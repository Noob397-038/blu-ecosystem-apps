#!/usr/bin/env python3
"""Publish signed .bluapp files to the app server's folder (Builder 3's server lists packages from there).

    tools/publish.py dist/com.oceanblu.docs-1.0.0.bluapp
    tools/publish.py --dest builder@appserver.local:/srv/blu-apps/packages FILE...
    tools/publish.py --dry-run FILE
    tools/publish.py --install-key         # put keys/app-test.pub where the server trusts it (once)

Builder 3's server (4 Nov): packages are copied with rsync to <dest>/<id>-<version>.bluapp; the TEST app key's
public half goes in /srv/blu-apps/keys/test/<key id>.pub (keys/test/, not keys/, or every package is refused);
a version is never republished with different bytes (to fix a package, raise its version); every manifest has
"changes" in English and Bangla (tools/bluapp.py refuses one without).

For each file, in this order, and nothing is copied unless all hold:
  1. it passes our own check (tools/bluapp.py) against keys/, and Blu AOS's checker
     (python3 -m bluaos.appkg check FILE, from ~/bluaos-layer) when that is there;
  2. it was packed from committed sources (its .json beside it says clean), so its bytes come from one commit;
  3. a version, once published, is never published again with different bytes: releases.json (in this repository)
     and the server's copy, if one is there, must be these bytes or absent.
It is copied with rsync (which writes a hidden temporary file and renames it, so the server never lists half a
file), then its SHA-256 is read back from the server and compared. releases.json gets one line per published version; commit it afterwards.
"""

from __future__ import annotations

import argparse
import json
import shlex
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import bluapp  # noqa: E402

REPO = Path(__file__).resolve().parent.parent
DEST = "builder@appserver.local:/srv/blu-apps/packages"
KEYS_DEST = "builder@appserver.local:/srv/blu-apps/keys/test"
RELEASES = REPO / "releases.json"
LAYER = Path.home() / "bluaos-layer"
SSH = ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=10"]


def reference_check(path: Path) -> str:
    """Blu AOS's own checker, if Builder 2 has pushed it; '' when it is not there yet."""
    if not (LAYER / "bluaos" / "appkg.py").exists() and not (LAYER / "bluaos" / "appkg").is_dir():
        return ""
    result = subprocess.run([sys.executable, "-m", "bluaos.appkg", "check", str(path.resolve())], cwd=LAYER,
                            capture_output=True, text=True)
    if result.returncode != 0:
        raise SystemExit(f"{path.name}: Blu AOS's checker refused it:\n{result.stdout}{result.stderr}")
    return (result.stdout.strip().splitlines() or ["ok"])[-1]


def install_key() -> None:
    public = REPO / "keys" / "app-test.pub"
    kid = bluapp.key_id(bluapp.load_public(public))
    host, folder = KEYS_DEST.split(":", 1)
    target = f"{folder}/{kid}.pub"
    made = remote(host, f"mkdir -p {shlex.quote(folder)}")
    if made.returncode != 0:
        raise SystemExit(f"cannot make {KEYS_DEST}: {made.stderr.strip()}")
    subprocess.run(["rsync", "--chmod=F0644", "-e", " ".join(SSH), str(public), f"{host}:{target}"], check=True)
    back = remote(host, f"openssl pkey -pubin -in {shlex.quote(target)} -outform DER | tail -c 32 | sha256sum")
    got = back.stdout.split()[0][:16] if back.stdout.strip() else ""
    if got != kid:
        raise SystemExit(f"{host}:{target} reads back as key id {got!r}, not {kid}")
    print(f"test key {kid} installed at {host}:{target} (read back: {got})")


def remote(host: str, command: str) -> subprocess.CompletedProcess:
    return subprocess.run(SSH + [host, command], capture_output=True, text=True, timeout=120)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("files", nargs="*", type=Path)
    parser.add_argument("--install-key", action="store_true",
                        help="copy keys/app-test.pub to the server's keys/test/<key id>.pub and read it back")
    parser.add_argument("--dest", default=DEST)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    if args.install_key:
        install_key()
    if not args.files:
        return 0
    host, folder = args.dest.split(":", 1)
    keys = bluapp.trusted_keys([REPO / "keys"])
    releases = json.loads(RELEASES.read_text()) if RELEASES.exists() else []
    for path in args.files:
        checked = bluapp.check_package(path, keys)
        m = checked.manifest
        info_path = path.with_name(path.name + ".json")
        info = json.loads(info_path.read_text()) if info_path.exists() else {}
        if not info.get("clean") or info.get("sha256") != checked.sha256:
            raise SystemExit(f"{path.name}: not packed from committed sources (see {info_path.name}); "
                             "commit, pack again, then publish")
        ref = reference_check(path)
        for one in releases:
            if (one["id"], one["version"]) == (m["id"], m["version"]) and one["sha256"] != checked.sha256:
                raise SystemExit(f"{path.name}: {m['version']} was published before with other bytes "
                                 f"({one['sha256']}); give it a new version")
        target = f"{folder.rstrip('/')}/{path.name}"
        there = remote(host, f"test -e {shlex.quote(target)} && sha256sum {shlex.quote(target)} || true")
        if there.returncode != 0:
            raise SystemExit(f"cannot reach {host}: {there.stderr.strip()}")
        existing = there.stdout.split()[0] if there.stdout.strip() else ""
        if existing and existing != checked.sha256:
            raise SystemExit(f"{host}:{target} is other bytes ({existing}); a version is never replaced")
        print(f"{path.name}: checked ok (ours{'; Blu AOS: ' + ref if ref else '; Blu AOS checker not pushed yet'})")
        if args.dry_run:
            print(f"  would copy to {host}:{target}")
            continue
        if existing:
            print(f"  already on the server with the same bytes")
        else:
            subprocess.run(["rsync", "--ignore-existing", "--chmod=F0644", "-e", " ".join(SSH), str(path),
                            f"{host}:{target}"], check=True)
            moved = remote(host, f"sha256sum {shlex.quote(target)}")
            if moved.returncode != 0 or moved.stdout.split()[0] != checked.sha256:
                raise SystemExit(f"  copy failed or changed on the way: {moved.stdout}{moved.stderr}")
            print(f"  copied to {host}:{target}, sha256 read back {moved.stdout.split()[0]}")
        if not any((r["id"], r["version"]) == (m["id"], m["version"]) for r in releases):
            releases.append({"id": m["id"], "version": m["version"], "file": path.name, "sha256": checked.sha256,
                             "size": checked.size, "signer": m["signer"], "test": m["test"], "made": m["made"],
                             "commit": info.get("commit"), "server": f"{host}:{target}"})
            RELEASES.write_text(json.dumps(releases, indent=1, ensure_ascii=False) + "\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
