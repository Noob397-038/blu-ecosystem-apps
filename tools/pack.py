#!/usr/bin/env python3
"""Pack an app of this repository into <id>-<version>.bluapp, exactly as contract 1.0's APP-PACKAGE.md says, sign
it with an app key, and check the result.

    tools/pack.py apps/docs                       # signs with the TEST app key (~/bluaos-build/keys/app-test.key)
    tools/pack.py apps/docs --key PATH --out DIR

An app folder holds:
    app.json      the manifest's own fields (id, version, name, summary, changes, publisher, bluaos, entry, access),
                  plus `category` (for the catalogue, not signed) and `files`: what goes into app.tar
    icon.png      256 x 256 PNG
    vendor.lock   optional: pure-Python wheels, one per line "file sha256 url"; unpacked into lib/, their licence
                  files into licenses/<name>/

The package is the same bytes every time for the same commit: `made` and every mtime are the commit's time, members
and files are in sorted order, owners are 0:0, and Ed25519 signatures are deterministic. A tree with changes not yet
committed packs with the current time and is marked so; tools/publish.py refuses those.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import bluapp  # noqa: E402

REPO = Path(__file__).resolve().parent.parent
DEFAULT_KEY = Path.home() / "bluaos-build" / "keys" / "app-test.key"
DEFAULT_TRUST = REPO / "keys"
WHEELS = Path.home() / ".cache" / "blu-apps" / "wheels"
SIGNED_FIELDS = ("access", "bluaos", "changes", "entry", "id", "name", "publisher", "summary", "version")
SKIP = {"__pycache__", ".pytest_cache", ".mypy_cache"}


def git(*args: str) -> str:
    return subprocess.run(["git", "-C", str(REPO), *args], check=True, capture_output=True, text=True).stdout.strip()


def source_state(app_dir: Path) -> tuple[int, str, bool]:
    """(epoch for `made` and mtimes, commit, clean): the commit's time when the app folder has nothing uncommitted."""
    commit = git("rev-parse", "HEAD")
    dirty = bool(git("status", "--porcelain", "--", str(app_dir.relative_to(REPO)), "tools"))
    epoch = int(time.time()) if dirty else int(git("log", "-1", "--format=%ct"))
    return epoch, commit, not dirty


def fetch_wheel(name: str, sha256: str, url: str) -> Path:
    WHEELS.mkdir(parents=True, exist_ok=True)
    path = WHEELS / name
    if not path.exists() or hashlib.sha256(path.read_bytes()).hexdigest() != sha256:
        with urllib.request.urlopen(url, timeout=60) as answer:
            data = answer.read()
        if hashlib.sha256(data).hexdigest() != sha256:
            raise SystemExit(f"{name}: downloaded file is not the locked SHA-256")
        path.write_bytes(data)
    return path


def vendor(lock: Path, stage: Path) -> list[str]:
    """Unpack each locked wheel's importable files into stage/lib and its licences into stage/licenses/<dist>."""
    done = []
    for line in lock.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        name, sha256, url = line.split()
        wheel = fetch_wheel(name, sha256, url)
        dist = name.split("-")[0]
        with zipfile.ZipFile(wheel) as archive:
            for info in archive.infolist():
                parts = Path(info.filename).parts
                if info.is_dir() or ".." in parts or info.filename.startswith("/"):
                    continue
                if parts[0].endswith(".dist-info"):
                    if any(word in parts[-1].upper() for word in ("LICENSE", "LICENCE", "COPYING", "NOTICE")):
                        target = stage / "licenses" / dist / Path(*parts[1:])
                    else:
                        continue
                else:
                    if any(part in SKIP for part in parts):
                        continue
                    target = stage / "lib" / Path(*parts)
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(archive.read(info))
                target.chmod(0o644)
        done.append(name)
    return done


def stage_files(app_dir: Path, spec: dict, stage: Path) -> None:
    for entry in spec["files"]:
        source = app_dir / entry
        if not source.exists():
            raise SystemExit(f"{source}: listed in app.json files but missing")
        if source.is_dir():
            shutil.copytree(source, stage / entry, symlinks=True,
                            ignore=lambda _d, names: [n for n in names if n in SKIP or n.endswith((".pyc", ".pyo"))])
        else:
            (stage / entry).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, stage / entry, follow_symlinks=False)
    for path in stage.rglob("*"):
        if path.is_symlink():
            raise SystemExit(f"{path.relative_to(stage)}: a link; app.tar takes regular files only")
        if path.is_dir():
            path.chmod(0o755)
        else:
            path.chmod(0o755 if path.stat().st_mode & 0o100 else 0o644)
    run = stage / spec["entry"]["run"]
    if not run.is_file():
        raise SystemExit(f"entry.run {spec['entry']['run']} is not in the app's files")
    run.chmod(0o755)


def pack(app_dir: Path, key_path: Path, out_dir: Path, trust: list[Path],
         release: bool = False) -> tuple[Path, bluapp.Checked, dict]:
    app_dir = app_dir.resolve()
    spec = json.loads((app_dir / "app.json").read_text(encoding="utf-8"))
    key = bluapp.load_private(key_path)
    public = key.public_key()
    test = not release
    if release and "test" in key_path.name:
        raise SystemExit(f"{key_path} looks like a test key; a release package is signed with a release app key")
    epoch, commit, clean = source_state(app_dir)
    icon = (app_dir / "icon.png").read_bytes()
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="bluapp-") as tmp:
        stage = Path(tmp) / "stage"
        stage.mkdir()
        stage_files(app_dir, spec, stage)
        vendored = vendor(app_dir / "vendor.lock", stage) if (app_dir / "vendor.lock").exists() else []
        for path in stage.rglob("*"):
            if path.is_dir():
                path.chmod(0o755)
        app_tar = Path(tmp) / "app.tar"
        installed = bluapp.make_app_tar(stage, app_tar, epoch)
        tar_size, tar_sha = bluapp.file_digest(app_tar)
        fields = {name: spec[name] for name in SIGNED_FIELDS}
        fields.update({
            "files": [{"name": "icon.png", "sha256": bluapp.sha256_bytes(icon), "size": len(icon)},
                      {"name": "app.tar", "sha256": tar_sha, "size": tar_size}],
            "format": bluapp.FORMAT,
            "installed_size": installed,
            "kind": "app",
            "made": bluapp.iso_time(epoch),
            "signer": bluapp.key_id(public),
            "test": test,
        })
        bluapp.check_fields(fields)
        manifest = bluapp.manifest_bytes(fields)
        if len(manifest) > bluapp.MANIFEST_MOST:
            raise SystemExit("manifest.json over 64 KiB")
        signature = key.sign(manifest)
        target = out_dir / f"{fields['id']}-{fields['version']}.bluapp"
        bluapp.write_package(target, manifest, signature, icon, app_tar, epoch)
    keys = bluapp.trusted_keys(trust)
    keys.setdefault(bluapp.key_id(public), public)
    checked = bluapp.check_package(target, keys)
    info = {"id": fields["id"], "version": fields["version"], "file": target.name, "sha256": checked.sha256,
            "size": checked.size, "installed_size": installed, "signer": fields["signer"], "test": test,
            "made": fields["made"], "commit": commit, "clean": clean, "category": spec.get("category"),
            "vendored": vendored}
    (out_dir / (target.name + ".json")).write_text(json.dumps(info, indent=1, sort_keys=True) + "\n")
    return target, checked, info


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("app", type=Path, help="the app's folder, e.g. apps/docs")
    parser.add_argument("--key", type=Path, default=DEFAULT_KEY, help="the app key (Ed25519 PEM) to sign with")
    parser.add_argument("--out", type=Path, default=REPO / "dist", help="where the .bluapp goes")
    parser.add_argument("--release", action="store_true",
                        help="sign as a release package (\"test\": false); the default is a test package")
    parser.add_argument("--trust", type=Path, action="append", default=None,
                        help="trusted public keys (.pub files or folders) to check against; default keys/")
    args = parser.parse_args()
    target, checked, info = pack(args.app, args.key, args.out, args.trust or [DEFAULT_TRUST], args.release)
    print(f"{target}  {info['size']} bytes  sha256 {info['sha256']}")
    print(f"  signer {info['signer']}{' (test)' if info['test'] else ''}  made {info['made']}  "
          f"commit {info['commit'][:12]}{'' if info['clean'] else ' + uncommitted changes'}")
    for note in checked.notes:
        print("  note:", note)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
