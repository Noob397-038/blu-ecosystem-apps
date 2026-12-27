#!/usr/bin/env python3
"""Check .bluapp files the way Blu AOS's installer does (contract 1.0, APP-PACKAGE.md), offline.

    tools/check.py dist/com.oceanblu.docs-1.0.0.bluapp [more files]
    tools/check.py --release FILE          # as a release Blu AOS: a test-signed package is refused
    tools/check.py --trust DIR_OR_PUB FILE  # trusted app public keys (default: keys/ of this repository)

Prints "ok" and the manifest's main fields for each good file, or "refused (<code>): what"; exits 1 if any is
refused. When Blu AOS's own checker is in ~/bluaos-layer (python3 -m bluaos.appkg check FILE), tools/release.py runs
that too.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import bluapp  # noqa: E402

REPO = Path(__file__).resolve().parent.parent


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("files", nargs="+", type=Path)
    parser.add_argument("--trust", type=Path, action="append", default=None)
    parser.add_argument("--release", action="store_true")
    args = parser.parse_args()
    keys = bluapp.trusted_keys(args.trust or [REPO / "keys"])
    bad = 0
    for path in args.files:
        try:
            checked = bluapp.check_package(path, keys, release=args.release)
        except bluapp.Refused as refused:
            print(f"{path}: refused ({refused.code}): {refused.detail}")
            bad += 1
            continue
        except OSError as error:
            print(f"{path}: cannot read: {error}")
            bad += 1
            continue
        m = checked.manifest
        print(f"{path}: ok  {m['id']} {m['version']}  {checked.size} bytes  sha256 {checked.sha256}")
        print(f"  {m['name']['en']} / {m['name']['bn']}  signer {m['signer']}{' (test)' if m['test'] else ''}  "
              f"access {', '.join(m['access'])}  installed {m['installed_size']} bytes in {len(checked.files)} files")
        for note in checked.notes:
            print("  note:", note)
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
