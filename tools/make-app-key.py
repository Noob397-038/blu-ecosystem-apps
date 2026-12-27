#!/usr/bin/env python3
"""Make an Ed25519 app key, outside every repository.

    tools/make-app-key.py                          # the TEST app key: ~/bluaos-build/keys/app-test.key (0600)
                                                   # and its public half, keys/app-test.pub in this repository
    tools/make-app-key.py --private P --public Q   # elsewhere

The private half is PEM (PKCS#8, unencrypted, mode 0600) and never goes in a repository; this refuses to write it
inside one. The public half is PEM (SubjectPublicKeyInfo), the same form as Blu AOS's bluaos/data/update-key.pub.
Prints the key id: the first 16 hex characters of the SHA-256 of the 32-byte raw public key (contract README.md).
An existing key is never overwritten.
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import bluapp  # noqa: E402

REPO = Path(__file__).resolve().parent.parent


def inside_repository(path: Path) -> bool:
    probe = path.parent
    while not probe.exists():
        probe = probe.parent
    result = subprocess.run(["git", "-C", str(probe), "rev-parse", "--is-inside-work-tree"],
                            capture_output=True, text=True)
    return result.returncode == 0 and result.stdout.strip() == "true"


def main() -> int:
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--private", type=Path, default=Path.home() / "bluaos-build" / "keys" / "app-test.key")
    parser.add_argument("--public", type=Path, default=REPO / "keys" / "app-test.pub")
    args = parser.parse_args()
    private, public = args.private.expanduser().resolve(), args.public.resolve()
    if private.exists():
        raise SystemExit(f"{private} exists; not overwriting a key")
    if inside_repository(private):
        raise SystemExit(f"{private} is inside a git repository; a private key never goes in one")
    key = Ed25519PrivateKey.generate()
    pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                            serialization.NoEncryption())
    private.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    descriptor = os.open(private, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(descriptor, "wb") as handle:
        handle.write(pem)
    public.parent.mkdir(parents=True, exist_ok=True)
    public.write_bytes(key.public_key().public_bytes(serialization.Encoding.PEM,
                                                     serialization.PublicFormat.SubjectPublicKeyInfo))
    print(f"private: {private} (0600, not in any repository)")
    print(f"public:  {public}")
    print(f"key id:  {bluapp.key_id(key.public_key())}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
