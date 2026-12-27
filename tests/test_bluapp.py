"""The pack and check tools against APP-PACKAGE.md: a good package passes, and each way of being wrong is refused with
the installer's code."""

from __future__ import annotations

import hashlib
import io
import json
import struct
import subprocess
import sys
import tarfile
import zlib
from pathlib import Path

import pytest
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "tools"))
import bluapp  # noqa: E402
import pack  # noqa: E402


def png(width: int, height: int) -> bytes:
    def chunk(kind, body):
        return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
    rows = b"".join(b"\x00" + b"\x10\x60\xc0\xff" * width for _ in range(height))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))


APP_JSON = {
    "id": "com.oceanblu.example", "version": "1.2.3",
    "name": {"en": "Example", "bn": "উদাহরণ"}, "summary": {"en": "An example", "bn": "একটি উদাহরণ"},
    "changes": {"en": "First version.", "bn": "প্রথম সংস্করণ।"}, "category": "tools",
    "publisher": {"id": "oceanblu", "name": "OceanBlu Technologies & Ventures Ltd."},
    "access": ["notices", "files.write:Documents"],
    "bluaos": {"generation": 1, "min_build": 29, "needs_blu": False},
    "entry": {"run": "bin/example", "args": []}, "files": ["bin", "lib"],
}


@pytest.fixture()
def keyfile(tmp_path):
    key = Ed25519PrivateKey.generate()
    path = tmp_path / "keys" / "app-test.key"
    path.parent.mkdir()
    path.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                       serialization.NoEncryption()))
    pub = tmp_path / "keys" / "app-test.pub"
    pub.write_bytes(key.public_key().public_bytes(serialization.Encoding.PEM,
                                                  serialization.PublicFormat.SubjectPublicKeyInfo))
    return path, key


@pytest.fixture()
def app_dir(tmp_path):
    root = tmp_path / "example"
    (root / "bin").mkdir(parents=True)
    (root / "lib" / "example").mkdir(parents=True)
    (root / "bin" / "example").write_text("#!/usr/bin/python3\nprint('hi')\n")
    (root / "bin" / "example").chmod(0o755)
    (root / "lib" / "example" / "__init__.py").write_text("")
    (root / "app.json").write_text(json.dumps(APP_JSON, ensure_ascii=False))
    (root / "icon.png").write_bytes(png(256, 256))
    return root


@pytest.fixture()
def packed(app_dir, keyfile, tmp_path, monkeypatch):
    monkeypatch.setattr(pack, "source_state", lambda _d: (1762250400, "0" * 40, True))
    target, checked, info = pack.pack(app_dir, keyfile[0], tmp_path / "dist", [keyfile[0].parent])
    return target, checked, info, bluapp.trusted_keys([keyfile[0].parent])


def members(path: Path) -> list[tarfile.TarInfo]:
    with tarfile.open(path) as tar:
        return tar.getmembers()


def rebuild(path: Path, target: Path, change) -> Path:
    """The package's members, passed through change(list of (TarInfo, bytes)), written as a new package."""
    with tarfile.open(path) as tar:
        items = [(m, tar.extractfile(m).read()) for m in tar.getmembers()]
    items = change(items)
    with tarfile.open(target, "w", format=tarfile.PAX_FORMAT) as tar:
        for info, data in items:
            info.size = len(data)
            tar.addfile(info, io.BytesIO(data))
    return target


def resign(items, key, edit):
    manifest = json.loads(items[0][1])
    edit(manifest)
    raw = bluapp.manifest_bytes(manifest)
    items[0] = (items[0][0], raw)
    items[1] = (items[1][0], key.sign(raw))
    return items


def test_good_package(packed):
    target, checked, info, _keys = packed
    assert target.name == "com.oceanblu.example-1.2.3.bluapp"
    assert [m.name for m in members(target)] == ["manifest.json", "manifest.sig", "icon.png", "app.tar"]
    m = checked.manifest
    assert m["kind"] == "app" and m["format"] == 1 and m["test"] is True
    assert [f["name"] for f in m["files"]] == ["icon.png", "app.tar"]
    assert m["made"] == "2025-11-04T16:00:00+06:00"
    assert checked.manifest_bytes == bluapp.manifest_bytes(m)  # canonical: sorted keys
    assert list(json.loads(checked.manifest_bytes)) == sorted(m)
    assert "bin/example" in checked.files and checked.notes == []
    assert "category" not in m and "files" in m and isinstance(m["files"], list)


def test_app_tar_rules(packed):
    target = packed[0]
    with tarfile.open(target) as outer:
        inner = outer.extractfile("app.tar").read()
    with tarfile.open(fileobj=io.BytesIO(inner)) as tar:
        for member in tar.getmembers():
            assert member.uid == 0 and member.gid == 0
            assert (member.mode & 0o7777) in ((0o755,) if member.isdir() else (0o644, 0o755))
        assert tar.getmember("bin/example").mode & 0o7777 == 0o755
        assert tar.getmember("lib/example/__init__.py").mode & 0o7777 == 0o644


def test_same_commit_same_bytes(app_dir, keyfile, tmp_path, monkeypatch):
    monkeypatch.setattr(pack, "source_state", lambda _d: (1762250400, "0" * 40, True))
    a = pack.pack(app_dir, keyfile[0], tmp_path / "a", [keyfile[0].parent])[0].read_bytes()
    b = pack.pack(app_dir, keyfile[0], tmp_path / "b", [keyfile[0].parent])[0].read_bytes()
    assert hashlib.sha256(a).digest() == hashlib.sha256(b).digest()


def test_untrusted_signer(packed, tmp_path):
    other = Ed25519PrivateKey.generate().public_key()
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(packed[0], {bluapp.key_id(other): other})
    assert refused.value.code == "untrusted-signer"


def test_signature_invalid(packed, tmp_path):
    def flip(items):
        raw = bytearray(items[0][1])
        raw[raw.index(b'"Example"') + 1] ^= 0x20  # Example -> example: one bit
        items[0] = (items[0][0], bytes(raw))
        return items
    bad = rebuild(packed[0], tmp_path / packed[0].name, flip)
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(bad, packed[3])
    assert refused.value.code == "signature-invalid"


def test_test_signed_on_release(packed):
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(packed[0], packed[3], release=True)
    assert refused.value.code == "test-signed"


@pytest.mark.parametrize("edit, code", [
    (lambda m: m.update(access=m["access"] + ["files.write:Secrets"]), "access-unknown"),
    (lambda m: m.update(access=m["access"] + ["vault"]), "access-unknown"),
    (lambda m: m.update(kind="agent"), "bad-package"),
    (lambda m: m.update(format=2), "bad-package"),
    (lambda m: m["name"].pop("bn"), "bad-package"),
    (lambda m: m["name"].update(en="x" * 41), "bad-package"),
    (lambda m: m.update(id="Com.OceanBlu.Docs"), "bad-package"),
    (lambda m: m.update(version="1.2"), "bad-package"),
    (lambda m: m.update(made="2026-11-04 18:00"), "bad-package"),
    (lambda m: m["files"][1].update(sha256="0" * 64), "bad-package"),
    (lambda m: m.update(installed_size=m["installed_size"] + 1), "bad-package"),
    (lambda m: m["entry"].update(run="bin/missing"), "bad-package"),
])
def test_manifest_refusals(packed, keyfile, tmp_path, edit, code):
    bad = rebuild(packed[0], tmp_path / packed[0].name, lambda items: resign(items, keyfile[1], edit))
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(bad, packed[3])
    assert refused.value.code == code


def test_member_order_and_extras(packed, tmp_path):
    swapped = rebuild(packed[0], tmp_path / packed[0].name, lambda items: [items[0], items[1], items[3], items[2]])
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(swapped, packed[3])
    assert refused.value.code == "bad-package"

    (tmp_path / "extra").mkdir()
    extra = rebuild(packed[0], tmp_path / "extra" / packed[0].name,
                    lambda items: items + [(tarfile.TarInfo("extra.txt"), b"more")])
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(extra, packed[3])
    assert refused.value.code == "bad-package"


def test_unsafe_app_tar(packed, keyfile, tmp_path):
    def with_link(items):
        inner = io.BytesIO()
        with tarfile.open(fileobj=inner, mode="w", format=tarfile.PAX_FORMAT) as tar:
            info = tarfile.TarInfo("bin/example")
            data = b"#!/bin/sh\n"
            info.size, info.mode = len(data), 0o755
            tar.addfile(info, io.BytesIO(data))
            link = tarfile.TarInfo("lib/evil")
            link.type, link.linkname = tarfile.SYMTYPE, "/etc/shadow"
            tar.addfile(link)
        data = inner.getvalue()
        items[3] = (items[3][0], data)
        return resign(items, keyfile[1], lambda m: (m["files"][1].update(sha256=hashlib.sha256(data).hexdigest(),
                                                                          size=len(data)),
                                                     m.update(installed_size=10)))
    bad = rebuild(packed[0], tmp_path / packed[0].name, with_link)
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(bad, packed[3])
    assert refused.value.code == "unsafe-files"


def test_icon_must_be_256(app_dir, keyfile, tmp_path, monkeypatch):
    (app_dir / "icon.png").write_bytes(png(128, 128))
    monkeypatch.setattr(pack, "source_state", lambda _d: (1762250400, "0" * 40, True))
    with pytest.raises(bluapp.Refused) as refused:
        pack.pack(app_dir, keyfile[0], tmp_path / "dist", [keyfile[0].parent])
    assert refused.value.code == "bad-package" and "256" in refused.value.detail


def test_wrong_file_name(packed, tmp_path):
    renamed = tmp_path / "com.oceanblu.example-9.9.9.bluapp"
    renamed.write_bytes(packed[0].read_bytes())
    with pytest.raises(bluapp.Refused) as refused:
        bluapp.check_package(renamed, packed[3])
    assert refused.value.code == "wrong-package"


def test_catalogue_checks(packed):
    target, checked, _info, keys = packed
    entry = {"sha256": checked.sha256, "id": "com.oceanblu.example", "version": "1.2.3",
             "access": ["files.write:Documents", "notices"]}
    bluapp.check_package(target, keys, catalogue=entry)
    for change, code in [({"sha256": "0" * 64}, "checksum-mismatch"), ({"version": "1.2.4"}, "wrong-package"),
                         ({"access": ["notices"]}, "access-mismatch")]:
        with pytest.raises(bluapp.Refused) as refused:
            bluapp.check_package(target, keys, catalogue={**entry, **change})
        assert refused.value.code == code


def test_key_id_matches_openssl(keyfile):
    pub = keyfile[0].parent / "app-test.pub"
    der = subprocess.run(["openssl", "pkey", "-pubin", "-in", str(pub), "-outform", "DER"],
                         capture_output=True, check=True).stdout
    assert bluapp.key_id(bluapp.load_public(pub)) == hashlib.sha256(der[-32:]).hexdigest()[:16]


def test_committed_test_key():
    key = bluapp.load_public(REPO / "keys" / "app-test.pub")
    assert bluapp.key_id(key) == "1df03283dc4c0900"
