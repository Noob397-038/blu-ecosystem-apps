"""The .bluapp package, as contract 1.0 (bluaos-layer docs/contract/APP-PACKAGE.md) says: how one is made and signed
here, and how it is checked before it goes anywhere.

    <id>-<version>.bluapp   an uncompressed POSIX/PAX tar, its members in exactly this order, nothing else:
      manifest.json         what the app is; at most 64 KiB; sorted keys, so the same app gives the same bytes
      manifest.sig          Ed25519 signature of manifest.json's bytes, 64 raw bytes, made with an app key
      icon.png              256 x 256 PNG, at most 256 KiB
      app.tar               the app's own files: regular files and folders only, modes 0644/0755

`check_package` runs, offline, every check Blu AOS's installer runs that does not need the catalogue or the disk
(APP-PACKAGE.md "How Blu AOS installs an app", step 2), in the same order and with the same refusal codes, plus the
field rules of the manifest table. It is our own check, kept until Blu AOS's reference checker
(`python3 -m bluaos.appkg check FILE`) is pushed; after that both are run before every release.

Only the standard library and `cryptography` (for Ed25519) are used. The tar is only ever read member by member,
never extracted to a path the package chose.
"""

from __future__ import annotations

import base64
import datetime as _dt
import hashlib
import io
import json
import os
import re
import stat
import struct
import tarfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

FORMAT = 1
MEMBERS = ("manifest.json", "manifest.sig", "icon.png", "app.tar")
MANIFEST_MOST = 64 * 1024
SIGNATURE_SIZE = 64
ICON_MOST = 256 * 1024
ICON_SIZE = (256, 256)
PACKAGE_MOST = 1 << 30
PATH_MOST = 255
CHUNK = 4 << 20

ID_RE = re.compile(r"^[a-z][a-z0-9-]*(\.[a-z][a-z0-9-]*){2,}$")
ID_MOST = 64
VERSION_RE = re.compile(r"^(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})$")
PUBLISHER_RE = re.compile(r"^[a-z][a-z0-9-]{1,31}$")
HEX64 = re.compile(r"^[0-9a-f]{64}$")
KEY_ID_RE = re.compile(r"^[0-9a-f]{16}$")
# ISO 8601 with its offset, as README.md's common rules say.
TIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?[+-]\d{2}:\d{2}$")

PLACES = ("Documents", "Downloads", "Pictures", "Music", "Videos", "Desktop")
PLAIN_ACCESS = ("files.pick", "network", "sound", "microphone", "camera", "notices", "blu.work", "cursor")
TEXT_MOST = {"name": 40, "summary": 120, "changes": 2000}
CATEGORIES = ("documents", "communication", "meetings", "finance", "operations", "tools")
DHAKA = _dt.timezone(_dt.timedelta(hours=6))


class Refused(Exception):
    """A package that is not taken. `code` is the contract's refusal code; `detail` says what, for people."""

    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code}: {detail}" if detail else code)
        self.code = code
        self.detail = detail


# --- keys ------------------------------------------------------------------------------------------------------------

def raw_public(public_key) -> bytes:
    from cryptography.hazmat.primitives import serialization
    return public_key.public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)


def key_id(public_key) -> str:
    """README.md: the first 16 hex characters of the SHA-256 of the 32-byte raw Ed25519 public key."""
    return hashlib.sha256(raw_public(public_key)).hexdigest()[:16]


def load_private(path: Path):
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    key = serialization.load_pem_private_key(Path(path).read_bytes(), password=None)
    if not isinstance(key, Ed25519PrivateKey):
        raise ValueError(f"{path} is not an Ed25519 private key")
    return key


def load_public(path: Path):
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    key = serialization.load_pem_public_key(Path(path).read_bytes())
    if not isinstance(key, Ed25519PublicKey):
        raise ValueError(f"{path} is not an Ed25519 public key")
    return key


def trusted_keys(paths: Iterable[Path]) -> dict[str, object]:
    """key id -> public key, for every .pub file given (files, or folders of them)."""
    keys = {}
    for path in paths:
        path = Path(path)
        for one in sorted(path.glob("*.pub")) if path.is_dir() else [path]:
            key = load_public(one)
            keys[key_id(key)] = key
    return keys


# --- small readers -----------------------------------------------------------------------------------------------------

def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def file_digest(path: Path) -> tuple[int, str]:
    h, size = hashlib.sha256(), 0
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(CHUNK), b""):
            h.update(block)
            size += len(block)
    return size, h.hexdigest()


def png_size(data: bytes) -> tuple[int, int]:
    """Width and height of a PNG, after checking its signature, its IHDR and every chunk's CRC up to IEND."""
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("not a PNG")
    pos, size, seen_end = 8, None, False
    while pos + 8 <= len(data):
        length, kind = struct.unpack(">I4s", data[pos:pos + 8])
        body = data[pos + 8:pos + 8 + length]
        crc = data[pos + 8 + length:pos + 12 + length]
        if len(body) != length or len(crc) != 4 or zlib.crc32(kind + body) != struct.unpack(">I", crc)[0]:
            raise ValueError("a damaged PNG chunk")
        if size is None:
            if kind != b"IHDR" or length != 13:
                raise ValueError("no IHDR first")
            size = struct.unpack(">II", body[:8])
        if kind == b"IEND":
            seen_end = True
            break
        pos += 12 + length
    if size is None or not seen_end:
        raise ValueError("a PNG cut short")
    return size


# --- app.tar ---------------------------------------------------------------------------------------------------------

def _tar_info(name: str, size: int, mode: int, directory: bool, mtime: int) -> tarfile.TarInfo:
    info = tarfile.TarInfo(name)
    info.type = tarfile.DIRTYPE if directory else tarfile.REGTYPE
    info.size = 0 if directory else size
    info.mode, info.mtime, info.uid, info.gid, info.uname, info.gname = mode, mtime, 0, 0, "", ""
    return info


def make_app_tar(root: Path, target: Path, mtime: int) -> int:
    """app.tar from the folder `root`: folders and files in sorted order, owned by 0:0, mtime fixed, folders and
    executables 0755, other files 0644. Refuses anything that is not a regular file or a folder. Returns the
    installed size (the total of the files' sizes)."""
    root = Path(root)
    entries: list[tuple[str, Path]] = []
    for dirpath, dirnames, filenames in os.walk(root, followlinks=False):
        dirnames.sort()
        here = Path(dirpath)
        for name in sorted(dirnames) + sorted(filenames):
            path = here / name
            rel = path.relative_to(root).as_posix()
            entries.append((rel, path))
    entries.sort(key=lambda item: item[0])
    installed = 0
    with tarfile.open(target, "w", format=tarfile.PAX_FORMAT) as tar:
        for rel, path in entries:
            mode = os.lstat(path).st_mode
            if len(rel.encode()) > PATH_MOST:
                raise Refused("unsafe-files", f"path over {PATH_MOST} bytes: {rel}")
            if stat.S_ISDIR(mode):
                tar.addfile(_tar_info(rel, 0, 0o755, True, mtime))
            elif stat.S_ISREG(mode):
                size = os.path.getsize(path)
                executable = bool(mode & stat.S_IXUSR)
                with open(path, "rb") as handle:
                    tar.addfile(_tar_info(rel, size, 0o755 if executable else 0o644, False, mtime), handle)
                installed += size
            else:
                raise Refused("unsafe-files", f"not a regular file or folder: {rel}")
    return installed


def check_app_tar(stream, entry_run: str | None = None) -> tuple[int, set[str]]:
    """APP-PACKAGE.md's app.tar rules, read member by member. Returns (installed size, file names)."""
    installed, files, folders = 0, set(), set()
    try:
        with tarfile.open(fileobj=stream, mode="r|") as tar:
            for member in tar:
                name = member.name
                if not (member.isfile() or member.isdir()):
                    raise Refused("unsafe-files", f"not a regular file or folder: {name}")
                if (not name or name.startswith("/") or ".." in name.split("/") or "\\" in name
                        or "\x00" in name or len(name.encode()) > PATH_MOST):
                    raise Refused("unsafe-files", f"unsafe path: {name!r}")
                perm = member.mode & 0o7777
                if member.mode & (stat.S_ISUID | stat.S_ISGID):
                    raise Refused("unsafe-files", f"setuid or setgid: {name}")
                if member.isdir() and perm != 0o755:
                    raise Refused("unsafe-files", f"folder mode {perm:o}: {name}")
                if member.isfile() and perm not in (0o644, 0o755):
                    raise Refused("unsafe-files", f"file mode {perm:o}: {name}")
                key = name.rstrip("/")
                if key in files or key in folders:
                    raise Refused("unsafe-files", f"twice: {name}")
                if member.isdir():
                    folders.add(key)
                else:
                    files.add(key)
                    installed += member.size
                    if key == entry_run and perm != 0o755:
                        raise Refused("unsafe-files", f"entry not executable: {name}")
    except tarfile.TarError as error:
        raise Refused("unsafe-files", f"app.tar is not a tar: {error}") from None
    if entry_run is not None and entry_run not in files:
        raise Refused("bad-package", f"entry.run {entry_run!r} is not a file in app.tar")
    return installed, files


# --- the manifest ------------------------------------------------------------------------------------------------------

def manifest_bytes(fields: dict) -> bytes:
    """The manifest's bytes exactly as signed: UTF-8 JSON, sorted keys, one-space indent, ending in a newline."""
    return (json.dumps(fields, sort_keys=True, indent=1, ensure_ascii=False) + "\n").encode("utf-8")


def access_known(access: str) -> bool:
    if access in PLAIN_ACCESS:
        return True
    for prefix in ("files.read:", "files.write:"):
        if access.startswith(prefix) and access[len(prefix):] in PLACES:
            return True
    return False


def version_tuple(text: str) -> tuple[int, int, int]:
    if not isinstance(text, str) or not VERSION_RE.match(text):
        raise ValueError(f"not a MAJOR.MINOR.PATCH version: {text!r}")
    return tuple(int(part) for part in text.split("."))  # type: ignore[return-value]


def _both(fields: dict, name: str) -> None:
    value = fields.get(name)
    if not isinstance(value, dict) or set(value) - {"en", "bn"} or not all(
            isinstance(value.get(lang), str) and value[lang].strip() for lang in ("en", "bn")):
        raise Refused("bad-package", f"{name}: needs non-empty 'en' and 'bn'")
    for lang in ("en", "bn"):
        if len(value[lang]) > TEXT_MOST[name]:
            raise Refused("bad-package", f"{name}.{lang}: over {TEXT_MOST[name]} characters")


def check_fields(fields: dict) -> None:
    """The manifest table's rules (the parts the installer refuses as bad-package or access-unknown)."""
    if fields.get("kind") != "app":
        raise Refused("bad-package", f"kind {fields.get('kind')!r}")
    if fields.get("format") != FORMAT or isinstance(fields.get("format"), bool):
        raise Refused("bad-package", f"format {fields.get('format')!r}")
    app_id = fields.get("id")
    if not isinstance(app_id, str) or len(app_id) > ID_MOST or not ID_RE.match(app_id):
        raise Refused("bad-package", f"id {app_id!r}")
    try:
        version_tuple(fields.get("version"))
    except ValueError as error:
        raise Refused("bad-package", str(error)) from None
    for name in ("name", "summary", "changes"):
        _both(fields, name)
    publisher = fields.get("publisher")
    if (not isinstance(publisher, dict) or not isinstance(publisher.get("id"), str)
            or not PUBLISHER_RE.match(publisher["id"]) or not isinstance(publisher.get("name"), str)
            or not publisher["name"].strip()):
        raise Refused("bad-package", "publisher needs id and name")
    bluaos = fields.get("bluaos")
    if not isinstance(bluaos, dict):
        raise Refused("bad-package", "no bluaos")
    for name in ("generation", "min_build"):
        if not isinstance(bluaos.get(name), int) or isinstance(bluaos.get(name), bool) or bluaos[name] < 0:
            raise Refused("bad-package", f"bluaos.{name}")
    if not isinstance(bluaos.get("needs_blu"), bool):
        raise Refused("bad-package", "bluaos.needs_blu")
    if bluaos["needs_blu"]:
        if not isinstance(bluaos.get("min_blu"), int) or isinstance(bluaos.get("min_blu"), bool):
            raise Refused("bad-package", "bluaos.min_blu (needed with needs_blu)")
    elif "min_blu" in bluaos:
        raise Refused("bad-package", "bluaos.min_blu only with needs_blu")
    entry = fields.get("entry")
    if (not isinstance(entry, dict) or not isinstance(entry.get("run"), str) or not entry["run"]
            or not isinstance(entry.get("args"), list) or not all(isinstance(a, str) for a in entry["args"])):
        raise Refused("bad-package", "entry needs run and args")
    access = fields.get("access")
    if not isinstance(access, list) or not all(isinstance(a, str) for a in access) or len(set(access)) != len(access):
        raise Refused("bad-package", "access is not a list of distinct strings")
    for one in access:
        if not access_known(one):
            raise Refused("access-unknown", one)
    files = fields.get("files")
    if not isinstance(files, list) or [f.get("name") if isinstance(f, dict) else None for f in files] != [
            "icon.png", "app.tar"]:
        raise Refused("bad-package", "files is not icon.png then app.tar")
    for one in files:
        if not isinstance(one.get("size"), int) or isinstance(one.get("size"), bool) or one["size"] <= 0:
            raise Refused("bad-package", f"{one['name']}: size")
        if not isinstance(one.get("sha256"), str) or not HEX64.match(one["sha256"]):
            raise Refused("bad-package", f"{one['name']}: sha256")
    if not isinstance(fields.get("installed_size"), int) or isinstance(fields.get("installed_size"), bool):
        raise Refused("bad-package", "installed_size")
    if not isinstance(fields.get("signer"), str) or not KEY_ID_RE.match(fields["signer"]):
        raise Refused("bad-package", "signer is not a key id")
    if not isinstance(fields.get("test"), bool):
        raise Refused("bad-package", "test is not true or false")
    if not isinstance(fields.get("made"), str) or not TIME_RE.match(fields["made"]):
        raise Refused("bad-package", "made is not an ISO 8601 time with its offset")


# --- making a package --------------------------------------------------------------------------------------------------

def _outer(name: str, size: int, mtime: int) -> tarfile.TarInfo:
    return _tar_info(name, size, 0o644, False, mtime)


def write_package(target: Path, manifest: bytes, signature: bytes, icon: bytes, app_tar: Path, mtime: int) -> None:
    """The .bluapp, members in their order, written to TARGET.part then renamed."""
    part = target.with_name(target.name + ".part")
    with tarfile.open(part, "w", format=tarfile.PAX_FORMAT) as tar:
        tar.addfile(_outer("manifest.json", len(manifest), mtime), io.BytesIO(manifest))
        tar.addfile(_outer("manifest.sig", len(signature), mtime), io.BytesIO(signature))
        tar.addfile(_outer("icon.png", len(icon), mtime), io.BytesIO(icon))
        with open(app_tar, "rb") as handle:
            tar.addfile(_outer("app.tar", os.path.getsize(app_tar), mtime), handle)
    part.rename(target)


def iso_time(epoch: int) -> str:
    return _dt.datetime.fromtimestamp(epoch, DHAKA).isoformat(timespec="seconds")


# --- checking a package ------------------------------------------------------------------------------------------------

@dataclass
class Checked:
    manifest: dict
    manifest_bytes: bytes
    size: int
    sha256: str
    files: set[str] = field(default_factory=set)
    notes: list[str] = field(default_factory=list)


class _Hashing(io.RawIOBase):
    """A reader that hashes what passes through, so the whole file's SHA-256 is known after one pass."""

    def __init__(self, handle):
        self.handle, self.hash, self.count = handle, hashlib.sha256(), 0

    def readable(self):
        return True

    def readinto(self, buffer):
        data = self.handle.read(len(buffer))
        self.hash.update(data)
        self.count += len(data)
        buffer[:len(data)] = data
        return len(data)


def check_package(path: Path, keys: dict[str, object], release: bool = False,
                  catalogue: dict | None = None) -> Checked:
    """Every installer check that needs no disk, in the installer's order. `keys` is key id -> public key of the
    trusted app keys; `release` is True to check as a release Blu AOS would (no test key). `catalogue`, when given,
    is the catalogue's entry for the package (sha256, id, version, access), checked as the installer would."""
    from cryptography.exceptions import InvalidSignature
    path = Path(path)
    size = path.stat().st_size
    if size > PACKAGE_MOST:
        raise Refused("bad-package", "over 1 GiB")
    whole_size, whole_sha = file_digest(path)
    if catalogue is not None and catalogue.get("sha256") != whole_sha:
        raise Refused("checksum-mismatch", path.name)
    with open(path, "rb") as raw:
        try:
            tar = tarfile.open(fileobj=raw, mode="r|")
            names: list[str] = []
            contents: dict[str, bytes] = {}
            app_info = None
            for member in tar:
                names.append(member.name)
                if len(names) > len(MEMBERS) or member.name != MEMBERS[len(names) - 1] or not member.isfile():
                    raise Refused("bad-package", f"member {len(names)} is {member.name!r}, not "
                                                 f"{MEMBERS[len(names) - 1] if len(names) <= len(MEMBERS) else 'nothing'}")
                if member.name == "manifest.json" and member.size > MANIFEST_MOST:
                    raise Refused("bad-package", "manifest.json over 64 KiB")
                if member.name == "manifest.sig" and member.size != SIGNATURE_SIZE:
                    raise Refused("bad-package", "manifest.sig is not 64 bytes")
                if member.name == "icon.png" and member.size > ICON_MOST:
                    raise Refused("bad-package", "icon.png over 256 KiB")
                if member.name == "app.tar":
                    app_info = member
                    hashing = _Hashing(tar.extractfile(member))
                    manifest = _verified(contents, keys, release, catalogue, InvalidSignature)
                    _check_icon(manifest, contents["icon.png"])
                    installed, files = check_app_tar(io.BufferedReader(hashing, CHUNK), manifest["entry"]["run"])
                    while hashing.read(CHUNK):
                        pass
                    entry = manifest["files"][1]
                    if entry["size"] != member.size or entry["sha256"] != hashing.hash.hexdigest():
                        raise Refused("bad-package", "app.tar is not the size and SHA-256 the manifest says")
                    if installed != manifest["installed_size"]:
                        raise Refused("bad-package", f"installed_size {manifest['installed_size']} but app.tar's "
                                                     f"files come to {installed}")
                else:
                    contents[member.name] = tar.extractfile(member).read()
                    if member.name == "manifest.sig":
                        _verified(contents, keys, release, catalogue, InvalidSignature)
            tar.close()
        except (tarfile.TarError, EOFError) as error:
            raise Refused("bad-package", f"not a tar: {error}") from None
    if names[:2] != ["manifest.json", "manifest.sig"]:
        raise Refused("bad-package", "no manifest.json and manifest.sig first")
    if names != list(MEMBERS) or app_info is None:
        raise Refused("bad-package", f"members are {names}, not {list(MEMBERS)}")
    manifest = json.loads(contents["manifest.json"])
    expected = f"{manifest['id']}-{manifest['version']}.bluapp"
    notes = []
    if path.name != expected:
        raise Refused("wrong-package", f"file is {path.name}, its manifest says {expected}")
    if contents["manifest.json"] != manifest_bytes(manifest):
        notes.append("manifest.json is valid but not in the canonical sorted-keys form")
    return Checked(manifest, contents["manifest.json"], whole_size, whole_sha, files, notes)


def _verified(contents, keys, release, catalogue, InvalidSignature) -> dict:
    """Signature first, then what the manifest says (only once its signature is good)."""
    raw, signature = contents["manifest.json"], contents["manifest.sig"]
    try:
        unsigned = json.loads(raw)
    except ValueError:
        unsigned = None
    signer = unsigned.get("signer") if isinstance(unsigned, dict) else None
    key = keys.get(signer) if isinstance(signer, str) else None
    if key is None:
        raise Refused("untrusted-signer", f"signer {signer!r} is not a trusted app key")
    try:
        key.verify(signature, raw)
    except InvalidSignature:
        raise Refused("signature-invalid", "manifest.sig is not the signer's signature of manifest.json") from None
    if not isinstance(unsigned, dict):
        raise Refused("bad-package", "manifest.json is not a JSON object")
    manifest = unsigned
    if release and manifest.get("test") is not False:
        raise Refused("test-signed", "signed with a test key")
    if manifest.get("kind") != "app" or manifest.get("format") != FORMAT:
        raise Refused("bad-package", f"kind {manifest.get('kind')!r}, format {manifest.get('format')!r}")
    if catalogue is not None and (catalogue.get("id"), catalogue.get("version")) != (
            manifest.get("id"), manifest.get("version")):
        raise Refused("wrong-package", "not the catalogue's id and version")
    check_fields(manifest)
    if catalogue is not None and catalogue.get("access") is not None and sorted(catalogue["access"]) != sorted(
            manifest["access"]):
        raise Refused("access-mismatch", "not the access the catalogue showed")
    return manifest


def _check_icon(manifest: dict, icon: bytes) -> None:
    entry = manifest["files"][0]
    if entry["size"] != len(icon) or entry["sha256"] != sha256_bytes(icon):
        raise Refused("bad-package", "icon.png is not the size and SHA-256 the manifest says")
    try:
        width_height = png_size(icon)
    except ValueError as error:
        raise Refused("bad-package", f"icon.png: {error}") from None
    if width_height != ICON_SIZE:
        raise Refused("bad-package", f"icon.png is {width_height[0]} x {width_height[1]}, not 256 x 256")


def public_pem_b64(public_key) -> str:
    return base64.b64encode(raw_public(public_key)).decode()
