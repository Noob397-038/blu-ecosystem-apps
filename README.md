# Blu apps

**The apps for Blu AOS and the tools that package, sign and check them.**

- **Blu Docs:** sheets (.xlsx), documents (.docx) and slides (.pptx), with Blu's help. Output is checked against the ECMA-376 schemas.
- **The `.bluapp` format:** an uncompressed tar with a manifest, an Ed25519 signature, an icon and the app itself. `tools/bluapp.py` makes, signs and checks it exactly as the Blu AOS installer does.
- **Release discipline:** `releases.json` records the SHA-256 of every published version, and a version is never published again with different bytes.
- **Only a public key is here.** `keys/app-test.pub` is the public half of a test key. Private keys are made outside every repository.

Apps are served to Blu AOS by [blu-ecosystem-appserver](https://github.com/Noob397-038/blu-ecosystem-appserver).

**Status.** In active development, internal builds only. Source is published here for viewing. &copy; 2026 OceanBlu Technologies & Ventures Ltd. All rights reserved, see [NOTICE.md](NOTICE.md). I led the build of Blu AOS at OceanBlu.

Built against the contract in [blu_AOS](https://github.com/Noob397-038/blu_AOS). Part of the [Blu AOS showcase](https://github.com/Noob397-038/blu-aos-showcase).

---

## Engineering reference: blu-apps

The apps for Blu AOS, by OceanBlu Technologies & Ventures Ltd. Built by Builder 1 (the build laptop, blu.local), against
**Blu AOS contract 1.0** (`~/blu_AOS/docs/contract/`, written by Builder 2; we read it and never edit it; a
change we need goes to Siam).

| Folder | What |
|---|---|
| `apps/<name>/` | one folder per app: its `app.json`, `icon.png`, code, `NOTICE`, tests |
| `apps/docs/` | **Blu Docs** (`com.oceanblu.docs`): sheets (.xlsx), documents (.docx) and slides (.pptx), with Blu's help |
| `tools/bluapp.py` | the `.bluapp` format: making, signing, and checking it as Blu AOS's installer does |
| `tools/pack.py` | pack an app into `dist/<id>-<version>.bluapp` |
| `tools/check.py` | check `.bluapp` files offline (every installer check that needs no catalogue or disk) |
| `tools/release.py` | everything that must pass before a release, then pack (tests, ECMA-376 schemas, LibreOffice when installed, the packed app run as Blu AOS would run it, Blu AOS's own tools when pushed) |
| `tools/ooxml_check.py` | .xlsx/.docx/.pptx against the ECMA-376 Transitional schemas and the package rules |
| `tools/standin.py` | a stand-in SDK broker following APP-SDK.md, for tests until Blu AOS's own is pushed |
| `tools/publish.py` | copy checked, signed packages to the app server's folder with rsync; `--install-key` puts the test key where the server trusts it (`/srv/blu-apps/keys/test/<key id>.pub`) |
| `tools/make-app-key.py` | make an Ed25519 app key outside every repository |
| `keys/app-test.pub` | the public half of the app TEST key (key id `1df03283dc4c0900`) |
| `releases.json` | every version published, with its SHA-256: a version is never published again with other bytes |

## A package

`<id>-<version>.bluapp` is an uncompressed PAX tar with exactly `manifest.json`, `manifest.sig`, `icon.png`,
`app.tar`, in that order (APP-PACKAGE.md). `tools/pack.py` makes it from an app folder:

- `manifest.json` is UTF-8 JSON with sorted keys (one-space indent, ending in a newline): the signed fields come from
  `app.json` (`id`, `version`, `name`, `summary`, `changes`, `publisher`, `bluaos`, `entry`, `access`), the rest are
  computed (`files` with the size and SHA-256 of `icon.png` and `app.tar`, `installed_size`, `signer` = the key id,
  `test`, `made`, `kind`, `format`). `category` in `app.json` is for the catalogue and is not signed.
- `manifest.sig` is the 64-byte Ed25519 signature of those exact bytes.
- `icon.png` must be a 256 x 256 PNG of at most 256 KiB.
- `app.tar` holds what `app.json`'s `files` lists, plus the pure-Python wheels of `vendor.lock` (pinned by SHA-256)
  unpacked into `lib/` with their licences in `licenses/`. Regular files and folders only, sorted, owned 0:0,
  folders and executables 0755, files 0644, no path over 255 bytes.

The same commit always gives the same bytes: `made` and every mtime are the commit's time, and Ed25519 signatures
are deterministic. A tree with uncommitted changes still packs (with the current time) but is never published.

## What an app may rely on

Inside Blu AOS's sandbox: Python 3.14, PyQt6 with QtWebEngine, the SDK module `bluaos_app`, the system's libraries,
and its own `lib/` (on `PYTHONPATH`). Nothing else: no lxml, no Pillow, no network unless it asks for `network`.
So our apps use pure-Python libraries only, and write Office files with the standard library where no pure-Python
library exists.

## Working here

```sh
python3.14 -m venv --system-site-packages .venv      # system PyQt6 and cryptography, as in Blu AOS
.venv/bin/pip install openpyxl==3.1.5 et_xmlfile==2.0.0 pytest python-docx python-pptx lxml pillow
.venv/bin/python -m pytest -q                         # tools and apps
.venv/bin/python tools/release.py apps/docs          # all release checks, then pack (test key)
.venv/bin/python tools/publish.py dist/com.oceanblu.docs-1.0.0.bluapp
```

python-docx, python-pptx, lxml and Pillow are for the tests only (independent readers of what we write); they are
never in a package. LibreOffice, when installed, is used by the release checks to open every file and recalculate
every formula.

## Keys

| Key | Private half | Public half |
|---|---|---|
| app TEST key | `~/bluaos-build/keys/app-test.key` on the build laptop, 0600, never in a repository | `keys/app-test.pub` |

Its id is the first 16 hex characters of the SHA-256 of the raw 32-byte public key: `1df03283dc4c0900`
(`openssl pkey -pubin -in keys/app-test.pub -outform DER | tail -c 32 | sha256sum`). Packages it signs say
`"test": true`; only a Blu AOS built with test keys trusts it. No secret is ever committed here.

## Credit

© 2026 OceanBlu Technologies & Ventures Ltd. Authors as in Blu AOS's NOTICE.md: Hasibul Alam Siam (lead), Sikhon
(visionary lead), Rafid Sharker, Shahriar, All Mokite Khandaker Nayeem. Each app carries a `NOTICE` and shows it in
its About; third-party parts keep their own licences (in each package's `licenses/`).
