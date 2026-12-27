#!/usr/bin/env python3
"""A stand-in Blu AOS SDK broker, for testing our apps before Blu AOS's own one (python3 -m bluaos.appsdk.standin,
from bluaos-layer) is pushed. It follows APP-SDK.md only; when Builder 2's stand-in exists, the release checks run
against that one too, and this one stays for our unit tests.

    tools/standin.py --socket /tmp/app.sock --manifest apps/docs/app.json [--grant blu.work] [--pick FILE]
                     [--work-data FILE.json] [--language bn] [--deny files.write:Documents]

What it does, per message: hello -> welcome (granted = --grant), nothing answered before hello; notice -> ok (needs
`notices`); permission -> permission (granted unless --deny; not-granted when not in the manifest); pick -> picked
(the --pick file copied under a /picked-like folder, or null); work -> two work-progress then work-result (data from
--work-data, keyed by the schema's title, or text); work-cancel -> ok and the work ends `cancelled`; unknown type ->
unknown-type; a line over 1 MiB -> too-big; a third work at once -> busy. Every message it saw is printed as JSON
to stdout (one per line, prefixed "seen "), so tests can check what the app sent.
"""

from __future__ import annotations

import argparse
import asyncio
import json
import shutil
import sys
from pathlib import Path

MOST = 1 << 20
NEEDS = {"notice": "notices", "pick": "files.pick", "work": "blu.work"}
TASKS = ("summarise", "translate", "draft", "extract", "answer", "transcribe")


class Broker:
    def __init__(self, args):
        self.args = args
        manifest = json.loads(Path(args.manifest).read_text(encoding="utf-8"))
        self.access = set(manifest.get("access") or [])
        self.granted = set(args.grant or [])
        self.denied = set(args.deny or [])
        self.work_data = json.loads(Path(args.work_data).read_text()) if args.work_data else {}
        self.picked = 0

    async def serve(self, reader, writer):
        hello = False
        works: dict[str, asyncio.Task] = {}

        async def send(message):
            writer.write((json.dumps(message, ensure_ascii=False) + "\n").encode())
            await writer.drain()

        async def run_work(mid, message):
            try:
                await asyncio.sleep(0.05)
                await send({"type": "work-progress", "re": mid, "status": "Reading", "percent": 10})
                await asyncio.sleep(0.05)
                await send({"type": "work-progress", "re": mid, "status": "Writing", "percent": 70})
                await asyncio.sleep(self.args.work_delay)
                task, inp = message.get("task"), message.get("input") or {}
                if task not in TASKS:
                    await send({"type": "error", "re": mid, "code": "not-allowed"})
                    return
                data = None
                text = "Done."
                if task == "extract":
                    title = (inp.get("schema") or {}).get("title", "")
                    data = self.work_data.get(title)
                    if data is None:
                        await send({"type": "work-result", "re": mid, "ok": False, "text": "No data for " + title,
                                    "data": None, "files": [], "code": "failed"})
                        return
                    text = ""
                await send({"type": "work-result", "re": mid, "ok": True, "text": text, "data": data, "files": [],
                            "code": None})
            except asyncio.CancelledError:
                await send({"type": "work-result", "re": mid, "ok": False, "text": "", "data": None, "files": [],
                            "code": "cancelled"})
            finally:
                works.pop(mid, None)

        while True:
            try:
                line = await reader.readuntil(b"\n")
            except asyncio.IncompleteReadError:
                break
            except asyncio.LimitOverrunError:
                await send({"type": "error", "re": None, "code": "too-big"})
                break
            if len(line) > MOST:
                await send({"type": "error", "re": None, "code": "too-big"})
                continue
            try:
                message = json.loads(line)
            except ValueError:
                await send({"type": "error", "re": None, "code": "bad-message"})
                continue
            print("seen " + json.dumps(message, ensure_ascii=False), flush=True)
            kind, mid = message.get("type"), message.get("id")
            if not hello:
                if kind == "hello":
                    hello = True
                    await send({"type": "welcome", "re": mid, "sdk": 1, "bluaos": "1.2.29.6",
                                "language": self.args.language, "granted": sorted(self.granted & self.access),
                                "blu": not self.args.no_blu})
                continue
            if kind == "bye":
                break
            need = NEEDS.get(kind)
            if need and need not in self.access:
                await send({"type": "error", "re": mid, "code": "not-granted"})
                continue
            if kind == "notice":
                await send({"type": "ok", "re": mid})
            elif kind == "permission":
                access = message.get("access")
                if access not in self.access:
                    await send({"type": "error", "re": mid, "code": "not-granted"})
                    continue
                ok = access not in self.denied
                if ok:
                    self.granted.add(access)
                await send({"type": "permission", "re": mid, "access": access, "granted": ok,
                            "remember": "always" if ok else "never"})
            elif kind == "pick":
                path = None
                if self.args.pick:
                    self.picked += 1
                    folder = Path(self.args.picked_root) / str(self.picked)
                    folder.mkdir(parents=True, exist_ok=True)
                    path = str(folder / Path(self.args.pick).name)
                    shutil.copy(self.args.pick, path)
                await send({"type": "picked", "re": mid, "path": path, "write": bool(message.get("write"))})
            elif kind == "work":
                if "blu.work" not in self.granted:
                    await send({"type": "error", "re": mid, "code": "not-granted"})
                elif self.args.no_blu:
                    await send({"type": "error", "re": mid, "code": "blu-not-running"})
                elif len(works) >= 2:
                    await send({"type": "error", "re": mid, "code": "busy"})
                else:
                    works[mid] = asyncio.create_task(run_work(mid, message))
            elif kind == "work-cancel":
                task = works.get(message.get("work"))
                if task:
                    task.cancel()
                await send({"type": "ok", "re": mid})
            elif kind in ("cursor-take", "cursor-move", "cursor-give"):
                await send({"type": "error", "re": mid, "code": "not-granted"})
            else:
                await send({"type": "error", "re": mid, "code": "unknown-type"})
        writer.close()


async def main_async(args):
    broker = Broker(args)
    Path(args.socket).unlink(missing_ok=True)
    server = await asyncio.start_unix_server(broker.serve, path=args.socket, limit=MOST + 2)
    print("ready", flush=True)
    async with server:
        await server.serve_forever()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--socket", required=True)
    parser.add_argument("--manifest", required=True, help="app.json or manifest.json (for its access list)")
    parser.add_argument("--grant", action="append", help="access already allowed at welcome")
    parser.add_argument("--deny", action="append", help="access the person refuses when asked")
    parser.add_argument("--pick", help="the file the person picks")
    parser.add_argument("--picked-root", default="/tmp/standin-picked")
    parser.add_argument("--work-data", help="JSON: schema title -> data for extract")
    parser.add_argument("--work-delay", type=float, default=0.05)
    parser.add_argument("--language", default="en", choices=("en", "bn"))
    parser.add_argument("--no-blu", action="store_true")
    args = parser.parse_args()
    try:
        asyncio.run(main_async(args))
    except KeyboardInterrupt:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
