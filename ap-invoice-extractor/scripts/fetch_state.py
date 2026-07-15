#!/usr/bin/env python3
"""fetch_state.py — deterministic helpers for the optional email-fetch phase.

The actual fetching is done at runtime by whatever email tool is connected
(MCP with attachment download). This script owns the deterministic parts so
they behave identically on every run:

  * the run watermark (how far back to search)
  * message-ID dedup (never download the same message twice)
  * collision-free target filenames ({YYYYMMDD}_{sender-domain}_{original-name})

All state lives in <target-folder>/.ap_state/fetched_message_ids.json so it
survives skill reinstalls/updates (amendment A5).

Subcommands:
  get-watermark   --state-dir D [--default-days 30]      → prints ISO timestamp
  set-watermark   --state-dir D --timestamp ISO          → records last successful run
  filter-new      --state-dir D --ids id1 id2 ...        → prints JSON array of not-yet-fetched ids
  record-fetched  --state-dir D --id MSGID [--sender S] [--saved-as F]
  resolve-filename --target-dir T --date YYYYMMDD --sender-domain DOM --name NAME
                                                          → prints a collision-free filename
Exit code is 0 on success, 1 on bad input.
"""

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

STATE_FILE = "fetched_message_ids.json"


def load_state(state_dir):
    path = Path(state_dir) / STATE_FILE
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass
    return {"watermark": None, "messages": {}}


def save_state(state_dir, state):
    state_dir = Path(state_dir)
    state_dir.mkdir(parents=True, exist_ok=True)
    (state_dir / STATE_FILE).write_text(json.dumps(state, indent=2), encoding="utf-8")


def cmd_get_watermark(args):
    state = load_state(args.state_dir)
    if state.get("watermark"):
        print(state["watermark"])
    else:
        since = dt.datetime.now() - dt.timedelta(days=args.default_days)
        print(since.strftime("%Y-%m-%dT%H:%M:%S"))
    return 0


def cmd_set_watermark(args):
    state = load_state(args.state_dir)
    state["watermark"] = args.timestamp
    save_state(args.state_dir, state)
    return 0


def cmd_filter_new(args):
    state = load_state(args.state_dir)
    seen = set(state.get("messages", {}))
    print(json.dumps([mid for mid in args.ids if mid not in seen]))
    return 0


def cmd_record_fetched(args):
    state = load_state(args.state_dir)
    state.setdefault("messages", {})[args.id] = {
        "sender": args.sender,
        "saved_as": args.saved_as,
        "fetched_at": dt.datetime.now().isoformat(),
    }
    save_state(args.state_dir, state)
    return 0


def sanitize(part):
    return re.sub(r"[^\w.\-]+", "-", str(part)).strip("-.")


def cmd_resolve_filename(args):
    target = Path(args.target_dir)
    base = f"{sanitize(args.date)}_{sanitize(args.sender_domain)}_{sanitize(args.name)}"
    stem, dot, ext = base.rpartition(".")
    if not dot:
        stem, ext = base, ""
    candidate = base
    n = 1
    while (target / candidate).exists():
        n += 1
        candidate = f"{stem}_{n}.{ext}" if ext else f"{stem}_{n}"
    print(candidate)
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("get-watermark")
    p.add_argument("--state-dir", required=True)
    p.add_argument("--default-days", type=int, default=30)
    p.set_defaults(func=cmd_get_watermark)

    p = sub.add_parser("set-watermark")
    p.add_argument("--state-dir", required=True)
    p.add_argument("--timestamp", required=True)
    p.set_defaults(func=cmd_set_watermark)

    p = sub.add_parser("filter-new")
    p.add_argument("--state-dir", required=True)
    p.add_argument("--ids", nargs="*", default=[])
    p.set_defaults(func=cmd_filter_new)

    p = sub.add_parser("record-fetched")
    p.add_argument("--state-dir", required=True)
    p.add_argument("--id", required=True)
    p.add_argument("--sender", default=None)
    p.add_argument("--saved-as", default=None)
    p.set_defaults(func=cmd_record_fetched)

    p = sub.add_parser("resolve-filename")
    p.add_argument("--target-dir", required=True)
    p.add_argument("--date", required=True)
    p.add_argument("--sender-domain", required=True)
    p.add_argument("--name", required=True)
    p.set_defaults(func=cmd_resolve_filename)

    args = ap.parse_args()
    return args.func(args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
