"""Open the Chrome the Etsy bots can work in.

Pick the store's profile, check the IP and open the Etsy listings page yourself. The bot takes over from there.
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "create_listing"))

import create_listing as cl


def main() -> int:
    cfg = cl._load_config()
    chrome, user_data, _ = cl.resolve_paths(cfg)
    folder = cl.bot_user_data(user_data)
    folder.mkdir(parents=True, exist_ok=True)
    subprocess.Popen([
        str(chrome),
        f"--remote-debugging-port={int(cfg.get('debug_port') or 9222)}",
        "--remote-allow-origins=*",
        f"--user-data-dir={folder}",
        "--no-first-run",
        "--no-default-browser-check",
    ])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
