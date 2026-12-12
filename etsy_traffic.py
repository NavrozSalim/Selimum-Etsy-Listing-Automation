"""Conservative browser traffic controls; no network or browser startup on import."""
from __future__ import annotations

import hashlib
import json
import logging
import os
import random
import time
from pathlib import Path

COOLDOWN_SECONDS = 6


class HumanCheckTimeout(RuntimeError):
    """Stop the run and leave the current browser available for review."""


class EtsyAccessRestricted(HumanCheckTimeout):
    """Etsy restricted access or the profile is still in its cooldown."""


class TrafficGuard:
    def __init__(self, root: Path, user_data: Path, profile: str):
        identity = os.path.normcase(str(user_data.resolve() / profile))
        key = hashlib.sha256(identity.encode()).hexdigest()[:24]
        self.path = root / "traffic_state" / (key + ".json")
        self.next_navigation = 0.0
        self.missing_skus = {}

    def ensure_allowed(self):
        if not self.path.exists():
            return
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            until = float(data["blocked_until"])
            # Older state files stored a six-hour deadline without a start time.
            started = float(data.get("restricted_at", until - 6 * 60 * 60))
            until = min(until, started + COOLDOWN_SECONDS)
            if not 0 < until < float("inf"):
                raise ValueError("invalid cooldown")
        except (OSError, ValueError, TypeError, KeyError) as exc:
            raise EtsyAccessRestricted(
                f"Cannot read Etsy cooldown state. Review {self.path} before restarting."
            ) from exc
        remaining = until - time.time()
        if remaining > 0:
            raise EtsyAccessRestricted(
                f"Etsy access cooldown: {int(remaining) + 1} seconds remaining. "
                "Wait, then check Etsy manually before resubmitting remaining rows."
            )

    def record_restriction(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_suffix(".tmp")
        now = time.time()
        temporary.write_text(json.dumps({"restricted_at": now, "blocked_until": now + COOLDOWN_SECONDS}), encoding="utf-8")
        temporary.replace(self.path)

    def before_navigation(self):
        self.ensure_allowed()
        delay = self.next_navigation - time.monotonic()
        if delay > 0:
            time.sleep(delay)
        self.next_navigation = time.monotonic() + random.uniform(8, 15)
