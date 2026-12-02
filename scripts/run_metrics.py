"""Measured stages and atomic JSON reports shared by command-line workflows."""
from contextlib import contextmanager
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import tempfile
import time
import uuid


def write_json_atomic(path: Path, data) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", suffix=".tmp",
                                     dir=path.parent, delete=False) as stream:
        temporary = Path(stream.name)
        try:
            json.dump(data, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
        except BaseException:
            stream.close()
            temporary.unlink(missing_ok=True)
            raise
    try:
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


class RunMetrics:
    def __init__(self):
        self.run_id = uuid.uuid4().hex
        self.started_at = datetime.now(timezone.utc).isoformat()
        self.started = time.monotonic()
        self.stages = {}
        self.counters = {}

    @contextmanager
    def stage(self, name):
        start = time.monotonic()
        status = "passed"
        try:
            yield
        except BaseException:
            status = "failed"
            raise
        finally:
            elapsed = time.monotonic() - start
            previous = self.stages.get(name, {"seconds": 0, "calls": 0})
            self.stages[name] = {
                "seconds": previous["seconds"] + elapsed,
                "calls": previous["calls"] + 1,
                "status": "failed" if previous.get("status") == "failed" else status,
            }
            print(f"[TIME] {name}: {elapsed:.3f}s ({status})")

    def snapshot(self):
        return {
            "run_id": self.run_id,
            "started_at": self.started_at,
            "total_seconds": round(time.monotonic() - self.started, 3),
            "stages": {name: {**entry, "seconds": round(entry["seconds"], 3)}
                       for name, entry in self.stages.items()},
            "counters": dict(self.counters),
            "scope": "instrumented run; excludes process startup/imports, agent reasoning and human review",
        }
