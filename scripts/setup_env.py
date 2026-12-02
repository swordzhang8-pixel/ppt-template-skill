"""Check dependencies and reuse a project virtual environment when installation is needed."""
import argparse
import json
import os
from pathlib import Path
import re
from itertools import zip_longest
import shutil
import subprocess
import sys
import venv

from run_metrics import RunMetrics, write_json_atomic

ROOT = Path(__file__).resolve().parents[1]


def probe_environment(python):
    code = """
import importlib, importlib.metadata, json, sys
packages = {"python-pptx": "pptx", "lxml": "lxml", "Pillow": "PIL", "jsonschema": "jsonschema"}
result = {"python": list(sys.version_info[:3]), "packages": {}, "errors": {}}
for name, module in packages.items():
    try:
        importlib.import_module(module)
        result["packages"][name] = importlib.metadata.version(name)
    except Exception as exc:
        result["errors"][name] = type(exc).__name__
print(json.dumps(result))
"""
    try:
        completed = subprocess.run([str(python), "-c", code], capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.TimeoutExpired):
        return {"python": [], "packages": {}, "errors": {"interpreter": "probe_failed"}}
    if completed.returncode:
        return {"python": [], "packages": {}, "errors": {"interpreter": "probe_failed"}}
    return json.loads(completed.stdout)


def environment_ready(probe, requirements):
    if tuple(probe.get("python", [])) < (3, 11):
        return False
    for line in requirements.read_text(encoding="utf-8").splitlines():
        line = line.split("#", 1)[0].strip()
        if not line:
            continue
        match = re.fullmatch(r"([A-Za-z0-9_-]+)>=([0-9.]+)", line)
        if match is None:
            raise ValueError(f"Unsupported dependency constraint in setup check: {line}")
        name, minimum = match.groups()
        actual = probe.get("packages", {}).get(name)
        if actual is None or name in probe.get("errors", {}):
            return False
        def numeric(version):
            return tuple(int(part) for part in version.split("."))
        release = re.match(r"[0-9]+(?:\.[0-9]+)*", actual)
        if release is None:
            return False
        compared = list(zip_longest(numeric(release.group()), numeric(minimum), fillvalue=0))
        if tuple(actual for actual, required in compared) < tuple(required for actual, required in compared):
            return False
    return True


def prepare_environment(install=False, env_dir=None, metrics=None):
    metrics = metrics or RunMetrics()
    env_dir = Path(env_dir or ROOT / ".venv").resolve()
    env_python = env_dir / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    requirements = ROOT / "requirements.txt"
    ready = None
    with metrics.stage("environment_check"):
        candidates = [env_python, Path(sys.executable)] if env_python.exists() else [Path(sys.executable)]
        for python in candidates:
            probe = probe_environment(python)
            if environment_ready(probe, requirements):
                ready = {"status": "ready", "python": str(python), "reused": True, "probe": probe}
                break
    if ready:
        return {**ready, "libreoffice_available": bool(shutil.which("soffice") or shutil.which("libreoffice")),
                "timings": metrics.snapshot()}
    if not install:
        return {"status": "needs_install", "python": str(sys.executable), "reused": False,
                "timings": metrics.snapshot()}
    if sys.version_info < (3, 11):
        raise RuntimeError("Run setup_env.py with Python 3.11 or later")
    with metrics.stage("environment_create"):
        if not env_python.exists():
            venv.EnvBuilder(with_pip=True).create(env_dir)
    with metrics.stage("dependency_install"):
        subprocess.run([str(env_python), "-m", "pip", "install", "--prefer-binary",
                        "-r", str(requirements)], check=True, timeout=180)
    with metrics.stage("environment_verify"):
        probe = probe_environment(env_python)
        if not environment_ready(probe, requirements):
            raise RuntimeError("Dependency installation completed but verification failed")
    return {"status": "ready", "python": str(env_python), "reused": False,
            "probe": probe, "libreoffice_available": bool(shutil.which("soffice") or shutil.which("libreoffice")),
            "timings": metrics.snapshot()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--install", action="store_true", help="Create/reuse .venv and install only when dependencies are missing/outdated")
    parser.add_argument("--env-dir", type=Path)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()
    if args.report and args.report.suffix.lower() != ".json":
        parser.error("--report must use a .json filename")
    metrics = RunMetrics()
    try:
        result = prepare_environment(args.install, args.env_dir, metrics)
    except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as exc:
        result = {"status": "failed", "error": str(exc), "timings": metrics.snapshot()}
    if args.report:
        write_json_atomic(args.report, result)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if result["status"] == "needs_install":
        print("[NEXT] Run python scripts/setup_env.py --install once.")
    raise SystemExit(0 if result["status"] == "ready" else 1)


if __name__ == "__main__":
    main()
