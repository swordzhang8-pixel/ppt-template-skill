"""Offline regressions for bounded downloads, reviewed caches and environment reuse."""
import io
import json
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import fetch_assets
import setup_env
from run_metrics import RunMetrics, write_json_atomic


class CollectionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.photos = []
        for _ in range(4):
            buffer = io.BytesIO()
            Image.effect_noise((1600, 900), 70).convert("RGB").save(buffer, "JPEG", quality=95)
            cls.photos.append(buffer.getvalue())

    def setUp(self):
        (ROOT / "workspace").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=ROOT / "workspace")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.urls = [(f"https://example.test/campus-{i}.jpg", "Campus", "https://example.test/campus")
                     for i in range(4)]
        bing = patch.object(fetch_assets, "_search_bing_images", return_value=self.urls)
        commons = patch.object(fetch_assets, "_search_wikimedia_commons", return_value=[])
        bing.start()
        commons.start()
        self.addCleanup(bing.stop)
        self.addCleanup(commons.stop)

    def response(self, url, timeout):
        index = int(url.rsplit("-", 1)[1].split(".", 1)[0])
        return self.photos[index % len(self.photos)], None

    def collect(self, name="photos", query="School A campus", **kwargs):
        return fetch_assets.fetch_candidates(query, self.root / name,
            cache_dir=self.root / "cache", **kwargs)

    def test_downloads_overlap_and_respect_worker_limit(self):
        lock = threading.Lock()
        active = 0
        peak = 0

        def delayed(url, timeout):
            nonlocal active, peak
            with lock:
                active += 1
                peak = max(active, peak)
            try:
                time.sleep(0.08)
                return self.response(url, timeout)
            finally:
                with lock:
                    active -= 1

        with patch.object(fetch_assets, "_http_get", side_effect=delayed):
            manifest = self.collect(count=4, workers=2)
        self.assertEqual(len(manifest["candidates"]), 4)
        self.assertEqual(peak, 2)
        self.assertEqual(manifest["timings"]["counters"]["download_attempts"], 4)
        self.assertIn("asset_download_and_filter", manifest["timings"]["stages"])
        self.assertEqual(manifest["selected"], [])

    def test_budget_discards_late_results_without_background_writes(self):
        release = threading.Event()
        finished = []

        def blocked(url, timeout):
            release.wait(3)
            finished.append(url)
            return self.response(url, timeout)

        with patch.object(fetch_assets, "_http_get", side_effect=blocked):
            try:
                started = time.monotonic()
                manifest = self.collect(count=4, workers=2, budget_seconds=0.04)
                self.assertLess(time.monotonic() - started, 1.0)
                self.assertEqual(manifest["diagnostics"]["budget_exhausted"], 1)
                self.assertEqual(manifest["candidates"], [])
                path = self.root / "photos" / "assets_manifest.json"
                before = path.read_bytes()
            finally:
                release.set()
            for _ in range(100):
                if len(finished) >= manifest["timings"]["counters"]["discarded_inflight"]:
                    break
                time.sleep(0.01)
            self.assertEqual(path.read_bytes(), before)
            self.assertFalse(list(path.parent.glob("cand_*.jpg")))

    def test_institution_cache_reuses_reviewed_photos_across_queries(self):
        with patch.object(fetch_assets, "_http_get", side_effect=self.response) as http:
            first = self.collect(count=2, org_id=" School-A/Main ")
            fetch_assets.apply_selection(self.root / "photos", [1, 2])
            selected = json.loads((self.root / "photos/assets_manifest.json").read_text())
            self.assertFalse(selected["review_pending"])
            http.reset_mock()
            reused = self.collect("second", "School A library", count=2, org_id="school-a/main")
            http.assert_not_called()
            self.assertEqual(reused["timings"]["counters"]["cache_hits"], 2)
            self.assertEqual({p["sha256"] for p in first["candidates"]},
                             {p["sha256"] for p in reused["candidates"]})
            self.collect("other", count=2, org_id="School-B/Main")
            self.assertTrue(http.called)

    def test_partial_cache_fetches_shortfall_and_does_not_approve_new_images(self):
        with patch.object(fetch_assets, "_http_get", side_effect=self.response) as http:
            self.collect(count=2, org_id="School A")
            fetch_assets.apply_selection(self.root / "photos", [1, 2])
            http.reset_mock()
            manifest = self.collect("second", count=4, org_id="School A")
            self.assertTrue(http.called)
            self.assertEqual(len(manifest["candidates"]), 4)
            self.assertEqual(len(manifest["selected"]), 2)
            self.assertTrue(manifest["review_pending"])

    def test_cache_rejects_tampered_content_and_selection_checks_hashes(self):
        with patch.object(fetch_assets, "_http_get", side_effect=self.response) as http:
            self.collect(count=1, org_id="School A")
            fetch_assets.apply_selection(self.root / "photos", [1])
            cache = fetch_assets._institution_cache(self.root / "cache", "School A")
            cached = json.loads((cache / "assets_manifest.json").read_text())
            Path(cached["approved"][0]["path"]).write_bytes(b"tampered")
            http.reset_mock()
            manifest = self.collect("second", count=1, org_id="School A")
            self.assertTrue(http.called)
            self.assertEqual(manifest["timings"]["counters"]["cache_hits"], 0)
            Path(manifest["candidates"][0]["path"]).write_bytes(b"changed after review")
            with self.assertRaisesRegex(ValueError, "changed"):
                fetch_assets.apply_selection(self.root / "second", [1])

    def test_corrupt_cache_entries_do_not_hide_other_valid_entries(self):
        with patch.object(fetch_assets, "_http_get", side_effect=self.response):
            manifest = self.collect(count=2)
            fetch_assets.apply_selection(self.root / "photos", [1, 2])
            Path(manifest["candidates"][0]["path"]).unlink()
        entries = fetch_assets._reviewed_entries(self.root / "photos/assets_manifest.json",
                                                "School A campus", None, 1400, 780, 14)
        self.assertEqual(len(entries), 1)
        (self.root / "photos/assets_manifest.json").write_text("[]")
        self.assertEqual(fetch_assets._reviewed_entries(self.root / "photos/assets_manifest.json",
                                                       "School A campus", None, 1400, 780, 14), [])

    def test_candidate_cap_and_style_defaults(self):
        with patch.object(fetch_assets, "_http_get", side_effect=self.response) as http:
            manifest = self.collect(count=8, max_candidates=3)
        self.assertEqual(http.call_count, 3)
        with patch.object(fetch_assets, "_search_bing_images", return_value=[]):
            for style, count in (("academic", 8), ("cinematic", 16)):
                self.assertEqual(self.collect(style, style=style)["requested_count"], count)

    def test_blurred_and_small_images_are_still_rejected(self):
        buffer = io.BytesIO()
        Image.new("RGB", (1600, 900), "gray").save(buffer, "PNG")
        self.assertEqual(fetch_assets._inspect_photo(buffer.getvalue(), 1400, 780, 14)[2], "filtered_blurry")
        buffer = io.BytesIO()
        Image.effect_noise((1200, 800), 70).save(buffer, "JPEG")
        self.assertEqual(fetch_assets._inspect_photo(buffer.getvalue(), 1400, 780, 14)[2], "filtered_small_size")


class EnvironmentTests(unittest.TestCase):
    ready = {"python": [3, 11, 8], "packages": {
        "python-pptx": "1.0.2", "lxml": "5.3.0", "Pillow": "10.4.0", "jsonschema": "4.23.0"}, "errors": {}}

    def test_healthy_environment_never_reinstalls(self):
        with tempfile.TemporaryDirectory() as root, \
             patch.object(setup_env, "probe_environment", return_value=self.ready), \
             patch.object(setup_env.subprocess, "run") as run:
            result = setup_env.prepare_environment(install=True, env_dir=Path(root) / "env")
        self.assertTrue(result["reused"])
        self.assertEqual(result["status"], "ready")
        self.assertIn("environment_check", result["timings"]["stages"])
        run.assert_not_called()

    def test_missing_environment_only_installs_when_requested(self):
        missing = {"python": [3, 11, 8], "packages": {}, "errors": {}}
        with tempfile.TemporaryDirectory() as root, \
             patch.object(setup_env, "probe_environment", return_value=missing), \
             patch.object(setup_env.subprocess, "run") as run:
            result = setup_env.prepare_environment(env_dir=Path(root) / "env")
            self.assertEqual(result["status"], "needs_install")
            run.assert_not_called()
        with tempfile.TemporaryDirectory() as root, \
             patch.object(setup_env, "probe_environment", side_effect=[missing, self.ready]), \
             patch.object(setup_env.venv, "EnvBuilder") as builder, \
             patch.object(setup_env.subprocess, "run") as run:
            result = setup_env.prepare_environment(install=True, env_dir=Path(root) / "env")
            self.assertFalse(result["reused"])
            builder.return_value.create.assert_called_once()
            self.assertIn("pip", run.call_args.args[0])
            self.assertEqual(run.call_count, 1)

    def test_version_check_and_broken_interpreter(self):
        old = {**self.ready, "packages": {**self.ready["packages"], "Pillow": "9.5.0"}}
        self.assertFalse(setup_env.environment_ready(old, ROOT / "requirements.txt"))
        with patch.object(setup_env.subprocess, "run", side_effect=OSError("broken interpreter")):
            self.assertIn("interpreter", setup_env.probe_environment("broken")["errors"])


class MetricsTests(unittest.TestCase):
    def test_failed_stage_is_recorded_and_report_written_atomically(self):
        metrics = RunMetrics()
        with self.assertRaises(ValueError), metrics.stage("download"):
            raise ValueError("failure")
        with metrics.stage("download"):
            pass
        report = metrics.snapshot()
        self.assertEqual(report["stages"]["download"]["status"], "failed")
        self.assertEqual(report["stages"]["download"]["calls"], 2)
        with tempfile.TemporaryDirectory() as root:
            path = Path(root) / "metrics.json"
            write_json_atomic(path, report)
            self.assertEqual(json.loads(path.read_text())["run_id"], metrics.run_id)
            original = path.read_bytes()
            with self.assertRaises(TypeError):
                write_json_atomic(path, {"invalid": object()})
            self.assertEqual(path.read_bytes(), original)
            self.assertEqual(list(path.parent.iterdir()), [path])


if __name__ == "__main__":
    unittest.main()
