"""Regression coverage for brand assets, rebranding, QA and offline asset caching."""
import copy
import io
import json
import sys
import tempfile
import subprocess
import os
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageDraw, UnidentifiedImageError
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from color_engine import derive_palette, resolve_colors
from image_processor import clean_and_trim_logo, inspect_logo_integrity
from ppt_builder import build_template, load_config
from pptx_motion import apply_deck_motion, apply_staggered_fade_in, NS_P
from qa_checker import run_qa_check
from photo_sources import read_photo_sources
from svg_to_pptx import render_svg_to_slide
import fetch_assets


class RegressionTests(unittest.TestCase):
    def setUp(self):
        (ROOT / "workspace").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=ROOT / "workspace")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.photos = []
        for index in range(16):
            path = self.root / f"photo{index}.jpg"
            image = Image.new("RGB", (1600, 900), (200 + index, 205, 210))
            draw = ImageDraw.Draw(image)
            for x in range(index, 1600, 25):
                for y in range(0, 900, 25):
                    draw.rectangle((x, y, x+14, y+16), fill=(25, 35, 50))
            image.save(path)
            self.photos.append(str(path))
        image = Image.new("RGBA", (1200, 1200), (0, 0, 0, 0))
        ImageDraw.Draw(image).ellipse((100, 100, 1100, 1100), fill="#94070A")
        self.logo = self.root / "logo.png"
        image.save(self.logo)
        self.config = {
            "org_name": "Audit University", "org_name_en": "AUDIT UNIVERSITY",
            "org_type": "university", "style": "academic",
            "colors": derive_palette("#183868"),
            "assets": {"landmark_paths": self.photos},
            "output_path": str(self.root / "deck.pptx"),
            "export_brand_pack": False, "generate_thumbnail_wall": False,
        }

    def test_all_styles_and_cinematic_tones(self):
        for style in ("academic", "tech_dark", "formal_gov", "eco_fresh"):
            with self.subTest(style=style):
                config = {**self.config, "style": style}
                out = build_template(config)
                ok, issues = run_qa_check(out, True)
                self.assertTrue(ok, issues)
                self.assertEqual(len(Presentation(out).slides), 23)
        for tone in ("auto", "obsidian", "navy", "forest", "crimson", "ivory"):
            with self.subTest(tone=tone):
                out = build_template({**self.config, "style": "cinematic", "cinematic_tone": tone})
                ok, issues = run_qa_check(out, True)
                self.assertTrue(ok, issues)

    def test_source_duplicates_fail_after_different_crops(self):
        config = copy.deepcopy(self.config)
        config["assets"]["landmark_paths"] = self.photos[:4]
        out = build_template(config)
        self.assertTrue(read_photo_sources(Presentation(out)))
        self.assertTrue(any("[Uniqueness]" in issue for issue in run_qa_check(out, True)[1]))

    def test_missing_asset_and_missing_reference(self):
        for change in (
            {"assets": {"logo_path": str(self.root / "missing.png")}},
            {"reference_template": {"path": str(self.root / "missing.pptx")}},
        ):
            with self.assertRaises(FileNotFoundError):
                build_template({**self.config, **change})

    def test_cli_automatic_config_and_relative_paths(self):
        path = self.root / "config.json"
        path.write_text(json.dumps({
            "org_name": "Audit", "org_type": "university",
            "assets": {"logo_path": "logo.png"}, "output_path": str(self.root / "auto.pptx"),
        }), encoding="utf-8")
        config = load_config(path)
        self.assertEqual(Path(config["assets"]["logo_path"]), self.logo)
        config.update(export_brand_pack=False, generate_thumbnail_wall=False)
        self.assertTrue(build_template(config).exists())

    def test_logo_resize_and_skip_for_all_brand_assets(self):
        processed = self.root / "processed.png"
        clean_and_trim_logo(self.logo, processed)
        self.assertFalse(inspect_logo_integrity(self.logo, processed))
        # A white rectangle must survive the explicit preserve option for each asset.
        opaque = self.root / "opaque.png"
        image = Image.new("RGBA", (400, 150), "white")
        ImageDraw.Draw(image).rectangle((30, 30, 350, 100), fill="#94070A")
        image.save(opaque)
        config = copy.deepcopy(self.config)
        config["assets"].update({key: str(opaque) for key in (
            "logo_path", "secondary_logo_path", "wordmark_path", "lockup_path")})
        config["assets"]["skip_logo_bg_removal"] = True
        config["export_brand_pack"] = True
        out = build_template(config)
        assets = out.with_name(out.stem + "_brand_pack") / "assets"
        for name in ("logo", "secondary_logo", "wordmark", "lockup"):
            with Image.open(assets / f"{name}_clean.png") as image:
                self.assertEqual(image.getpixel((0, 0))[3], 255)

    def test_qa_catches_hidden_text(self):
        for case in ("second_paragraph", "own_fill", "group", "table"):
            with self.subTest(case=case):
                prs = Presentation()
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                shapes = slide.shapes.add_group_shape().shapes if case == "group" else slide.shapes
                box = shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
                frame = box.text_frame
                paragraph = frame.paragraphs[0]
                paragraph.text = "Readable"
                paragraph.font.color.rgb = RGBColor(0, 0, 0)
                if case == "second_paragraph":
                    paragraph = frame.add_paragraph()
                if case in ("second_paragraph", "group"):
                    paragraph.text = "Invisible"
                    paragraph.font.color.rgb = RGBColor(255, 255, 255)
                if case == "own_fill":
                    box.fill.solid()
                    box.fill.fore_color.rgb = RGBColor(0, 0, 0)
                if case == "table":
                    cell = slide.shapes.add_table(1, 1, 0, Inches(3), Inches(3), Inches(1)).table.cell(0, 0)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(255, 255, 255)
                    cell.text = "Invisible table text"
                    cell.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
                out = self.root / f"{case}.pptx"
                prs.save(out)
                self.assertTrue(any("[Contrast]" in issue for issue in run_qa_check(out)[1]))

    def test_rebrand_keeps_animation_and_exports_actual_layouts(self):
        old_image = self.root / "old.jpg"
        Image.new("RGB", (600, 900), "red").save(old_image)
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        pic = slide.shapes.add_picture(str(old_image), 0, 0, Inches(4), Inches(6))
        pic.rotation = 15
        shape_id = pic.shape_id
        apply_staggered_fade_in(slide)
        ref = self.root / "reference.pptx"
        prs.save(ref)
        config = {**self.config, "reference_template": {"path": str(ref)},
                  "export_brand_pack": True,
                  "assets": {"logo_path": str(self.logo), "landmark_paths": self.photos}}
        out = build_template(config)
        result = Presentation(out)
        picture = result.slides[0].shapes[0]
        self.assertEqual(picture.shape_id, shape_id)
        self.assertEqual(picture.rotation, 15)
        self.assertEqual(picture.image.size, (960, 1440))
        self.assertTrue(all(target == str(shape_id) for target in
            result.slides[0]._element.xpath(".//*[local-name()='spTgt']/@spid")))
        with zipfile.ZipFile(out) as archive:
            self.assertFalse(any(archive.read(name) == old_image.read_bytes()
                                 for name in archive.namelist() if name.startswith("ppt/media/")))
        pack = out.with_name(out.stem + "_brand_pack")
        brand = json.loads((pack / "brand.json").read_text())
        self.assertTrue((pack / brand["bundled_assets"]["logo_clean"]).exists())
        clean = Presentation(pack / "clean_master.pptx")
        self.assertEqual(len(clean.slides), 0)
        self.assertTrue(any(shape.name == "BrandLogo" for shape in clean.slide_masters[0].shapes))
        layouts = json.loads((pack / "layouts.json").read_text(encoding="utf-8"))
        self.assertEqual(layouts["semantic_layout_map"]["blank"], 6)

    def test_official_color_and_report_metadata(self):
        colors = resolve_colors(official_vi_hex="#8C1515", topic="ocean")
        self.assertEqual(colors["primary"], "#8C1515")
        self.assertEqual(colors["source"], "vi_official")
        out = build_template({**self.config, "report_date": "2027.03",
                              "contact_email": "research@example.org", "website": "https://example.org"})
        prs = Presentation(out)
        all_text = "\n".join(sh.text for slide in prs.slides for sh in slide.shapes if sh.has_text_frame)
        self.assertIn("2027.03", all_text)
        self.assertIn("research@example.org", all_text)
        self.assertNotIn("contact@example.edu.cn", all_text)

    def test_all_theme_parts_are_rebranded(self):
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        ref = self.root / "two_themes.pptx"
        prs.save(ref)
        with zipfile.ZipFile(ref, "a") as archive:
            theme = archive.read("ppt/theme/theme1.xml")
            archive.writestr("ppt/theme/theme2.xml", theme)
        out = build_template({**self.config, "reference_template": {"path": str(ref)},
                              "assets": {}})
        from lxml import etree
        with zipfile.ZipFile(out) as archive:
            for name in ("ppt/theme/theme1.xml", "ppt/theme/theme2.xml"):
                theme = etree.fromstring(archive.read(name))
                actual = theme.xpath(".//*[local-name()='accent1']/*[local-name()='srgbClr']/@val")
                self.assertEqual(actual, [self.config["colors"]["primary"].lstrip("#")])

    def test_rebrand_failure_preserves_existing_files(self):
        reference = self.root / "reference.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(reference)
        original = reference.read_bytes()
        corrupt_logo = self.root / "corrupt.png"
        corrupt_logo.write_text("invalid image", encoding="utf-8")
        for same_path in (True, False):
            output = reference if same_path else self.root / "existing.pptx"
            if not same_path:
                output.write_bytes(original)
            config = {
                **self.config, "reference_template": {"path": str(reference)},
                "output_path": str(output), "assets": {"logo_path": str(corrupt_logo)},
            }
            with self.assertRaises(UnidentifiedImageError):
                build_template(config)
            self.assertEqual(reference.read_bytes(), original)
            self.assertEqual(output.read_bytes(), original)
            self.assertFalse(list(self.root.glob(".rebrand-*")))

    def test_rebrand_in_place_commits_successfully(self):
        reference = self.root / "same.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(reference)
        original = reference.read_bytes()
        output = build_template({
            **self.config, "reference_template": {"path": str(reference)},
            "output_path": str(reference), "assets": {"logo_path": str(self.logo)},
        })
        self.assertEqual(output, reference)
        self.assertNotEqual(reference.read_bytes(), original)
        self.assertEqual(len(Presentation(reference).slides), 1)
        self.assertFalse(list(self.root.glob(".rebrand-*")))

    def test_invalid_font_size_returns_diagnostic(self):
        for value in ("12.5", "invalid", "", "²"):
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            frame = slide.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text_frame
            frame.text = "Invalid size"
            frame.paragraphs[0]._p.get_or_add_pPr().get_or_add_defRPr().set("sz", value)
            path = self.root / "invalid_font.pptx"
            prs.save(path)
            ok, issues = run_qa_check(path)
            self.assertFalse(ok)
            self.assertTrue(any("[OpenXML]" in issue for issue in issues))
        path.write_bytes(b"invalid zip")
        self.assertFalse(run_qa_check(path)[0])

    def test_svg_unsupported_features_fail_before_mutation(self):
        for inner in (
            '<path d="M0 0 L10 10" fill="#FF0000"/>',
            '<rect width="10" height="10"/><path d="M0 0 L10 10"/>',
            '<g transform="rotate(45)"><rect width="10" height="10"/></g>',
            '<rect width="10" height="10" style="fill: red"/>',
            '<g/>',
        ):
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            svg = self.root / "unsupported.svg"
            svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">' + inner + '</svg>', encoding="utf-8")
            with self.assertRaises(ValueError):
                render_svg_to_slide(slide, svg, {})
            self.assertEqual(len(slide.shapes), 0)

    def test_photo_overlay_changes_backgrounds(self):
        for style in ("academic", "cinematic"):
            media_digests = []
            for opacity in (0, 0.95):
                config = copy.deepcopy(self.config)
                config["style"] = style
                config["assets"]["bg_overlay_opacity"] = opacity
                path = build_template(config)
                with zipfile.ZipFile(path) as archive:
                    media_digests.append({name: archive.read(name) for name in archive.namelist()
                                          if name.startswith("ppt/media/")})
            self.assertNotEqual(media_digests[0], media_digests[1])

    def test_documented_examples_and_cli_report(self):
        for name, strict in (("academic", True), ("cinematic_navy", False)):
            config = load_config(ROOT / f"examples/starlight_university/config_{name}.json")
            config.update(output_path=str(self.root / f"{name}.pptx"),
                          export_brand_pack=False, generate_thumbnail_wall=False)
            path = build_template(config)
            ok, issues = run_qa_check(path, require_unique_backgrounds=strict)
            self.assertTrue(ok, issues)
            if strict:
                sources = read_photo_sources(Presentation(path))
                self.assertEqual(len(sources), 6)
                self.assertEqual(len({source["sha256"] for source in sources}), 6)
        config_file = self.root / "cli_config.json"
        config = {**self.config, "assets": {"landmark_paths": self.photos[:4]}}
        config_file.write_text(json.dumps(config), encoding="utf-8")
        report = self.root / "qa_report.json"
        command = [sys.executable, "-B", str(ROOT / "scripts/ppt_builder.py"),
                   "--config", str(config_file), "--qa", "--require-unique-bg", "--qa-report", str(report)]
        env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
        result = subprocess.run(command, cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8", timeout=60)
        self.assertEqual(result.returncode, 1, result.stderr)
        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(data["technical_qa"], "failed")
        config["assets"]["landmark_paths"] = self.photos
        config_file.write_text(json.dumps(config), encoding="utf-8")
        result = subprocess.run(command, cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8", timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(data["technical_qa"], "passed")
        self.assertEqual(data["visual_review"], "pending")
        self.assertEqual(data["timings"]["counters"], {"generation_attempts": 1, "qa_runs": 1})
        for stage in ("configuration", "asset_validation", "photo_preparation", "deck_generation", "technical_qa"):
            self.assertIn(stage, data["timings"]["stages"])
        original = config_file.read_bytes()
        colliding_command = command[:-1] + [str(config_file)]
        result = subprocess.run(colliding_command, cwd=ROOT, env=env, capture_output=True,
                                text=True, encoding="utf-8", timeout=60)
        self.assertEqual(result.returncode, 2)
        self.assertEqual(config_file.read_bytes(), original)


    def test_motion_none(self):
        prs = Presentation()
        for _ in range(2):
            prs.slides.add_slide(prs.slide_layouts[6])
        apply_deck_motion(prs, {"transition": "fade"})
        apply_deck_motion(prs, {"transition": "none"})
        for slide in prs.slides:
            self.assertFalse(slide._element.findall("{" + NS_P + "}transition"))

    def test_cache_requires_review_and_matching_query(self):
        buffer = io.BytesIO()
        Image.effect_noise((1600, 900), 70).convert("RGB").save(buffer, format="JPEG", quality=95)
        directory = self.root / "fetch"
        with patch.object(fetch_assets, "_search_bing_images", return_value=[("https://example/image", "Campus", "https://example")]),              patch.object(fetch_assets, "_search_wikimedia_commons", return_value=[]),              patch.object(fetch_assets, "_http_get", return_value=(buffer.getvalue(), None)) as http:
            result = fetch_assets.fetch_candidates("School A", directory, count=1)
            self.assertEqual(result["selected"], [])
            fetch_assets.apply_selection(directory, [1])
            http.reset_mock()
            fetch_assets.fetch_candidates("School A", directory, count=1)
            http.assert_not_called()
            result = fetch_assets.fetch_candidates("School B", directory, count=1)
            self.assertEqual(result["query"], "School B")


if __name__ == "__main__":
    unittest.main()
