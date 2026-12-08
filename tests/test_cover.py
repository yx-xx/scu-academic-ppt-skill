"""Preserve the reusable reference cover and complete editable cover content."""

import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches


SKILL = Path(__file__).resolve().parents[1] / 'skills/scu-academic-ppt'
SPEC = importlib.util.spec_from_file_location('cover_generator', SKILL / 'scripts/make_ppt.py')
GENERATOR = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(GENERATOR)


class CoverTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.work = Path(self.temp.name)
        self.output = self.work / 'cover.pptx'
        self.data = {
            'title': 'SCU',
            'subtitle': '面向外力扰动的恢复\n与多阶段任务继续',
            'sections': [{'name': name, 'bullets': ['来自已有材料的内容']}
                         for name in GENERATOR.FIXED_MODULES],
        }

    def generate(self):
        GENERATOR.build(self.data, self.work, self.output)
        return Presentation(self.output)

    def validate(self):
        source = self.work / 'source.json'
        source.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        return subprocess.run(
            [sys.executable, str(SKILL / 'scripts/validate_ppt.py'),
             str(self.output), '--content', str(source)],
            text=True, capture_output=True,
        )

    def test_default_reference_cover_and_editable_wording(self):
        self.data.update(presenter='张三', advisor='李老师', institution='学院', date='2026-12-08')
        prs = self.generate()
        shapes = {shape.name: shape for shape in prs.slides[0].shapes}
        self.assertNotIn('style:header', shapes)
        self.assertFalse(any(name.startswith('nav:') for name in shapes))
        self.assertEqual(shapes['cover:title'].text, self.data['title'])
        self.assertEqual(shapes['cover:subtitle'].text, self.data['subtitle'])
        for value in ('张三', '李老师', '学院', '2026-12-08'):
            self.assertIn(value, shapes['cover:metadata'].text)
        self.assertEqual(shapes['cover:title'].text_frame.paragraphs[0].runs[0].font.size.pt, 74)
        self.assertEqual(str(shapes['cover:side-panel'].fill.fore_color.rgb), '54814F')
        self.assertEqual(shapes['cover:side-panel'].left, Inches(10))
        self.assertTrue(any(shape.name == 'style:header' for shape in prs.slides[1].shapes))
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_long_chinese_title_remains_complete_in_white_region(self):
        self.data['title'] = '面向复杂动态环境的机器人任务恢复与多阶段任务继续'
        self.data['subtitle'] = '研究主题说明'
        cover = self.generate().slides[0]
        title = next(shape for shape in cover.shapes if shape.name == 'cover:title')
        self.assertEqual(title.text, self.data['title'])
        self.assertGreaterEqual(title.text_frame.paragraphs[0].runs[0].font.size.pt, 36)
        self.assertLess(title.text_frame.paragraphs[0].runs[0].font.size.pt, 74)
        self.assertLess(title.left + title.width, Inches(10))
        self.assertFalse(any(shape.name == 'cover:metadata' for shape in cover.shapes))
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_requested_picture_and_nonsquare_logo_preserve_split_and_aspect(self):
        Image.new('RGB', (600, 200), 'white').save(self.work / 'logo.png')
        Image.new('RGB', (300, 600), 'blue').save(self.work / 'picture.png')
        self.data.update(logo='logo.png', cover_image='picture.png', presenter='张三')
        shapes = {shape.name: shape for shape in self.generate().slides[0].shapes}
        emblem = shapes['style:school-emblem']
        self.assertAlmostEqual(emblem.width / emblem.height, 3, places=4)
        picture = shapes['cover:image']
        self.assertAlmostEqual(picture.width / picture.height, 0.5, places=4)
        self.assertLess(picture.left + picture.width, shapes['cover:side-panel'].left)
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_validator_detects_broken_cover_design_or_title(self):
        for damage in ('missing_panel', 'moved_panel', 'wrong_color', 'wrong_title'):
            with self.subTest(damage=damage):
                prs = self.generate()
                shapes = {shape.name: shape for shape in prs.slides[0].shapes}
                panel = shapes['cover:side-panel']
                if damage == 'missing_panel':
                    panel._element.getparent().remove(panel._element)
                elif damage == 'moved_panel':
                    panel.left = Inches(9)
                elif damage == 'wrong_color':
                    panel.fill.fore_color.rgb = RGBColor.from_string('FFFFFF')
                else:
                    shapes['cover:title'].text = '错误标题'
                prs.save(self.output)
                result = self.validate()
                self.assertEqual(result.returncode, 1, result.stderr)
                self.assertIn('slide 1:', result.stderr)

    def test_unfittable_title_is_rejected_without_truncation(self):
        self.data['title'] = '完整研究题目' * 30
        with self.assertRaisesRegex(ValueError, 'Cover title is too long'):
            self.generate()
        self.assertFalse(self.output.exists())


if __name__ == '__main__':
    unittest.main()
