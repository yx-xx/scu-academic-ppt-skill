"""Keep planned slides and content intact through generation and validation."""

import copy
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation


SKILL = Path(__file__).resolve().parents[1] / 'skills/scu-academic-ppt'
SCRIPTS = SKILL / 'scripts'
SPEC = importlib.util.spec_from_file_location('integrity_generator', SCRIPTS / 'make_ppt.py')
GENERATOR = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(GENERATOR)


class ContentIntegrityTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.work = Path(self.temp.name)
        self.output = self.work / 'test.pptx'
        self.data = {
            'title': '内容完整性检查',
            'sections': [
                {'name': '研究背景', 'slides': [
                    {'title': '首先构建数据', 'bullets': ['保留第一条来源内容']},
                    {'title': '随后设计模型', 'bullets': ['保留第二条来源内容']},
                ]},
                {'name': '研究问题', 'slides': [
                    {'title': '验证模型效果', 'bullets': ['保留第三条来源内容']},
                ]},
            ],
        }
        self.data['sections'].extend(
            {'name': name, 'bullets': ['来自用户的内容']}
            for name in ('研究现状', '研究内容', '技术路线', '实验设计')
        )

    def generate(self):
        GENERATOR.build(self.data, self.work, self.output)
        return Presentation(self.output)

    def validate(self):
        source = self.work / 'content.json'
        source.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        return subprocess.run(
            [sys.executable, str(SCRIPTS / 'validate_ppt.py'), str(self.output), '--content', str(source)],
            text=True, capture_output=True,
        )

    def test_source_accepts_single_slide_sections_and_no_closing(self):
        self.data['sections'][1] = {'name': '研究问题', 'bullets': ['来源内容']}
        self.data['closing'] = False
        self.generate()
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_reordering_within_one_module_is_detected(self):
        prs = self.generate()
        ids = prs.slides._sldIdLst
        second = ids[2]
        ids.remove(second)
        ids.insert(1, second)
        prs.save(self.output)
        result = self.validate()
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn('title or slide order does not match source JSON', result.stderr)

    def test_missing_or_duplicate_content_slide_is_detected(self):
        for operation in ('remove', 'duplicate'):
            with self.subTest(operation=operation):
                prs = self.generate()
                ids = prs.slides._sldIdLst
                if operation == 'remove':
                    ids.remove(ids[2])
                else:
                    ids.insert(2, copy.deepcopy(ids[1]))
                prs.save(self.output)
                result = self.validate()
                self.assertEqual(result.returncode, 1, result.stderr)
                self.assertIn('content slide count does not match source JSON', result.stderr)

    def test_incorrect_active_module_is_detected_even_when_module_order_matches(self):
        prs = self.generate()
        slide = prs.slides[2]
        old_active = next(shape for shape in slide.shapes if shape.name.endswith(':active'))
        old_active.name = 'nav:研究背景'
        new_active = next(shape for shape in slide.shapes if shape.name == 'nav:研究问题')
        new_active.name += ':active'
        prs.save(self.output)
        result = self.validate()
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn('active module does not match source JSON', result.stderr)
        self.assertNotIn('content sections do not follow', result.stderr)

    def test_empty_and_metadata_only_slides_are_rejected(self):
        for slide in ({}, {'title': '仅标题'}, {'summary': '仅总结'}, {'body': '  '}, {'bullets': ['  ']}, {'bullets': [{}]}):
            with self.subTest(slide=slide):
                self.data['sections'][0]['slides'].append(slide)
                try:
                    with self.assertRaisesRegex(ValueError, "Section '研究背景', slide 3"):
                        self.generate()
                    self.assertFalse(self.output.exists())
                finally:
                    self.data['sections'][0]['slides'].pop()

    def test_conflicting_layout_content_is_rejected(self):
        examples = [
            {'bullets': ['不能丢弃的要点'], 'table': {'headers': ['指标'], 'rows': [['值']]}},
            {'layout': 'table', 'table': {'headers': ['指标'], 'rows': [['值']]}, 'images': ['figure.png']},
            {'bullets': ['第一份内容'], 'body': '第二份内容'},
        ]
        for slide in examples:
            with self.subTest(slide=slide):
                self.data['sections'][0]['slides'][0] = slide
                with self.assertRaisesRegex(ValueError, 'ignore|discard'):
                    self.generate()
                self.assertFalse(self.output.exists())

    def test_malformed_source_is_rejected_with_a_useful_error(self):
        for source in ([], None, {'title': None, 'sections': []}):
            with self.subTest(source=source), self.assertRaises(ValueError):
                GENERATOR.validate_input(source)
        for slides in (None, {}, '错误类型', [None]):
            with self.subTest(slides=slides):
                self.data['sections'][0]['slides'] = slides
                with self.assertRaises(ValueError):
                    GENERATOR.validate_input(self.data)
        for field, value in (('bullets', '不可逐字拆开'), ('cards', {'title': '不可当作数组'}), ('table', ['不可当作对象'])):
            with self.subTest(field=field):
                self.data['sections'][0]['slides'] = [{field: value}]
                with self.assertRaises(ValueError):
                    GENERATOR.validate_input(self.data)

    def test_body_text_with_image_is_preserved(self):
        Image.new('RGB', (160, 100), 'white').save(self.work / 'figure.png')
        self.data['sections'][0]['slides'][0] = {
            'title': '图文共同说明', 'body': '第一条说明\n第二条说明', 'images': ['figure.png'],
        }
        prs = self.generate()
        texts = [shape.text for shape in prs.slides[1].shapes if shape.has_text_frame]
        self.assertIn('第一条说明', texts)
        self.assertIn('第二条说明', texts)
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_fixed_modules_may_share_a_consistent_accent(self):
        self.data['section_colors'] = {'研究问题': '5E7658'}
        self.generate()
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)


if __name__ == '__main__':
    unittest.main()
