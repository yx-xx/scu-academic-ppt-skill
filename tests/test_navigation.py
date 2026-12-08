"""Enforce the fixed six modules in every generated and validated deck."""

import copy
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from pptx import Presentation


SKILL = Path(__file__).resolve().parents[1] / "skills/scu-academic-ppt"
SCRIPTS = SKILL / "scripts"
SPEC = importlib.util.spec_from_file_location("ppt_generator", SCRIPTS / "make_ppt.py")
GENERATOR = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(GENERATOR)


class NavigationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.work = Path(self.temp.name)
        self.modules = ["研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计"]
        self.data = {
            "title": "导航模块检查",
            "navigation": self.modules.copy(),
            "sections": [
                {"name": name, "slides": [{"title": name, "bullets": ["测试内容"]}]}
                for name in self.modules
            ],
        }
        self.data["sections"][0]["slides"].append({"title": "补充说明", "bullets": ["测试内容"]})
        self.output = self.work / "test.pptx"

    def generate(self, data=None):
        GENERATOR.build(data if data is not None else self.data, self.work, self.output)
        return Presentation(self.output)

    def validate(self, *, source=False):
        command = [sys.executable, str(SCRIPTS / "validate_ppt.py"), str(self.output)]
        if source:
            content = self.work / "content.json"
            content.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
            command.extend(["--content", str(content)])
        return subprocess.run(command, text=True, capture_output=True)

    def test_exact_modules_on_every_content_slide(self):
        for explicit_navigation in (True, False):
            with self.subTest(explicit_navigation=explicit_navigation):
                data = copy.deepcopy(self.data)
                if not explicit_navigation:
                    del data["navigation"]
                prs = self.generate(data)
                expected_active = [self.modules[0], *self.modules]
                for slide, active in zip(list(prs.slides)[1:-1], expected_active, strict=True):
                    nav = sorted((shape for shape in slide.shapes if shape.name.startswith("nav:")), key=lambda shape: shape.left)
                    self.assertEqual([shape.text for shape in nav], self.modules)
                    self.assertEqual([shape.text for shape in nav if shape.name.endswith(":active")], [active])
                result = self.validate(source=True)
                self.assertEqual(result.returncode, 0, result.stderr)

    def test_invalid_navigation_is_rejected_without_writing_a_deck(self):
        invalid = [
            ["任务定义", "方法设计", "总结展望"],
            self.modules + ["额外模块"],
            self.modules[:-1],
            self.modules[::-1],
            ["任务定义", "任务定义", "验证结果"],
            [],
            "任务定义 / 方法设计 / 验证结果",
            None,
        ]
        for navigation in invalid:
            with self.subTest(navigation=navigation):
                data = copy.deepcopy(self.data)
                data["navigation"] = navigation
                with self.assertRaises(ValueError):
                    self.generate(data)
                self.assertFalse(self.output.exists())

    def test_self_consistent_project_chapters_are_rejected(self):
        chapter_lists = [
            ["研究问题", "总体方案", "核心机制", "数据构建", "当前进展", "验证计划"],
            self.modules[:3],
            self.modules[::-1],
            self.modules + ["总结展望"],
        ]
        for chapters in chapter_lists:
            for explicit_navigation in (True, False):
                with self.subTest(chapters=chapters, explicit_navigation=explicit_navigation):
                    data = {
                        "title": "项目自行拟定的章节",
                        "sections": [{"name": name, "bullets": ["已有材料"]} for name in chapters],
                    }
                    if explicit_navigation:
                        data["navigation"] = chapters.copy()
                    with self.assertRaisesRegex(ValueError, "fixed six modules"):
                        self.generate(data)
                    self.assertFalse(self.output.exists())

    def test_project_topics_remain_slide_titles_within_fixed_modules(self):
        self.data["sections"][3]["slides"][0]["title"] = "核心机制"
        self.data["sections"][4]["slides"][0]["title"] = "数据构建"
        self.data["sections"][5]["slides"][0]["title"] = "当前进展与验证计划"
        self.generate()
        result = self.validate(source=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_empty_or_duplicate_modules_are_rejected(self):
        for problem in ("empty", "duplicate"):
            with self.subTest(problem=problem):
                data = copy.deepcopy(self.data)
                if problem == "empty":
                    data["sections"][1]["slides"] = []
                else:
                    data["sections"][1]["name"] = self.modules[0]
                with self.assertRaises(ValueError):
                    GENERATOR.validate_input(data)

    def test_validator_detects_uniformly_wrong_modules_with_or_without_source(self):
        prs = self.generate()
        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.name.startswith("nav:"):
                    shape.text = "错误" + shape.text
        prs.save(self.output)
        for source in (True, False):
            with self.subTest(source=source):
                result = self.validate(source=source)
                self.assertEqual(result.returncode, 1, result.stderr)
                self.assertIn("navigation does not match", result.stderr)

    def test_validator_detects_navigation_drift_without_source(self):
        prs = self.generate()
        shape = next(shape for shape in prs.slides[2].shapes if shape.name.startswith("nav:"))
        shape.text = "额外模块"
        prs.save(self.output)
        result = self.validate()
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn("navigation does not match", result.stderr)

    def test_validator_detects_reordered_module_content(self):
        prs = self.generate()
        slide_ids = prs.slides._sldIdLst
        last_module = slide_ids[4]
        slide_ids.remove(last_module)
        slide_ids.insert(3, last_module)
        prs.save(self.output)
        result = self.validate(source=True)
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn("content sections do not follow", result.stderr)


if __name__ == "__main__":
    unittest.main()
