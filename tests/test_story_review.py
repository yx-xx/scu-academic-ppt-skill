"""Planning metadata is optional; visible-page warnings and structure still work."""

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
SPEC = importlib.util.spec_from_file_location("story_generator", SCRIPTS / "make_ppt.py")
GENERATOR = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(GENERATOR)


class StoryReviewTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.work = Path(self.temp.name)
        self.output = self.work / "story.pptx"
        modules = ["研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计"]
        self.data = {
            "title": "学术论述示例",
            "sections": [
                {"name": name, "slides": [{"title": f"第{index + 1}页论点", "bullets": ["可见支持内容"]}]}
                for index, name in enumerate(modules)
            ],
        }

    def validate(self, with_source=True):
        command = [sys.executable, str(SCRIPTS / "validate_ppt.py"), str(self.output)]
        if with_source:
            source = self.work / "content.json"
            source.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
            command.extend(["--content", str(source)])
        return subprocess.run(command, text=True, capture_output=True)

    def test_minimal_deck_needs_no_planning_fields_even_with_legacy_flag(self):
        for flag in (None, False, True):
            with self.subTest(story_review=flag):
                if flag is not None:
                    self.data["story_review"] = flag
                GENERATOR.build(self.data, self.work, self.output)
                self.assertEqual(len(Presentation(self.output).slides), 8)
                result = self.validate()
                self.assertEqual(result.returncode, 0, result.stderr)

    def test_partial_planning_and_non_experimental_evidence_are_accepted(self):
        self.data.update({
            "argument": {"what_this_work_does": "证明某个命题的成立条件"},
            "argument_architecture": "proof_dependencies",
        })
        self.data["sections"][4]["slides"][0].update({
            "answers": "内部规划：解释证明中的依赖关系",
            "evidence_status": "理论证明",
        })
        GENERATOR.build(self.data, self.work, self.output)
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)
        visible_text = "\n".join(
            shape.text for slide in Presentation(self.output).slides
            for shape in slide.shapes if shape.has_text_frame
        )
        self.assertNotIn("内部规划", visible_text)

    def test_legacy_complete_metadata_remains_compatible(self):
        self.data.update({
            "story_review": True,
            "presentation_type": "研究方案",
            "audience": "领域同行",
            "objective": "理解研究问题和证据边界",
            "duration_minutes": 15,
            "argument_architecture": "question_answer",
            "argument": {field: "已有规划说明" for field in GENERATOR.ARGUMENT_FIELDS},
        })
        for section in self.data["sections"]:
            section["slides"][0].update({
                "argument_role": "context",
                "answers": "解释本页问题",
                "depends_on": "前提",
                "leads_to": "下一步",
                "evidence_status": "方法示意",
            })
        GENERATOR.build(self.data, self.work, self.output)
        result = self.validate()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_malformed_supplied_planning_data_is_rejected_without_opt_in(self):
        cases = [
            ({"story_review": "true"}, "story_review"),
            ({"audience": []}, "audience"),
            ({"duration_minutes": False}, "duration_minutes"),
            ({"argument": []}, "argument"),
            ({"argument": {"what_this_work_does": None}}, "what_this_work_does"),
        ]
        for extra, field in cases:
            with self.subTest(field=field):
                broken = copy.deepcopy(self.data)
                broken.update(extra)
                with self.assertRaisesRegex(ValueError, field):
                    GENERATOR.validate_input(broken)
        for field, value in (("answers", []), ("argument_role", "invalid"), ("evidence_status", " ")):
            with self.subTest(field=field):
                broken = copy.deepcopy(self.data)
                broken["sections"][0]["slides"][0][field] = value
                with self.assertRaisesRegex(ValueError, field):
                    GENERATOR.validate_input(broken)

    def test_generic_title_warning_uses_visible_deck_without_source_or_review_flag(self):
        GENERATOR.build(self.data, self.work, self.output)
        prs = Presentation(self.output)
        title = next(shape for shape in prs.slides[1].shapes if shape.name == "style:slide-title")
        title.text_frame.paragraphs[0].runs[0].text = "当前进展"
        prs.save(self.output)
        result = self.validate(with_source=False)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("generic title '当前进展'", result.stdout)


if __name__ == "__main__":
    unittest.main()
