"""Word 交付回归。不依赖实际安装的文档插件，也不触碰用户数据。"""
import argparse
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import word
from validate_minutes import validate


class WordTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.md = self.root / "材料.md"
        self.dest = self.root / "成稿.docx"
        self.args = argparse.Namespace(command="create", source=self.md, output=self.dest)

    def test_word_and_minutes_roundtrip(self):
        self.md.write_text("# 讨论记录\n会议性质：研讨交流\n\n## 会议结论\n"
                           "会议未形成决议。\n\n## 会议内容\n### 仓储\n"
                           "会议讨论了**到货批次**和库存占用。", encoding="utf-8-sig")
        word.build(self.args)
        doc = Document(self.dest)
        self.assertEqual(doc.paragraphs[2].style.name, "Heading 1")
        self.assertTrue(doc.paragraphs[-1].runs[1].bold)
        self.assertEqual(validate(self.dest)[0], 0)
        self.assertEqual(word.inspect_doc(self.dest)[1][-1][1], "会议讨论了到货批次和库存占用。")

    def test_freeform_with_table(self):
        self.md.write_text("# 通知\n- 请按时到场\n| 部门 | 联系人 |\n| --- | --- |\n"
                           "| 设计 | 小王 |\n\n散会。", encoding="utf-8")
        with patch.dict(os.environ, {"DOCUMENTS_SKILL_DIR": str(self.root / "missing")}):
            word.build(self.args)
        stats, blocks = word.inspect_doc(self.dest)
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(blocks[2], ("t", [["部门", "联系人"], ["设计", "小王"]]))
        self.assertEqual(blocks[3], ("p", "散会。"))
        self.assertIn("tblHeader", Document(self.dest).tables[0].rows[0]._tr.xml)

    def test_no_clobber(self):
        self.md.write_text("新稿", encoding="utf-8")
        self.dest.write_bytes(b"original")
        with self.assertRaises(ValueError):
            word.build(self.args)
        self.assertEqual(self.dest.read_bytes(), b"original")

    def test_reject_conflicting_columns_and_empty_input(self):
        for data in ("  \n", "| A | B |\n| --- | --- |\n| A |"):
            self.md.write_text(data, encoding="utf-8")
            with self.assertRaises(ValueError):
                word.build(self.args)
            self.assertEqual(list(self.root.iterdir()), [self.md])

    def test_read_suggestions_without_accepting_changes(self):
        doc = Document()
        for p in (doc.add_paragraph("原定"), doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]):
            for tag, elem, text in (("del", "delText", "周三"), ("ins", "t", "周四")):
                change = OxmlElement("w:" + tag)
                run = OxmlElement("w:r")
                label = OxmlElement("w:" + elem)
                label.text = text
                run.append(label)
                change.append(run)
                p._p.append(change)
        doc.save(self.dest)
        before = self.dest.read_bytes()
        stats, blocks = word.inspect_doc(self.dest)
        self.assertEqual(blocks, [("p", "原定周四"), ("t", [["周四"]])])
        self.assertEqual((stats["insertions"], stats["deletions"]), (2, 2))
        self.assertEqual(before, self.dest.read_bytes())

    def test_revision_settings_order(self):
        doc = Document()
        doc.add_paragraph("保持正文")
        doc.settings.element.insert(0, OxmlElement("w:trackRevisions"))
        doc.save(self.dest)
        word.order_revision_setting(self.dest)
        result = Document(self.dest)
        tags = [x.tag for x in result.settings.element]
        self.assertLess(tags.index(qn("w:zoom")), tags.index(qn("w:trackRevisions")))
        self.assertLess(tags.index(qn("w:trackRevisions")), tags.index(qn("w:defaultTabStop")))
        self.assertEqual(result.paragraphs[0].text, "保持正文")

    def test_insertions_and_deletions_inherit_character_format(self):
        original = Document()
        original.add_paragraph().add_run("周三").bold = True
        original.save(self.dest)
        target = self.root / "审阅.docx"
        staged = Document()
        p = staged.add_paragraph()
        for i, tag in enumerate(("del", "ins")):
            node = OxmlElement("w:" + tag)
            node.set(qn("w:id"), str(i))
            node.append(OxmlElement("w:r"))
            p._p.append(node)
        staged.save(target)
        word.order_revision_setting(target, self.dest, "周三")
        runs = list(Document(target).element.body.iter(qn("w:r")))
        self.assertEqual(len(runs), 2)
        self.assertTrue(all(run.rPr.b.val for run in runs))

    def test_pick_installed_tool_by_numeric_version(self):
        base = self.root / "plugins/cache/openai-primary-runtime/documents"
        for version in ("26.9", "26.10", "26.11"):
            path = base / version / "skills/documents"
            path.mkdir(parents=True)
            (path / "SKILL.md").touch()
            if version != "26.11":
                (path / "render_docx.py").touch()
        with patch.dict(os.environ, {"CODEX_HOME": str(self.root), "DOCUMENTS_SKILL_DIR": ""}):
            self.assertEqual(word.documents_root(), base / "26.10/skills/documents")
            os.environ["DOCUMENTS_SKILL_DIR"] = str(self.root / "unknown")
            with self.assertRaises(FileNotFoundError):
                word.tool("render_docx.py")

    def test_ambiguous_anchor_never_publishes(self):
        self.md.write_text("周三讨论，周三交付。", encoding="utf-8")
        word.build(self.args)
        output = self.root / "review.docx"
        args = argparse.Namespace(command="comment", source=self.dest, output=output,
                                  anchor="周三", text="核对日期", author="审阅人")
        with self.assertRaisesRegex(ValueError, "唯一"):
            word.build(args)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
