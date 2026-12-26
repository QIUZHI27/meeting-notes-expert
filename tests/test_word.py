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
from validate_minutes import export_structured, validate

EXAMPLE = Path(__file__).resolve().parents[1] / "references" / "agenda-example.md"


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

    def test_dynamic_footer_by_kind(self):
        import meeting_layout
        from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
        from zipfile import ZipFile
        for kind in ("summary", "minutes", "document"):
            doc = meeting_layout.make_document("# 主题\n一页\n<!-- page -->\n二页", kind)
            doc.save(self.dest)
            with ZipFile(self.dest) as z:
                self.assertNotIn("word/header1.xml", z.namelist())
            doc = Document(self.dest)
            p, = doc.sections[0].footer.paragraphs
            if kind == "summary":
                self.assertEqual(p.alignment, Align.CENTER)
                self.assertEqual(p._p.xpath("./w:r/w:t/text()"), ["-", "-"])
                self.assertEqual(p._p.xpath("./w:fldSimple/@w:instr"), ["PAGE"])
                self.assertEqual(p._p[2].tag, qn("w:fldSimple"))
            else:
                self.assertEqual([s.strip() for s in p._p.xpath(".//w:instrText/text()")], ["PAGE", "NUMPAGES"])
                self.assertTrue(p.text.startswith("主题\t第 "))
                self.assertTrue(p._p.xpath("./w:pPr/w:tabs/w:tab[@w:val='right']"))
            self.assertEqual(meeting_layout.layout_warnings(doc), [])
            p.add_run(" / 总页数")
            self.assertTrue(meeting_layout.layout_warnings(doc))

    def test_timed_chapters_and_bullets(self):
        import meeting_layout
        text = "# 项目总结稿\n> 先做小范围复核。\n## [1:01:30] 复核\n- **日期** 未定\n## [03:18] 计划\n- 先试用"
        self.md.write_text(text, encoding="utf8")
        word.build(self.args)
        doc = Document(self.dest)
        self.assertEqual(doc.paragraphs[1].text, "全文概要")
        self.assertTrue(doc.paragraphs[3].text.startswith("章节速览"))
        self.assertEqual(doc.element.xpath("//w:hyperlink/@w:anchor"), ["Chapter2", "Chapter1"])
        self.assertEqual(doc.element.xpath("//w:bookmarkStart/@w:name"), ["Chapter1", "Chapter2"])
        self.assertEqual([p.text for p in doc.paragraphs[-4:]], ["复核", "日期 未定", "计划", "先试用"])
        self.assertEqual(doc.paragraphs[-1].style.name, "List Bullet")
        self.assertTrue(doc.part.numbering_part.element.xpath("//w:lvl/w:rPr/w:color[@w:val='2368D8']"))
        self.assertEqual(meeting_layout.layout_warnings(doc), [])
        with self.assertRaisesRegex(ValueError, "时间"):
            meeting_layout.make_document("## [1:88:33] 复核", "summary")
        plain = meeting_layout.make_document("# 简讯\n一段话", "summary")
        self.assertFalse(plain.element.xpath("//w:hyperlink"))
        self.assertEqual(len(plain.paragraphs), 2)

    def test_summary_layout(self):
        from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
        from docx.shared import Cm, Pt
        import meeting_layout
        self.md.write_text("# 例会总结\n会议日期：周五\n> **试算** 尚待复核\n"
                           "## 方案\n| 部门 | 占比 |\n| --- | --- |\n"
                           "| 甲\\|乙 | 60% |\n<!-- page -->\n## 风险\n可能延期。", encoding="utf8")
        self.args.kind = "summary"
        word.build(self.args)
        doc = Document(self.dest)
        self.assertEqual(doc.core_properties.category, "meeting-notes-expert/summary")
        self.assertEqual([p.style.name for p in doc.paragraphs],
                         ["Title", "Meeting Details", "Heading 1", "Meeting Lead", "Heading 1", "Heading 1", "Meeting Text"])
        self.assertTrue(doc.paragraphs[3].runs[0].bold)
        self.assertTrue(doc.paragraphs[5].paragraph_format.page_break_before)
        self.assertEqual(doc.styles["Meeting Text"].font.size, Pt(11.5))
        self.assertTrue(doc.styles["Heading 1"].paragraph_format.keep_with_next)
        self.assertTrue(doc.styles["Meeting Text"].paragraph_format.widow_control)
        self.assertFalse(doc.element.xpath("//w:hyperlink"))
        t, = doc.tables
        self.assertEqual(t.cell(1, 0).text, "甲|乙")
        self.assertEqual(t.cell(1, 1).paragraphs[0].alignment, Align.CENTER)
        self.assertTrue(t.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
        self.assertTrue(t.rows[1]._tr.xpath("./w:trPr/w:cantSplit"))
        self.assertLessEqual(sum(c.width for c in t.columns), Cm(16.36))
        self.assertEqual(meeting_layout.layout_warnings(doc), [])

    def test_minutes_auto_and_override(self):
        from docx.shared import Pt
        import meeting_layout
        text = "# 项目会议纪要\n会议性质：工作推进\n## 会议结论\n会议同意复核。\n" \
               "<!-- page -->\n## 会议内容\n### 工作量\n会议讨论了核算口径。\n**范围** 仅本期。"
        self.md.write_text(text, encoding="utf8")
        word.build(self.args)
        doc = Document(self.dest)
        self.assertEqual(doc.core_properties.category, "meeting-notes-expert/minutes")
        self.assertEqual(doc.styles["Meeting Text"].paragraph_format.first_line_indent, Pt(24))
        self.assertEqual(doc.paragraphs[-1].style.name, "Meeting Text")
        self.assertEqual(doc.paragraphs[3].style.name, "Meeting Text")
        self.assertEqual(doc.paragraphs[5].style.name, "Heading 2")
        self.assertNotIn(("p", "<!-- page -->"), word.parse_md(text))
        self.assertEqual(validate(self.dest)[0], 0)
        self.assertEqual(meeting_layout.select_kind(Path("会议总结-例.md"), text), "summary")
        self.assertEqual(meeting_layout.select_kind(Path("纪要.md"), text, "document"), "document")
        self.assertEqual(meeting_layout.select_kind(self.md, "# 周会总结稿"), "summary")

    def test_minutes_office_layout_and_export(self):
        from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
        from docx.shared import Cm, Pt
        from fix_minutes_docx import fix_table
        word.create(EXAMPLE, self.dest)
        doc = Document(self.dest)
        sec = doc.sections[0]
        self.assertAlmostEqual(sec.page_width.cm, 21, places=2)
        self.assertAlmostEqual(sec.page_height.cm, 29.7, places=2)
        self.assertEqual(doc.paragraphs[0].text, "会议纪要")
        self.assertEqual(doc.styles["Title"].paragraph_format.alignment, Align.CENTER)
        self.assertEqual(len(doc.sections), 3)
        for s in doc.sections:
            for margin in (s.left_margin, s.top_margin, s.right_margin, s.bottom_margin):
                self.assertAlmostEqual(margin.cm, 2.5, places=2)
        self.assertEqual(doc.sections[1]._sectPr.xpath("w:cols/w:col/@w:w"),
                         [str(Cm(9.5).twips), str(Cm(5.7).twips)])
        self.assertEqual(doc.paragraphs[1].style.name, "会议主题")
        self.assertEqual(doc.paragraphs[0]._p.xpath(".//w:spacing/@w:val"), ["80"])
        headings = [p for p in doc.paragraphs if p.style.name == "Heading 1"]
        self.assertEqual([p.text for p in headings],
                         ["会议目的", "会议议程", "会议内容摘要", "待办事项", "下次会议计划", "其他需要说明的事项"])
        self.assertTrue(all(p._p.xpath("w:pPr/w:numPr/w:numId") for p in headings))
        for name, face, size, line, bold in [
                ("Title", "宋体", 22, 33, True), ("会议主题", "黑体", 13, 22, False),
                ("Heading 1", "黑体", 16, 25, False), ("Heading 2", "黑体", 14, 22, False),
                ("Meeting Text", "宋体", 12, 22, False), ("Meeting Details", "宋体", 11, 19, False),
                ("Meeting Table", "宋体", 10.5, 17, False)]:
            st = doc.styles[name]
            self.assertEqual(st.element.rPr.rFonts.get(qn("w:eastAsia")), face, name)
            self.assertEqual(st.font.name, "Times New Roman")
            self.assertEqual(str(st.font.color.rgb), "000000")
            self.assertEqual(st.font.bold, bold, name)
            self.assertEqual(st.font.size, Pt(size), name)
            self.assertEqual(st.paragraph_format.line_spacing, Pt(line))
        pairs = [p for p in doc.paragraphs if p.style.name == "议题内容"]
        self.assertEqual(len(pairs), 6)
        for index, p in enumerate(pairs):
            self.assertTrue(p.text.startswith("核心讨论：\t" if index % 2 == 0 else "决议：\t"))
            self.assertEqual(p.paragraph_format.first_line_indent, Pt(-61))
            self.assertEqual(p.paragraph_format.left_indent, Pt(61))
        table, = doc.tables
        self.assertEqual([cell.text for cell in table.rows[0].cells],
                         ["序号", "待办任务内容", "责任人", "协办人", "完成时限", "备注"])
        self.assertEqual([round(c.width.mm) for c in table.columns], [12, 58, 18, 18, 27, 27])
        self.assertLessEqual(sum(c.width for c in table.columns), Cm(16.01))
        self.assertTrue(table.rows[0]._tr.xpath("w:trPr/w:tblHeader"))
        self.assertTrue(all(row._tr.xpath("w:trPr/w:cantSplit") for row in table.rows))
        for repair in (False, True):
            if repair:
                # 模拟旧版红底白字表头、白色数据行底纹。
                from docx.shared import RGBColor
                for i, row in enumerate(table.rows):
                    for cell in row.cells:
                        fill = OxmlElement("w:shd")
                        fill.set(qn("w:fill"), "FFFFFF" if i else "C00000")
                        cell._tc.get_or_add_tcPr().append(fill)
                        if not i:
                            cell.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("FFFFFF")
                fix_table(table, [c.width.cm for c in table.columns])
            self.assertFalse(table._tbl.xpath(".//w:shd"))
            self.assertEqual(table._tbl.xpath("w:tblPr/w:tblBorders/w:insideV/@w:val"), ["nil"])
            self.assertEqual(table._tbl.xpath("w:tblPr/w:tblBorders/w:insideH/@w:sz"), ["3"])
            self.assertTrue(table.cell(1, 2).paragraphs[0].runs[0].bold)
            self.assertFalse(table.cell(1, 3).paragraphs[0].runs[0].bold)
            for cell in table.rows[0].cells:
                run = cell.paragraphs[0].runs[0]
                self.assertTrue(run.bold)
                self.assertEqual(str(run.font.color.rgb), "000000")
        for path in (EXAMPLE, self.dest):
            data = export_structured(path)
            self.assertEqual(data["document_kind"], "agenda")
            self.assertEqual(data["document_status"], "complete", data["processing_warnings"])
            self.assertEqual(len(data["basic_info"]), 7)
            self.assertEqual(len(data["decisions"]), 3)
            self.assertEqual(data["action_section"], "待办事项")
            self.assertEqual(len(data["action_items"]), 3)
            self.assertEqual(data["action_items"][0],
                             dict(id="1", task="完成试样", owner="林晓", collaborator="周宁",
                                  due="12月18日", note="逐色留样"))

    def test_minutes_five_levels_renumbered_once(self):
        import meeting_layout
        draft = "# 会议纪要\n## 一、会议目的\n### （一）议题\n#### 1. 讨论\n##### （1）说明\n" \
                "###### ①依据\n### 2026年安排\n#### 3.5米样品\n## 待办任务表"
        doc = meeting_layout.make_document(draft, "minutes")
        self.assertEqual([p.text for p in doc.paragraphs],
                         ["会议纪要", "一、会议目的", "（一）议题", "1. 讨论", "（1）说明", "①依据",
                          "（二）2026年安排", "1. 3.5米样品", "二、待办事项"])

    def test_minutes_task_section_legacy_names(self):
        text = EXAMPLE.read_text(encoding="utf-8")
        for old in ("待办任务表", "待办任务表（最重要）", "待办任务表(最重要)"):
            self.md.write_text(text.replace("## 待办事项", "## 四、" + old), encoding="utf-8")
            word.create(self.md, self.dest)
            doc = Document(self.dest)
            heading, = [p for p in doc.paragraphs if p.text == "待办事项"]
            heading.text = "四、" + old
            doc.save(self.dest)
            for path in (self.md, self.dest):
                data = export_structured(path)
                self.assertEqual(data["document_kind"], "agenda")
                self.assertEqual(data["document_status"], "complete")
                self.assertEqual(data["action_section"], "待办事项")
                self.assertEqual(len(data["action_items"]), 3)
            self.dest.unlink()

    def test_long_location_and_inline_label_roundtrip(self):
        import meeting_layout
        text = EXAMPLE.read_text(encoding="utf-8")
        location = "会议地点：" + "公司总部" * 9
        text = text.replace("会议地点：研发楼会议室", location)
        text = text.replace("#### 核心讨论\n\n", "核心讨论：").replace("#### 结论/决议\n\n", "决议：")
        doc = meeting_layout.make_document(text, "minutes")
        self.assertEqual(len(doc.sections), 1)
        self.assertIn(location, [p.text for p in doc.paragraphs])
        doc.save(self.dest)
        self.assertEqual(export_structured(self.dest)["decisions"], export_structured(EXAMPLE)["decisions"])

    def test_minutes_malformed_agenda(self):
        text = EXAMPLE.read_text(encoding="utf-8")
        for old, new in [("主持人：林晓", ""), ("主持人：林晓", "主持人：林晓\n主持人：林晓"),
                         ("# 会议纪要", "# 会议纪要（模板）"), ("## 会议议程", "## 会议议程\n## 会议议程"),
                         ("#### 结论/决议", ""), ("责任人 | 协办人", "协办人 | 责任人"),
                         ("预计时间：2026年12月25日（周五）上午", "预计时间："),
                         ("| 3 | 寄出样品", "| 5 | 寄出样品"), ("## 会议目的", "## 其他")]:
            with self.subTest(old=old):
                self.assertIn(old, text)
                self.md.write_text(text.replace(old, new, 1), encoding="utf-8")
                self.assertEqual(export_structured(self.md)["document_status"], "failed")

    def test_minutes_sources_keep_facts_skip_numbering(self):
        src = "林晓、陈雨和周宁讨论两种颜色的试制，统一验收标准，月底前寄样。"
        text = EXAMPLE.read_text(encoding="utf-8")
        word.create(EXAMPLE, self.dest)
        for path in (EXAMPLE, self.dest):
            data = export_structured(path, src)
            self.assertEqual(data["document_status"], "complete", data["processing_warnings"])
        text = text.replace("| 周宁 | 12月18日", "| 李明 | 12月18日").replace("完成试样", "完成83件试样")
        self.md.write_text(text, encoding="utf-8")
        issues = {name: detail for status, name, detail in validate(self.md, src)[1] if status == "WARN"}
        self.assertIn("李明", issues["协办人溯源"])
        self.assertIn("83", issues["数字溯源"])

    def test_minutes_no_task_no_false_decision(self):
        text = EXAMPLE.read_text(encoding="utf-8")
        text = text[:text.index("| 1 |")] + "| 1 | | | | | |\n\n本次会议未形成待办任务。\n\n" + \
            text[text.index("## 下次会议计划"):]
        text = text.replace("两种颜色合并寄送，每份样品附上对应批号。", "未形成决议。")
        self.md.write_text(text, encoding="utf-8")
        word.create(self.md, self.dest)
        for path in (self.md, self.dest):
            data = export_structured(path)
            self.assertEqual(data["document_status"], "complete", data["processing_warnings"])
            self.assertEqual(data["action_items"], [])
            self.assertEqual(len(data["decisions"]), 2)
        self.md.write_text(text.replace("本次会议未形成待办任务。", ""), encoding="utf-8")
        self.assertNotEqual(validate(self.md)[0], 0)

    def test_layout_warnings_and_invalid_table(self):
        import meeting_layout
        doc = meeting_layout.make_document("# 试算\n> " + "例"*86 + "\n" + "文"*101 +
                                            "\n## 说明\n<!-- page -->\n另起。", "summary")
        warnings = meeting_layout.layout_warnings(doc)
        self.assertEqual(len(warnings), 3)
        self.assertIn("86", warnings[0])
        self.assertIn("101", warnings[1])
        self.assertIn("同页", warnings[2])
        for bad in ("|甲|乙|\n|---|", "|甲|\n|---|\n|甲|乙|", "# 表\n<!-- page -->\n|甲|\n|---|"):
            with self.assertRaises(ValueError):
                meeting_layout.make_document(bad, "summary")

    def test_freeform_with_table(self):
        self.md.write_text("# 通知\n- 请按时到场\n| 部门 | 联系人 |\n| --- | --- |\n"
                           "| 设计 | 小王 |\n\n散会。", encoding="utf-8")
        with patch.dict(os.environ, {"DOCUMENTS_SKILL_DIR": str(self.root / "missing")}):
            word.build(self.args)
        stats, blocks = word.inspect_doc(self.dest)
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(blocks[2], ("t", [["部门", "联系人"], ["设计", "小王"]]))
        self.assertEqual(blocks[3], ("p", "散会。"))
        doc = Document(self.dest)
        self.assertIn("tblHeader", doc.tables[0].rows[0]._tr.xml)
        self.assertEqual(doc.styles["Normal"].font.size.pt, 12)
        self.assertEqual(doc.styles["Title"].paragraph_format.line_spacing.pt, 32)
        self.assertEqual(doc.styles["Heading 1"].paragraph_format.space_before.pt, 14)
        self.assertAlmostEqual(doc.sections[0].left_margin.mm, 25, places=1)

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

    def test_comment_keeps_paragraph_properties_first(self):
        doc = Document()
        p = doc.add_paragraph("核实金额", style="Heading 1")
        start = OxmlElement("w:commentRangeStart")
        start.set(qn("w:id"), "3")
        p._p.insert(0, start)
        doc.save(self.dest)
        word.order_comment_properties(self.dest)
        p = Document(self.dest).paragraphs[0]
        self.assertEqual([x.tag for x in p._p][:2], [qn("w:pPr"), qn("w:commentRangeStart")])
        self.assertEqual(p.style.name, "Heading 1")
        self.assertEqual(p.text, "核实金额")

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
