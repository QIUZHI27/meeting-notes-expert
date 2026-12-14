"""会议总结与纪要的 Word 版式。模块只依赖 python-docx，供技能和转写管线共用。"""
import re
import unicodedata

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


INK, BODY, GREY = "183047", "212F3A", "526373"
ACCENT = {"summary": "00685F", "minutes": "274970"}
BODY_STYLE, LEAD, META, CELL = "Meeting Text", "Meeting Lead", "Meeting Details", "Meeting Table"
BREAK = "<!-- page -->"
NUMBER = re.compile(r"^[+−-]?[\d,.]+(?:[%％]|元|万元|米|万米|天|人|次|分)?$")


def select_kind(source, text, kind="auto"):
    if kind != "auto":
        return kind
    label = source.stem
    for prefix, mode in ((r"^(?:会议)?纪要", "minutes"), (r"^(?:会议)?总结", "summary")):
        if re.match(prefix, label):
            return mode
    headings = {s.strip() for s in re.findall(r"^##[ \t]+(.+)$", text, re.M)}
    if {"会议结论", "会议内容"} <= headings:
        return "minutes"
    title = re.search(r"^#\s+(.+)$", text, re.M)
    if title and title[1].endswith(("会议纪要", "会议总结", "总结稿")):
        return "minutes" if title[1].endswith("会议纪要") else "summary"
    return "document"


def _element(name, **props):
    node = OxmlElement("w:" + name)
    for key, value in props.items():
        node.set(qn("w:" + key), str(value))
    return node


def _style(doc, name, size, line, *, before=0, after=7, color=BODY, bold=False, face="微软雅黑"):
    styles = doc.styles
    st = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = styles["Normal"]
    st.font.name, st.font.size, st.font.bold = "Calibri", Pt(size), bold
    st.font.color.rgb = RGBColor.from_string(color)
    fonts = st.element.rPr.rFonts
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme"):
        fonts.attrib.pop(qn("w:" + key), None)
    fonts.set(qn("w:eastAsia"), face)
    fmt = st.paragraph_format
    fmt.line_spacing = Pt(line)
    fmt.space_before, fmt.space_after = Pt(before), Pt(after)
    fmt.widow_control = True
    if name.startswith("Heading") or name == "Title":
        fmt.keep_with_next = fmt.keep_together = True
        fmt.alignment = Align.LEFT
        for border in st.element.pPr.xpath("./w:pBdr"):
            st.element.pPr.remove(border)
    return fmt


def _configure(doc, kind):
    minutes = kind == "minutes"
    accent = ACCENT[kind]
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.5)
    section.top_margin, section.bottom_margin = Cm(2.55), Cm(2.25)
    section.header_distance = section.footer_distance = Cm(1.15)
    doc.core_properties.category = "meeting-notes-expert/" + kind
    _style(doc, "Title", 22, 34, after=11, color=INK, bold=True).alignment = (
        Align.CENTER if minutes else Align.LEFT)
    for level in range(1, 6):
        _style(doc, f"Heading {level}", 16 if level == 1 else 13, 26 if level == 1 else 22,
               before=13 if level == 1 else 9, after=6, bold=True,
               color=INK if level == 1 else accent)
    body = _style(doc, BODY_STYLE, 12, 23 if minutes else 22, after=6 if minutes else 8,
                  face="宋体" if minutes else "微软雅黑")
    if minutes:
        body.first_line_indent = Pt(24)
    _style(doc, "List Bullet", 12, 22, after=6)
    _style(doc, META, 10.5, 18, after=2, color=GREY).keep_with_next = True
    _style(doc, CELL, 10.5, 17, after=0)
    lead = _style(doc, LEAD, 12, 23, before=5, after=11, color=INK)
    lead.keep_together = True
    lead.left_indent, lead.right_indent = Pt(14), Pt(10)
    pr = doc.styles[LEAD].element.pPr
    border = _element("pBdr")
    border.append(_element("left", val="single", color=accent, sz=18, space=9))
    pr.insert_element_before(border, "w:spacing", "w:ind")
    pr.insert_element_before(_element("shd", val="clear", fill="EDF5F4" if not minutes else "EFF3F8"),
                             "w:spacing", "w:ind")
    _style(doc, "Meeting Folio", 10, 16, after=0, color=GREY)


def _running_text(doc, kind, title):
    sec = doc.sections[0]
    head, foot = sec.header.paragraphs[0], sec.footer.paragraphs[0]
    head.style = foot.style = "Meeting Folio"
    label = head.add_run("会议总结" if kind == "summary" else "会议纪要")
    label.bold = True
    label.font.color.rgb = RGBColor.from_string(ACCENT[kind])
    foot.paragraph_format.tab_stops.add_tab_stop(Cm(15.95), WD_TAB_ALIGNMENT.RIGHT)
    if len(title) <= 26:
        foot.add_run(title)
    foot.add_run("\t")
    for i, field in enumerate(("PAGE", "NUMPAGES")):
        if i:
            foot.add_run(" / ")
        foot._p.append(_element("fldSimple", instr=field))


def _write(p, text, color=None, bold=False):
    for i, part in enumerate(re.split(r"\*\*([^*]+)\*\*", text)):
        if not part:
            continue
        run = p.add_run(part)
        if i % 2 or bold:
            run.bold = True
        if color:
            run.font.color.rgb = RGBColor.from_string(color)


def _cells(line):
    if line.startswith("|") and line.endswith("|"):
        return [v.strip().replace(r"\|", "|") for v in re.split(r"(?<!\\)\|", line[1:-1])]
    return []


def _blocks(lines):
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        i += 1
        if not line:
            continue
        head = _cells(line)
        sep = _cells(lines[i].strip()) if head and i < len(lines) else []
        if sep and all(re.fullmatch(r":?-{3,}:?", c) for c in sep):
            if len(head) != len(sep):
                raise ValueError(f"第 {i + 1} 行表格分隔列数不一致")
            i += 1
            rows = [head]
            while i < len(lines) and (row := _cells(lines[i].strip())):
                if len(row) != len(head):
                    raise ValueError(f"第 {i + 1} 行表格列数不一致")
                rows.append(row)
                i += 1
            yield rows
        else:
            yield line


def _weight(text):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in text.replace("**", ""))


def _table(doc, rows, accent):
    cols = list(zip(*rows))
    weights = [max(8, min(32, max(map(_weight, col)))) for col in cols]
    numeric = [bool(col[1:]) and all(NUMBER.fullmatch(v.strip("*")) for v in col[1:]) for col in cols]
    tbl = doc.add_table(rows=0, cols=len(cols))
    tbl.alignment, tbl.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    for col, weight in zip(tbl.columns, weights):
        col.width = Cm(15.9 * weight / sum(weights))
    for i, values in enumerate(rows):
        row = tbl.add_row()
        props = row._tr.get_or_add_trPr()
        props.append(_element("cantSplit"))
        if i == 0:
            props.append(_element("tblHeader"))
        for j, (cell, text) in enumerate(zip(row.cells, values)):
            fill = accent if i == 0 else ("EDF2F5" if i % 2 else "F8FAFB")
            cell._tc.get_or_add_tcPr().append(_element("shd", val="clear", fill=fill))
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.style = CELL
            fmt = p.paragraph_format
            fmt.space_before = fmt.space_after = Pt(5)
            fmt.keep_with_next = i == 0
            fmt.alignment = Align.RIGHT if numeric[j] else Align.LEFT
            _write(p, text, "FFFFFF" if not i else INK, bold=not i or j == 0)


def make_document(text, kind):
    doc = Document()
    _configure(doc, kind)
    title, section = "", ""
    page = False
    for block in _blocks(text.splitlines()):
        if isinstance(block, list):
            if page:
                raise ValueError("分页标记后请先写标题或说明，避免表格失去上下文")
            _table(doc, block, ACCENT[kind])
            continue
        if block == BREAK:
            page = bool(doc.paragraphs or doc.tables)
            continue
        line = block
        if m := re.match(r"^(#{1,6})\s+(.+)$", line):
            level, line = len(m[1]) - 1, m[2]
            p = doc.add_heading(level=level)
            if level == 0:
                title = line.replace("**", "")
            elif level == 1:
                section = line
        elif line.startswith("> "):
            p = doc.add_paragraph(style=LEAD)
            line = line[2:]
        elif line.startswith(("- ", "* ")):
            p = doc.add_paragraph(style="List Bullet")
            line = line[2:]
        elif not section and re.match(r"^(会议日期|会议时间|会议地点|会议性质|参会人员|主持人|记录人|日期)[：:]", line):
            p = doc.add_paragraph(style=META)
        else:
            p = doc.add_paragraph(style=BODY_STYLE)
            if line.startswith("**"):
                p.paragraph_format.first_line_indent = Pt(0)
        if page:
            p.paragraph_format.page_break_before = True
            page = False
        _write(p, line)
    if not doc.paragraphs and not doc.tables:
        raise ValueError("没有可输出的正文")
    doc.core_properties.title = title
    _running_text(doc, kind, title)
    return doc


def layout_warnings(doc):
    """提示需要编辑判断的阅读问题，保留原稿和用户模板。实际换页须另行预览。"""
    paragraphs = doc.paragraphs
    warnings = []
    if sum(p.style.name == "Title" and bool(p.text.strip()) for p in paragraphs) != 1:
        warnings.append("检查是否只有一个非空文档标题")
    for i, p in enumerate(paragraphs, 1):
        style = p.style.name
        n = len(re.sub(r"\s+", "", p.text))
        if (style == LEAD and n > 85) or (style in (BODY_STYLE, "List Bullet") and n > 100):
            warnings.append(f"段落 {i} 有 {n} 字，请检查能否按事项拆分")
        if style.startswith("Heading"):
            nxt = p._p.getnext()
            if nxt is None or nxt.tag == qn("w:sectPr") or (
                    nxt.tag == qn("w:p") and nxt.xpath("./w:pPr/w:pageBreakBefore[not(@w:val='0')]")):
                warnings.append(f"段落 {i} 的标题后缺少同页内容")
    sec = doc.sections[0]
    width = sec.page_width - sec.left_margin - sec.right_margin
    for i, table in enumerate(doc.tables, 1):
        if sum(c.width or 0 for c in table.columns) > width + Pt(1):
            warnings.append(f"表格 {i} 超出版心")
        if not table.rows or not table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"):
            warnings.append(f"表格 {i} 缺少重复表头")
    return warnings
