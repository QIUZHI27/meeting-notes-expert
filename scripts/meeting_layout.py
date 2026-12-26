"""会议总结与纪要的 Word 版式。模块只依赖 python-docx，供技能和转写管线共用。"""
import re
import unicodedata

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor


INK, BODY, GREY, BLUE = "16191F", "303640", "657185", "2368D8"
BODY_STYLE, LEAD, META, CELL = "Meeting Text", "Meeting Lead", "Meeting Details", "Meeting Table"
BREAK = "<!-- page -->"
NUMBER = re.compile(r"^[+−-]?[\d,.]+(?:[%％]|元|万元|米|万米|天|人|次|分)?$")
TASK_WIDTHS_MM = (12, 58, 18, 18, 27, 27)


def select_kind(source, text, kind="auto"):
    if kind != "auto":
        return kind
    label = source.stem
    for prefix, mode in ((r"^(?:会议)?纪要", "minutes"), (r"^(?:会议)?总结", "summary")):
        if re.match(prefix, label):
            return mode
    headings = {s.strip() for s in re.findall(r"^##[ \t]+(.+)$", text, re.M)}
    if ({"会议结论", "会议内容"} <= headings
            or any(re.fullmatch(r"(?:[一二三四五六]、\s*)?会议内容摘要", h) for h in headings)):
        return "minutes"
    title = re.search(r"^#\s+(.+)$", text, re.M)
    if title and title[1].endswith(("会议纪要", "会议总结", "总结稿")):
        return "minutes" if title[1].endswith("会议纪要") else "summary"
    return "document"


def _element(tag, **props):
    node = OxmlElement("w:" + tag)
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


def _panel(pr, fill, space):
    border = _element("pBdr")
    for side in ("top", "left", "bottom", "right"):
        border.append(_element(side, val="single", sz=4, space=space, color=fill))
    pr.insert_element_before(border, "w:shd", "w:tabs", "w:spacing", "w:ind")
    pr.insert_element_before(_element("shd", val="clear", fill=fill), "w:tabs", "w:spacing", "w:ind")


def _bullet_style(doc):
    """给内置列表样式使用独立的蓝色圆点，保留可编辑的 Word 编号。"""
    fmt = _style(doc, "List Bullet", 11.5, 21.5, after=6)
    fmt.left_indent, fmt.first_line_indent = Pt(16), Pt(-16)
    nums = doc.part.numbering_part.element
    index = max(int(n.get(qn("w:abstractNumId"))) for n in nums.findall(qn("w:abstractNum"))) + 1
    abstract = _element("abstractNum", abstractNumId=index)
    abstract.append(_element("multiLevelType", val="singleLevel"))
    level = _element("lvl", ilvl=0)
    level.extend([_element("start", val=1), _element("numFmt", val="bullet"),
                  _element("lvlText", val="•"), _element("lvlJc", val="left")])
    pr, tabs = _element("pPr"), _element("tabs")
    tabs.append(_element("tab", val="num", pos=320))
    pr.extend([tabs, _element("ind", left=320, hanging=320)])
    font = _element("rPr")
    font.extend([_element("rFonts", ascii="Arial", hAnsi="Arial"),
                 _element("color", val=BLUE), _element("sz", val=23)])
    level.extend([pr, font])
    abstract.append(level)
    nums.insert_element_before(abstract, "w:num")
    numbering = doc.styles["List Bullet"].element.pPr.get_or_add_numPr()
    numbering.get_or_add_ilvl().val = 0
    numbering.get_or_add_numId().val = nums.add_num(index).numId


def _office_style(doc, name, face, size, line, before=0, after=0, *, align=Align.LEFT,
                  bold=False, keep=False, indent=0, color="000000"):
    """指定全部关键属性，避免 Word 主题或中文文档网格覆盖字号与行距。"""
    styles = doc.styles
    st = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    if name != "Normal":
        st.base_style = styles["Normal"]
        st.next_paragraph_style = styles["Normal"]
    pr = st.element.get_or_add_pPr()
    for node in list(pr):
        if node.tag != qn("w:outlineLvl"):
            pr.remove(node)
    fmt = st.paragraph_format
    fmt.keep_with_next = fmt.keep_together = keep
    fmt.widow_control = True
    for flag, val in (("kinsoku", 1), ("wordWrap", 0), ("autoSpaceDE", 0),
                      ("autoSpaceDN", 0), ("snapToGrid", 0)):
        pr.insert_element_before(_element(flag, val=val), "w:outlineLvl")
    fmt.space_before, fmt.space_after = Pt(before), Pt(after)
    fmt.line_spacing, fmt.alignment = Pt(line), align
    fmt.left_indent, fmt.first_line_indent = Pt(0), Pt(indent)
    _office_font(st, face, size, color, bold)
    return st


def _office_font(obj, face, size, color, bold=False):
    pr = obj._element.get_or_add_rPr()
    for node in pr.xpath("./w:rFonts|./w:spacing|./w:kern|./w:position"):
        pr.remove(node)
    latin = "Times New Roman"
    pr.insert(0, _element("rFonts", ascii=latin, hAnsi=latin, eastAsia=face, cs=latin, hint="eastAsia"))
    obj.font.size, obj.font.bold, obj.font.italic = Pt(size), bold, False
    obj.font.color.rgb = RGBColor.from_string(color)


def _office_styles(doc, minutes):
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Mm(25)
    sec.header_distance, sec.footer_distance = Mm(12.5), Mm(13.5)
    for style in ("Normal", BODY_STYLE):
        _office_style(doc, style, "宋体", 12, 22, after=4, align=Align.JUSTIFY, indent=24)
    _office_style(doc, "Title", "宋体", 22, 33 if minutes else 32, after=7 if minutes else 12,
                  align=Align.CENTER, keep=True, bold=True)
    _office_style(doc, "Heading 1", "黑体", 16, 25, 13 if minutes else 14, 5 if minutes else 6, keep=True)
    _office_style(doc, "Heading 2", "黑体", 14, 22, 8 if minutes else 10, 4, keep=True)
    for n in range(3, 6):
        _office_style(doc, f"Heading {n}", "宋体", 12, 22, 8, 4, keep=True, bold=n == 3)
    _office_style(doc, "会议主题", "黑体", 13, 22, after=12, align=Align.CENTER, keep=True)
    _office_style(doc, META, "宋体", 11, 19, after=1)
    _office_style(doc, "议程条目", "宋体", 12, 21, after=1)
    _office_style(doc, "议题内容", "宋体", 12, 22, after=5, align=Align.JUSTIFY)
    _office_style(doc, "下次会议", "宋体", 12, 22, after=3)
    _office_style(doc, "表头", "宋体" if minutes else "黑体", 10.5, 17 if minutes else 16,
                  align=Align.CENTER if minutes else Align.LEFT, bold=minutes)
    _office_style(doc, CELL, "宋体", 10.5, 17 if minutes else 16)
    _office_style(doc, "Caption", "黑体", 11, 18, 8, 5, align=Align.CENTER, keep=True)
    _office_style(doc, "表注", "宋体", 10, 16, 4, color="434E4B")
    _office_style(doc, "Meeting Folio", "宋体", 9.5, 16, color="434E4B")


def _office_footer(doc, topic):
    p = doc.sections[0].footer.paragraphs[0]
    p.style = "Meeting Folio"
    p.paragraph_format.tab_stops.add_tab_stop(Mm(159.5), WD_TAB_ALIGNMENT.RIGHT)
    rule = _element("pBdr")
    rule.append(_element("top", val="single", sz=4, space=7, color="BDCAC6"))
    p._p.get_or_add_pPr().insert_element_before(rule, "w:tabs")
    # 只在页脚缩写长主题，题下信息完整保留。
    clean = re.sub(r"\s+", " ", topic.replace("**", "")).strip()
    if _weight(clean) > 52:
        clean = clean[:next(i for i in range(1, 53) if _weight(clean[:i]) > 50) - 1] + "…"
    p.add_run(clean + "\t第 ")
    for code, suffix in (("PAGE", " 页　共 "), ("NUMPAGES", " 页")):
        r = p.add_run()
        r._r.append(_element("fldChar", fldCharType="begin"))
        instr = _element("instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {code} "
        r._r.extend((instr, _element("fldChar", fldCharType="separate")))
        p.add_run("1")
        p.add_run()._r.append(_element("fldChar", fldCharType="end"))
        p.add_run(suffix)


def _columns(doc, two):
    """在前段末尾分节，七个字段仍可逐段提取，不插入占行的空段。"""
    sec = doc.add_section(WD_SECTION.CONTINUOUS)
    marker = doc.paragraphs[-1]._p
    marker.getprevious().get_or_add_pPr().append(marker.pPr.sectPr)
    marker.getparent().remove(marker)
    cols = sec._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = _element("cols")
        sec._sectPr.insert_element_before(cols, "w:docGrid")
    cols.clear()
    cols.set(qn("w:num"), "2" if two else "1")
    if two:
        cols.set(qn("w:equalWidth"), "0")
        cols.set(qn("w:space"), str(Mm(8).twips))
        cols.extend((_element("col", w=Mm(95).twips, space=Mm(8).twips),
                     _element("col", w=Mm(57).twips, space=0)))


def _numbering(doc, fmt, template, size, hanging=0):
    """每一类编号各建独立序列，移动或增删议题时随文更新。"""
    nums = doc.part.numbering_part.element
    index = max(int(n.get(qn("w:abstractNumId"))) for n in nums.findall(qn("w:abstractNum"))) + 1
    abstract = _element("abstractNum", abstractNumId=index)
    abstract.append(_element("multiLevelType", val="singleLevel"))
    lvl = _element("lvl", ilvl=0)
    lvl.extend([_element("start", val=1), _element("numFmt", val=fmt),
                _element("suff", val="tab" if hanging else "nothing"),
                _element("lvlText", val=template), _element("lvlJc", val="left")])
    pr = _element("pPr")
    if hanging:
        tabs = _element("tabs")
        tabs.append(_element("tab", val="num", pos=hanging))
        pr.append(tabs)
    pr.append(_element("ind", left=hanging, hanging=hanging))
    run = _element("rPr")
    face = "Calibri" if hanging else "黑体"
    run.extend([_element("rFonts", ascii=face, hAnsi=face, eastAsia=face),
                _element("color", val="000000"), _element("sz", val=size*2)])
    lvl.extend((pr, run))
    abstract.append(lvl)
    nums.insert_element_before(abstract, "w:num")
    num = nums.add_num(index)
    num.add_lvlOverride(ilvl=0).add_startOverride(1)
    return num.numId


def _sequence(p, num_id, hanging=0):
    num = p._p.get_or_add_pPr().get_or_add_numPr()
    num.get_or_add_ilvl().val = 0
    num.get_or_add_numId().val = num_id
    if hanging:
        fmt = p.paragraph_format
        fmt.left_indent, fmt.first_line_indent = Pt(hanging), Pt(-hanging)
        fmt.tab_stops.add_tab_stop(Pt(hanging))


def _configure(doc, kind):
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.32)
    section.top_margin, section.bottom_margin = Cm(1.95), Cm(1.9)
    section.footer_distance = Cm(.94)
    doc.core_properties.category = "meeting-notes-expert/" + kind
    if kind in ("minutes", "document"):
        _office_styles(doc, kind == "minutes")
        return
    _style(doc, "Title", 22, 34, after=3, color="090B0E", bold=True)
    for level in range(1, 6):
        _style(doc, f"Heading {level}", 16 if level == 1 else 13, 26 if level == 1 else 22,
               before=14 if level == 1 else 9, after=5 if level == 1 else 4, bold=True, color=INK)
    _style(doc, BODY_STYLE, 11.5, 21.5, after=6)
    _bullet_style(doc)
    _style(doc, META, 10.5, 18, after=3, color=GREY).keep_with_next = True
    _style(doc, CELL, 10.5, 18, after=0)
    lead = _style(doc, LEAD, 11.5, 21.5, before=9, after=12)
    lead.keep_together = True
    lead.left_indent = lead.right_indent = Pt(8)
    _panel(doc.styles[LEAD].element.pPr, "F0F5FF", 7)
    _style(doc, "Meeting Folio", 10.5, 16, after=0, color=BODY)
    foot = section.footer.paragraphs[0]
    foot.style = "Meeting Folio"
    foot.alignment = Align.CENTER
    foot.add_run("-")
    foot._p.append(_element("fldSimple", instr="PAGE"))
    foot.add_run("-")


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


def is_task_header(cells):
    return (len(cells) == 6 and cells[1].strip() == "待办任务内容"
            and cells[3].strip() == "协办人")


def style_office_table(table, task=False):
    """新建和修复共用边线及行高规则，保留行内文字、换行和链接。"""
    pr = table._tbl.tblPr
    for node in pr.xpath("./w:tblBorders|./w:tblCellMar|./w:shd"):
        pr.remove(node)
    borders = _element("tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge in ("top", "bottom"):
            borders.append(_element(edge, val="single", sz=8, color="161D1B"))
        elif task and edge == "insideH":
            borders.append(_element(edge, val="single", sz=3, color="B9C8C3"))
        else:
            borders.append(_element(edge, val="nil"))
    pr.insert_element_before(borders, "w:tblLayout", "w:tblLook", "w:tblCaption")
    margins = _element("tblCellMar")
    for edge in ("top", "left", "bottom", "right"):
        pad = (100 if task else 80) if edge in ("top", "bottom") else 85
        margins.append(_element(edge, w=pad, type="dxa"))
    pr.insert_element_before(margins, "w:tblLook", "w:tblCaption")
    if task and pr.find(qn("w:tblCaption")) is None:
        pr.append(_element("tblCaption", val="待办事项"))
    numeric = set()
    if not task:
        for j, column in enumerate(table.columns):
            cells = [c.text.strip() for c in column.cells[1:] if c.text.strip() not in ("", "—")]
            if cells and all(NUMBER.fullmatch(s) for s in cells) and not re.search(
                    r"编号|货号|色号|花号|代码|电话|邮编", column.cells[0].text):
                numeric.add(j)
    for i, row in enumerate(table.rows):
        tr = row._tr.get_or_add_trPr()
        if tr.find(qn("w:cantSplit")) is None:
            tr.insert_element_before(_element("cantSplit"), "w:trHeight", "w:tblHeader")
        row.height, row.height_rule = Pt(32 if task else 25), WD_ROW_HEIGHT_RULE.AT_LEAST
        if not i and tr.find(qn("w:tblHeader")) is None:
            tr.append(_element("tblHeader"))
        for j, cell in enumerate(row.cells):
            props = cell._tc.get_or_add_tcPr()
            for node in props.xpath("./w:tcBorders|./w:shd"):
                props.remove(node)
            if not i:
                line = _element("tcBorders")
                line.append(_element("bottom", val="single", sz=4, color="1A201F"))
                props.insert_element_before(line, "w:tcMar", "w:vAlign")
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for p in cell.paragraphs:
                fmt = p.paragraph_format
                fmt.keep_with_next = not i
                fmt.first_line_indent = fmt.space_before = fmt.space_after = Pt(0)
                if task:
                    fmt.line_spacing = Pt(17)
                    fmt.alignment = Align.LEFT if i and j == 1 else Align.CENTER
                    for r in p.runs:
                        _office_font(r, "宋体", 10.5, "000000", not i or j == 2 or bool(r.bold))
                else:
                    fmt.alignment = Align.RIGHT if j in numeric else Align.LEFT


def _office_table(doc, rows, minutes):
    count = len(rows[0])
    task = minutes and is_task_header(rows[0])
    sec = doc.sections[0]
    width = sec.page_width - sec.left_margin - sec.right_margin
    weights = (TASK_WIDTHS_MM if task else
               [max(8, min(36, max(map(_weight, col)))) for col in zip(*rows)])
    table = doc.add_table(rows=0, cols=count)
    table.alignment, table.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    tw = table._tbl.tblPr.find(qn("w:tblW"))
    tw.set(qn("w:type"), "dxa")
    tw.set(qn("w:w"), str(round(width / Pt(1) * 20)))
    for column, weight in zip(table.columns, weights):
        column.width = int(width * weight / sum(weights))
    for i, values in enumerate(rows):
        row = table.add_row()
        for cell, value in zip(row.cells, values):
            p = cell.paragraphs[0]
            p.style = CELL if i else "表头"
            _write(p, value)
    style_office_table(table, task)


def _table(doc, rows):
    cols = list(zip(*rows))
    weights = [max(8, min(32, max(map(_weight, col)))) for col in cols]
    numeric = [bool(col[1:]) and all(NUMBER.fullmatch(v.strip("*")) for v in col[1:]) for col in cols]
    tbl = doc.add_table(rows=0, cols=len(cols))
    tbl.alignment, tbl.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    for col, weight in zip(tbl.columns, weights):
        col.width = Cm(16.2 * weight / sum(weights))
    for i, values in enumerate(rows):
        row = tbl.add_row()
        props = row._tr.get_or_add_trPr()
        props.append(_element("cantSplit"))
        if i == 0:
            props.append(_element("tblHeader"))
        for j, (cell, text) in enumerate(zip(row.cells, values)):
            cell_props = cell._tc.get_or_add_tcPr()
            borders = _element("tcBorders")
            borders.append(_element("bottom", val="single", sz=5, color="DFE5EF"))
            cell_props.append(borders)
            cell_props.append(_element("shd", val="clear", fill="EAF1FE" if not i else "FFFFFF"))
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.style = CELL
            fmt = p.paragraph_format
            fmt.space_before = fmt.space_after = Pt(5)
            fmt.keep_with_next = i == 0
            fmt.alignment = Align.CENTER if numeric[j] else Align.LEFT
            _write(p, text, "274F94" if not i else BODY, bold=not i or j == 0)


def _chapter_index(doc, chapters):
    """按时间排序，链接到标题。没有时间标记时不生成索引。"""
    if not chapters:
        return
    target = next(p for p in doc.paragraphs
                  if p.style.name.startswith("Heading") and p.text != "全文概要")
    caption = target.insert_paragraph_before("章节速览", style="Heading 1")
    caption.paragraph_format.tab_stops.add_tab_stop(Cm(16.28), WD_TAB_ALIGNMENT.RIGHT)
    hint = caption.add_run("\t录音时间  ·  点击议题跳至正文")
    hint.font.bold, hint.font.size, hint.font.color.rgb = False, Pt(9.5), RGBColor.from_string(GREY)
    fmt = _style(doc, "Meeting Chapters", 11.5, 26, before=3, after=3)
    fmt.left_indent = fmt.right_indent = Pt(5)
    fmt.keep_together = True
    _panel(doc.styles["Meeting Chapters"].element.pPr, "F2F6FD", 4)
    chapters.sort(key=lambda item: item[0])
    columns = 2 if all(_weight(t + name) <= 32 for _, t, name, _ in chapters) else 1
    for i, (_, time, name, anchor) in enumerate(chapters):
        if i % columns == 0:
            p = target.insert_paragraph_before(style="Meeting Chapters")
            if columns == 2:
                p.paragraph_format.tab_stops.add_tab_stop(Cm(8.22))
        else:
            p.add_run("\t")
        link = _element("hyperlink", anchor=anchor)
        for value, color, bold in [(time + "   ", BLUE, True), (name, BODY, False)]:
            r = p.add_run(value)
            r.bold = bold
            r.font.color.rgb = RGBColor.from_string(color)
            link.append(r._r)
        p._p.append(link)


def _cn(n):
    digits = "零一二三四五六七八九"
    if n < 10:
        return digits[n]
    if n >= 100:
        return str(n)
    return (digits[n // 10] if n >= 20 else "") + "十" + (digits[n % 10] if n % 10 else "")


def _numbered_heading(line, level, counters):
    """重复排版时替换现有编号，保留议题名称中的年份、金额等数字。"""
    counters[level-1] += 1
    counters[level:] = [0] * (5-level)
    i = counters[level-1]
    clean = re.sub(r"^(?:[一二三四五六七八九十百]+、|[（(][一二三四五六七八九十百\d]+[）)]|"
                   r"\d+[.．、](?!\d)|[①-⑳])\s*", "", line)
    if level == 1 and clean in ("待办任务表", "待办任务表（最重要）", "待办任务表(最重要)"):
        clean = "待办事项"
    prefix = (_cn(i) + "、", f"（{_cn(i)}）", f"{i}. ", f"（{i}）",
              chr(0x245f+i) if i <= 20 else f"（{i}）")[level-1]
    return prefix + clean


def _labeled(p, key, body, size):
    _office_font(p.add_run(key + "："), "黑体", size, "354440")
    _write(p, body)


_TOPIC_LABEL = re.compile(r"^(?:####\s+)?(?:\d+[.．、]\s*)?(核心讨论|结论[/／]决议|结论|决议)(?:[：:]\s*|$)(.*)")
_PENDING = re.compile(r"^(?:本次会议)?(?:未形成|未达成|暂未形成|尚未形成|暂无决议|待定|—)")


def _discussion(doc, label, body):
    p = doc.add_paragraph(style="议题内容")
    fmt = p.paragraph_format
    fmt.left_indent, fmt.first_line_indent = Pt(61), Pt(-61)
    fmt.tab_stops.add_tab_stop(Pt(61))
    decision = label != "核心讨论"
    pending = decision and _PENDING.match(body.replace("**", ""))
    if pending or label == "结论":
        label = "结论"
    elif decision:
        label = "决议"
    _office_font(p.add_run(label + "："), "黑体", 11.5, "11544A" if decision else "434E4B")
    p.add_run("\t")
    if pending:
        # 约 33 字宽的正文刚好溢出一行时，给末行多留几个字。
        if 66 <= _weight(body) <= 76:
            fmt.right_indent = Pt(76)
        key = re.match(r"^(?:\*\*)?(?:本次会议)?(?:(?:暂未|尚未|未)(?:形成|达成)(?:决议|结论|一致意见|共识)?|暂无决议|待定|—)[。；，]?(?:\*\*)?", body)
        if key:
            _write(p, key[0].replace("**", ""), "663900", bold=True)
            body = body[key.end():]
    elif decision and "**" not in body:
        # 只突出带币种的一笔金额，文字和单位保持不变。
        body = re.sub(r"(?<![\d.,])(\d[\d,]*(?:\.\d+)?[ \u00a0]*(?:万元|元))", r"**\1**", body, count=1)
    _write(p, body)
    fmt.keep_together = _weight(body) <= 440
    fmt.keep_with_next = not decision and fmt.keep_together
    return p


def _short_fields(blocks):
    # 连续分栏依赖四个独立单行，任一字段过长或缺失就保留通栏。
    expected = ("会议时间", "会议地点", "主持人", "记录人")
    return len(blocks) == 4 and all(
        isinstance(s, str) and re.match(key + "[：:]", s) and _weight(s) <= limit
        for s, key, limit in zip(blocks, expected, (48, 46, 26, 26))
    )


def _office_document(doc, text, minutes):
    blocks = list(_blocks(text.splitlines()))
    title = topic = section = ""
    columns_end = -1
    page = False
    counters = [0] * 5
    agenda = minutes and bool(re.search(r"^##\s+(?:[一二三四五六]、\s*)?会议内容摘要\s*$", text, re.M))
    if agenda:
        main_num = _numbering(doc, "chineseCounting", "%1、", 16)
        topic_num = _numbering(doc, "chineseCounting", "（%1）", 14)
        list_num = _numbering(doc, "decimal", "%1.", 12, 480)
    i = 0
    while i < len(blocks):
        line = blocks[i]
        i += 1
        if isinstance(line, list):
            if page:
                raise ValueError("分页标记后请先写标题或说明，避免表格失去上下文")
            _office_table(doc, line, minutes)
            continue
        if line == BREAK:
            page = bool(doc.paragraphs or doc.tables)
            continue
        heading = re.match(r"^(#{1,6})\s+(.+)$", line)
        field = re.match(r"^([^：:]+)[：:]\s*(.*)$", re.sub(r"^[-*>]\s+", "", line))
        discussion = section == "会议内容摘要" and _TOPIC_LABEL.match(line.replace("**", "") if line.startswith("**") else line)
        if discussion:
            label, value = discussion.groups()
            if not value and i < len(blocks) and isinstance(blocks[i], str):
                nxt = blocks[i]
                if nxt != BREAK and not nxt.startswith("#") and not _TOPIC_LABEL.match(nxt):
                    value = re.sub(r"^[-*>]\s+", "", nxt)
                    i += 1
            p = _discussion(doc, label, value)
        elif heading:
            level, value = len(heading[1]) - 1, heading[2]
            p = doc.add_heading(level=level)
            if level == 0:
                title = value.replace("**", "")
            elif minutes:
                value = _numbered_heading(value, level, counters)
                if level == 1:
                    section = value.split("、", 1)[-1]
                    if section == "待办事项":
                        p.paragraph_format.space_after = Pt(9)
                    if agenda:
                        value = section
                        _sequence(p, main_num)
                elif agenda and level == 2 and section == "会议内容摘要":
                    value = value.split("）", 1)[-1]
                    _sequence(p, topic_num)
            _write(p, value)
            if minutes and level == 0 and p.runs:
                p.runs[0]._r.get_or_add_rPr().insert_element_before(_element("spacing", val=80), "w:sz")
        elif minutes and not section and field:
            key, value = field.groups()
            if key == "会议主题":
                topic = value
                p = doc.add_paragraph(style="会议主题")
                _write(p, key + "：" + value)
                if _short_fields(blocks[i:i+4]):
                    _columns(doc, True)
                    columns_end = i + 4
            else:
                p = doc.add_paragraph(style=META)
                _labeled(p, key, value, 10.5)
                if i == columns_end:
                    _columns(doc, False)
        elif agenda and section == "会议议程" and re.match(r"^(?:\d+[.．、](?!\d)|[-*]\s)", line):
            p = doc.add_paragraph(style="议程条目")
            _sequence(p, list_num, 24)
            _write(p, re.sub(r"^(?:\d+[.．、]|[-*])\s*", "", line))
        elif minutes and section == "下次会议计划" and field:
            p = doc.add_paragraph(style="下次会议")
            _labeled(p, field[1], field[2], 11)
        elif not minutes and line.startswith(("- ", "* ")):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.first_line_indent = Pt(-14)
            p.paragraph_format.left_indent = Pt(14)
            _write(p, line[2:])
        else:
            style = BODY_STYLE
            if not minutes and re.match(r"^[表图]\s*\d+[\s　]", line):
                style = "Caption"
            elif not minutes and line.startswith(("注：", "说明：", "资料来源：")):
                style = "表注"
            p = doc.add_paragraph(style=style)
            _write(p, re.sub(r"^[-*>]\s+", "", line) if minutes else line)
        if page:
            p.paragraph_format.page_break_before = True
            p.paragraph_format.space_before = Pt(0)
            page = False
    if not doc.paragraphs and not doc.tables:
        raise ValueError("没有可输出的正文")
    doc.core_properties.title = title
    _office_footer(doc, topic if topic and topic != "—" else title)
    return doc


def make_document(text, kind):
    doc = Document()
    _configure(doc, kind)
    if kind in ("minutes", "document"):
        return _office_document(doc, text, kind == "minutes")
    title, section = "", ""
    page = False
    chapters = []
    for block in _blocks(text.splitlines()):
        if isinstance(block, list):
            if page:
                raise ValueError("分页标记后请先写标题或说明，避免表格失去上下文")
            _table(doc, block)
            continue
        if block == BREAK:
            page = bool(doc.paragraphs or doc.tables)
            continue
        line = block
        bookmark_id = None
        if m := re.match(r"^(#{1,6})\s+(.+)$", line):
            level, line = len(m[1]) - 1, m[2]
            p = doc.add_heading(level=level)
            stamp = re.match(r"^\[((?:\d+:)?\d+:\d{2})\]\s+(.+)$", line)
            if kind == "summary" and level and stamp:
                time, line = stamp.groups()
                parts = [int(n) for n in time.split(":")]
                if parts[-1] >= 60 or (len(parts) == 3 and parts[1] >= 60):
                    raise ValueError(f"章节时间无效 {time}")
                seconds = sum(n * 60**i for i, n in enumerate(reversed(parts)))
                name = line.replace("**", "")
                if name == "全文概要":
                    raise ValueError("请把时间戳放在议题标题前")
                index = len(chapters) + 1
                anchor = f"Chapter{index}"
                chapters.append((seconds, time, name, anchor))
                p._p.append(_element("bookmarkStart", id=index, name=anchor))
                bookmark_id = index
            if level == 0:
                title = line.replace("**", "")
            elif level == 1:
                section = line
        elif line.startswith("> "):
            if kind == "summary" and title and not section:
                section = "全文概要"
                doc.add_heading(section, level=1)
            p = doc.add_paragraph(style=LEAD)
            line = line[2:]
        elif not section and re.match(r"^(会议日期|会议时间|会议地点|会议性质|参会人员|主持人|记录人|日期|录音时长)[：:]", line):
            p = doc.add_paragraph(style=META)
        elif line.startswith(("- ", "* ")):
            p = doc.add_paragraph(style="List Bullet")
            line = re.sub(r"^[-*] ", "", line)
        else:
            p = doc.add_paragraph(style=BODY_STYLE)
        if page:
            p.paragraph_format.page_break_before = True
            p.paragraph_format.space_before = Pt(0)
            page = False
        _write(p, line)
        if bookmark_id:
            p._p.append(_element("bookmarkEnd", id=bookmark_id))
    if not doc.paragraphs and not doc.tables:
        raise ValueError("没有可输出的正文")
    doc.core_properties.title = title
    _chapter_index(doc, chapters)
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
        if (style == LEAD and n > 85) or (style in (BODY_STYLE, "List Bullet", "议题内容") and n > 100):
            warnings.append(f"段落 {i} 有 {n} 字，请检查能否按事项拆分")
        if style.startswith("Heading"):
            nxt = p._p.getnext()
            if nxt is None or nxt.tag == qn("w:sectPr") or (
                    nxt.tag == qn("w:p") and nxt.xpath("./w:pPr/w:pageBreakBefore[not(@w:val='0')]")):
                warnings.append(f"段落 {i} 的标题后缺少同页内容")
    sec = doc.sections[0]
    footer = sec.footer.paragraphs
    if doc.core_properties.category in ("meeting-notes-expert/minutes", "meeting-notes-expert/document"):
        fields = [v.strip() for p in footer for v in p._p.xpath(".//w:instrText/text()")]
        if (len(footer) != 1 or fields != ["PAGE", "NUMPAGES"] or not footer[0].text.endswith(" 页")
                or not footer[0]._p.xpath("./w:pPr/w:tabs/w:tab[@w:val='right']")):
            warnings.append("检查页脚主题、动态页码和总页数")
    elif (len(footer) != 1 or footer[0].alignment != Align.CENTER or
            footer[0]._p.xpath("./w:r/w:t/text()") != ["-", "-"] or
            footer[0]._p.xpath("./w:fldSimple/@w:instr") != ["PAGE"]):
        warnings.append("页面底部应仅保留居中的动态页码 -n-")
    width = sec.page_width - sec.left_margin - sec.right_margin
    for i, table in enumerate(doc.tables, 1):
        if sum(c.width or 0 for c in table.columns) > width + Pt(1):
            warnings.append(f"表格 {i} 超出版心")
        if not table.rows or not table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"):
            warnings.append(f"表格 {i} 缺少重复表头")
    return warnings
