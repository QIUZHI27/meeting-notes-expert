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


INK, BODY, GREY, BLUE = "16191F", "303640", "657185", "2368D8"
BODY_STYLE, LEAD, META, CELL = "Meeting Text", "Meeting Lead", "Meeting Details", "Meeting Table"
BREAK = "<!-- page -->"
NUMBER = re.compile(r"^[+−-]?[\d,.]+(?:[%％]|元|万元|米|万米|天|人|次|分)?$")
MINUTES_RED, TABLE_RED = "E32019", "C00000"
TASK_WIDTHS_MM = (17, 49, 22, 22, 34, 30)


def _fangsong():
    """优先用指定字库。Windows 缺旧版字库时显式用仿宋，避免渲染器误选粗黑体。"""
    try:
        import winreg
    except ImportError:
        return "仿宋_GB2312"
    installed = []
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                for i in range(winreg.QueryInfoKey(key)[1]):
                    installed.append(winreg.EnumValue(key, i)[0].casefold())
        except OSError:
            continue
    if any("仿宋_gb2312" in f or "fangsong_gb2312" in f for f in installed):
        return "仿宋_GB2312"
    return "仿宋" if any(f.startswith(("仿宋 ", "fangsong ")) for f in installed) else "仿宋_GB2312"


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


def _minutes_styles(doc):
    """格式 2，标题层级由原生 Word 样式表达，编号在纯文本中也可见。"""
    sec = doc.sections[0]
    face = _fangsong()
    sec.left_margin = sec.right_margin = Cm(1.8)
    title = _style(doc, "Title", 22, 34, after=10, bold=True, face="宋体", color="000000")
    title.alignment = Align.CENTER
    for level in range(1, 6):
        major = level == 1
        _style(doc, f"Heading {level}", 22 if major else 16, 33 if major else 25,
               before=10 if major else 5, after=3 if major else 1,
               bold=level <= 3, face="宋体" if major else ("仿宋" if level <= 3 else face),
               color=MINUTES_RED if major else "000000")
    _style(doc, BODY_STYLE, 16, 25, after=3, face=face, color="000000")
    _style(doc, META, 16, 25, after=2, face=face, color="000000")
    _style(doc, CELL, 16, 22, after=0, face=face, color="000000")
    for name in ("Title", BODY_STYLE, META, CELL, *(f"Heading {i}" for i in range(1, 6))):
        style = doc.styles[name]
        style.font.name = "宋体" if name in ("Title", "Heading 1") else "仿宋"
        # Word 默认标题主题含字符间距、字体和字色，不能覆盖指定的中文字号和颜色。
        for elem in style.element.rPr.xpath("./w:spacing | ./w:kern"):
            elem.getparent().remove(elem)


def _configure(doc, kind):
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.32)
    section.top_margin, section.bottom_margin = Cm(1.95), Cm(1.9)
    section.footer_distance = Cm(.94)
    doc.core_properties.category = "meeting-notes-expert/" + kind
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
    if kind == "minutes":
        _minutes_styles(doc)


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


def _minutes_table(doc, rows):
    count = len(rows[0])
    task_table = is_task_header(rows[0])
    sec = doc.sections[0]
    width = sec.page_width - sec.left_margin - sec.right_margin
    weights = (TASK_WIDTHS_MM if count == 6 else
               [max(8, min(36, max(map(_weight, col)))) for col in zip(*rows)])
    table = doc.add_table(rows=0, cols=count)
    table.alignment, table.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    borders = _element("tblBorders")
    for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
        borders.append(_element(edge, val="single", sz=5, color="505050"))
    table._tbl.tblPr.append(borders)
    for column, weight in zip(table.columns, weights):
        column.width = int(width * weight / sum(weights))
    for i, values in enumerate(rows):
        row = table.add_row()
        props = row._tr.get_or_add_trPr()
        props.append(_element("cantSplit"))
        if i == 0:
            props.append(_element("tblHeader"))
        for j, (cell, value) in enumerate(zip(row.cells, values)):
            if not task_table:
                cell._tc.get_or_add_tcPr().append(_element("shd", val="clear", fill=TABLE_RED if not i else "FFFFFF"))
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.style = CELL
            fmt = p.paragraph_format
            fmt.keep_with_next = i == 0
            fmt.space_before = fmt.space_after = Pt(4)
            fmt.alignment = Align.LEFT if i and j in (1, count-1) else Align.CENTER
            _write(p, value, "000000" if task_table or i else "FFFFFF", bold=not i)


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


def make_document(text, kind):
    doc = Document()
    _configure(doc, kind)
    title, section = "", ""
    page = False
    chapters = []
    counters = [0] * 5
    for block in _blocks(text.splitlines()):
        if isinstance(block, list):
            if page:
                raise ValueError("分页标记后请先写标题或说明，避免表格失去上下文")
            if kind == "minutes":
                _minutes_table(doc, block)
            else:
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
            if kind == "minutes" and level:
                line = _numbered_heading(line, level, counters)
        elif kind == "minutes":
            p = doc.add_paragraph(style=BODY_STYLE if section else META)
            line = re.sub(r"^[-*>]\s+", "", line)
            if not section:
                p.paragraph_format.keep_with_next = True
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
        if (style == LEAD and n > 85) or (style in (BODY_STYLE, "List Bullet") and n > 100):
            warnings.append(f"段落 {i} 有 {n} 字，请检查能否按事项拆分")
        if style.startswith("Heading"):
            nxt = p._p.getnext()
            if nxt is None or nxt.tag == qn("w:sectPr") or (
                    nxt.tag == qn("w:p") and nxt.xpath("./w:pPr/w:pageBreakBefore[not(@w:val='0')]")):
                warnings.append(f"段落 {i} 的标题后缺少同页内容")
    sec = doc.sections[0]
    footer = sec.footer.paragraphs
    if (len(footer) != 1 or footer[0].alignment != Align.CENTER or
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
