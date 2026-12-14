"""统一 Word 入口。基础出稿与读回在本地完成，修订、批注和渲染使用已安装的文档工具。"""
import argparse
from collections import Counter
from copy import deepcopy
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from validate_minutes import parse_docx, parse_md


def documents_root():
    override = os.environ.get("DOCUMENTS_SKILL_DIR")
    if override:
        candidates = [Path(override).expanduser()]
    else:
        home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
        cache = home / "plugins/cache/openai-primary-runtime/documents"
        versions = sorted((p for p in cache.glob("*") if re.fullmatch(r"\d+(?:\.\d+)*", p.name)),
                          key=lambda p: tuple(map(int, p.name.split("."))), reverse=True)
        candidates = [v / "skills/documents" for v in versions]
    return next((p for p in candidates if (p / "SKILL.md").is_file()
                 and (p / "render_docx.py").is_file()), None)


def tool(relative):
    root = documents_root()
    if root is None or not (root / relative).is_file():
        raise FileNotFoundError(f"找不到文档工具 {relative}，请检查 DOCUMENTS_SKILL_DIR")
    return root / relative


def inspect_doc(path):
    with ZipFile(path) as package:
        if package.testzip():
            raise ValueError("DOCX 包损坏")
        xml = ET.fromstring(package.read("word/document.xml"))
        tags = Counter(elem.tag.split("}")[-1] for elem in xml.iter())
        comments = (len(ET.fromstring(package.read("word/comments.xml")))
                    if "word/comments.xml" in package.namelist() else 0)
    blocks = parse_docx(path)
    return {"paragraphs": tags["p"], "tables": tags["tbl"], "comments": comments,
            "insertions": tags["ins"], "deletions": tags["del"]}, blocks


def create(source, output, kind="auto"):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    from fix_minutes_docx import fix_table, _available_width_cm, _proportional_widths

    text = source.read_text(encoding="utf-8-sig")
    if not text.strip():
        raise ValueError("底稿为空")
    import meeting_layout
    kind = meeting_layout.select_kind(source, text, kind)
    if kind != "document":
        meeting_layout.make_document(text, kind).save(output)
        return
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.3)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    fmt = doc.styles["Normal"].paragraph_format
    fmt.space_after, fmt.line_spacing, fmt.widow_control = Pt(6), 1.4, True

    def write(p, value, size=11.5, bold=False, color="20344A"):
        for i, chunk in enumerate(re.split(r"\*\*([^*]+)\*\*", value)):
            if not chunk:
                continue
            r = p.add_run(chunk)
            r.font.name = "Calibri"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
            r.bold = bold or bool(i % 2)
            r.font.color.rgb = RGBColor.from_string(color)
            r.font.size = Pt(size)

    for kind, block in parse_md(text):
        if kind == "t":
            count = len(block[0])
            if not count or any(len(row) != count for row in block):
                raise ValueError("表格列数不一致，请先核对底稿")
            table = doc.add_table(rows=0, cols=count)
            for i, row in enumerate(block):
                for cell, value in zip(table.add_row().cells, row):
                    write(cell.paragraphs[0], value, 10, not i)
            fix_table(table, _proportional_widths(table, _available_width_cm(doc)))
        elif line := block.strip():
            if match := re.match(r"^(#{1,6})\s+(.+)$", line):
                level = len(match[1]) - 1
                p = doc.add_heading(level=level)
                p.paragraph_format.keep_with_next = True
                write(p, match[2], (21, 15, 13, 12, 12, 12)[level], True,
                      "00675E" if level else "182F47")
            elif line.startswith(("- ", "* ")):
                write(doc.add_paragraph(style="List Bullet"), line[2:])
            else:
                write(doc.add_paragraph(), line)
    if not doc.paragraphs and not doc.tables:
        raise ValueError("没有可输出的正文")
    doc.save(output)


def order_revision_setting(path, source=None, anchor=None):
    """Word 的修订开关应位于视图选项之后、格式跟踪与制表设置之前。"""
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(path)
    changed = False
    if source is not None:
        # 只给新增修订补上原文字样式，不重设文档中已有的修订。
        old = Document(source)
        targets = [run for p in old.paragraphs for run in p.runs if anchor in run.text]
        if len(targets) != 1:
            raise ValueError("修订文字跨越多个格式片段，需单独处理")
        style = targets[0]._r.rPr
        if style is not None:
            for tag in ("del", "ins"):
                old_ids = {e.get(qn("w:id")) for e in old.element.body.iter(qn("w:" + tag))}
                for edit in doc.element.body.iter(qn("w:" + tag)):
                    if edit.get(qn("w:id")) in old_ids:
                        continue
                    for run in edit.iter(qn("w:r")):
                        if run.rPr is None:
                            run.insert(0, deepcopy(style))
                            changed = True
    settings = doc.settings.element
    switch = settings.find(qn("w:trackRevisions"))
    if switch is None:
        if changed:
            doc.save(path)
        return
    earlier = set("""writeProtection view zoom removePersonalInformation removeDateAndTime
        doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText
        printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts
        saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader
        bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors
        activeWritingStyle proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter
        stylePaneSortMethod documentType mailMerge revisionView""".split())
    index = settings.index(switch)
    settings.remove(switch)
    before = next((i for i, e in enumerate(settings) if e.tag.split("}")[-1] not in earlier),
                  len(settings))
    settings.insert(before, switch)
    if changed or index != before:
        doc.save(path)


def order_comment_properties(path):
    """部分批注工具把范围起点插在段落属性之前，Word 要求 pPr 始终在最前。"""
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(path)
    changed = False
    for p in doc.element.body.iter(qn("w:p")):
        if len(p) and p[0].tag == qn("w:commentRangeStart"):
            props = p.find(qn("w:pPr"))
            if props is not None:
                p.insert(0, props)
                changed = True
    if changed:
        doc.save(path)


def publish(draft, target):
    """同卷发布，目标重名时拒绝覆盖，包括并发创建。"""
    if os.name == "nt":
        draft.rename(target)
    else:
        os.link(draft, target)


def build(args):
    target = args.output
    if target.suffix.lower() != ".docx" or target.exists():
        raise ValueError("请指定尚不存在的 .docx 输出文件")
    if args.command == "create" and args.source.suffix.lower() != ".md":
        raise ValueError("新建文档需要 UTF-8 Markdown 底稿")
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as tmp:
        draft = Path(tmp) / "draft.docx"
        if args.command == "create":
            create(args.source, draft, getattr(args, "kind", "auto"))
        else:
            stats, blocks = inspect_doc(args.source)
            if not args.anchor.strip() or "=" in args.anchor or not args.text.strip():
                raise ValueError("请提供有效的定位文字和内容，定位文字不能包含等号")
            if sum(s.count(args.anchor) for kind, s in blocks if kind == "p") != 1:
                raise ValueError("定位文字须在正文段落中唯一出现，请扩大选取范围")
            if args.command == "comment":
                script, flags, key = "comments_add", ["--require_all", "--add"], "comments"
            else:
                script, flags, key = "add_tracked_replacements", ["--replace"], "insertions"
            cmd = [sys.executable, str(tool(f"scripts/{script}.py")), str(args.source),
                   "--out", str(draft), "--author", args.author, *flags, args.anchor + "=" + args.text]
            subprocess.run(cmd, check=True, timeout=120)
            if args.command == "redline":
                order_revision_setting(draft, args.source, args.anchor)
            else:
                order_comment_properties(draft)
        after, result = inspect_doc(draft)
        if args.command == "comment" and result != blocks:
            raise ValueError("批注改变了原稿正文，未发布文件")
        if args.command == "redline":
            expected = [(k, s.replace(args.anchor, args.text, 1) if k == "p" else s)
                        for k, s in blocks]
            if result != expected or after["deletions"] <= stats["deletions"]:
                raise ValueError("修订后正文与预期不同，未发布文件")
        if args.command != "create" and after[key] <= stats[key]:
            raise ValueError("复核未发现新增批注或修订，未发布文件")
        publish(draft, target)
        print(target)


def render(path, folder):
    if folder.exists():
        raise ValueError("请使用新的临时预览目录")
    env = os.environ.copy()
    if os.name == "nt" and not shutil.which("soffice.exe"):
        office = Path(env.get("ProgramFiles", "C:/Program Files")) / "LibreOffice/program"
        if (office / "soffice.exe").is_file():
            env["PATH"] = str(office) + os.pathsep + env.get("PATH", "")
    subprocess.run([sys.executable, str(tool("render_docx.py")), str(path),
                    "--output_dir", str(folder), "--emit_pdf"], env=env, check=True, timeout=600)
    if not any(folder.glob("page-*.png")):
        raise ValueError("未生成预览页")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    subs = parser.add_subparsers(dest="command", required=True)
    subs.add_parser("tools", help="显示当前文档工具目录")
    for name in ("create", "read", "check", "redline", "comment", "render"):
        sub = subs.add_parser(name)
        sub.add_argument("source", type=Path)
        if name == "create":
            sub.add_argument("--kind", choices=("auto", "summary", "minutes", "document"),
                             default="auto", help="按文件名或内容识别，可显式指定总结、纪要或通用文档")
        if name not in ("read", "check"):
            sub.add_argument("-o", "--output", type=Path, required=True)
        if name in ("redline", "comment"):
            sub.add_argument("anchor")
            sub.add_argument("text")
            sub.add_argument("--author", default="审阅人")
    args = parser.parse_args()
    if args.command == "tools":
        print(tool("SKILL.md").parent)
    elif args.command in ("read", "check"):
        stats, blocks = inspect_doc(args.source)
        if args.command == "check":
            with ZipFile(args.source) as package:
                if "docProps/core.xml" in package.namelist():
                    core = ET.fromstring(package.read("docProps/core.xml"))
                    category = core.findtext("{*}category", "")
                    if category in ("meeting-notes-expert/summary", "meeting-notes-expert/minutes"):
                        from docx import Document
                        from meeting_layout import layout_warnings
                        stats["layout"] = category.split("/")[-1]
                        stats["layout_warnings"] = layout_warnings(Document(args.source))
        print(json.dumps(stats if args.command == "check" else blocks, ensure_ascii=False))
    elif args.command == "render":
        render(args.source, args.output)
    else:
        build(args)


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, BadZipFile, subprocess.SubprocessError) as exc:
        sys.exit(str(exc))
