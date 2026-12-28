# -*- coding: utf-8 -*-
"""把多份 docx 合并成带封面、真实页码目录的合集。

    python merge_docs.py a.docx b.docx -o 合集.docx --title "标题" [--org ..] [--subtitle ..] [--names 甲 乙]

依赖：python-docx、pypdf、LibreOffice（soffice）。
"""
import argparse, copy, io, subprocess, sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Pt
from docx.text.paragraph import Paragraph
from pypdf import PdfReader
from build_chronicle import BODYC, TEXT_W, TITLE, ChronicleBuilder

UNSUPPORTED = {"footnoteReference": "脚注", "commentReference": "批注", "ins": "修订", "del": "修订", "numPr": "自动编号"}


def level_of(p):
    """返回 0（一级）、1（二级）或 None。先看大纲级别，再按字号识别。"""
    if not p.text.strip(): return None
    o = p._p.find(".//" + qn("w:outlineLvl"))
    if o is not None: return int(o.get(qn("w:val"))) if int(o.get(qn("w:val"))) < 2 else None
    name = p.style.name if p.style is not None else ""
    if name in ("Heading 1", "Heading 2"): return int(name[-1]) - 1
    run = next((r for r in p.runs if r.text.strip()), None)
    if run is None or not run.font.bold or run.font.size is None: return None
    return {15.0: 0, 12.5: 1}.get(run.font.size.pt)


def set_level(p, level):
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:outlineLvl")): pPr.remove(old)
    o = OxmlElement("w:outlineLvl"); o.set(qn("w:val"), str(level)); pPr.append(o)


def bookmark(p, idx):
    for tag, pos in (("bookmarkStart", 0), ("bookmarkEnd", None)):
        e = OxmlElement("w:" + tag); e.set(qn("w:id"), str(idx))
        if pos == 0:
            e.set(qn("w:name"), f"toc_{idx}")
            pPr = p._p.pPr
            (pPr.addnext(e) if pPr is not None else p._p.insert(0, e))
        else: p._p.append(e)


def build(files, names, args, pages):
    c = ChronicleBuilder(); doc = c.doc
    c.cover(args.org, args.title, args.subtitle)
    c.footer(args.title)
    c.heading("目录"); set_level(doc.paragraphs[-1], 9)
    anchor = doc.paragraphs[-1]._p
    entries, warns = [], set()

    for path, name in zip(files, names):
        c.heading(name); head = doc.paragraphs[-1]; head.paragraph_format.page_break_before = True
        entries.append((name, 0)); bookmark(head, len(entries))
        src = Document(path); sect = doc.element.body.sectPr
        for el in src.element.body:
            if el.tag == qn("w:sectPr"): continue
            for k, label in UNSUPPORTED.items():
                if next(el.iter(qn("w:" + k)), None) is not None: warns.add(f"{Path(path).name}：含{label}，合并后可能丢失或错乱")
            new = copy.deepcopy(el)
            for tag in ("bookmarkStart", "bookmarkEnd"):
                for b in list(new.iter(qn("w:" + tag))): b.getparent().remove(b)
            # 图片与超链接的关系编号只在原文件里有效，需重新登记
            for node in new.iter():
                for attr in (qn("r:embed"), qn("r:link"), qn("r:id")):
                    rid = node.get(attr)
                    if not rid or rid not in src.part.rels: continue
                    rel = src.part.rels[rid]
                    if rel.reltype == RT.IMAGE and not rel.is_external:
                        node.set(attr, doc.part.get_or_add_image(io.BytesIO(rel.target_part.blob))[0])
                    elif rel.is_external:
                        node.set(attr, doc.part.relate_to(rel.target_ref, rel.reltype, is_external=True))
                    else: warns.add(f"{Path(path).name}：含无法迁移的嵌入对象")
            sect.addprevious(new)
            if el.tag == qn("w:p"):
                lv = level_of(Paragraph(el, src._body))
                if lv is not None:
                    p = Paragraph(new, doc._body); set_level(p, lv + 1)
                    entries.append((p.text.strip(), lv + 1)); bookmark(p, len(entries))

    for i, e in enumerate(doc.element.body.iter(qn("wp:docPr")), 1): e.set("id", str(i))

    shown = [(i, t, lv) for i, (t, lv) in enumerate(entries, 1) if lv <= args.depth]
    for i, text, lv in shown:
        p = doc.add_paragraph(); pf = p.paragraph_format
        pf.left_indent = Emu(200000 * lv); pf.right_indent = Emu(450000)
        pf.space_after = Pt(2); pf.space_before = Pt(6 if lv == 0 else 0); pf.line_spacing = 1.2
        pf.tab_stops.add_tab_stop(Emu(TEXT_W), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        size, color = (11, TITLE) if lv == 0 else (10, BODYC)
        c._font(p.add_run(text + "\t"), size, color, lv == 0)
        c._field(p, f"PAGEREF toc_{i} \\h", str(pages[i - 1]) if pages else "000", size, color)
        anchor.addnext(p._p); anchor = p._p
    return c, entries, warns


def read_pages(docx, tmp):
    """从 PDF 书签按顺序读取每个标题的页码。"""
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp}/lo", "--headless", "--convert-to", "pdf",
                    "--outdir", str(tmp), str(docx)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    pdf = PdfReader(str(Path(tmp) / (Path(docx).stem + ".pdf"))); out = []
    def walk(items):
        for it in items:
            if isinstance(it, list): walk(it)
            else: out.append(("".join(it.title.split()), pdf.get_destination_page_number(it) + 1))
    walk(pdf.outline); return out


def main():
    ap = argparse.ArgumentParser(description="合并多份 docx，生成带真实页码目录的合集")
    ap.add_argument("files", nargs="+"); ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--title", required=True); ap.add_argument("--org", default=""); ap.add_argument("--subtitle", default="")
    ap.add_argument("--names", nargs="+"); ap.add_argument("--depth", type=int, default=2, choices=(0, 1, 2), help="目录层级")
    a = ap.parse_args(); names = a.names or [Path(f).stem for f in a.files]
    if len(names) != len(a.files): ap.error("--names 的数量要与文件一致")
    if Path(a.output).resolve() in [Path(f).resolve() for f in a.files]: ap.error("输出文件不能与输入相同")
    pages = None
    with tempfile.TemporaryDirectory() as tmp:
        for _ in range(4):
            c, entries, warns = build(a.files, names, a, pages)
            draft = Path(tmp) / "draft.docx"; c.save(str(draft))
            marks = read_pages(draft, tmp)
            if [m[0] for m in marks] != ["".join(t.split()) for t, _ in entries]:
                sys.exit("PDF 书签与标题对不上，无法确定页码，未生成合集。请检查原文标题。")
            found = [m[1] for m in marks]
            if found == pages: break
            pages = found
        else: sys.exit("页码未能稳定，未生成合集。")
    c.save(a.output)
    for w in sorted(warns): print("注意：" + w)
    print(f"已生成 {a.output}：{len(names)} 篇，{len(entries)} 个标题")


if __name__ == "__main__":
    main()
