# -*- coding: utf-8 -*-
"""会议纪要与全天纪实 Word 排版库。只需填内容，字体、配色、间距和表格样式已内置。

    from build_chronicle import ChronicleBuilder
    c = ChronicleBuilder()
    c.cover("主办单位", "标题", "关键词一 · 关键词二 · 关键词三")
    c.heading("第一部分　…"); c.body("…"); c.save("out.docx")

完整示例见 examples/demo.py，视觉规范见 reference/style_spec.md。
依赖：python-docx；使用 picture() 时由 python-docx 读取图片尺寸。
"""
from docx import Document
from docx.shared import Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ===== 设计令牌 =====
FONT   = "Microsoft YaHei"
TITLE  = RGBColor(0x1F, 0x4D, 0x78)   # 藏青：标题/小标题/表头底/元信息标签
SUBT   = RGBColor(0x2E, 0x74, 0xB5)   # 强调蓝：副标题/引用左边框
BODYC  = RGBColor(0x22, 0x22, 0x22)   # 正文近黑
GRAY   = RGBColor(0x59, 0x59, 0x59)   # 灰：元信息值/存疑小字
BIZ    = RGBColor(0x1F, 0x3B, 0x57)   # 深藏蓝：▍业务线小标题/引用金句文字
GOLD   = RGBColor(0xC6, 0x9A, 0x3A)   # 金：※ 存疑符号
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
HDRFILL = "1F4D78"   # 表头填充
ZEBRA   = "F5F8FC"   # 表格斑马/引用底
QUOTEBG = "F5F8FC"   # 引用底
NOTEBG  = "FBF7EE"   # ※ 存疑底（浅米）
TBL_BORDER = "D0DCEC"

# ===== 页面尺寸（A4，单位 EMU）=====
PAGE_W, PAGE_H = 7560310, 10692130
MARGIN = dict(left=762000, right=762000, top=914400, bottom=812800)
TEXT_W = PAGE_W - MARGIN["left"] - MARGIN["right"]
TEXT_H = PAGE_H - MARGIN["top"] - MARGIN["bottom"]

# OOXML 规定了子元素顺序，保存前统一整理，避免严格校验时报错
_ORDER = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "numPr",
            "pBdr", "shd", "tabs", "spacing", "ind", "jc", "outlineLvl", "rPr", "sectPr"],
    "tcPr": ["tcW", "gridSpan", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "vAlign"],
    "tblPr": ["tblStyle", "tblW", "jc", "tblInd", "tblBorders", "tblLayout", "tblCellMar", "tblLook"],
}


class ChronicleBuilder:
    def __init__(self):
        self.doc = Document()
        s = self.doc.sections[0]
        s.page_width, s.page_height = Emu(PAGE_W), Emu(PAGE_H)
        s.left_margin, s.right_margin = Emu(MARGIN["left"]), Emu(MARGIN["right"])
        s.top_margin, s.bottom_margin = Emu(MARGIN["top"]), Emu(MARGIN["bottom"])
        ns = self.doc.styles["Normal"]
        ns.font.name = FONT; ns.font.size = Pt(11)
        ns.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    # ---- 低层工具 ----
    def _font(self, run, size, color, bold=False, italic=False):
        run.font.name = FONT; run.font.size = Pt(size); run.font.color.rgb = color
        run.font.bold = bold; run.font.italic = italic
        rf = run._element.get_or_add_rPr().get_or_add_rFonts()
        rf.set(qn("w:eastAsia"), FONT); rf.set(qn("w:ascii"), FONT); rf.set(qn("w:hAnsi"), FONT)

    def _sp(self, p, line=1.4, before=0.0, after=7.0):
        pf = p.paragraph_format; pf.line_spacing = line
        pf.space_before = Pt(before); pf.space_after = Pt(after)

    def _shade(self, p, fill):
        pPr = p._p.get_or_add_pPr(); shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
        pPr.append(shd)

    def _border(self, p, edge, sz, color, space="6"):
        pPr = p._p.get_or_add_pPr(); pbdr = pPr.find(qn("w:pBdr"))
        if pbdr is None:
            pbdr = OxmlElement("w:pBdr"); pPr.append(pbdr)
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), space); e.set(qn("w:color"), color)
        pbdr.append(e)

    def _indent(self, p, left=None, hanging=None):
        pPr = p._p.get_or_add_pPr(); ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind"); pPr.append(ind)
        if left is not None: ind.set(qn("w:left"), str(left))
        if hanging is not None: ind.set(qn("w:hanging"), str(hanging))

    def _outline(self, p, level):
        """设大纲级别：Word 导航窗格、PDF 书签和合集目录都靠它。"""
        o = OxmlElement("w:outlineLvl"); o.set(qn("w:val"), str(level))
        p._p.get_or_add_pPr().append(o)

    def _field(self, p, code, cached, size, color):
        """插入 Word 域，cached 为未刷新时显示的值。"""
        for kind, text in (("begin", None), (None, code), ("separate", None), ("text", cached), ("end", None)):
            run = p.add_run(); self._font(run, size, color)
            if kind == "text": run.text = text
            elif kind is None:
                e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = f" {text} "; run._r.append(e)
            else:
                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind); run._r.append(e)

    def _p(self):
        return self.doc.add_paragraph()

    # ---- 封面 ----
    def cover(self, org, title, subtitle):
        """封面三行：机构（13pt藏青）/ 大标题（23pt粗藏青）/ 副标题（13pt强调蓝）。"""
        for text, size, color, bold in [
            (org, 13, TITLE, False), (title, 23, TITLE, True), (subtitle, 13, SUBT, False)
        ]:
            p = self._p(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self._sp(p, 1.3, 0, 2); self._font(p.add_run(text), size, color, bold)
        self._p().paragraph_format.space_after = Pt(2)

    def meta(self, label, value):
        """元信息行：标签（粗藏青）+ 全角空格 + 值（灰），10.5pt。"""
        p = self._p(); self._sp(p, 1.4, 0, 2)
        self._font(p.add_run(label), 10.5, TITLE, True)
        self._font(p.add_run("　" + value), 10.5, GRAY, False)

    def contline(self, text):
        """延续说明行（灰 10.5pt）。"""
        p = self._p(); self._sp(p, 1.4, 8, 6); self._font(p.add_run(text), 10.5, GRAY, False)

    # ---- 标题层级 ----
    def heading(self, text):
        """一级标题（写在前面/第一部分/…/结语）：15pt 粗藏青 + 下方细横线。"""
        p = self._p(); p.paragraph_format.keep_with_next = True; self._sp(p, 1.4, 14, 6)
        self._font(p.add_run(text), 15, TITLE, True); self._border(p, "bottom", 10, "1F4D78"); self._outline(p, 0)

    def secsub(self, text):
        """一级标题下的副标题：13pt 强调蓝。"""
        p = self._p(); p.paragraph_format.keep_with_next = True; self._sp(p, 1.4, 2, 8); self._font(p.add_run(text), 13, SUBT, False)

    def subhead(self, text):
        """二级小标题（1.1 / 2.3 …）：12.5pt 粗藏青。"""
        p = self._p(); p.paragraph_format.keep_with_next = True; self._sp(p, 1.4, 10, 5); self._font(p.add_run(text), 12.5, TITLE, True); self._outline(p, 1)

    def biz(self, text):
        """业务线小标题（以 ▍ 开头）：11.5pt 粗深藏蓝。"""
        p = self._p(); p.paragraph_format.keep_with_next = True; self._sp(p, 1.4, 7.5, 4); self._font(p.add_run(text), 11.5, BIZ, True)

    # ---- 正文构件 ----
    def body(self, text):
        """正文段落：11pt 近黑，行距 1.4。"""
        p = self._p(); self._sp(p, 1.4, 0, 7); self._font(p.add_run(text), 11, BODYC, False)

    def quote(self, text):
        """金句引用：浅蓝底 + 左侧蓝色粗边 + 斜体深藏蓝，独占一段。"""
        p = self._p(); self._sp(p, 1.4, 2, 8)
        self._shade(p, QUOTEBG); self._border(p, "left", 22, "2E74B5", space="8"); self._indent(p, left=360)
        self._font(p.add_run(text), 11, BIZ, False, italic=True)

    def note(self, text):
        """存疑/说明小字：浅米底 + ※ 金色符号 + 灰色文字，10pt，悬挂缩进。"""
        p = self._p(); self._sp(p, 1.35, 2, 6); self._shade(p, NOTEBG); self._indent(p, left=340, hanging=340)
        self._font(p.add_run("※  "), 10, GOLD, True); self._font(p.add_run(text), 10, GRAY, False)

    def point(self, term, desc):
        """要点项：▸ 术语（粗藏青）　说明（正文），悬挂缩进。"""
        p = self._p(); self._sp(p, 1.4, 2, 5); self._indent(p, left=360, hanging=360)
        self._font(p.add_run("▸  " + term + "　"), 11, TITLE, True); self._font(p.add_run(desc), 11, BODYC, False)

    def todo(self, text):
        """待办项：☐ + 文本，悬挂缩进。"""
        p = self._p(); self._sp(p, 1.4, 2, 5); self._indent(p, left=340, hanging=340)
        self._font(p.add_run("☐  "), 11, TITLE, True); self._font(p.add_run(text), 11, BODYC, False)

    def spacer(self, pt=4):
        self._p().paragraph_format.space_after = Pt(pt)

    # ---- 表格（仅用于全景/对比/清单）----
    def _cell(self, cell, text, size, color, bold, fill=None, center=False):
        cell.text = ""; p = cell.paragraphs[0]
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(2)
        if center: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._font(p.add_run(text), size, color, bold)
        tcPr = cell._tc.get_or_add_tcPr()
        if fill:
            shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill); tcPr.append(shd)
        va = OxmlElement("w:vAlign"); va.set(qn("w:val"), "center"); tcPr.append(va)

    def _tbl_borders(self, tbl):
        b = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement("w:" + edge)
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:space"), "0"); e.set(qn("w:color"), TBL_BORDER)
            b.append(e)
        tbl._tbl.tblPr.append(b)

    def table(self, headers, rows, widths):
        """
        headers: 表头字符串列表；rows: 二维列表；widths: 各列 EMU 宽度（之和≈表宽 6036310）。
        表头藏青底白字粗体 10.5pt；正文 10pt 近黑；偶数行浅蓝斑马。
        """
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        self._tbl_borders(t)
        for i, h in enumerate(headers):
            self._cell(t.rows[0].cells[i], h, 10.5, WHITE, True, fill=HDRFILL, center=True)
        for ri, row in enumerate(rows):
            cells = t.add_row().cells; fill = ZEBRA if ri % 2 == 0 else None
            for ci, val in enumerate(row):
                self._cell(cells[ci], val, 10, BODYC, False, fill=fill)
        for ri in range(len(t.rows)):
            for ci, w in enumerate(widths):
                t.rows[ri].cells[ci].width = Emu(w)
        # 列网格同步，否则 LibreOffice 会忽略列宽
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            g.set(qn("w:w"), str(int(w / 635)))
        # 行不跨页，表头跨页重复，表头不与首行分离
        for ri, tr in enumerate(t.rows):
            trPr = tr._tr.get_or_add_trPr(); trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trPr.append(OxmlElement("w:tblHeader"))
                for cell in tr.cells: cell.paragraphs[0].paragraph_format.keep_with_next = True
        self.spacer(2)
        return t

    # ---- 图片与分页 ----
    def picture(self, path, alt="", max_height=8300000):
        """居中插图，按正文宽度缩放，过高时按高度缩放。"""
        p = self._p(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(4)
        pic = p.add_run().add_picture(path, width=Emu(TEXT_W))
        limit = min(max_height, TEXT_H)
        if pic.height > limit:
            pic.width, pic.height = Emu(int(pic.width * limit / pic.height)), Emu(limit)
        if alt: pic._inline.docPr.set("descr", alt)
        return pic

    def footer(self, text=""):
        """页脚：可选文字加页码，居中。"""
        p = self.doc.sections[0].footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text: self._font(p.add_run(text + "　·　"), 9, GRAY)
        self._field(p, "PAGE", "1", 9, GRAY)

    def page_break(self):
        self.doc.add_page_break()

    def _normalize(self):
        for tag, order in _ORDER.items():
            rank = {qn("w:" + n): i for i, n in enumerate(order)}
            for el in self.doc.element.body.iter(qn("w:" + tag)):
                el[:] = sorted(el, key=lambda ch: rank.get(ch.tag, len(order)))

    def save(self, path):
        self._normalize()
        self.doc.save(path)
        return path
