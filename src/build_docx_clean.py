# -*- coding: utf-8 -*-
"""把 实验报告.html 重排为规范 Word 文档（原生标题样式 / 统一字体 / 标准表格 / 图片题注 / 克制 callout）。"""
import re
from html.parser import HTMLParser
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = "."
HTML = f"{BASE}/实验报告.html"

# ---------- 1. 解析 HTML 为块序列 ----------
class P(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []          # 每个元素: {'type':..., ...}
        self.cur = None
        self.runs = []            # [(text, fmt)]  fmt={'b','c'}
        self.bold = 0
        self.color = None
        self.ignore = 0
        self.skip = False         # 跳过 span.no 数字
        self.div_stack = []
        self.list_type = None
        self.table = None
        self.row = None

    def _push(self, t):
        if t:
            self.runs.append((t, {'b': self.bold > 0, 'c': self.color}))

    def _store(self):
        if self.cur is None:
            self.runs = []
            return
        if self.cur['type'] in ('h2', 'h3', 'h4', 'p'):
            self.cur['runs'] = self.runs[:]
        elif self.cur['type'] in ('think', 'point'):
            if self.cur.get('title') is None:
                self.cur['body'] = self.runs[:]
            else:
                self.cur['body'] = self.runs[:]
        elif self.cur['type'] == 'cap':
            if self.cur.get('title') is None:
                self.cur['title'] = self.runs[:]
            else:
                self.cur['body'] = self.runs[:]
        self.runs = []

    def flush(self):
        if self.cur is not None:
            self._store()
            self.blocks.append(self.cur)
            self.cur = None

    def handle_starttag(self, tag, attrs):
        d = dict(attrs); cls = d.get('class', '')
        if self.ignore:
            if tag in ('style', 'script', 'nav', 'header'):
                self.ignore += 1
            return
        if tag in ('style', 'script', 'nav', 'header'):
            self.ignore += 1; return
        if tag in ('h2', 'h3', 'h4', 'p'):
            self.flush(); self.cur = {'type': tag, 'cls': cls}
        elif tag == 'div':
            self.div_stack.append(cls)
            if 'think' in cls: self.flush(); self.cur = {'type': 'think'}
            elif 'point' in cls: self.flush(); self.cur = {'type': 'point'}
            elif 'fig' in cls: self.flush(); self.cur = {'type': 'fig', 'img': None}
            elif 'cap' in cls: self.flush(); self.cur = {'type': 'cap'}
            elif 't' in cls.split():
                # callout 标题子块
                self.runs = []; self._title_mode = True
        elif tag == 'table':
            self.flush(); self.cur = {'type': 'table', 'rows': []}; self.table = self.cur
        elif tag == 'tr':
            self.row = []
        elif tag == 'img':
            if self.cur and self.cur.get('type') == 'fig':
                self.cur['img'] = d.get('src')
        elif tag == 'b' or tag == 'strong':
            self.bold += 1
        elif tag == 'span':
            if 'no' in cls.split(): self.skip = True
            elif 'hlpos' in cls: self.color = 'green'
            elif 'hlneg' in cls: self.color = 'red'
            elif 'hl' in cls: self.color = 'yellow'
        elif tag == 'ul': self.list_type = 'ul'
        elif tag == 'ol': self.list_type = 'ol'

    def handle_endtag(self, tag):
        if self.ignore:
            if tag in ('style', 'script', 'nav', 'header'):
                self.ignore -= 1
            return
        if tag in ('h2', 'h3', 'h4', 'p'):
            self.flush()
        elif tag == 'div':
            if self.div_stack:
                cls = self.div_stack.pop()
                if cls in ('think', 'point', 'fig'):
                    self.flush()
                elif cls == 'cap':
                    # 把 cap 挂到最近的 fig
                    captext = self.runs[:]
                    for b in reversed(self.blocks):
                        if b['type'] == 'fig':
                            b['cap'] = captext
                            break
                    self.runs = []
                    self.cur = None
                elif cls == 't':
                    if self.cur is not None and self.cur.get('type') in ('think', 'point'):
                        self.cur['title'] = self.runs[:]; self.runs = []
                    self._title_mode = False
        elif tag == 'table':
            self.flush(); self.table = None
        elif tag == 'tr':
            if self.table and self.row is not None:
                self.table['rows'].append(self.row); self.row = None
        elif tag in ('td', 'th'):
            if self.row is not None:
                self.row.append({'runs': self.runs[:], 'h': tag == 'th'})
                self.runs = []
        elif tag in ('b', 'strong'):
            self.bold = max(0, self.bold - 1)
        elif tag == 'span':
            self.color = None; self.skip = False
        elif tag in ('ul', 'ol'):
            self.list_type = None

    def handle_data(self, data):
        if self.ignore: return
        if self.skip: return
        self._push(data)

parser = P()
parser.feed(open(HTML, encoding='utf-8').read())
blocks = parser.blocks

# ---------- 2. 字体/样式工具 ----------
CN = '宋体'; EN = 'Calibri'; HEI = '黑体'
C_GREEN = RGBColor(0x16, 0xa3, 0x4a)
C_RED = RGBColor(0xdc, 0x26, 0x26)
C_YELLOW = RGBColor(0xb4, 0x7a, 0x00)
C_BLUE = RGBColor(0x1d, 0x4e, 0xd8)
C_ORANGE = RGBColor(0xb4, 0x53, 0x09)
C_GREY = RGBColor(0x52, 0x60, 0x6d)

def set_run(run, cn=CN, en=EN, size=None, bold=None, color=None):
    run.font.name = en
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts'); rpr.append(rfonts)
    rfonts.set(qn('w:eastAsia'), cn)
    rfonts.set(qn('w:ascii'), en)
    rfonts.set(qn('w:hAnsi'), en)
    if size: run.font.size = Pt(size)
    if bold is not None: run.bold = bold
    if color: run.font.color.rgb = color

def add_runs(p, runs, base_size=11, base_cn=CN, base_bold=False):
    for text, fmt in runs:
        r = p.add_run(text)
        col = {'green': C_GREEN, 'red': C_RED, 'yellow': C_YELLOW}.get(fmt['c'])
        set_run(r, cn=base_cn, size=base_size, bold=(base_bold or fmt['b']), color=col)

def shade(el, hexcolor):
    if hasattr(el, '_tc'):
        pr = el._tc.get_or_add_tcPr()
    else:
        pr = el._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hexcolor)
    pr.append(shd)

def left_bar(par, hexcolor, sz=24):
    pPr = par._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single'); left.set(qn('w:sz'), str(sz))
    left.set(qn('w:space'), '8'); left.set(qn('w:color'), hexcolor)
    pbdr.append(left); pPr.append(pbdr)

def set_cell_border(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4')
        e.set(qn('w:space'), '0'); e.set(qn('w:color'), '9aa0a6')
        borders.append(e)
    tblPr.append(borders)

# ---------- 3. 构建文档 ----------
doc = Document()
# 默认正文样式（对齐参考 Word：宋体 12pt / 1.5 倍行距）
normal = doc.styles['Normal']
normal.font.name = EN
normal.font.size = Pt(12)
normal._element.rPr.rFonts.set(qn('w:eastAsia'), CN)
pf = normal.paragraph_format
pf.line_spacing = 1.5
pf.space_after = Pt(6)
for lvl, sz, cn, col in [('Heading 1', 14, HEI, RGBColor(0x36,0x5f,0x91)),
                          ('Heading 2', 13, HEI, RGBColor(0x4f,0x81,0xbd)),
                          ('Heading 3', 12, HEI, RGBColor(0x0e,0x74,0x90))]:
    st = doc.styles[lvl]
    st.font.name = EN; st.font.size = Pt(sz); st.font.bold = True
    st.font.color.rgb = col
    st._element.rPr.rFonts.set(qn('w:eastAsia'), cn)

# 页边距
sec = doc.sections[0]
sec.top_margin = Cm(2.4); sec.bottom_margin = Cm(2.2)
sec.left_margin = Cm(2.6); sec.right_margin = Cm(2.6)

# 封面
t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t.add_run('网络评论有用性预测'); set_run(r, cn=HEI, size=26, bold=True, color=RGBColor(0x1e,0x3a,0x8a))
t2 = doc.add_paragraph(); t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t2.add_run('实验报告'); set_run(r, cn=HEI, size=26, bold=True, color=RGBColor(0x1e,0x3a,0x8a))
sub = doc.add_paragraph(); sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub.add_run('从数据处理决策到「特征↔判别目标 y」可视化关联'); set_run(r, cn=CN, size=13, color=C_GREY)
doc.add_paragraph()
meta = doc.add_paragraph(); meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = meta.add_run('数据规模：359,540 条评论 / 5,320 个产品  →  建模集 19,156 条（正文去重 + 分层相对标签）\n'
                 '方法：35 个工程特征 / 5 大类 · LR · RandomForest · LightGBM\n'
                 '日期：2026-11-04')
set_run(r, cn=CN, size=11, color=C_GREY)
doc.add_page_break()

# 目录标题 + 域
toc_h = doc.add_paragraph(); tr = toc_h.add_run('目录'); set_run(tr, cn=HEI, size=16, bold=True, color=RGBColor(0x1e,0x3a,0x8a))
p = doc.add_paragraph()
run = p.add_run()
f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = 'TOC \\o "1-3" \\h \\z \\u'
f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'separate')
ft = OxmlElement('w:t'); ft.text = '（在目录上右键 → 更新域，即可生成）'
f3 = OxmlElement('w:fldChar'); f3.set(qn('w:fldCharType'), 'end')
run._r.append(f1); run._r.append(instr); run._r.append(f2); run._r.append(ft); run._r.append(f3)
doc.add_page_break()

# 章节渲染
fig_idx = 0
for b in blocks:
    bt = b['type']
    if bt == 'h2':
        para = doc.add_paragraph(style='Heading 1')
        title = ''.join(t for t, _ in b['runs'])
        rr = para.add_run(title); set_run(rr, cn=HEI, size=14, bold=True, color=RGBColor(0x36,0x5f,0x91))
    elif bt == 'h3':
        para = doc.add_paragraph(style='Heading 2')
        add_runs(para, b['runs'], base_size=13, base_cn=HEI, base_bold=True)
        for r in para.runs: set_run(r, cn=HEI, size=13, bold=True, color=RGBColor(0x4f,0x81,0xbd))
    elif bt == 'h4':
        para = doc.add_paragraph(style='Heading 3')
        add_runs(para, b['runs'], base_size=12, base_cn=HEI, base_bold=True)
        for r in para.runs: set_run(r, cn=HEI, size=12, bold=True, color=RGBColor(0x0e,0x74,0x90))
    elif bt == 'p':
        para = doc.add_paragraph()
        add_runs(para, b['runs'], base_size=11)
    elif bt == 'li':
        para = doc.add_paragraph(style='List Bullet' if b.get('list') != 'ol' else 'List Number')
        add_runs(para, b['runs'], base_size=11)
    elif bt == 'think':
        para = doc.add_paragraph()
        shade(para, 'FFF7ED'); left_bar(para, 'D97706')
        title = ''.join(t for t, _ in b.get('title', [])) or '思考'
        rt = para.add_run(title + '  '); set_run(rt, cn=CN, size=11, bold=True, color=C_ORANGE)
        add_runs(para, b.get('body', []), base_size=11)
    elif bt == 'point':
        para = doc.add_paragraph()
        shade(para, 'EFF6FF'); left_bar(para, '2563EB')
        title = ''.join(t for t, _ in b.get('title', [])) or '观点'
        rt = para.add_run(title + '  '); set_run(rt, cn=CN, size=11, bold=True, color=C_BLUE)
        add_runs(para, b.get('body', []), base_size=11)
    elif bt == 'fig':
        fig_idx += 1
        src = b['img']
        if src and src.startswith('/'):
            try:
                para = doc.add_paragraph(); para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.add_run().add_picture(src, width=Inches(6.0))
            except Exception as e:
                para = doc.add_paragraph(); para.add_run(f'[图片缺失: {src}]')
        cap = ''.join(t for t, _ in b.get('cap', [])).strip()
        cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cp.add_run(f'图 {fig_idx}  {cap}'); set_run(r, cn=CN, size=9.5, color=C_GREY)
    elif bt == 'table':
        rows = b['rows']
        if not rows: continue
        ncol = max(len(r) for r in rows)
        tb = doc.add_table(rows=len(rows), cols=ncol)
        tb.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_cell_border(tb)
        for i, row in enumerate(rows):
            for j in range(ncol):
                cell = tb.cell(i, j)
                cell_data = row[j] if j < len(row) else {'runs': [('', {})], 'h': False}
                cell.text = ''
                para = cell.paragraphs[0]
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER if not cell_data['h'] else WD_ALIGN_PARAGRAPH.CENTER
                add_runs(para, cell_data['runs'], base_size=10)
                if cell_data['h']:
                    for r in para.runs: set_run(r, cn=CN, size=10, bold=True, color=RGBColor(0x1f,0x29,0x33))
                    shade(cell, 'F1F5F9')
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        doc.add_paragraph()

doc.save(f"{BASE}/网络评论有用性预测_实验报告.docx")
print("OK saved. blocks:", len(blocks), "figures:", fig_idx)
