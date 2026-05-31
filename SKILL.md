---
name: Word / DOCX
slug: word-docx
version: 2.0.0
description: "Create, fill templates, and analyze Microsoft Word (.docx) documents. Pure Python — lxml + python-docx. Framework-agnostic."
---

# Word / DOCX Skill

> Requires: `pip install lxml python-docx`

## Quick Route

```
Task
├─ No input file → Route A: CREATE
├─ Have a .docx template, fill values → Route B: FILL
└─ Have a .docx, read format/text only → Route C: ANALYZE
```

---

## Route A: CREATE (python-docx)

### Basic document

```python
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

# --- Page setup (A4) ---
section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(3.18)
section.right_margin = Cm(3.18)

# --- Default style ---
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

# --- Helpers ---
def add_paragraph(doc, text, font_name='SimSun', size=Pt(12), bold=False,
                  alignment=None, first_line_indent=True, spacing=1.5):
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    pPr = p._element.get_or_add_pPr()
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:line'), str(int(spacing * 240)))
    sp.set(qn('w:lineRule'), 'auto')
    pPr.append(sp)
    if first_line_indent:
        ind = OxmlElement('w:ind')
        ind.set(qn('w:firstLine'), str(int(size.pt * 20 * 2)))
        pPr.append(ind)
    run = p.add_run(text)
    run.font.size = size
    run.bold = bold
    run.font.name = 'Times New Roman'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    return p

def add_page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    run._element.append(br)

def count_characters(doc):
    import re
    text = ''.join(p.text for p in doc.paragraphs)
    return len(re.findall(r'[\u4e00-\u9fff]', text))

# --- Main title (centered, bold, large) ---
add_paragraph(doc, 'Document Title', font_name='SimHei', size=Pt(22),
              bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER,
              first_line_indent=False)

# --- Subtitle ---
add_paragraph(doc, 'Subtitle or description line', font_name='SimSun', size=Pt(14),
              alignment=WD_ALIGN_PARAGRAPH.CENTER,
              first_line_indent=False)

# --- Body text ---
add_paragraph(doc, 'Body paragraph text. ' * 20)

# --- Save ---
doc.save('output.docx')
```

### With cover page

```python
# Cover: large centered title
add_paragraph(doc, 'Document Title', font_name='SimHei', size=Pt(36),
              bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER,
              first_line_indent=False)

# Cover: metadata fields
for label in ['Field A: value', 'Field B: value', 'Field C: value', 'Date: 2026-06-01']:
    add_paragraph(doc, label, size=Pt(16), bold=True,
                  alignment=WD_ALIGN_PARAGRAPH.CENTER,
                  first_line_indent=False)

# Page break → body
add_page_break(doc)
add_paragraph(doc, '1. Section Heading', font_name='SimHei', size=Pt(14), bold=True)
add_paragraph(doc, 'Body content...')
```

---

## Route B: FILL (XML String Injection)

**Rule: Copy template → inject values in-place. Never regenerate, never add/remove fields.**

### B1. Analyze template structure

```python
import zipfile
from lxml import etree  # ⚠️ MUST use lxml, NEVER xml.etree.ElementTree

NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

with zipfile.ZipFile('template.docx', 'r') as z:
    doc_xml = z.read('word/document.xml')

root = etree.fromstring(doc_xml)
body = root.find(f'{{{NS}}}body')

for child in body:
    tag = child.tag.split('}')[1] if '}' in child.tag else child.tag
    texts = [t.text or '' for t in child.iter(f'{{{NS}}}t')]
    full_text = ''.join(texts).strip()
    if full_text:
        if tag == 'tbl':
            print(f'[Table]')
            for row in child.findall(f'.//{{{NS}}}tr'):
                cells = []
                for tc in row.findall(f'.//{{{NS}}}tc'):
                    ct = ''.join((t.text or '') for t in tc.iter(f'{{{NS}}}t')).strip()
                    cells.append(ct)
                print(f'  {" | ".join(cells)}')
        else:
            print(f'[{tag}] {full_text[:80]}')
```

### B2. String-level injection (preferred)

Modify raw XML bytes directly — everything outside target cells stays byte-identical.

```python
import zipfile, re

# 1. Read all ZIP entries
with zipfile.ZipFile('template.docx', 'r') as z:
    zip_data = {name: z.read(name) for name in z.namelist()}

xml = zip_data['word/document.xml'].decode('utf-8')

# 2. Locate table cell by (row, col) — 0-based
def find_cell(xml_str, row_idx, col_idx):
    tr_starts = [m.start() for m in re.finditer(r'<w:tr[\s>]', xml_str)]
    tr_start = tr_starts[row_idx]
    tr_end = tr_starts[row_idx + 1] if row_idx + 1 < len(tr_starts) else len(xml_str)
    tr_xml = xml_str[tr_start:tr_end]
    tc_starts = [m.start() for m in re.finditer(r'<w:tc[\s>]', tr_xml)]
    tc_start = tr_start + tc_starts[col_idx]
    tc_end = tr_start + (tc_starts[col_idx + 1] if col_idx + 1 < len(tc_starts) else len(tr_xml))
    end_tag = xml_str[tc_start:tc_end].rfind('</w:tc>')
    return tc_start, tc_start + end_tag + len('</w:tc>')

# 3. Replace cell content
def replace_cell(xml_str, row_idx, col_idx, new_paragraphs_xml):
    start, end = find_cell(xml_str, row_idx, col_idx)
    cell_xml = xml_str[start:end]
    tcPr_match = re.search(r'<w:tcPr>.*?</w:tcPr>', cell_xml, re.DOTALL)
    tcPr = tcPr_match.group(0) if tcPr_match else ''
    new_cell = f'<w:tc>{tcPr}{new_paragraphs_xml}</w:tc>'
    return xml_str[:start] + new_cell + xml_str[end:]

# 4. Build paragraph XML
def make_p(text, font='SimSun', size='24'):  # size = half-pt (24 = 12pt)
    return (
        f'<w:p>'
        f'<w:pPr><w:rPr>'
        f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}"/>'
        f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
        f'</w:rPr></w:pPr>'
        f'<w:r><w:rPr>'
        f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}" w:hint="eastAsia"/>'
        f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
        f'<w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
        f'</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'
        f'</w:p>'
    )

# 5. Apply
xml = replace_cell(xml, row=0, col=3, new=make_p('Value A', size='24'))
xml = replace_cell(xml, row=1, col=1, new=make_p('Value B', size='24'))

# 6. Replace paragraph text (non-table)
def replace_paragraph_text(xml_str, old_text, new_text):
    pattern = re.compile(
        r'(<w:p[\s>].*?' + re.escape(old_text) + r'.*?</w:p>)', re.DOTALL
    )
    match = pattern.search(xml_str)
    if not match:
        return xml_str
    return xml_str.replace(match.group(1), make_p(new_text), 1)

# 7. Validate
from lxml import etree
etree.fromstring(xml.encode('utf-8'))  # raises if broken

# 8. Write back
zip_data['word/document.xml'] = xml.encode('utf-8')
with zipfile.ZipFile('output.docx', 'w', zipfile.ZIP_DEFLATED) as zout:
    for name in zip_data:
        zout.writestr(name, zip_data[name])
```

### B3. Validation checklist

```python
# 1) All non-document.xml entries are byte-identical to original
with zipfile.ZipFile('template.docx') as a, zipfile.ZipFile('output.docx') as b:
    names_a, names_b = set(a.namelist()), set(b.namelist())
    assert names_a == names_b, f'File list mismatch: {names_a ^ names_b}'
    for n in names_a:
        if n != 'word/document.xml':
            assert a.read(n) == b.read(n), f'{n} was modified!'

# 2) Opens without error
from docx import Document
Document('output.docx')

# 3) Placeholder text removed — manually verify
```

---

## Route C: ANALYZE (Read Format)

```python
import zipfile
from lxml import etree

NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def analyze(path):
    with zipfile.ZipFile(path) as z:
        doc_xml = z.read('word/document.xml')
    root = etree.fromstring(doc_xml)

    for i, p in enumerate(root.iter(f'{{{NS}}}p')):
        ppr = p.find(f'{{{NS}}}pPr')
        jc = ppr.find(f'{{{NS}}}jc') if ppr is not None else None
        align = jc.get(f'{{{NS}}}val') if jc is not None else None
        for r in p.findall(f'{{{NS}}}r'):
            rpr = r.find(f'{{{NS}}}rPr')
            txt = r.find(f'{{{NS}}}t')
            if txt is not None and txt.text and txt.text.strip():
                rfonts = rpr.find(f'{{{NS}}}rFonts') if rpr is not None else None
                sz = rpr.find(f'{{{NS}}}sz') if rpr is not None else None
                east = rfonts.get(f'{{{NS}}}eastAsia') if rfonts is not None else None
                size_pt = int(sz.get(f'{{{NS}}}val')) / 2 if sz is not None else None
                bold = rpr.find(f'{{{NS}}}b') is not None if rpr is not None else False
                print(f'  [{size_pt}pt {east or "?"} bold={bold} align={align}] "{txt.text[:60]}"')

    # Page setup
    sectPr = root.find(f'{{{NS}}}body/{{{NS}}}sectPr')
    if sectPr is not None:
        pgMar = sectPr.find(f'{{{NS}}}pgMar')
        if pgMar is not None:
            for k in ['top', 'bottom', 'left', 'right']:
                twip = pgMar.get(f'{{{NS}}}{k}')
                if twip:
                    print(f'  margin-{k}: {int(twip)/1440*25.4:.1f}mm')
        pgSz = sectPr.find(f'{{{NS}}}pgSz')
        if pgSz is not None:
            w = pgSz.get(f'{{{NS}}}w')
            h = pgSz.get(f'{{{NS}}}h')
            if w and h:
                print(f'  page: {int(w)/1440*25.4:.0f}x{int(h)/1440*25.4:.0f}mm')

analyze('sample.docx')
```

---

## ⚠️ Critical Pitfalls

| Mistake | Result | Correct |
|---------|--------|---------|
| Parse then serialize template with `xml.etree.ElementTree` | Broken file — namespace prefixes stripped, bookmarks deleted | Use **lxml** or **string injection** |
| Open template with python-docx then save | Format loss — borders, images, headers gone | Use **string injection** |
| Only scan `<w:p>`, ignore `<w:tbl>` | Miss table fields entirely | Check `child.tag` for `tbl` |
| Rebuild template from scratch | All formatting, logos, margins lost | Copy template, inject values |
| Add or remove template fields | Output looks wrong to recipient | Never add/remove/rename fields |

---

## Font Size Reference

| Name | half-pt | Pt | Typical Use |
|------|---------|-----|-------------|
| No.2 | 36 | 18pt | Document title |
| No.4 | 28 | 14pt | Section heading |
| Small 4 | 24 | 12pt | Body text |
| No.5 | 21 | 10.5pt | Footnotes / tables |
