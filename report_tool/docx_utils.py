from __future__ import annotations
import re
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph


def norm(s: str) -> str:
    return re.sub(r"\s+", "", str(s or "")).replace("：",":").lower()


def iter_paragraphs(parent):
    if hasattr(parent, "paragraphs"):
        yield from parent.paragraphs
    if hasattr(parent, "tables"):
        for table in parent.tables:
            for row in table.rows:
                for cell in row.cells:
                    yield from iter_paragraphs(cell)


def all_paragraphs(document):
    yield from iter_paragraphs(document)
    for section in document.sections:
        yield from iter_paragraphs(section.header)
        yield from iter_paragraphs(section.footer)


def replace_in_paragraph(paragraph: Paragraph, mapping: dict[str,str]) -> bool:
    if not paragraph.runs:
        return False
    original = "".join(r.text for r in paragraph.runs)
    updated = original
    for old,new in mapping.items():
        updated = updated.replace(old, str(new))
    if updated == original: return False
    paragraph.runs[0].text = updated
    for run in paragraph.runs[1:]: run.text = ""
    return True


def replace_macros(document, mapping: dict[str,str]):
    for p in all_paragraphs(document): replace_in_paragraph(p, mapping)


def set_paragraph_text(p: Paragraph, text: str):
    if p.runs:
        p.runs[0].text = str(text)
        for r in p.runs[1:]: r.text = ""
    else: p.add_run(str(text))


def set_cell_text(cell, text: str):
    p = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    set_paragraph_text(p, text)
    for extra in cell.paragraphs[1:]: set_paragraph_text(extra, "")


def table_signature(table, rows: int = 2):
    return [[norm(c.text) for c in row.cells] for row in table.rows[:rows]]


def find_tables(document, required: list[str], max_rows: int = 2):
    req=[norm(x) for x in required]
    out=[]
    for table in document.tables:
        text="|".join(norm(c.text) for row in table.rows[:max_rows] for c in row.cells)
        if all(x in text for x in req): out.append(table)
    return out


def find_table(document, required: list[str], occurrence: int = 0, max_rows: int = 2):
    tables=find_tables(document,required,max_rows)
    return tables[occurrence] if len(tables)>occurrence else None


def replace_rows(table, data: list[list[str]], data_start: int = 1, template_row: int | None = None):
    if table is None: return
    if template_row is None: template_row = data_start if len(table.rows)>data_start else len(table.rows)-1
    if template_row < 0: raise ValueError("表格沒有可複製的資料列")
    sample=deepcopy(table.rows[template_row]._tr)
    for idx in range(len(table.rows)-1, data_start-1, -1):
        table._tbl.remove(table.rows[idx]._tr)
    for values in data:
        tr=deepcopy(sample); table._tbl.append(tr)
        row=table.rows[-1]
        for i,val in enumerate(values):
            if i < len(row.cells): set_cell_text(row.cells[i], val)



def replace_rows_preserve_templates(table, data: list[list[str]], data_start: int = 1):
    """Replace rows while preserving each original template row's formatting.

    This is used for schedule tables whose final delivery-document row has
    distinct typography that must not be replaced by the first data-row style.
    """
    if table is None:
        return
    original = [deepcopy(row._tr) for row in table.rows[data_start:]]
    if not original:
        return replace_rows(table, data, data_start, data_start if len(table.rows) > data_start else len(table.rows)-1)
    for idx in range(len(table.rows)-1, data_start-1, -1):
        table._tbl.remove(table.rows[idx]._tr)
    for index, values in enumerate(data):
        sample = original[index] if index < len(original) else original[-1]
        table._tbl.append(deepcopy(sample))
        row = table.rows[-1]
        for i, val in enumerate(values):
            if i < len(row.cells):
                set_cell_text(row.cells[i], val)



def color_terms_in_paragraph(paragraph: Paragraph, term_colors: dict[str, str]):
    """Color exact text terms while preserving surrounding run formatting.

    Longer terms are matched first so a short vulnerability name contained in a
    longer one does not split or override the longer match.
    """
    terms = sorted(
        {str(term): str(color) for term, color in term_colors.items() if str(term)}.items(),
        key=lambda item: len(item[0]),
        reverse=True,
    )
    if not terms or not paragraph.runs:
        return
    full = "".join(run.text for run in paragraph.runs)
    if not any(term in full for term, _color in terms):
        return

    source_runs = list(paragraph.runs)
    spans = []
    pos = 0
    for run in source_runs:
        end = pos + len(run.text)
        spans.append((pos, end, run))
        pos = end

    pattern = re.compile("(" + "|".join(re.escape(term) for term, _color in terms) + ")")
    color_map = {term: color for term, color in terms}
    parts = []
    cursor = 0
    for match in pattern.finditer(full):
        if match.start() > cursor:
            parts.append((full[cursor:match.start()], None, cursor))
        parts.append((match.group(0), color_map[match.group(0)], match.start()))
        cursor = match.end()
    if cursor < len(full):
        parts.append((full[cursor:], None, cursor))

    for run in source_runs:
        paragraph._p.remove(run._r)

    for text, color_hex, start in parts:
        if not text:
            continue
        src = source_runs[0]
        for a, b, run in spans:
            if a <= start < b:
                src = run
                break
        new_run = paragraph.add_run(text)
        if src._r.rPr is not None:
            if new_run._r.rPr is not None:
                new_run._r.remove(new_run._r.rPr)
            new_run._r.insert(0, deepcopy(src._r.rPr))
        if color_hex:
            new_run.font.color.rgb = RGBColor.from_string(color_hex)


def color_terms_in_cell(cell, term_colors: dict[str, str]):
    for paragraph in cell.paragraphs:
        color_terms_in_paragraph(paragraph, term_colors)

def underline_terms_in_paragraph(paragraph: Paragraph, terms: list[str]):
    """Underline exact terms while retaining the surrounding run formatting."""
    terms = sorted({str(t) for t in terms if str(t)}, key=len, reverse=True)
    if not terms or not paragraph.runs:
        return
    full = "".join(run.text for run in paragraph.runs)
    if not any(term in full for term in terms):
        return

    source_runs = list(paragraph.runs)
    spans = []
    pos = 0
    for run in source_runs:
        end = pos + len(run.text)
        spans.append((pos, end, run))
        pos = end

    pattern = re.compile("(" + "|".join(re.escape(t) for t in terms) + ")")
    parts = []
    cursor = 0
    for match in pattern.finditer(full):
        if match.start() > cursor:
            parts.append((full[cursor:match.start()], False, cursor))
        parts.append((match.group(0), True, match.start()))
        cursor = match.end()
    if cursor < len(full):
        parts.append((full[cursor:], False, cursor))

    for run in source_runs:
        paragraph._p.remove(run._r)

    for text, underline, start in parts:
        if not text:
            continue
        src = source_runs[0]
        for a, b, run in spans:
            if a <= start < b:
                src = run
                break
        new_run = paragraph.add_run(text)
        if src._r.rPr is not None:
            if new_run._r.rPr is not None:
                new_run._r.remove(new_run._r.rPr)
            new_run._r.insert(0, deepcopy(src._r.rPr))
        if underline:
            new_run.underline = True


def underline_confidentiality_names(document, customer_name: str):
    terms = [customer_name, "數聯資安股份有限公司"]
    for paragraph in all_paragraphs(document):
        text = paragraph.text
        if "營業機密資訊" in text or text.startswith("如果您並非本文件之收件者"):
            underline_terms_in_paragraph(paragraph, terms)

def clone_table_after(table):
    new_tbl=deepcopy(table._tbl)
    table._tbl.addnext(new_tbl)
    return new_tbl


def remove_table(table):
    tbl=table._tbl; tbl.getparent().remove(tbl)


def fill_detail_table(table, values: list[str]):
    for i,val in enumerate(values):
        if i < len(table.rows) and len(table.rows[i].cells)>1:
            set_cell_text(table.rows[i].cells[1], val)




def set_run_font_families(run, latin_font: str = "Times New Roman", east_asia_font: str = "標楷體", size_pt: float | None = None):
    """Set Latin/digit and East Asian fonts without flattening run formatting."""
    run.font.name = latin_font
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin_font)
    rfonts.set(qn("w:hAnsi"), latin_font)
    rfonts.set(qn("w:cs"), latin_font)
    rfonts.set(qn("w:eastAsia"), east_asia_font)
    if size_pt is not None:
        run.font.size = Pt(size_pt)


def apply_table_font_families(document, latin_font: str = "Times New Roman", east_asia_font: str = "標楷體", size_pt: float | None = None):
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        set_run_font_families(run, latin_font, east_asia_font, size_pt)


def apply_document_font_families(document, latin_font: str = "Times New Roman", east_asia_font: str = "標楷體", size_pt: float | None = None):
    for paragraph in all_paragraphs(document):
        for run in paragraph.runs:
            set_run_font_families(run, latin_font, east_asia_font, size_pt)

def patch_docx_package(
    path: Path,
    remove_highlight: bool = True,
    update_fields: bool = True,
    latin_font: str | None = None,
    east_asia_font: str | None = None,
):
    tmp=path.with_suffix(".tmp.docx")
    with ZipFile(path,"r") as zin, ZipFile(tmp,"w",ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data=zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                from lxml import etree
                root=etree.fromstring(data)
                ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                if remove_highlight:
                    for n in root.xpath('//w:highlight',namespaces=ns): n.getparent().remove(n)
                    for n in root.xpath('//w:shd',namespaces=ns):
                        fill=(n.get(qn('w:fill')) or '').upper()
                        if fill in {'FFFF00','FFF2CC','FFE699','FFFF99'}: n.getparent().remove(n)
                if latin_font or east_asia_font:
                    for run in root.xpath('//w:r', namespaces=ns):
                        rpr = run.find(qn('w:rPr'))
                        if rpr is None:
                            rpr = etree.Element(qn('w:rPr'))
                            run.insert(0, rpr)
                        rfonts = rpr.find(qn('w:rFonts'))
                        if rfonts is None:
                            rfonts = etree.Element(qn('w:rFonts'))
                            rpr.insert(0, rfonts)
                        if latin_font:
                            rfonts.set(qn('w:ascii'), latin_font)
                            rfonts.set(qn('w:hAnsi'), latin_font)
                            rfonts.set(qn('w:cs'), latin_font)
                        if east_asia_font:
                            rfonts.set(qn('w:eastAsia'), east_asia_font)
                if update_fields and item.filename=='word/settings.xml':
                    update=root.find(qn('w:updateFields'))
                    if update is None:
                        update=etree.SubElement(root,qn('w:updateFields'))
                    update.set(qn('w:val'),'true')
                data=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone='yes')
            zout.writestr(item,data)
    tmp.replace(path)
