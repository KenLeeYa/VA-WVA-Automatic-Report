from __future__ import annotations

import re
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

from .analyzer import ReportData, natural_key
from .models import ProjectConfig, SEVERITY_ORDER, SEVERITY_TC
from .docx_utils import (
    all_paragraphs,
    fill_detail_table,
    find_table,
    find_tables,
    norm,
    patch_docx_package,
    remove_table,
    replace_macros,
    replace_rows,
    replace_rows_preserve_templates,
    set_cell_text,
    set_paragraph_text,
    underline_confidentiality_names,
)
from .va_localization import localize_findings


def pct(n, d):
    return "0.00%" if not d else f"{n / d:.2%}"


def _replace_highlighted_run_text(doc, old_text: str, new_text: str):
    """Replace an exact yellow-highlighted run only."""
    if not old_text or not new_text:
        return
    for paragraph in all_paragraphs(doc):
        for run in paragraph.runs:
            if run.text == old_text and run._r.xpath('./w:rPr/w:highlight'):
                run.text = new_text


def _remove_table3_prefix(doc):
    """Remove the accidental leading ``a`` before the Table 3 caption.

    The correction is applied at XML text-node level so existing SEQ, REF and
    PAGEREF fields are not flattened or destroyed.
    """
    for paragraph in all_paragraphs(doc):
        full = paragraph.text.strip()
        if not re.match(r"^a\s*表\s*3\s*[：:]", full):
            continue
        for node in paragraph._p.xpath('.//w:t'):
            text = node.text or ""
            pos = text.find("a")
            if pos >= 0:
                node.text = text[:pos] + text[pos + 1:]
                break


def _replace_va_highlighted_paragraphs(doc, data: ReportData, cfg: ProjectConfig):
    counts = data.counts
    customer_name = str(cfg.get_for("VA", "CustomerName", "") or "")
    title_date = str(cfg.get_for("VA", "TitleDate", "") or "")

    replace_macros(doc, {
        "{CustomerName}": customer_name,
        "{ProjectName}": str(cfg.get_for("VA", "ProjectName", "")),
        "{TitleDate}": title_date,
        "{TitleName}": str(cfg.get_for("VA", "TitleName", "")),
    })
    _replace_highlighted_run_text(doc, "股份有限公司", customer_name)

    for p in all_paragraphs(doc):
        t = p.text
        if title_date and re.fullmatch(r"中華民國.+年.+月", t.strip()) and p._p.xpath('./w:r/w:rPr/w:highlight'):
            set_paragraph_text(p, title_date)
        elif "系統弱點掃描服務範圍數量或網段如表" in t:
            set_paragraph_text(
                p,
                re.sub(
                    r"共\s*\d+\s*個\s*IP，另有\s*\d+\s*台設備無法連線",
                    f"共 {len(data.all_targets)} 個 IP，另有 {int(cfg.get('FailedHostCount', 0) or 0)} 台設備無法連線",
                    t,
                ),
            )
        elif re.match(r"本次檢測標的共\d+組IP", t):
            set_paragraph_text(p, f"本次檢測標的共{len(data.all_targets)}組IP。")
        elif re.match(r"其中含有弱點之標的共\d+個IP", t):
            set_paragraph_text(p, f"其中含有弱點之標的共{len({f.target for f in data.findings})}個IP。")
        elif t.startswith("共有") and "個嚴重風險" in t:
            set_paragraph_text(
                p,
                f"共有{counts['Critical']}個嚴重風險、{counts['High']}個高風險、"
                f"{counts['Medium']}個中風險、{counts['Low']}個低風險。",
            )


def _fill_version(doc, cfg):
    table = find_table(doc, ["日期", "版次", "說明"], max_rows=1)
    rows = cfg.version_rows("VA")
    if table and rows:
        replace_rows(table, rows, 1, 1)


def _fill_summary(doc, data, cfg):
    counts = data.counts
    table = find_table(doc, ["項目", "執行時間", "嚴重", "高", "中", "低", "總計"], max_rows=1)
    if table:
        replace_rows(
            table,
            [[
                str(cfg.get_for("VA", "SummaryItem", "本次掃描")),
                str(cfg.get_for("VA", "ExecuteDate", "")),
                counts['Critical'], counts['High'], counts['Medium'], counts['Low'], data.total,
            ]],
            1,
            1,
        )
    table = find_table(doc, ["工作項目", "執行時程", "交付文件"], max_rows=1)
    if table and cfg.schedule:
        replace_rows_preserve_templates(table, cfg.schedule, 1)


def _fill_members(doc, cfg):
    table = find_table(doc, ["組別", "姓名", "工作職掌"], max_rows=1)
    if table and cfg.members:
        replace_rows(table, cfg.members, 1, 1)


def _scope_rows(data, cfg, template_table=None):
    configured = list(cfg.va_hosts) if cfg.yes("UseVAHostList", True) and cfg.va_hosts else []
    if not configured:
        configured = [s for s in cfg.scope if s.report_type.upper() in {"", "AUTO", "VA"}]
    if configured:
        rows = []
        used = set()
        for i, item in enumerate(configured, 1):
            target = str(item.target or "").strip()
            if not target or target in used:
                continue
            used.add(target)
            rows.append([
                item.item_no or i,
                item.name or "",
                target,
                item.service_mode or str(cfg.get("DefaultServiceMode", "到場服務")),
            ])
        if cfg.yes("AppendDiscoveredVAHosts", False):
            for target in data.all_targets:
                if target not in used:
                    rows.append([len(rows) + 1, "", target, str(cfg.get("DefaultServiceMode", "到場服務"))])
                    used.add(target)
        return rows

    existing = []
    used = set()
    if template_table is not None:
        known = set(data.all_targets)
        for row in template_table.rows[1:]:
            if len(row.cells) < 4:
                continue
            target = row.cells[2].text.strip()
            if target and target in known and target not in used:
                existing.append([
                    len(existing) + 1,
                    row.cells[1].text.strip(),
                    target,
                    row.cells[3].text.strip() or str(cfg.get("DefaultServiceMode", "到場服務")),
                ])
                used.add(target)
    for target in data.all_targets:
        if target not in used:
            existing.append([len(existing) + 1, "", target, str(cfg.get("DefaultServiceMode", "到場服務"))])
    return existing


def _fill_scope(doc, data, cfg):
    table = find_table(doc, ["項次", "用途", "IP/網段", "服務方式"], max_rows=1)
    if table:
        rows = _scope_rows(data, cfg, table)
        replace_rows(table, rows or [["N/A", "N/A", "N/A", "N/A"]], 1, 1)


def _first_run_color(cell) -> str | None:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.font.color.rgb:
                return str(run.font.color.rgb)
    return None


def _severity_color_map(doc) -> dict[str, str]:
    """Read the authoritative severity colors from Table 5 in the template."""
    table = find_table(doc, ["項次", "IP", "嚴重", "高", "中", "低", "弱點總數"], max_rows=1)
    defaults = {"嚴重": "FF0000", "高": "ED7D31", "中": "0000FF", "低": "008000"}
    if not table or not table.rows:
        return defaults
    labels = [cell.text.strip() for cell in table.rows[0].cells]
    for label in ("嚴重", "高", "中", "低"):
        if label in labels:
            color = _first_run_color(table.rows[0].cells[labels.index(label)])
            if color:
                defaults[label] = color
    return defaults


def _color_severity_cells(table, severity_column: int, color_map: dict[str, str], start_row: int = 1):
    if not table:
        return
    for row in table.rows[start_row:]:
        if severity_column >= len(row.cells):
            continue
        cell = row.cells[severity_column]
        label = cell.text.strip()
        color = color_map.get(label)
        if not color:
            continue
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor.from_string(color)


def _fill_core_tables(doc, data, cfg):
    counts = data.counts
    total = data.total
    empty = "N/A"
    color_map = _severity_color_map(doc)

    def na(cols):
        return [[empty for _ in range(cols)]]

    table = find_table(doc, ["項次", "IP", "嚴重", "高", "中", "低", "弱點總數"], max_rows=1)
    rows = []
    for i, row in enumerate(data.host_counts(), 1):
        rows.append([i, row['target'], row['Critical'], row['High'], row['Medium'], row['Low'], row['total']])
    if rows:
        rows.append(["總計", "", counts['Critical'], counts['High'], counts['Medium'], counts['Low'], total])
    if table:
        replace_rows(table, rows or na(7), 1, 1)

    table = find_table(doc, ["項次", "風險等級", "弱點編號", "弱點名稱", "IP"], max_rows=1)
    rows = []
    for i, group in enumerate(data.grouped_vulnerabilities(), 1):
        endpoints = sorted({item.endpoint for item in group['items']}, key=natural_key)
        rows.append([i, SEVERITY_TC[group['severity']], group['plugin_id'], group['name'], "、".join(endpoints)])
    if table:
        replace_rows(table, rows or na(5), 1, 1)
        _color_severity_cells(table, 1, color_map, 1)
        if not rows and len(table.rows) > 1:
            for cell in table.rows[1].cells:
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.font.size = Pt(9)

    table = find_table(doc, ["風險等級", "數量", "百分比"], max_rows=1)
    if table:
        rows = [[SEVERITY_TC[s], counts[s], pct(counts[s], total)] for s in ["Critical", "High", "Medium", "Low"]]
        rows.append(["總計", total, "100.00%" if total else "0.00%"])
        replace_rows(table, rows, 1, 1)

    table = find_table(doc, ["No.", "主機IP", "數量", "百分比"], max_rows=1)
    if table:
        rows = [[i, row['target'], row['total'], pct(row['total'], total)]
                for i, row in enumerate([x for x in data.host_counts() if x['total'] > 0][:10], 1)]
        replace_rows(table, rows or na(4), 1, 1)

    table = find_table(doc, ["No.", "主機IP", "最高風險", "最高VPR分數"], max_rows=1)
    if table:
        ranked = []
        for target in {finding.target for finding in data.findings}:
            findings = [finding for finding in data.findings if finding.target == target]
            highest = max(findings, key=lambda finding: SEVERITY_ORDER[finding.severity]).severity
            ranked.append((target, highest, max([finding.vpr for finding in findings] or [0]), len(findings)))
        ranked.sort(key=lambda x: (-SEVERITY_ORDER[x[1]], -x[2], -x[3], natural_key(x[0])))
        rows = [[i, target, SEVERITY_TC[highest], vpr or ""]
                for i, (target, highest, vpr, _count) in enumerate(ranked[:10], 1)]
        replace_rows(table, rows or na(4), 1, 1)

    top_tables = find_tables(doc, ["No.", "風險", "弱點編號", "弱點名稱", "數量", "百分比", "可利用"], max_rows=1)
    group_sets = [data.grouped_vulnerabilities()] + [data.grouped_vulnerabilities(s) for s in ["Critical", "High", "Medium", "Low"]]
    for table, groups in zip(top_tables, group_sets):
        denominator = total if groups is group_sets[0] else sum(len(group['items']) for group in groups)
        rows = [[
            i,
            SEVERITY_TC[group['severity']],
            group['plugin_id'],
            group['name'],
            len(group['items']),
            pct(len(group['items']), denominator),
            "是" if group['exploitable'] else "否",
        ] for i, group in enumerate(groups[:10], 1)]
        replace_rows(table, rows or na(7), 1, 1)

    table = find_table(doc, ["項次", "風險等級", "弱點編號", "弱點名稱", "數量"], max_rows=1)
    if table:
        rows = [[i, SEVERITY_TC[group['severity']], group['plugin_id'], group['name'], len(group['items'])]
                for i, group in enumerate(data.grouped_vulnerabilities(), 1)]
        replace_rows(table, rows or na(5), 1, 1)


def _detail_signature(table):
    labels = [norm(row.cells[0].text) for row in table.rows if row.cells]
    return len(table.rows) == 5 and labels[:5] == [norm(x) for x in ["弱點名稱", "弱點編號", "弱點說明", "修補建議", "IP清單"]]


def _detail_sections(doc):
    """Return detail tables and section heading anchors grouped by severity."""
    sections = {severity: [] for severity in ["Critical", "High", "Medium", "Low"]}
    anchors = {severity: None for severity in sections}
    old_captions = []
    current = None
    markers = {
        "Critical": "嚴重風險等級改善建議",
        "High": "高風險等級改善建議",
        "Medium": "中風險等級改善建議",
        "Low": "低風險等級改善建議",
    }
    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            paragraph = Paragraph(child, doc)
            text = norm(paragraph.text)
            matched_caption = False
            for severity, marker in markers.items():
                if text.startswith("表") and norm(marker) in text:
                    current = severity
                    old_captions.append(paragraph)
                    matched_caption = True
                    break
            if matched_caption:
                continue
            for severity, marker in markers.items():
                if norm(marker) in text and not text.startswith("表"):
                    current = severity
                    anchors[severity] = paragraph
                    break
        elif isinstance(child, CT_Tbl):
            table = Table(child, doc)
            if current and _detail_signature(table):
                sections[current].append(table)
    return sections, anchors, old_captions


def _clone_separated_after(table, template_xml):
    spacer = OxmlElement("w:p")
    new_tbl = deepcopy(template_xml)
    table._tbl.addnext(spacer)
    spacer.addnext(new_tbl)
    return Table(new_tbl, table._parent)


def _insert_table_after_paragraph(paragraph, template_xml):
    new_tbl = deepcopy(template_xml)
    paragraph._p.addnext(new_tbl)
    return Table(new_tbl, paragraph._parent)


def _detail_values(group, empty):
    if group is None:
        return [empty, empty, empty, empty, empty]
    endpoints = "、".join(sorted({item.endpoint for item in group['items']}, key=natural_key)) or empty
    return [
        group['name'] or empty,
        group['plugin_id'] or empty,
        group['description'] or empty,
        group['solution'] or empty,
        endpoints,
    ]


def _remove_paragraph(paragraph):
    element = paragraph._p
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _fill_details(doc, data, cfg):
    sections, anchors, old_captions = _detail_sections(doc)
    all_existing = [table for tables in sections.values() for table in tables]
    if not all_existing:
        return []
    caption_template = None
    for paragraph in old_captions:
        if paragraph.style and paragraph.style.name == "Caption":
            caption_template = deepcopy(paragraph._p)
            break
    if caption_template is None and old_captions:
        caption_template = deepcopy(old_captions[0]._p)
    for paragraph in old_captions:
        _remove_paragraph(paragraph)

    template_xml = deepcopy(all_existing[0]._tbl)
    empty = "N/A"
    output = []
    for severity in ["Critical", "High", "Medium", "Low"]:
        existing = sections[severity]
        if existing:
            base = existing[0]
            for table in existing[1:]:
                remove_table(table)
        elif anchors.get(severity) is not None:
            base = _insert_table_after_paragraph(anchors[severity], template_xml)
        else:
            continue
        groups = data.grouped_vulnerabilities(severity)
        if not groups:
            fill_detail_table(base, _detail_values(None, empty))
            output.append((severity, base, None, caption_template))
            continue
        current = base
        for index, group in enumerate(groups):
            if index > 0:
                current = _clone_separated_after(current, template_xml)
            fill_detail_table(current, _detail_values(group, empty))
            output.append((severity, current, group, caption_template))
    return output


def _new_field_run(instruction: str, result: str, bookmark_name: str | None = None, bookmark_id: int | None = None):
    elements = []
    if bookmark_name is not None and bookmark_id is not None:
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(bookmark_id))
        start.set(qn("w:name"), bookmark_name)
        elements.append(start)

    begin_run = OxmlElement("w:r")
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    begin_run.append(begin)
    elements.append(begin_run)

    instr_run = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    instr_run.append(instr)
    elements.append(instr_run)

    sep_run = OxmlElement("w:r")
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    sep_run.append(sep)
    elements.append(sep_run)

    result_run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = str(result)
    result_run.append(text)
    elements.append(result_run)

    end_run = OxmlElement("w:r")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run.append(end)
    elements.append(end_run)

    if bookmark_name is not None and bookmark_id is not None:
        finish = OxmlElement("w:bookmarkEnd")
        finish.set(qn("w:id"), str(bookmark_id))
        elements.append(finish)
    return elements


def _clear_paragraph_content(paragraph):
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def _max_bookmark_id(doc) -> int:
    ids = []
    for node in doc.element.xpath('.//w:bookmarkStart'):
        try:
            ids.append(int(node.get(qn("w:id"))))
        except (TypeError, ValueError):
            pass
    return max(ids or [0])


def _count_table_seq_before(doc, target_table) -> int:
    count = 0
    for child in doc.element.body.iterchildren():
        if child is target_table._tbl:
            break
        instruction = "".join((node.text or "") for node in child.xpath('.//w:instrText'))
        if re.search(r"SEQ\s*表", instruction):
            count += 1
    return count


def _caption_paragraph_before(table, caption_template):
    if caption_template is not None:
        element = deepcopy(caption_template)
        paragraph = Paragraph(element, table._parent)
        _clear_paragraph_content(paragraph)
    else:
        element = OxmlElement("w:p")
        paragraph = Paragraph(element, table._parent)
        try:
            paragraph.style = "Caption"
        except KeyError:
            pass
    table._tbl.addprevious(element)
    return paragraph


def _add_detail_captions(doc, detail_tables):
    if not detail_tables:
        return []
    start_number = _count_table_seq_before(doc, detail_tables[0][1]) + 1
    bookmark_id = _max_bookmark_id(doc) + 1
    captions = []
    for index, (severity, table, group, caption_template) in enumerate(detail_tables):
        number = start_number + index
        name = group['name'] if group is not None else "N/A"
        title = f"{SEVERITY_TC[severity]}風險等級改善建議－{name}"
        bookmark_name = f"VA_DetailTable_{index + 1:03d}"
        paragraph = _caption_paragraph_before(table, caption_template)
        paragraph.add_run("表 ")
        for element in _new_field_run("SEQ 表 \\* ARABIC", str(number), bookmark_name, bookmark_id):
            paragraph._p.append(element)
        paragraph.add_run(f"：{title}")
        captions.append((paragraph, bookmark_name, number, title))
        bookmark_id += 1
    return captions


def _find_paragraph(doc, predicate):
    for paragraph in doc.paragraphs:
        if predicate(paragraph.text):
            return paragraph
    return None


def _update_detail_reference(doc, captions):
    if not captions:
        return
    paragraph = _find_paragraph(doc, lambda text: "依據各風險等級提出改善建議" in text)
    if paragraph is None:
        return
    first = captions[0]
    last = captions[-1]
    _clear_paragraph_content(paragraph)
    paragraph.add_run("針對弱點掃描結果，依據各風險等級提出改善建議，如表 ")
    for element in _new_field_run(f"REF {first[1]} \\h", str(first[2])):
        paragraph._p.append(element)
    paragraph.add_run(" 至表 ")
    for element in _new_field_run(f"REF {last[1]} \\h", str(last[2])):
        paragraph._p.append(element)
    paragraph.add_run("。")


def _insert_after(paragraph, element):
    paragraph._p.addnext(element)


def _replace_table_of_figures(doc):
    """Replace the stale static table list with a Word Table-of-Figures field."""
    paragraphs = list(doc.paragraphs)
    start_index = next((i for i, p in enumerate(paragraphs) if p.text.strip() == "表目次"), None)
    end_index = next((i for i, p in enumerate(paragraphs) if p.text.strip() == "圖目次" and (start_index is None or i > start_index)), None)
    if start_index is None or end_index is None:
        return
    start = paragraphs[start_index]
    for paragraph in paragraphs[start_index + 1:end_index]:
        _remove_paragraph(paragraph)
    field_p = OxmlElement("w:p")
    field_paragraph = Paragraph(field_p, doc)
    try:
        field_paragraph.style = "TOC 1"
    except KeyError:
        pass
    for element in _new_field_run('TOC \\h \\z \\c "表"', "請在 Word 中更新欄位以顯示表目次"):
        field_p.append(element)
    _insert_after(start, field_p)



def _table_caption_records(doc):
    records = []
    for paragraph in doc.paragraphs:
        instruction = "".join((node.text or "") for node in paragraph._p.xpath('.//w:instrText'))
        if not re.search(r"SEQ\s*表", instruction):
            continue
        bookmarks = [node.get(qn("w:name")) for node in paragraph._p.xpath('.//w:bookmarkStart') if node.get(qn("w:name"))]
        bookmark = next((name for name in bookmarks if name.startswith("VA_DetailTable_")), None)
        if bookmark is None:
            bookmark = next((name for name in bookmarks if name.startswith("_Toc")), None)
        if bookmark is None and bookmarks:
            bookmark = bookmarks[0]
        if bookmark:
            records.append((paragraph.text.strip(), bookmark))
    return records


def _field_delta(element):
    delta = 0
    for node in element.xpath('.//w:fldChar'):
        field_type = node.get(qn("w:fldCharType"))
        if field_type == "begin":
            delta += 1
        elif field_type == "end":
            delta -= 1
    return delta


def _refresh_table_of_figures_cache(doc):
    """Refresh cached Table-of-Figures titles while retaining the Word TOC field.

    Word will update page numbers and hyperlinks when the document opens.  The
    generated DOCX already contains every current caption in the cached field
    result, so the table list does not remain limited to the four template
    examples before the first field refresh.
    """
    records = _table_caption_records(doc)
    if not records:
        return
    children = list(doc.element.body.iterchildren())
    start_index = None
    for index, child in enumerate(children):
        if not isinstance(child, CT_P):
            continue
        instruction = "".join((node.text or "") for node in child.xpath('.//w:instrText'))
        if re.search(r'TOC.*\\c\s*"表"', instruction):
            start_index = index
            break
    if start_index is None:
        return
    depth = _field_delta(children[start_index])
    end_index = None
    for index in range(start_index + 1, len(children)):
        depth += _field_delta(children[index])
        if depth <= 0:
            end_index = index
            break
    if end_index is None:
        return

    entry_template = None
    for child in children[start_index + 1:end_index]:
        if isinstance(child, CT_P):
            text = "".join(child.xpath('.//w:t/text()'))
            instruction = "".join((node.text or "") for node in child.xpath('.//w:instrText'))
            if text.strip().startswith("表") and "PAGEREF" in instruction:
                entry_template = deepcopy(child)
                break

    parent = children[start_index].getparent()
    for child in children[start_index + 1:end_index]:
        parent.remove(child)
    end_element = children[end_index]

    for caption_text, bookmark in records:
        if entry_template is not None:
            element = deepcopy(entry_template)
            paragraph = Paragraph(element, doc)
            _clear_paragraph_content(paragraph)
        else:
            element = OxmlElement("w:p")
            paragraph = Paragraph(element, doc)
            try:
                paragraph.style = "TOC 1"
            except KeyError:
                pass
        paragraph.add_run(caption_text)
        paragraph.add_run("\t")
        for field_element in _new_field_run(f"PAGEREF {bookmark} \\h", ""):
            paragraph._p.append(field_element)
        end_element.addprevious(element)

def _summary_categories(groups):
    labels = []
    all_text = " ".join(group['name'].lower() for group in groups)
    candidates = [
        ("版本已停止支援或安全修補未及時套用", ["停止支援", "不支援", "版本低於", "以前版本", "seol", "vmsa", "ms1"]),
        ("加密協定、憑證或加密套件設定未符合安全基準", ["ssl", "tls", "加密", "憑證", "cipher", "terrapin", "fips"]),
        ("遠端管理服務、驗證機制或存取控制設定不足", ["未經驗證", "vnc", "x11", "xdmcp", "rdp", "終端機", "nla", "snmp", "community"]),
        ("非必要服務、危險方法或預設功能未關閉", ["telnet", "trace", "track", "echo", "qotd", "mdns", "預設檔案", "危險"]),
        ("應用程式或網路服務存在可被利用的程式弱點", ["遠端程式碼", "溢位", "越界", "xss", "ssrf", "阻斷服務", "多重安全弱點"]),
    ]
    for label, keywords in candidates:
        if any(keyword in all_text for keyword in keywords):
            labels.append(label)
    return labels or ["系統元件或服務存在未修補弱點及安全設定不足"]


def _severity_bullet(data, severity, mode):
    groups = data.grouped_vulnerabilities(severity)
    label = SEVERITY_TC[severity]
    if not groups:
        return f"{label}風險：本次未發現對應弱點。"
    count = sum(len(group['items']) for group in groups)
    hosts = len({item.target for group in groups for item in group['items']})
    top_names = "、".join(group['name'] for group in groups[:6])
    categories = "；".join(_summary_categories(groups))
    if mode == "cause":
        return (
            f"{label}風險：共 {count} 筆，涵蓋 {len(groups)} 類弱點與 {hosts} 個受影響 IP。"
            f"主要弱點包括：{top_names}。綜整原因為：{categories}。"
        )
    if mode == "improve":
        actions = []
        joined = " ".join(group['name'].lower() for group in groups)
        if any(k in joined for k in ["停止支援", "版本低於", "以前版本", "seol", "vmsa", "ms1"]):
            actions.append("升級或汰換停止支援元件，並依原廠公告套用安全更新")
        if any(k in joined for k in ["ssl", "tls", "加密", "憑證", "cipher", "fips"]):
            actions.append("停用舊版協定與弱式加密套件，更新憑證並採用 TLS 1.2 以上")
        if any(k in joined for k in ["未經驗證", "vnc", "x11", "rdp", "snmp", "community", "nla"]):
            actions.append("強化驗證與最小權限，移除預設認證資訊並限制管理來源")
        if any(k in joined for k in ["telnet", "trace", "track", "echo", "qotd", "mdns", "預設檔案", "危險"]):
            actions.append("關閉非必要服務、危險方法及預設功能，依安全基準完成組態強化")
        if not actions:
            actions.append("依弱點編號查閱原廠安全公告，套用修補程式或升級至安全版本")
        return f"{label}風險：" + "；".join(actions) + "；完成後執行複測並留存修補紀錄。"
    controls = []
    joined = " ".join(group['name'].lower() for group in groups)
    controls.append("修補前以防火牆、ACL 或網路分區限制受影響服務僅供必要來源存取")
    if any(k in joined for k in ["web", "http", "tomcat", "nginx", "xss", "ssrf"]):
        controls.append("對外網站服務搭配 WAF、IPS 與異常流量監控")
    if any(k in joined for k in ["rdp", "ssh", "vnc", "x11", "snmp", "telnet"]):
        controls.append("加強遠端管理服務登入稽核、來源白名單與異常行為告警")
    controls.append("對暫時無法修補的系統建立例外清單、補償控制、負責人與明確改善期限")
    return f"{label}風險：" + "；".join(controls) + "。"


def _set_bullet_cell(cell, lines):
    for paragraph in list(cell.paragraphs):
        paragraph._element.getparent().remove(paragraph._element)
    for line in lines:
        paragraph = cell.add_paragraph()
        paragraph.add_run("• ")
        paragraph.add_run(line)
        for run in paragraph.runs:
            run.font.size = Pt(14)


def _fill_root_cause(doc, data):
    table = find_table(doc, ["項目", "根因分析說明"], max_rows=1)
    if not table or len(table.rows) < 4:
        return
    severities = ["Critical", "High", "Medium", "Low"]
    blocks = [
        [_severity_bullet(data, severity, "cause") for severity in severities],
        [_severity_bullet(data, severity, "improve") for severity in severities],
        [_severity_bullet(data, severity, "mitigate") for severity in severities],
    ]
    for row, lines in zip(table.rows[1:4], blocks):
        if len(row.cells) > 1:
            _set_bullet_cell(row.cells[1], lines)


def generate_va(template: Path, output: Path, data: ReportData, cfg: ProjectConfig):
    doc = Document(template)

    # Use a self-contained Chinese VA dictionary and generated Chinese prose.
    # ProjectSetting overrides are re-applied afterward and remain the highest priority.
    localize_findings(data.findings)
    data.apply_overrides()

    _remove_table3_prefix(doc)
    _replace_va_highlighted_paragraphs(doc, data, cfg)
    _fill_version(doc, cfg)
    _fill_summary(doc, data, cfg)
    _fill_scope(doc, data, cfg)
    _fill_members(doc, cfg)
    _fill_core_tables(doc, data, cfg)
    detail_tables = _fill_details(doc, data, cfg)
    captions = _add_detail_captions(doc, detail_tables)
    _update_detail_reference(doc, captions)
    _refresh_table_of_figures_cache(doc)
    _fill_root_cause(doc, data)
    underline_confidentiality_names(doc, str(cfg.get_for("VA", "CustomerName", "")))

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    patch_docx_package(output, cfg.yes("RemoveTemplateHighlight", True), cfg.yes("UpdateFieldsOnOpen", True))
