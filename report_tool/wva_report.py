from __future__ import annotations
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

from .analyzer import ReportData, natural_key
from .models import ProjectConfig, SEVERITY_TC
from .docx_utils import (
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
    color_terms_in_paragraph,
    color_terms_in_cell,
)

SEVERITY_SEQUENCE = ["Critical", "High", "Medium", "Low"]
DEFAULT_SEVERITY_COLORS = {
    "Critical": "FF0000",
    "High": "FF6400",
    "Medium": "0000FF",
    "Low": "008000",
}


def _counts_row(row):
    return [row[s] for s in SEVERITY_SEQUENCE]


def _first_rgb(cell) -> str | None:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.text.strip() and run.font.color.rgb:
                return str(run.font.color.rgb)
    return None


def _severity_colors(doc) -> dict[str, str]:
    """Read the risk colors from the WVA overall statistics table.

    The supplied template uses these colors in the data row under
    「壹、整體結果統計說明」.  Reading the template rather than hard-coding the
    palette ensures the top-ten and summary tables stay consistent when the
    template colors are changed later.
    """
    colors = dict(DEFAULT_SEVERITY_COLORS)
    labels = [SEVERITY_TC[s] for s in SEVERITY_SEQUENCE]
    for table in doc.tables:
        if len(table.rows) < 3:
            continue
        header = [norm(cell.text) for cell in table.rows[1].cells]
        if not all(norm(label) in header for label in labels):
            continue
        for severity, label in zip(SEVERITY_SEQUENCE, labels):
            try:
                index = header.index(norm(label))
            except ValueError:
                continue
            color = _first_rgb(table.rows[2].cells[index]) or _first_rgb(table.rows[1].cells[index])
            if color:
                colors[severity] = color
        break
    return colors


def _set_cell_font_color(cell, color_hex: str):
    color = RGBColor.from_string(color_hex)
    for paragraph in cell.paragraphs:
        if not paragraph.runs:
            paragraph.add_run("")
        for run in paragraph.runs:
            run.font.color.rgb = color


def _color_name_cell(cell, name: str, severity: str, colors: dict[str, str]):
    if name:
        color_terms_in_cell(cell, {name: colors.get(severity, "000000")})


def _color_unique_vulnerability_names(doc, data, colors: dict[str, str]):
    severities_by_name = {}
    for group in data.grouped_vulnerabilities():
        name = str(group.get("name") or "").strip()
        if name:
            severities_by_name.setdefault(name, set()).add(group["severity"])
    term_colors = {
        name: colors[next(iter(severities))]
        for name, severities in severities_by_name.items()
        if len(severities) == 1
    }
    for paragraph in doc.paragraphs:
        color_terms_in_paragraph(paragraph, term_colors)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                color_terms_in_cell(cell, term_colors)


def _set_row_font_color(row, color_hex: str):
    for cell in row.cells:
        _set_cell_font_color(cell, color_hex)


def _color_data_rows(table, severities: list[str | None], data_start: int, colors: dict[str, str]):
    for offset, severity in enumerate(severities):
        row_index = data_start + offset
        if row_index >= len(table.rows):
            break
        color = colors.get(severity or "", "000000")
        _set_row_font_color(table.rows[row_index], color)


def _insert_logo(doc, cfg):
    logo = str(cfg.get_for("WVA", "CustomerLogoPath", "")).strip()
    if not logo:
        return
    path = Path(logo)
    if not path.is_absolute():
        path = cfg.project_root / logo
    if not path.exists():
        return
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if "{CustomerLogo}" in cell.text:
                    p = cell.paragraphs[0]
                    for r in p.runs:
                        r.text = ""
                    p.add_run().add_picture(str(path), width=Inches(1.6))
                    return


def _fill_common(doc, data, cfg, colors):
    c = data.counts
    types = data.types_by_severity()
    empty = "N/A"
    _insert_logo(doc, cfg)
    replace_macros(
        doc,
        {
            "{CustomerName}": cfg.get_for("WVA", "CustomerName", ""),
            "{ProjectName}": cfg.get_for("WVA", "ProjectName", ""),
            "{TitleDate}": cfg.get_for("WVA", "TitleDate", ""),
            "{TitleName}": cfg.get_for("WVA", "TitleName", ""),
            "{CustomerLogo}": "",
            "{Count_Target}": len(data.target_type_counts()),
            "{Count_Critical}": c["Critical"],
            "{Count_High}": c["High"],
            "{Count_Medium}": c["Medium"],
            "{Count_Low}": c["Low"],
            "{Count_RiskCount}": data.total,
        },
    )

    t = find_table(doc, ["日期", "版次", "說明"], max_rows=1)
    version_rows = cfg.version_rows("WVA")
    if t and version_rows:
        replace_rows(t, version_rows, 1, 1)

    t = find_table(doc, ["工作項目", "執行時程", "交付文件"], max_rows=1)
    if t and cfg.schedule:
        replace_rows_preserve_templates(t, cfg.schedule, 1)

    t = find_table(doc, ["序號", "網站名稱", "目標", "服務方式", "服務類型"], max_rows=1)
    if t:
        scope = [s for s in cfg.scope if s.report_type.upper() in {"", "AUTO", "WVA"}]
        rows = [[s.item_no or i, s.name, s.target, s.service_mode, s.service_type] for i, s in enumerate(scope, 1)]
        if not rows:
            rows = [
                [i, r["target"], r["target"], cfg.get("DefaultServiceMode", "到場掃描"), cfg.get("DefaultServiceType", "黑箱")]
                for i, r in enumerate(data.target_type_counts(), 1)
            ]
        replace_rows(t, rows or [[empty] * 5], 1, 1)

    t = find_table(doc, ["組別", "姓名", "工作職掌"], max_rows=1)
    if t and cfg.members:
        replace_rows(t, cfg.members, 1, 1)

    # Summary table (first one): data starts after two header rows.
    summary_tables = find_tables(doc, ["項目", "執行時間", "弱點種類", "嚴重", "高", "中", "低"], max_rows=2)
    if summary_tables:
        replace_rows(
            summary_tables[0],
            [[
                cfg.get_for("WVA", "SummaryItem", "本次測試"),
                cfg.get_for("WVA", "ExecuteDate", ""),
                types["Critical"],
                types["High"],
                types["Medium"],
                types["Low"],
                sum(types.values()),
            ]],
            2,
            2,
        )

    target_type = data.target_type_counts()
    target_occ = data.target_occurrence_counts()

    type_tables = find_tables(doc, ["序號", "目標", "弱點種類", "嚴重", "高", "中", "低"], max_rows=2)
    type_rows = [[i, r["target"], r["Critical"], r["High"], r["Medium"], r["Low"], r["total"]] for i, r in enumerate(target_type, 1)]
    if target_type:
        totals = [sum(r[s] for r in target_type) for s in SEVERITY_SEQUENCE]
        type_rows.append(["總數", "", *totals, sum(totals)])
    else:
        type_rows = [[empty, empty, empty, empty, empty, empty, empty]]
    for table in type_tables:
        replace_rows(table, type_rows, 2, 2)

    occ_tables = find_tables(doc, ["序號", "目標", "弱點數量", "嚴重", "高", "中", "低"], max_rows=2)
    occ_rows = [[i, r["target"], r["Critical"], r["High"], r["Medium"], r["Low"], r["total"]] for i, r in enumerate(target_occ, 1)]
    if target_occ:
        totals = [sum(r[s] for r in target_occ) for s in SEVERITY_SEQUENCE]
        occ_rows.append(["總數", "", *totals, sum(totals)])
    else:
        occ_rows = [[empty, empty, empty, empty, empty, empty, empty]]
    for table in occ_tables:
        replace_rows(table, occ_rows, 2, 2)

    # 三、弱點風險等級前十大排名：每列套用其風險顏色，而非全部沿用嚴重風險色。
    top_table = find_table(doc, ["No.", "風險等級", "弱點名稱", "數量"], max_rows=1)
    top_groups = data.grouped_vulnerabilities()[:10]
    if top_table:
        top_rows = [[i, SEVERITY_TC[g["severity"]], g["name"], len(g["items"])] for i, g in enumerate(top_groups, 1)]
        if not top_rows:
            top_rows = [[1, empty, empty, empty]]
        replace_rows(top_table, top_rows, 1, 1)
        _color_data_rows(top_table, [g["severity"] for g in top_groups] or [None], 1, colors)
        for row_index, group in enumerate(top_groups, 1):
            if row_index < len(top_table.rows) and len(top_table.rows[row_index].cells) > 2:
                _color_name_cell(top_table.rows[row_index].cells[2], group["name"], group["severity"], colors)

    # 參、弱點摘要及分析說明：同樣依每筆風險套用配色，總計列維持黑色。
    summary_table = find_table(doc, ["項次", "弱點等級", "弱點名稱", "弱點數量"], max_rows=1)
    summary_groups = data.grouped_vulnerabilities()
    if summary_table:
        summary_rows = [[i, SEVERITY_TC[g["severity"]], g["name"], len(g["items"])] for i, g in enumerate(summary_groups, 1)]
        summary_severities: list[str | None] = [g["severity"] for g in summary_groups]
        if not summary_rows:
            summary_rows = [[1, empty, empty, empty]]
            summary_severities = [None]
        summary_rows.append(["總計", "", "", data.total])
        summary_severities.append(None)
        replace_rows(summary_table, summary_rows, 1, 1)
        _color_data_rows(summary_table, summary_severities, 1, colors)
        for row_index, group in enumerate(summary_groups, 1):
            if row_index < len(summary_table.rows) and len(summary_table.rows[row_index].cells) > 2:
                _color_name_cell(summary_table.rows[row_index].cells[2], group["name"], group["severity"], colors)


def _detail_tables(doc) -> list[Table]:
    tables = []
    for table in doc.tables:
        if len(table.rows) >= 6 and norm(table.rows[0].cells[0].text) == norm("風險等級") and norm(table.rows[0].cells[-1].text) == norm("弱點名稱"):
            tables.append(table)
    return tables


def _clone_separated_after(table: Table, template_xml) -> Table:
    spacer = OxmlElement("w:p")
    new_tbl = deepcopy(template_xml)
    table._tbl.addnext(spacer)
    spacer.addnext(new_tbl)
    return Table(new_tbl, table._parent)


def _fill_wva_detail_table(table: Table, severity: str, group, empty: str, colors: dict[str, str], colorize: bool):
    risk_text = SEVERITY_TC[severity]
    name = empty
    endpoints = empty
    solution = empty
    if group is not None:
        name = group["name"] or empty
        endpoints = "\n".join(sorted({x.endpoint for x in group["items"]}, key=natural_key)) or empty
        solution = group["solution"] or f"請依原廠公告與安全最佳實務修正「{name}」，完成後執行複測。"

    # Supplied template layout: row 1 risk/name, row 3 target, row 5 solution.
    if len(table.rows) > 1 and len(table.rows[1].cells) >= 2:
        set_cell_text(table.rows[1].cells[0], risk_text)
        set_cell_text(table.rows[1].cells[1], name)
        if colorize:
            _set_row_font_color(table.rows[1], colors.get(severity, "000000"))
            _color_name_cell(table.rows[1].cells[1], name, severity, colors)
    if len(table.rows) > 3:
        set_cell_text(table.rows[3].cells[0], endpoints)
    if len(table.rows) > 5:
        set_cell_text(table.rows[5].cells[0], solution)
        if group is not None:
            color_terms_in_cell(table.rows[5].cells[0], {name: colors.get(severity, "000000")})


def _fill_result_details(doc, data, cfg, colors):
    """Fill WVA chapter 4 with one physically separate table per vulnerability.

    The output order is Critical -> High -> Medium -> Low.  Every adjacent table
    is separated by a blank paragraph so Word does not visually merge tables.
    A severity with no findings still receives one table whose content is N/A.
    """
    tables = _detail_tables(doc)
    if not tables:
        return

    base = tables[0]
    template_xml = deepcopy(base._tbl)
    for table in tables[1:]:
        remove_table(table)

    empty = "N/A"
    colorize = True
    split = True

    if not split:
        groups = data.grouped_vulnerabilities()
        if not groups:
            _fill_wva_detail_table(base, "Critical", None, empty, colors, colorize)
            return
        current = base
        for index, group in enumerate(groups):
            if index > 0:
                current = _clone_separated_after(current, template_xml)
            _fill_wva_detail_table(current, group["severity"], group, empty, colors, colorize)
        return

    current = base
    first = True
    for severity in SEVERITY_SEQUENCE:
        groups = data.grouped_vulnerabilities(severity)
        rows = groups if groups else [None]
        for group in rows:
            if not first:
                current = _clone_separated_after(current, template_xml)
            _fill_wva_detail_table(current, severity, group, empty, colors, colorize)
            first = False


def _fill_appendices(doc, data, cfg):
    empty = "N/A"
    # Four risk-specific "弱點名稱 / URL" tables.
    tables = find_tables(doc, ["弱點名稱", "URL"], max_rows=1)
    colors = _severity_colors(doc)
    for table, sev in zip(tables, SEVERITY_SEQUENCE):
        groups = data.grouped_vulnerabilities(sev)
        rows = []
        for group in groups:
            urls = "\n".join(sorted({x.endpoint for x in group["items"]}, key=natural_key))
            rows.append([f"{group['name']}（共{len(group['items'])}筆弱點）", urls])
        if not rows:
            rows = [[empty, empty]]
        replace_rows(table, rows, 1, 1)
        for row_index, group in enumerate(groups, 1):
            if row_index < len(table.rows):
                _color_name_cell(table.rows[row_index].cells[0], group["name"], sev, colors)

    _fill_affected_systems(doc, data, cfg)


def _wva_target_specs(data, cfg):
    """Return affected-system targets in ProjectSetting order.

    Matching is primarily based on WVA範圍與數量.網站名稱 and the
    掃描結果檔.目標名稱 written into Finding.target_name.  Findings not listed
    in the scope sheet are appended so no scan result is silently omitted.
    """
    specs = []
    seen_keys = set()
    scope = [s for s in cfg.scope if s.report_type.upper() in {"", "AUTO", "WVA"}]
    for index, item in enumerate(scope, 1):
        name = (item.name or item.target or f"目標{index}").strip()
        item_no = (item.item_no or str(index)).strip()
        title = name if name.startswith(f"{item_no}_") else f"{item_no}_{name}"
        keys = {x for x in [name, title, item.target.strip()] if x}
        specs.append({"title": title, "name": name, "target": item.target.strip(), "keys": keys})
        seen_keys.update(keys)

    discovered = sorted({(f.target_name or "").strip() for f in data.findings if (f.target_name or "").strip()}, key=natural_key)
    for name in discovered:
        if name in seen_keys:
            continue
        index = len(specs) + 1
        title = name if name.startswith(f"{index}_") else f"{index}_{name}"
        specs.append({"title": title, "name": name, "target": "", "keys": {name, title}})
        seen_keys.update({name, title})

    if not specs:
        specs.append({"title": "1_N/A", "name": "N/A", "target": "", "keys": set()})
    return specs


def _finding_matches_target(finding, spec) -> bool:
    target_name = (finding.target_name or "").strip()
    target = (finding.target or "").strip()
    keys = spec["keys"]
    # 掃描結果檔已指定「目標名稱」時，以該欄位為唯一分組依據，避免兩個
    # 系統共用相同網域或反向代理主機時被重複歸類。
    if target_name:
        return target_name in keys
    scope_target = spec.get("target", "")
    if scope_target and (scope_target == target or scope_target in target):
        return True
    return False


def _find_affected_system_template(doc):
    """Locate the body block following Heading 2「依據受影響系統」."""
    body = doc.element.body
    children = list(body.iterchildren())
    heading_index = None
    for index, child in enumerate(children):
        if child.tag != qn("w:p"):
            continue
        paragraph = Paragraph(child, doc)
        if norm(paragraph.text) == norm("依據受影響系統"):
            heading_index = index
            break
    if heading_index is None:
        return None

    start = None
    for index in range(heading_index + 1, len(children)):
        child = children[index]
        if child.tag == qn("w:sectPr"):
            break
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, doc)
            if paragraph.style and paragraph.style.name == "Heading 3":
                start = index
                break
    if start is None:
        return None

    end = len(children)
    for index in range(start + 1, len(children)):
        child = children[index]
        if child.tag == qn("w:sectPr"):
            end = index
            break
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, doc)
            if paragraph.style and paragraph.style.name == "Heading 2":
                end = index
                break
    return body, start, end, [deepcopy(x) for x in children[start:end]]


def _group_target_findings(findings, severity: str):
    groups = {}
    for finding in findings:
        if finding.severity != severity:
            continue
        key = (finding.plugin_id, finding.name)
        groups.setdefault(key, []).append(finding)
    return sorted(groups.items(), key=lambda item: natural_key(item[0][1]))


def _affected_system_prototypes(template_elements, doc):
    heading = None
    blank = None
    name_paragraph = None
    url_table = None
    severity_paragraphs = {}
    for element in template_elements:
        if element.tag == qn("w:p"):
            paragraph = Paragraph(element, doc)
            text = norm(paragraph.text)
            if heading is None and paragraph.style and paragraph.style.name == "Heading 3":
                heading = deepcopy(element)
            elif blank is None and not paragraph.text.strip():
                blank = deepcopy(element)
            elif text.startswith(norm("弱點名稱：")) and name_paragraph is None:
                name_paragraph = deepcopy(element)
            else:
                for severity in SEVERITY_SEQUENCE:
                    if text == norm(f"風險等級：{severity}"):
                        severity_paragraphs[severity] = deepcopy(element)
                        break
        elif element.tag == qn("w:tbl") and url_table is None:
            table = Table(element, doc)
            if (len(table.rows) >= 1 and len(table.rows[0].cells) == 1
                    and norm(table.rows[0].cells[0].text) == norm("URL")):
                url_table = deepcopy(element)
    return heading, (blank if blank is not None else OxmlElement("w:p")), severity_paragraphs, name_paragraph, url_table


def _make_paragraph(xml, doc, text: str | None = None, term_colors: dict[str, str] | None = None):
    element = deepcopy(xml) if xml is not None else OxmlElement("w:p")
    paragraph = Paragraph(element, doc)
    if text is not None:
        set_paragraph_text(paragraph, text)
    if term_colors:
        color_terms_in_paragraph(paragraph, term_colors)
    return element


def _make_url_table(xml, doc, urls: list[str], empty: str):
    element = deepcopy(xml)
    table = Table(element, doc)
    replace_rows(table, [[url] for url in urls] or [[empty]], 1, 1)
    return element


def _fill_affected_systems(doc, data, cfg):
    """Generate one independent name/URL block for every affected weakness.

    Structure: target -> severity -> vulnerability name -> URL table.  A blank
    paragraph is inserted between vulnerability tables so Word never merges
    adjacent blocks.  Empty severity sections retain a single N/A block.
    """
    located = _find_affected_system_template(doc)
    if not located:
        return
    body, start, end, template_elements = located
    empty = "N/A"
    colors = _severity_colors(doc)
    specs = _wva_target_specs(data, cfg)
    heading_xml, blank_xml, severity_xml, name_xml, url_xml = _affected_system_prototypes(template_elements, doc)
    if heading_xml is None or name_xml is None or url_xml is None:
        return

    original_children = list(body.iterchildren())
    insertion_anchor = original_children[end] if end < len(original_children) else None
    for child in original_children[start:end]:
        body.remove(child)

    output_elements = []
    for spec in specs:
        output_elements.append(_make_paragraph(heading_xml, doc, spec["title"]))
        output_elements.append(_make_paragraph(blank_xml, doc))
        target_findings = [finding for finding in data.findings if _finding_matches_target(finding, spec)]
        for severity in SEVERITY_SEQUENCE:
            sev_template = severity_xml.get(severity)
            output_elements.append(_make_paragraph(sev_template, doc, f"風險等級：{severity}"))
            groups = _group_target_findings(target_findings, severity)
            if not groups:
                output_elements.append(_make_paragraph(name_xml, doc, f"弱點名稱：{empty}"))
                output_elements.append(_make_url_table(url_xml, doc, [], empty))
                output_elements.append(_make_paragraph(blank_xml, doc))
                continue
            for (_plugin_id, name), group_findings in groups:
                urls = sorted({finding.endpoint for finding in group_findings if finding.endpoint}, key=natural_key)
                output_elements.append(_make_paragraph(
                    name_xml, doc, f"弱點名稱：{name or empty}",
                    {name: colors.get(severity, "000000")} if name else None,
                ))
                output_elements.append(_make_url_table(url_xml, doc, urls, empty))
                output_elements.append(_make_paragraph(blank_xml, doc))

    for element in output_elements:
        if insertion_anchor is None:
            body.append(element)
        else:
            insertion_anchor.addprevious(element)


def generate_wva(template: Path, output: Path, data: ReportData, cfg: ProjectConfig):
    doc = Document(template)
    colors = _severity_colors(doc)
    _fill_common(doc, data, cfg, colors)
    _fill_result_details(doc, data, cfg, colors)
    _fill_appendices(doc, data, cfg)
    _color_unique_vulnerability_names(doc, data, colors)
    underline_confidentiality_names(doc, str(cfg.get_for("WVA", "CustomerName", "")))
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    patch_docx_package(
        output,
        cfg.yes("RemoveTemplateHighlight", True),
        cfg.yes("UpdateFieldsOnOpen", True),
        latin_font="Times New Roman",
        east_asia_font="標楷體",
    )
