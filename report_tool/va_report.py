from __future__ import annotations
import re
from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from .analyzer import ReportData, natural_key
from .models import ProjectConfig, SEVERITY_TC, SEVERITY_ORDER
from .docx_utils import (
    all_paragraphs, find_table, find_tables, norm, replace_macros, replace_rows,
    replace_rows_preserve_templates, set_paragraph_text, fill_detail_table,
    remove_table, patch_docx_package, underline_confidentiality_names,
    apply_table_font_families, set_cell_text, color_terms_in_paragraph, color_terms_in_cell,
)
from .localization import localize_va_findings, vulnerability_category


def pct(n,d): return "0.00%" if not d else f"{n/d:.2%}"


def _remove_stray_table3_prefix(doc):
    """Remove the accidental ``a`` before the Table 3 caption and cached TOF entry."""
    for paragraph in all_paragraphs(doc):
        text_nodes = paragraph._p.xpath('.//w:t')
        full = ''.join(node.text or '' for node in text_nodes)
        if not re.match(r"^a表\s*3：弱點掃描範圍列表", full):
            continue
        for node in text_nodes:
            value = node.text or ''
            if value:
                if value.startswith('a'):
                    node.text = value[1:]
                break


def _first_rgb(cell) -> str | None:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.text.strip() and run.font.color.rgb:
                return str(run.font.color.rgb)
    return None


def _va_severity_colors(doc) -> dict[str, str]:
    colors = {"Critical": "FF0000", "High": "ED7D31", "Medium": "0000FF", "Low": "008000"}
    table = find_table(doc, ["項次", "IP", "嚴重", "高", "中", "低", "弱點總數"], max_rows=1)
    if not table or not table.rows:
        return colors
    header = [norm(cell.text) for cell in table.rows[0].cells]
    for severity, label in [("Critical", "嚴重"), ("High", "高"), ("Medium", "中"), ("Low", "低")]:
        try:
            index = header.index(norm(label))
        except ValueError:
            continue
        color = _first_rgb(table.rows[0].cells[index])
        if color:
            colors[severity] = color
    return colors


def _set_cell_font_color(cell, color_hex: str):
    color = RGBColor.from_string(color_hex)
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = color


def _color_name_cell(cell, name: str, severity: str, colors: dict[str, str]):
    if name:
        color_terms_in_cell(cell, {name: colors.get(severity, "000000")})


def _color_unique_vulnerability_names(doc, data, colors: dict[str, str]):
    """Color every unambiguous vulnerability-name occurrence in the report.

    Names used by more than one severity are handled by the context-specific
    table/paragraph coloring functions and are intentionally excluded here.
    """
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
    if not term_colors:
        return
    for paragraph in all_paragraphs(doc):
        color_terms_in_paragraph(paragraph, term_colors)


def _format_member_duties_left(doc):
    table = find_table(doc, ["組別", "姓名", "工作職掌"], max_rows=1)
    if not table:
        return
    for row in table.rows[1:]:
        if len(row.cells) < 3:
            continue
        for paragraph in row.cells[2].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _format_detail_tables(doc):
    sections, _anchors = _detail_sections(doc)
    for table in [item for tables in sections.values() for item in tables]:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                    paragraph.paragraph_format.line_spacing = Pt(24)
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)


def _replace_highlighted_run_text(doc, old_text: str, new_text: str):
    """Replace an exact yellow-highlighted run only.

    The supplied VA template uses the generic customer text ``股份有限公司``.
    A global text replacement would also corrupt the fixed vendor name
    ``數聯資安股份有限公司``. Restricting the operation to highlighted runs keeps
    all non-highlighted fixed template content unchanged.
    """
    if not old_text or not new_text:
        return
    for paragraph in all_paragraphs(doc):
        for run in paragraph.runs:
            if run.text == old_text and run._r.xpath('./w:rPr/w:highlight'):
                run.text = new_text


def _replace_va_highlighted_paragraphs(doc, data: ReportData, cfg: ProjectConfig):
    counts=data.counts
    customer_name=str(cfg.get_for("VA","CustomerName","") or "")
    title_date=str(cfg.get_for("VA","TitleDate","") or "")

    # Only macro tokens are replaced globally. Literal values from the newly
    # supplied VA template are replaced only where the template marks them in
    # yellow, so fixed wording and the vendor company name remain untouched.
    replace_macros(doc,{
        "{CustomerName}":customer_name,
        "{ProjectName}":str(cfg.get_for("VA","ProjectName","")),
        "{TitleDate}":title_date,
        "{TitleName}":str(cfg.get_for("VA","TitleName","")),
    })
    _replace_highlighted_run_text(doc,"股份有限公司",customer_name)

    for p in all_paragraphs(doc):
        t=p.text
        # Cover date in the supplied template is a Chinese ROC date paragraph
        # with the month highlighted. Replace the complete date value while
        # retaining the paragraph style and layout.
        if title_date and re.fullmatch(r"中華民國.+年.+月",t.strip()) and p._p.xpath('./w:r/w:rPr/w:highlight'):
            set_paragraph_text(p,title_date)
        elif "系統弱點掃描服務範圍數量或網段如表" in t:
            set_paragraph_text(p, re.sub(r"共\s*\d+\s*個\s*IP，另有\s*\d+\s*台設備無法連線", f"共 {len(data.all_targets)} 個 IP，另有 {int(cfg.get('FailedHostCount',0) or 0)} 台設備無法連線", t))
        elif re.match(r"本次檢測標的共\d+組IP",t): set_paragraph_text(p,f"本次檢測標的共{len(data.all_targets)}組IP。")
        elif re.match(r"其中含有弱點之標的共\d+個IP",t): set_paragraph_text(p,f"其中含有弱點之標的共{len({f.target for f in data.findings})}個IP。")
        elif t.startswith("共有") and "個嚴重風險" in t:
            set_paragraph_text(p,f"共有{counts['Critical']}個嚴重風險、{counts['High']}個高風險、{counts['Medium']}個中風險、{counts['Low']}個低風險。")


def _fill_version(doc,cfg):
    t=find_table(doc,["日期","版次","說明"],max_rows=1)
    rows=cfg.version_rows("VA")
    if t and rows: replace_rows(t,rows,1,1)


def _fill_summary(doc,data,cfg):
    c=data.counts
    t=find_table(doc,["項目","執行時間","嚴重","高","中","低","總計"],max_rows=1)
    if t: replace_rows(t,[[str(cfg.get_for("VA","SummaryItem","本次掃描")),str(cfg.get_for("VA","ExecuteDate","")),c['Critical'],c['High'],c['Medium'],c['Low'],data.total]],1,1)
    t=find_table(doc,["工作項目","執行時程","交付文件"],max_rows=1)
    if t and cfg.schedule: replace_rows_preserve_templates(t,cfg.schedule,1)


def _fill_members(doc, cfg):
    table = find_table(doc, ["組別", "姓名", "工作職掌"], max_rows=1)
    if table and cfg.members:
        replace_rows(table, cfg.members, 1, 1)
    _format_member_duties_left(doc)


def _scope_rows(data,cfg,template_table=None):
    # 1. VA主機清單為最高優先來源。
    configured = list(cfg.va_hosts) if cfg.yes("UseVAHostList", True) and cfg.va_hosts else []
    # 2. 相容舊版：舊版服務範圍與數量中報告類型為 VA/AUTO。
    if not configured:
        configured = [s for s in cfg.scope if s.report_type.upper() in {"","AUTO","VA"}]
    if configured:
        rows=[]; used=set()
        for i,item in enumerate(configured,1):
            target=str(item.target or "").strip()
            if not target or target in used:
                continue
            used.add(target)
            rows.append([item.item_no or i,item.name or "",target,item.service_mode or str(cfg.get("DefaultServiceMode","到場服務"))])
        if cfg.yes("AppendDiscoveredVAHosts", False):
            for target in data.all_targets:
                if target not in used:
                    rows.append([len(rows)+1,"",target,str(cfg.get("DefaultServiceMode","到場服務"))])
                    used.add(target)
        return rows
    # 3. 未設定時，沿用範本內既有用途與服務方式，再附加掃描新增目標。
    existing=[]; used=set()
    if template_table is not None:
        known=set(data.all_targets)
        for row in template_table.rows[1:]:
            if len(row.cells)<4: continue
            target=row.cells[2].text.strip()
            if target and target in known and target not in used:
                existing.append([len(existing)+1,row.cells[1].text.strip(),target,row.cells[3].text.strip() or str(cfg.get("DefaultServiceMode","到場服務"))])
                used.add(target)
    for target in data.all_targets:
        if target not in used:
            existing.append([len(existing)+1,"",target,str(cfg.get("DefaultServiceMode","到場服務"))])
    return existing


def _fill_scope(doc,data,cfg):
    t=find_table(doc,["項次","用途","IP/網段","服務方式"],max_rows=1)
    if t:
        rows=_scope_rows(data,cfg,t)
        empty="N/A"
        replace_rows(t,rows or [[empty,empty,empty,empty]],1,1)


def _fill_core_tables(doc,data,cfg):
    c=data.counts; total=data.total; empty="N/A"
    def na(cols): return [[empty for _ in range(cols)]]
    # Host counts
    t=find_table(doc,["項次","IP","嚴重","高","中","低","弱點總數"],max_rows=1)
    rows=[]
    for i,r in enumerate(data.host_counts(),1): rows.append([i,r['target'],r['Critical'],r['High'],r['Medium'],r['Low'],r['total']])
    if rows:
        rows.append(["總計","",c['Critical'],c['High'],c['Medium'],c['Low'],total])
    if t: replace_rows(t,rows or na(7),1,1)
    # Table 6: vulnerability/IP mapping, ordered by severity then count/name.
    t=find_table(doc,["項次","風險等級","弱點編號","弱點名稱","IP"],max_rows=1)
    rows=[]
    for i,g in enumerate(data.grouped_vulnerabilities(),1):
        endpoints=sorted({x.endpoint for x in g['items']},key=natural_key)
        rows.append([i,SEVERITY_TC[g['severity']],g['plugin_id'],g['name'],"、".join(endpoints)])
    if t:
        replace_rows(t,rows or na(5),1,1)
        colors = _va_severity_colors(doc)
        for row_index, group in enumerate(data.grouped_vulnerabilities(), 1):
            if row_index < len(t.rows) and len(t.rows[row_index].cells) > 3:
                _set_cell_font_color(t.rows[row_index].cells[1], colors.get(group["severity"], "000000"))
                _color_name_cell(t.rows[row_index].cells[3], group["name"], group["severity"], colors)
        if not rows and len(t.rows)>1:
            for cell in t.rows[1].cells:
                for paragraph in cell.paragraphs:
                    paragraph.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.font.size=Pt(14)
    # risk distribution
    t=find_table(doc,["風險等級","數量","百分比"],max_rows=1)
    if t:
        rows=[[SEVERITY_TC[s],c[s],pct(c[s],total)] for s in ["Critical","High","Medium","Low"]]+[["總計",total,"100.00%" if total else "0.00%"]]
        replace_rows(t,rows,1,1)
    # top hosts
    t=find_table(doc,["No.","主機IP","數量","百分比"],max_rows=1)
    if t:
        rows=[[i,r['target'],r['total'],pct(r['total'],total)] for i,r in enumerate([x for x in data.host_counts() if x['total']>0][:10],1)]
        replace_rows(t,rows or na(4),1,1)
    # top host risk
    t=find_table(doc,["No.","主機IP","最高風險","最高VPR分數"],max_rows=1)
    if t:
        ranked=[]
        for target in {f.target for f in data.findings}:
            fs=[f for f in data.findings if f.target==target]
            highest=max(fs,key=lambda f:SEVERITY_ORDER[f.severity]).severity
            ranked.append((target,highest,max([f.vpr for f in fs] or [0]),len(fs)))
        ranked.sort(key=lambda x:(-SEVERITY_ORDER[x[1]],-x[2],-x[3],natural_key(x[0])))
        rows=[[i,target,SEVERITY_TC[highest],vpr or ""] for i,(target,highest,vpr,_count) in enumerate(ranked[:10],1)]
        replace_rows(t,rows or na(4),1,1)
    # top overall then four severity tables
    top_tables=find_tables(doc,["No.","風險","弱點編號","弱點名稱","數量","百分比","可利用"],max_rows=1)
    group_sets=[data.grouped_vulnerabilities()]+[data.grouped_vulnerabilities(s) for s in ["Critical","High","Medium","Low"]]
    colors = _va_severity_colors(doc)
    for table,groups in zip(top_tables,group_sets):
        selected = groups[:10]
        denom=total if groups is group_sets[0] else sum(len(g['items']) for g in groups)
        rows=[[i,SEVERITY_TC[g['severity']],g['plugin_id'],g['name'],len(g['items']),pct(len(g['items']),denom),"是" if g['exploitable'] else "否"] for i,g in enumerate(selected,1)]
        replace_rows(table,rows or na(7),1,1)
        for row_index, group in enumerate(selected, 1):
            if row_index < len(table.rows) and len(table.rows[row_index].cells) > 3:
                _color_name_cell(table.rows[row_index].cells[3], group["name"], group["severity"], colors)
    # vulnerability statistics
    t=find_table(doc,["項次","風險等級","弱點編號","弱點名稱","數量"],max_rows=1)
    if t:
        groups = data.grouped_vulnerabilities()
        rows=[[i,SEVERITY_TC[g['severity']],g['plugin_id'],g['name'],len(g['items'])] for i,g in enumerate(groups,1)]
        replace_rows(t,rows or na(5),1,1)
        for row_index, group in enumerate(groups, 1):
            if row_index < len(t.rows) and len(t.rows[row_index].cells) > 3:
                _color_name_cell(t.rows[row_index].cells[3], group["name"], group["severity"], colors)


def _apply_template_text_overrides(doc,data):
    """Use the Chinese text already stored in the VA template as a built-in dictionary."""
    mapping={}
    wanted=[norm(x) for x in ["弱點名稱","弱點編號","弱點說明","修補建議","IP清單"]]
    for t in doc.tables:
        labels=[norm(r.cells[0].text) for r in t.rows if r.cells]
        if len(t.rows)==5 and labels[:5]==wanted and len(t.rows[0].cells)>1:
            pid=t.rows[1].cells[1].text.strip()
            if pid:
                mapping[pid]=(t.rows[0].cells[1].text.strip(),t.rows[2].cells[1].text.strip(),t.rows[3].cells[1].text.strip())
    for f in data.findings:
        if f.plugin_id in mapping:
            name,desc,solution=mapping[f.plugin_id]
            if name and re.search(r"[\u3400-\u9fff]", name) and not re.search(r"[\u3400-\u9fff]", f.name):
                f.name=name
            if desc and re.search(r"[\u3400-\u9fff]", desc) and not re.search(r"[\u3400-\u9fff]", f.description):
                f.description=desc
            if solution and re.search(r"[\u3400-\u9fff]", solution) and not re.search(r"[\u3400-\u9fff]", f.solution):
                f.solution=solution


def _detail_signature(table):
    labels=[norm(r.cells[0].text) for r in table.rows if r.cells]
    return len(table.rows)==5 and labels[:5]==[norm(x) for x in ["弱點名稱","弱點編號","弱點說明","修補建議","IP清單"]]


def _detail_sections(doc):
    """Return detail tables and caption anchors grouped by severity using document order."""
    sections={s:[] for s in ["Critical","High","Medium","Low"]}
    anchors={s:None for s in sections}
    current=None
    markers={
        "Critical":["嚴重風險等級改善建議","表15：嚴重風險等級改善建議列表"],
        "High":["高風險等級改善建議","表16：高風險等級改善建議列表"],
        "Medium":["中風險等級改善建議","表17：中風險等級改善建議列表"],
        "Low":["低風險等級改善建議","表18：低風險等級改善建議列表"],
    }
    for child in doc.element.body.iterchildren():
        if isinstance(child,CT_P):
            p=Paragraph(child,doc)
            text=norm(p.text)
            for sev,words in markers.items():
                if any(norm(w) in text for w in words):
                    current=sev
                    anchors[sev]=p
                    break
        elif isinstance(child,CT_Tbl):
            table=Table(child,doc)
            if current and _detail_signature(table):
                sections[current].append(table)
    return sections,anchors


def _clone_separated_after(table, template_xml):
    spacer=OxmlElement("w:p")
    new_tbl=deepcopy(template_xml)
    table._tbl.addnext(spacer)
    spacer.addnext(new_tbl)
    return Table(new_tbl,table._parent)


def _insert_table_after_paragraph(paragraph, template_xml):
    new_tbl=deepcopy(template_xml)
    paragraph._p.addnext(new_tbl)
    return Table(new_tbl,paragraph._parent)


def _detail_values(g,empty):
    if g is None:
        return [empty,empty,empty,empty,empty]
    desc=g['description'] or f"掃描結果顯示受影響主機存在「{g['name']}」問題，風險等級為{SEVERITY_TC[g['severity']]}。建議依風險等級排定修補時程。"
    sol=g['solution'] or f"請依原廠安全公告與最佳實務修正「{g['name']}」，完成後重新掃描確認已改善。"
    endpoints="、".join(sorted({x.endpoint for x in g['items']},key=natural_key)) or empty
    return [g['name'] or empty,g['plugin_id'] or empty,desc or empty,sol or empty,endpoints]


def _fill_details(doc,data,cfg):
    sections,anchors=_detail_sections(doc)
    all_existing=[t for tables in sections.values() for t in tables]
    if not all_existing:
        return
    template_xml=deepcopy(all_existing[0]._tbl)
    empty="N/A"
    colors = _va_severity_colors(doc)
    for severity in ["Critical","High","Medium","Low"]:
        existing=sections[severity]
        if existing:
            base=existing[0]
            for table in existing[1:]:
                remove_table(table)
        elif anchors.get(severity) is not None:
            base=_insert_table_after_paragraph(anchors[severity],template_xml)
        else:
            continue
        groups=data.grouped_vulnerabilities(severity)
        if not groups:
            fill_detail_table(base,_detail_values(None,empty))
            continue
        current=base
        for index,g in enumerate(groups):
            if index>0:
                current=_clone_separated_after(current,template_xml)
            fill_detail_table(current,_detail_values(g,empty))
            name = g["name"] or empty
            color_map = {name: colors.get(severity, "000000")}
            for row_index in (0, 2, 3):
                if row_index < len(current.rows) and len(current.rows[row_index].cells) > 1:
                    color_terms_in_cell(current.rows[row_index].cells[1], color_map)


def _category_reason(groups) -> str:
    categories = {vulnerability_category(group["name"]) for group in groups}
    phrases = []
    if "lifecycle" in categories:
        phrases.append("作業系統、資料庫、中介軟體或設備版本老舊、低於安全基準或已停止支援")
    if "code_execution" in categories:
        phrases.append("程式或通訊協定實作存在記憶體處理、輸入驗證或權限控管缺陷")
    if "access_control" in categories:
        phrases.append("遠端服務認證、預設設定、危險功能或存取控制未妥善限制")
    if "crypto" in categories:
        phrases.append("加密協定、加密套件、憑證或遠端連線安全設定不當")
    if "dos" in categories:
        phrases.append("服務可能被特製封包、大量請求或反射流量耗盡資源")
    if "information" in categories:
        phrases.append("非必要服務或資訊回應暴露系統與網路環境細節")
    if not phrases:
        phrases.append("版本管理、安全組態與存取權限未完全符合安全基準")
    return "；".join(phrases)


def _top_group_names(groups, limit: int = 6) -> str:
    names = [group["name"] for group in groups[:limit] if group.get("name")]
    return "、".join(names) if names else "N/A"


def _fill_root_cause(doc,data):
    table=find_table(doc,["項目","根因分析說明"],max_rows=1)
    if not table or len(table.rows)<4:
        return

    colors = _va_severity_colors(doc)
    cause_lines=[]
    cause_name_colors={}
    improve_lines=[]
    mitigate_lines=[]
    improve_by_severity={
        "Critical":"立即確認受影響主機與業務衝擊，優先升級、套用修補程式或停用高風險服務；修正後應立即複測。",
        "High":"於最近維護窗口完成版本更新、權限與服務設定強化，並限制高風險服務僅允許必要來源存取。",
        "Medium":"依弱點類型分批完成加密、憑證、遠端服務與系統組態強化，納入例行修補與複測追蹤。",
        "Low":"納入安全基準與生命週期管理，關閉非必要資訊回應與弱式演算法，並於例行維護時完成改善。",
    }
    mitigate_by_severity={
        "Critical":"修補前先隔離或下線受影響服務，以防火牆、ACL、網路分區及 EDR／IPS 阻擋非必要連線並加強告警。",
        "High":"限制管理介面、資料庫、SMB、RDP、VNC、SNMP 等服務來源，停用預設帳密與未經驗證存取，持續監控異常連線。",
        "Medium":"停用舊版 SSL／TLS、弱式 Cipher 與非必要通訊協定；暫時無法調整時，以來源限制、流量監控及例外核准降低曝險。",
        "Low":"透過網路邊界過濾、服務最小化、日誌留存與定期盤點降低資訊揭露，並建立後續改善期限。",
    }
    for severity in ["Critical","High","Medium","Low"]:
        groups=data.grouped_vulnerabilities(severity)
        count=sum(len(group["items"]) for group in groups)
        hosts=len({item.target for group in groups for item in group["items"]})
        label=SEVERITY_TC[severity]
        cause_lines.append(
            f"• {label}風險：共 {count} 筆、{len(groups)} 類，影響 {hosts} 個 IP。主要弱點包括：{_top_group_names(groups)}。綜合原因為{_category_reason(groups)}。"
        )
        for group in groups[:6]:
            if group.get("name"):
                cause_name_colors[group["name"]] = colors.get(severity, "000000")
        improve_lines.append(f"• {label}風險：{improve_by_severity[severity]}")
        mitigate_lines.append(f"• {label}風險：{mitigate_by_severity[severity]}")

    for row_index,(row,text) in enumerate(zip(table.rows[1:4],["\n".join(cause_lines),"\n".join(improve_lines),"\n".join(mitigate_lines)])):
        if len(row.cells)>1:
            set_cell_text(row.cells[1],text)
            for paragraph in row.cells[1].paragraphs:
                paragraph.alignment=WD_ALIGN_PARAGRAPH.LEFT
                if row_index == 0:
                    color_terms_in_paragraph(paragraph, cause_name_colors)



def generate_va(template: Path, output: Path, data: ReportData, cfg: ProjectConfig):
    doc=Document(template)
    _remove_stray_table3_prefix(doc)
    _apply_template_text_overrides(doc,data)
    localize_va_findings(data.findings)
    _replace_va_highlighted_paragraphs(doc,data,cfg)
    _fill_version(doc,cfg); _fill_summary(doc,data,cfg); _fill_scope(doc,data,cfg); _fill_members(doc,cfg)
    _fill_core_tables(doc,data,cfg); _fill_details(doc,data,cfg); _fill_root_cause(doc,data)
    _format_detail_tables(doc)
    apply_table_font_families(doc, "Times New Roman", "標楷體", 14)
    _color_unique_vulnerability_names(doc, data, _va_severity_colors(doc))
    underline_confidentiality_names(doc, str(cfg.get_for("VA", "CustomerName", "")))
    output.parent.mkdir(parents=True,exist_ok=True); doc.save(output)
    patch_docx_package(output,cfg.yes("RemoveTemplateHighlight",True),cfg.yes("UpdateFieldsOnOpen",True))
