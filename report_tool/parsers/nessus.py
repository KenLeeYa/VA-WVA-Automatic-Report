from __future__ import annotations
import csv
from pathlib import Path
from lxml import etree
from ..models import Finding, ParseResult, normalize_severity


def _float(v) -> float:
    try: return float(str(v or "0").strip())
    except Exception: return 0.0


def _truthy(v) -> bool:
    return str(v or "").strip().lower() not in {"", "0", "false", "no", "none", "nan"}


def parse_nessus_csv(path: Path, target_name: str = "") -> ParseResult:
    result = ParseResult()
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.DictReader(f)
        required = {"Plugin ID", "Risk", "Host", "Name"}
        if not required.issubset(set(reader.fieldnames or [])):
            raise ValueError(f"不是 Nessus CSV 或缺少欄位：{path.name}")
        for row in reader:
            host = str(row.get("Host") or "").strip()
            if host: result.discovered_targets.add(host)
            sev = normalize_severity(row.get("Risk"))
            if sev == "None": continue
            result.findings.append(Finding(
                plugin_id=str(row.get("Plugin ID") or "").strip(),
                name=str(row.get("Name") or "").strip(), severity=sev,
                target=host, target_name=target_name or host,
                protocol=str(row.get("Protocol") or "").strip(),
                port=str(row.get("Port") or "").strip(),
                description=str(row.get("Description") or "").strip(),
                solution=str(row.get("Solution") or "").strip(),
                cvss=max(_float(row.get("CVSS v4.0 Base Score")), _float(row.get("CVSS v3.0 Base Score")), _float(row.get("CVSS v2.0 Base Score"))),
                vpr=_float(row.get("VPR Score")),
                exploitable=any(_truthy(row.get(k)) for k in ("Metasploit", "Core Impact", "CANVAS")),
                source_file=path.name,
            ))
    return result


def parse_nessus_xml(path: Path, target_name: str = "") -> ParseResult:
    result = ParseResult()
    current_host = ""
    for event, elem in etree.iterparse(str(path), events=("start", "end"), recover=True, huge_tree=True):
        tag = etree.QName(elem).localname
        if event == "start" and tag == "ReportHost":
            current_host = str(elem.get("name") or "").strip()
            if current_host: result.discovered_targets.add(current_host)
        elif event == "end" and tag == "ReportItem":
            sev = normalize_severity(elem.get("severity"))
            if sev != "None":
                def child(name):
                    n = elem.find(name)
                    return "" if n is None else "".join(n.itertext()).strip()
                result.findings.append(Finding(
                    plugin_id=str(elem.get("pluginID") or "").strip(),
                    name=str(elem.get("pluginName") or "").strip(), severity=sev,
                    target=current_host, target_name=target_name or current_host,
                    protocol=str(elem.get("protocol") or "").strip(), port=str(elem.get("port") or "").strip(),
                    description=child("description"), solution=child("solution"),
                    cvss=max(_float(child("cvss4_base_score")), _float(child("cvss3_base_score")), _float(child("cvss_base_score"))),
                    vpr=_float(child("vpr_score")),
                    exploitable=any(_truthy(child(k)) for k in ("metasploit_name", "canvas_package", "core_name")),
                    source_file=path.name,
                ))
            elem.clear()
            while elem.getprevious() is not None:
                del elem.getparent()[0]
        elif event == "end" and tag == "ReportHost":
            current_host = ""
            elem.clear()
    return result
