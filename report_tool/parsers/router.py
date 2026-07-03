from __future__ import annotations
import csv
from pathlib import Path
from ..models import ParseResult, ProjectConfig
from .nessus import parse_nessus_csv, parse_nessus_xml
from .appscan import parse_appscan_xml
from .generic import parse_normalized_csv


def _detect_csv(path: Path) -> str:
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        headers = set(next(csv.reader(f), []))
    if {"Plugin ID", "Risk", "Host", "Name"} <= headers: return "NESSUS_CSV"
    if {"Plugin", "Plugin Name", "Severity", "TargetUrl"} <= headers: return "NORMALIZED_CSV"
    return "UNKNOWN"


def _detect_xml(path: Path) -> str:
    head = path.read_bytes()[:4096].lower()
    if b"nessusclientdata_v2" in head: return "NESSUS"
    if b"xml-report" in head or b"appscan" in head: return "APPSCAN"
    return "UNKNOWN"


def parse_scan_files(cfg: ProjectConfig, requested_type: str = "AUTO") -> ParseResult:
    merged = ParseResult()
    for item in cfg.scan_files:
        if not item.enabled: continue
        if requested_type != "AUTO" and item.report_type.upper() not in {"", "AUTO", requested_type.upper()}:
            continue
        path = Path(item.filename)
        if not path.is_absolute():
            path = cfg.input_dir / path
        if not path.exists():
            merged.warnings.append(f"找不到掃描結果檔：{path}")
            continue
        source = item.source_type.upper()
        if source == "AUTO":
            if path.suffix.lower() == ".nessus": source = "NESSUS"
            elif path.suffix.lower() == ".csv": source = _detect_csv(path)
            elif path.suffix.lower() == ".xml": source = _detect_xml(path)
        if source in {"NESSUS", "NESSUS_XML"}: result = parse_nessus_xml(path, item.target_name)
        elif source == "NESSUS_CSV": result = parse_nessus_csv(path, item.target_name)
        elif source in {"APPSCAN", "APPSCAN_XML"}: result = parse_appscan_xml(path, item.target_name)
        elif source == "NORMALIZED_CSV": result = parse_normalized_csv(path, item.target_name)
        else:
            merged.warnings.append(f"無法辨識輸入格式：{path.name}")
            continue
        merged.findings.extend(result.findings)
        merged.discovered_targets.update(result.discovered_targets)
        merged.warnings.extend(result.warnings)
    return merged
