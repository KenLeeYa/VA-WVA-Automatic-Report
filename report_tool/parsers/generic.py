from __future__ import annotations
import csv
from pathlib import Path
from ..models import Finding, ParseResult, normalize_severity


def parse_normalized_csv(path: Path, target_name: str = "") -> ParseResult:
    result = ParseResult()
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.DictReader(f)
        fields = set(reader.fieldnames or [])
        if not ({"Plugin", "Plugin Name", "Severity", "TargetUrl"} <= fields):
            raise ValueError(f"無法辨識 CSV 格式：{path.name}")
        for row in reader:
            target = str(row.get("TargetUrl") or "").strip()
            if target: result.discovered_targets.add(target)
            sev = normalize_severity(row.get("Severity"))
            if sev == "None": continue
            result.findings.append(Finding(
                plugin_id=str(row.get("Plugin") or "").strip(),
                name=str(row.get("Plugin Name") or "").strip(), severity=sev,
                target=target, target_name=str(row.get("TargetName") or target_name or "").strip(),
                protocol=str(row.get("Protocol") or "").strip(), port=str(row.get("Port") or "").strip(),
                description=str(row.get("Description") or "").strip(), solution=str(row.get("Solution") or "").strip(),
                source_file=path.name,
            ))
    return result
