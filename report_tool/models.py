from __future__ import annotations
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

SEVERITY_ORDER = {"Critical": 4, "High": 3, "Medium": 2, "Low": 1, "None": 0}
SEVERITY_TC = {"Critical": "嚴重", "High": "高", "Medium": "中", "Low": "低", "None": "參考"}


def normalize_severity(value: Any) -> str:
    s = str(value or "").strip().lower()
    mapping = {
        "critical": "Critical", "嚴重": "Critical", "4": "Critical",
        "high": "High", "高": "High", "3": "High",
        "medium": "Medium", "中": "Medium", "2": "Medium",
        "low": "Low", "低": "Low", "1": "Low",
        "none": "None", "info": "None", "informational": "None", "參考": "None", "0": "None",
    }
    return mapping.get(s, "None")


@dataclass(slots=True)
class Finding:
    plugin_id: str
    name: str
    severity: str
    target: str
    target_name: str = ""
    protocol: str = ""
    port: str = ""
    description: str = ""
    solution: str = ""
    cvss: float = 0.0
    vpr: float = 0.0
    exploitable: bool = False
    source_file: str = ""

    @property
    def endpoint(self) -> str:
        proto = self.protocol.upper().strip()
        if self.port and self.port not in {"nan", "None"}:
            return f"{self.target}:{self.port}" + (f"({proto})" if proto else "")
        return self.target


@dataclass(slots=True)
class ScanFile:
    enabled: bool
    report_type: str
    filename: str
    target_name: str = ""
    target_unit: str = ""
    source_type: str = "AUTO"


@dataclass(slots=True)
class ReportVersion:
    enabled: bool
    report_type: str
    date: str
    version: str
    notes: str


@dataclass(slots=True)
class ScopeItem:
    item_no: str
    report_type: str
    unit: str
    name: str
    target: str
    service_mode: str
    service_type: str = ""


@dataclass(slots=True)
class ProjectConfig:
    setting_path: Path
    project_root: Path
    params: dict[str, Any] = field(default_factory=dict)
    scan_files: list[ScanFile] = field(default_factory=list)
    versions: list[ReportVersion] = field(default_factory=list)
    scope: list[ScopeItem] = field(default_factory=list)
    va_hosts: list[ScopeItem] = field(default_factory=list)
    schedule: list[list[str]] = field(default_factory=list)
    members: list[list[str]] = field(default_factory=list)
    overrides: list[dict[str, str]] = field(default_factory=list)

    def get(self, key: str, default: Any = "") -> Any:
        value = self.params.get(key, default)
        return default if value is None else value

    def get_for(self, report_type: str, key: str, default: Any = "") -> Any:
        specific = f"{report_type.upper()}{key}"
        if specific in self.params and self.params[specific] not in (None, ""):
            return self.params[specific]
        return self.get(key, default)

    def yes(self, key: str, default: bool = False) -> bool:
        raw = str(self.get(key, "Y" if default else "N")).strip().upper()
        return raw in {"Y", "YES", "TRUE", "1", "是", "啟用"}

    def report_enabled(self, report_type: str) -> bool:
        return self.yes(f"Generate{report_type.upper()}", True)

    def version_rows(self, report_type: str) -> list[list[str]]:
        rt = report_type.upper()
        rows = []
        for item in self.versions:
            item_type = (item.report_type or "AUTO").upper()
            if item.enabled and item_type in {"", "AUTO", rt}:
                rows.append([item.date, item.version, item.notes])
        return rows

    @property
    def input_dir(self) -> Path:
        return self.project_root / str(self.get("InputFolder", "Projects/Input"))

    @property
    def output_dir(self) -> Path:
        return self.project_root / str(self.get("OutputFolder", "Projects/Output"))

    @property
    def temp_dir(self) -> Path:
        return self.project_root / str(self.get("TempFolder", "Projects/Temp"))


@dataclass(slots=True)
class ParseResult:
    findings: list[Finding] = field(default_factory=list)
    discovered_targets: set[str] = field(default_factory=set)
    warnings: list[str] = field(default_factory=list)
