from __future__ import annotations
from pathlib import Path
from typing import Any
from datetime import date, datetime
import re
from openpyxl import load_workbook
from .models import ProjectConfig, ScanFile, ReportVersion, ScopeItem


def _s(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y/%m/%d")
    if isinstance(v, date):
        return v.strftime("%Y/%m/%d")
    text = str(v).strip()
    # Excel/CSV date values sometimes become "YYYY-MM-DD 00:00:00".
    # Reports should display dates only, never a time component.
    text = re.sub(r"[ T]00:00:00(?:\.0+)?$", "", text)
    return text


def _sheet_rows(ws):
    return [[cell.value for cell in row] for row in ws.iter_rows()]


def load_config(setting_path: str | Path) -> ProjectConfig:
    path = Path(setting_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"找不到 ProjectSetting：{path}")
    root = path.parents[2] if path.parent.name.lower() == "conf" and path.parent.parent.name.lower() == "projects" else path.parent
    wb = load_workbook(path, data_only=True)
    cfg = ProjectConfig(setting_path=path, project_root=root)

    # 新版鍵值式設定；並相容舊版 ProjectSetting_wva.xlsx。
    ws = wb["專案報告參數"]
    rows = _sheet_rows(ws)
    for row in rows[1:]:
        if not row:
            continue
        key = _s(row[0])
        val = row[1] if len(row) > 1 else ""
        if key:
            cfg.params[key] = val

    legacy = {
        "公司名稱": "CustomerName", "專案名稱": "ProjectName", "封面日期": "TitleDate",
        "文件中抬頭": "TitleName", "嚴重": "IncludeCritical", "高": "IncludeHigh",
        "中": "IncludeMedium", "低": "IncludeLow", "存檔名稱": "NormalizedCsvName",
        "檔案名稱": "WVATemplate", "測試時間": "ExecuteDate", "初or複測": "AssessmentStage",
        "測試方式": "TestMethod",
    }
    for old, new in legacy.items():
        if old in cfg.params and new not in cfg.params:
            cfg.params[new] = cfg.params[old]

    # 新版掃描結果檔：啟用、報告類型、檔名、目標名稱、單位、來源類型。
    if "掃描結果檔" in wb.sheetnames:
        ws = wb["掃描結果檔"]
        rows = _sheet_rows(ws)
        headers = {_s(v): i for i, v in enumerate(rows[0])} if rows else {}
        for row in rows[1:]:
            filename = ""
            if "檔案名稱" in headers:
                filename = _s(row[headers["檔案名稱"]] if headers["檔案名稱"] < len(row) else "")
            elif row:
                filename = _s(row[0])
            if not filename:
                continue
            enabled = True
            if "啟用" in headers:
                enabled = _s(row[headers["啟用"]]).upper() not in {"N", "NO", "0", "否"}
            cfg.scan_files.append(ScanFile(
                enabled=enabled,
                report_type=_s(row[headers.get("報告類型", -1)]) if headers.get("報告類型", -1) >= 0 else "AUTO",
                filename=filename,
                target_name=_s(row[headers.get("目標名稱", -1)]) if headers.get("目標名稱", -1) >= 0 else "",
                target_unit=_s(row[headers.get("單位", -1)]) if headers.get("單位", -1) >= 0 else "",
                source_type=_s(row[headers.get("來源類型", -1)]) if headers.get("來源類型", -1) >= 0 else "AUTO",
            ))

    if "報告版本資訊" in wb.sheetnames:
        rows = _sheet_rows(wb["報告版本資訊"])
        headers = {_s(v): i for i, v in enumerate(rows[0])} if rows else {}
        modern = "報告類型" in headers or "啟用" in headers
        for row in rows[1:]:
            if modern:
                def version_val(name: str, default: str = "") -> str:
                    idx = headers.get(name, -1)
                    return _s(row[idx]) if idx >= 0 and idx < len(row) else default
                date = version_val("日期")
                version = version_val("版次")
                notes = version_val("說明")
                if not any((date, version, notes)):
                    continue
                cfg.versions.append(ReportVersion(
                    enabled=version_val("啟用", "Y").upper() not in {"N", "NO", "0", "否", "停用"},
                    report_type=version_val("報告類型", "AUTO") or "AUTO",
                    date=date, version=version, notes=notes,
                ))
            else:
                vals = [_s(x) for x in (row + ["", "", ""])[:3]]
                if any(vals):
                    cfg.versions.append(ReportVersion(True, "AUTO", vals[0], vals[1], vals[2]))

    # VA 專用主機清單：直接對應 VA 報告「弱點掃描範圍列表」。
    # 讀取優先序由 va_report.py 控制：VA主機清單 > 舊版服務範圍與數量(VA) > 掃描結果。
    if "VA主機清單" in wb.sheetnames:
        rows = _sheet_rows(wb["VA主機清單"])
        headers = {_s(v): i for i, v in enumerate(rows[0])} if rows else {}
        seen_targets = set()
        for row in rows[1:]:
            def va_val(*names, default=""):
                for name in names:
                    if name in headers and headers[name] < len(row):
                        v = _s(row[headers[name]])
                        if v:
                            return v
                return default
            target = va_val("IP/網段", "IP", "目標")
            name = va_val("用途", "名稱/用途", "名稱")
            if not target and not name:
                continue
            enabled = va_val("啟用", default="Y").upper() not in {"N", "NO", "0", "否", "停用"}
            if not enabled or not target or target in seen_targets:
                continue
            seen_targets.add(target)
            cfg.va_hosts.append(ScopeItem(
                item_no=va_val("項次", "序號", default=str(len(cfg.va_hosts)+1)),
                report_type="VA", unit="", name=name, target=target,
                service_mode=va_val("服務方式", default=_s(cfg.params.get("DefaultServiceMode", "到場服務")) or "到場服務"),
                service_type=va_val("備註"),
            ))

    # WVA 專用範圍清單。新版工作表為「WVA範圍與數量」；舊版名稱仍可讀取。
    scope_sheet = "WVA範圍與數量" if "WVA範圍與數量" in wb.sheetnames else ("服務範圍與數量" if "服務範圍與數量" in wb.sheetnames else "")
    if scope_sheet:
        rows = _sheet_rows(wb[scope_sheet])
        headers = {_s(v): i for i, v in enumerate(rows[0])} if rows else {}
        for row in rows[1:]:
            def val(*names, default=""):
                for name in names:
                    if name in headers and headers[name] < len(row):
                        v = _s(row[headers[name]])
                        if v:
                            return v
                return default
            target = val("目標", "網址目標", "IP/網段")
            name = val("網站名稱", "名稱/用途", "用途", "名稱")
            if not target and not name:
                continue
            cfg.scope.append(ScopeItem(
                item_no=val("項次", "序號", default=str(len(cfg.scope)+1)),
                report_type=val("報告類型", default="WVA"),
                unit=val("單位"), name=name, target=target,
                service_mode=val("服務方式", default="到場掃描"),
                service_type=val("服務類型"),
            ))

    if "專案執行時程" in wb.sheetnames:
        for row in _sheet_rows(wb["專案執行時程"])[1:]:
            vals = [_s(x) for x in (row + ["", "", ""])[:3]]
            if any(vals): cfg.schedule.append(vals)

    if "專案成員" in wb.sheetnames:
        for row in _sheet_rows(wb["專案成員"])[1:]:
            vals = [_s(x) for x in (row + ["", "", ""])[:3]]
            if any(vals): cfg.members.append(vals)

    if "弱點文字覆寫" in wb.sheetnames:
        rows = _sheet_rows(wb["弱點文字覆寫"])
        headers = [_s(v) for v in rows[0]] if rows else []
        for row in rows[1:]:
            item = {headers[i]: _s(row[i]) for i in range(min(len(headers), len(row))) if headers[i]}
            if any(item.values()): cfg.overrides.append(item)

    wb.close()
    return cfg
