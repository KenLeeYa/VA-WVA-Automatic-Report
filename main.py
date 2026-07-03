from __future__ import annotations
import argparse, sys, time
from pathlib import Path
from report_tool.config import load_config
from report_tool.parsers import parse_scan_files
from report_tool.analyzer import ReportData
from report_tool.va_report import generate_va
from report_tool.wva_report import generate_wva
from report_tool.exporter import export_intermediate
from report_tool.validator import validate


def template_path(cfg,key):
    p=Path(str(cfg.get(key,"")))
    return p if p.is_absolute() else cfg.project_root/"Projects"/"Template"/p


def resolve_types(cfg, requested):
    requested=requested.upper()
    if requested != "AUTO":
        candidates=[requested]
    else:
        setting=str(cfg.get("ReportType","AUTO")).upper()
        if setting in {"VA","WVA"}:
            candidates=[setting]
        else:
            types={x.report_type.upper() for x in cfg.scan_files if x.enabled and x.report_type.upper() in {"VA","WVA"}}
            candidates=sorted(types) if types else ["VA","WVA"]
    return [report_type for report_type in candidates if cfg.report_enabled(report_type)]


def main():
    ap=argparse.ArgumentParser(description="VA/WVA Integrated Report Tool")
    ap.add_argument("command",choices=["generate","validate"],nargs="?",default="generate")
    ap.add_argument("--setting",default="Projects/Conf/ProjectSetting.xlsx")
    ap.add_argument("--type",choices=["AUTO","VA","WVA"],default="AUTO")
    args=ap.parse_args()
    cfg=load_config(args.setting)
    if args.command=="validate":
        print("\n".join(validate(cfg))); return
    types=resolve_types(cfg,args.type)
    if not types:
        print("[WARN] 依 ProjectSetting 的 GenerateVA／GenerateWVA 開關，目前沒有需要產製的報告。")
        return
    any_output=False
    for report_type in types:
        print(f"[INFO] 解析 {report_type} 輸入檔...")
        parsed=parse_scan_files(cfg,report_type)
        for w in parsed.warnings: print("[WARN]",w)
        configured_targets = set()
        if report_type == "VA":
            configured_targets.update(x.target for x in cfg.va_hosts if x.target)
            # 僅保留舊版相容資料；新版 WVA範圍與數量不會被納入 VA。
            configured_targets.update(x.target for x in cfg.scope if x.report_type.upper() in {"", "AUTO", "VA"} and x.target)
        else:
            configured_targets.update(x.target for x in cfg.scope if x.report_type.upper() in {"", "AUTO", "WVA"} and x.target)
        if not parsed.findings:
            print(f"[WARN] {report_type} 沒有嚴重/高/中/低風險資料；仍會產製保留標題並顯示 N/A 的報告。")
        data=ReportData(parsed.findings, set(parsed.discovered_targets) | configured_targets, cfg)
        if cfg.yes("GenerateIntermediate",True):
            export_intermediate(data,cfg.temp_dir,str(cfg.get("NormalizedCsvName","all.csv")))
        stamp=time.strftime("%Y_%m_%d_%H_%M_%S")
        output_name=str(cfg.get(f"{report_type}OutputFile","")).strip() or f"{report_type}_Report_{stamp}.docx"
        output=cfg.output_dir/output_name
        if report_type=="VA": generate_va(template_path(cfg,"VATemplate"),output,data,cfg)
        else: generate_wva(template_path(cfg,"WVATemplate"),output,data,cfg)
        print(f"[OK] 已產出：{output}")
        any_output=True
    if not any_output: sys.exit(2)

if __name__=="__main__": main()
