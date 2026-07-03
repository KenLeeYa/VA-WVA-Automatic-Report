from __future__ import annotations
from pathlib import Path
from docx import Document
from .models import ProjectConfig


def validate(cfg: ProjectConfig) -> list[str]:
    messages=[]
    messages.append(f"[OK] 產製開關：VA={'Y' if cfg.report_enabled('VA') else 'N'}；WVA={'Y' if cfg.report_enabled('WVA') else 'N'}。")
    if not cfg.scan_files: messages.append("[ERROR] 掃描結果檔工作表沒有啟用的檔案。")
    for item in cfg.scan_files:
        p=Path(item.filename) if Path(item.filename).is_absolute() else cfg.input_dir/item.filename
        messages.append(("[OK] " if p.exists() else "[ERROR] ")+f"輸入檔：{p}")
    for report_type in ("VA","WVA"):
        rows=cfg.version_rows(report_type)
        messages.append(("[OK] " if rows else "[WARN] ")+f"{report_type} 報告版本資訊：{len(rows)} 筆啟用資料。")
    if cfg.va_hosts:
        messages.append(f"[OK] VA主機清單：共 {len(cfg.va_hosts)} 筆啟用且不重複的主機資料。")
    else:
        messages.append("[WARN] VA主機清單沒有啟用資料，VA 將回退至舊版服務範圍或掃描結果。")
    if cfg.scope:
        messages.append(f"[OK] WVA範圍與數量：共 {len(cfg.scope)} 筆範圍資料。")
    else:
        messages.append("[WARN] WVA範圍與數量沒有資料，WVA 將依掃描結果自動建立範圍。")
    messages.append("[OK] VA 空資料固定顯示 N/A；改善建議固定依風險分區並逐弱點分表。")
    messages.append("[OK] WVA 第四章固定逐弱點分表；風險列固定依範本配色。")
    for key in ("VATemplate","WVATemplate"):
        name=str(cfg.get(key,""))
        if not name: continue
        p=Path(name) if Path(name).is_absolute() else cfg.project_root/"Projects"/"Template"/name
        if p.exists():
            try:
                doc=Document(p); messages.append(f"[OK] {key}：{p.name}，共 {len(doc.tables)} 張表格。")
            except Exception as e: messages.append(f"[ERROR] {key} 無法開啟：{e}")
        else: messages.append(f"[ERROR] 找不到 {key}：{p}")
    return messages
