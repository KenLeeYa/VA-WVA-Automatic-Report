from __future__ import annotations
from pathlib import Path
import pandas as pd
from .analyzer import ReportData


def export_intermediate(data: ReportData, temp_dir: Path, csv_name: str = "all.csv"):
    temp_dir.mkdir(parents=True,exist_ok=True)
    df=pd.DataFrame(list(data.normalized_rows()))
    csv_path=temp_dir/csv_name
    df.to_csv(csv_path,index=False,encoding="utf-8-sig")
    summary_path=temp_dir/"summary.xlsx"
    with pd.ExcelWriter(summary_path,engine="openpyxl") as writer:
        pd.DataFrame([data.counts | {"Total":data.total}]).to_excel(writer,index=False,sheet_name="風險總覽")
        pd.DataFrame(data.host_counts()).to_excel(writer,index=False,sheet_name="主機統計")
        pd.DataFrame([{k:v for k,v in g.items() if k!='items'} | {"count":len(g['items'])} for g in data.grouped_vulnerabilities()]).to_excel(writer,index=False,sheet_name="弱點統計")
    return csv_path, summary_path
