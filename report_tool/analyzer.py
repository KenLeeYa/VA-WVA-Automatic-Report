from __future__ import annotations
from collections import Counter, defaultdict
from dataclasses import asdict
from typing import Iterable
from .models import Finding, ProjectConfig, SEVERITY_ORDER, SEVERITY_TC


def natural_key(value: str):
    import re
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r'(\d+)', str(value))]


class ReportData:
    def __init__(self, findings: list[Finding], all_targets: Iterable[str], cfg: ProjectConfig):
        self.cfg = cfg
        allowed = {sev for sev, key in [("Critical","IncludeCritical"),("High","IncludeHigh"),("Medium","IncludeMedium"),("Low","IncludeLow")] if cfg.yes(key, True)}
        self.findings = [f for f in findings if f.severity in allowed]
        self.all_targets = sorted(set(all_targets) | {f.target for f in findings if f.target}, key=natural_key)
        self._apply_overrides()

    def _apply_overrides(self):
        by_id, by_name = {}, {}
        for row in self.cfg.overrides:
            pid = row.get("弱點編號", "") or row.get("Plugin ID", "")
            src = row.get("原始弱點名稱", "") or row.get("Source Name", "")
            if pid: by_id[pid] = row
            if src: by_name[src] = row
        for f in self.findings:
            row = by_id.get(f.plugin_id) or by_name.get(f.name)
            if not row: continue
            f.name = row.get("顯示弱點名稱", "") or row.get("Display Name", "") or f.name
            f.description = row.get("弱點說明", "") or row.get("Description", "") or f.description
            f.solution = row.get("修補建議", "") or row.get("Solution", "") or f.solution

    @property
    def counts(self):
        c = Counter(f.severity for f in self.findings)
        return {s: c.get(s, 0) for s in ["Critical","High","Medium","Low"]}

    @property
    def total(self): return len(self.findings)

    def types_by_severity(self):
        out = {}
        for sev in ["Critical","High","Medium","Low"]:
            out[sev] = len({(f.plugin_id, f.name) for f in self.findings if f.severity == sev})
        return out

    def grouped_vulnerabilities(self, severity: str | None = None):
        groups = {}
        for f in self.findings:
            if severity and f.severity != severity: continue
            key = (f.plugin_id, f.name, f.severity)
            if key not in groups:
                groups[key] = {"plugin_id":f.plugin_id,"name":f.name,"severity":f.severity,"description":f.description,"solution":f.solution,"items":[],"vpr":0.0,"exploitable":False}
            g = groups[key]
            g["items"].append(f)
            if not g["description"] and f.description: g["description"] = f.description
            if not g["solution"] and f.solution: g["solution"] = f.solution
            g["vpr"] = max(g["vpr"], f.vpr)
            g["exploitable"] = g["exploitable"] or f.exploitable
        return sorted(groups.values(), key=lambda g:(-SEVERITY_ORDER[g["severity"]], -len(g["items"]), natural_key(g["name"])))

    def host_counts(self):
        counter = {t:Counter() for t in self.all_targets}
        for f in self.findings: counter.setdefault(f.target, Counter())[f.severity] += 1
        rows=[]
        for target,c in counter.items():
            total=sum(c.values())
            rows.append({"target":target,"Critical":c["Critical"],"High":c["High"],"Medium":c["Medium"],"Low":c["Low"],"total":total})
        return sorted(rows,key=lambda r:(-r["total"], natural_key(r["target"])))

    def target_type_counts(self):
        targets = sorted({f.target_name or f.target for f in self.findings}, key=natural_key)
        rows=[]
        for target in targets:
            fs=[f for f in self.findings if (f.target_name or f.target)==target]
            row={"target":target}
            for sev in ["Critical","High","Medium","Low"]:
                row[sev]=len({(f.plugin_id,f.name) for f in fs if f.severity==sev})
            row["total"]=sum(row[s] for s in ["Critical","High","Medium","Low"])
            rows.append(row)
        return rows

    def target_occurrence_counts(self):
        targets = sorted({f.target_name or f.target for f in self.findings}, key=natural_key)
        rows=[]
        for target in targets:
            fs=[f for f in self.findings if (f.target_name or f.target)==target]
            c=Counter(f.severity for f in fs)
            row={"target":target, **{s:c[s] for s in ["Critical","High","Medium","Low"]}}
            row["total"]=sum(row[s] for s in ["Critical","High","Medium","Low"])
            rows.append(row)
        return rows

    def normalized_rows(self):
        for f in self.findings:
            yield {**asdict(f), "endpoint":f.endpoint, "severity_tc":SEVERITY_TC[f.severity]}
