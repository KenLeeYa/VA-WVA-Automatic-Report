from pathlib import Path
import sys
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from report_tool.config import load_config
from report_tool.parsers import parse_scan_files
from report_tool.analyzer import ReportData
from report_tool.wva_report import generate_wva
from docx import Document

cfg=load_config(ROOT/'Projects/Conf/ProjectSetting.xlsx')
assert len(cfg.va_hosts)==368, len(cfg.va_hosts)
expected={
    'VA': {'total':2317,'targets':369,'counts':{'Critical':75,'High':74,'Medium':1894,'Low':274},'types':101},
    'WVA': {'total':91,'counts':{'Critical':0,'High':7,'Medium':72,'Low':12},'types':12},
}
for typ in ('VA','WVA'):
    parsed=parse_scan_files(cfg,typ)
    data=ReportData(parsed.findings,parsed.discovered_targets,cfg)
    exp=expected[typ]
    assert data.total==exp['total'],(typ,data.total)
    assert data.counts==exp['counts'],(typ,data.counts)
    assert len(data.grouped_vulnerabilities())==exp['types'],(typ,len(data.grouped_vulnerabilities()))
    if 'targets' in exp: assert len(data.all_targets)==exp['targets'],(typ,len(data.all_targets))
    print(f'[OK] {typ}: total={data.total}, counts={data.counts}, types={len(data.grouped_vulnerabilities())}')

# WVA「貳、依據受影響系統」必須依風險填入弱點名稱。
parsed=parse_scan_files(cfg,'WVA')
data=ReportData(parsed.findings,parsed.discovered_targets,cfg)
out=ROOT/'Projects/Temp/smoke_wva.docx'
generate_wva(ROOT/'Projects/Template/WVA_Report_Template.docx',out,data,cfg)
doc=Document(out)
affected=False
name_paragraphs=[]
targets=[]
for paragraph in doc.paragraphs:
    if paragraph.text.strip()=='依據受影響系統':
        affected=True
        continue
    if affected and paragraph.style.name=='Heading 3':
        targets.append(paragraph.text.strip())
    if affected and paragraph.text.startswith('弱點名稱：'):
        name_paragraphs.append(paragraph.text)
assert targets==['1_pwbmonitor'],targets
assert len(name_paragraphs)==13,len(name_paragraphs)  # Critical N/A + 12 independent vulnerabilities
assert name_paragraphs[0]=='弱點名稱：N/A',name_paragraphs[0]
assert any('整數溢位' in text for text in name_paragraphs),name_paragraphs
assert any('SameSite' in text for text in name_paragraphs),name_paragraphs
assert any('JavaScript 強制存取' in text for text in name_paragraphs),name_paragraphs
assert all('\n' not in text for text in name_paragraphs),name_paragraphs
out.unlink(missing_ok=True)
print('[OK] WVA affected systems: every vulnerability has an independent name/URL block')
