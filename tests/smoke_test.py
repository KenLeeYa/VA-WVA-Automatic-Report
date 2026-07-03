from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from docx import Document
from docx.oxml.ns import qn

from report_tool.config import load_config
from report_tool.parsers import parse_scan_files
from report_tool.analyzer import ReportData
from report_tool.va_report import generate_va
from report_tool.wva_report import generate_wva

cfg = load_config(ROOT / 'Projects/Conf/ProjectSetting.xlsx')
assert len(cfg.va_hosts) == 368, len(cfg.va_hosts)
expected = {
    'VA': {'total': 2317, 'targets': 369, 'counts': {'Critical': 75, 'High': 74, 'Medium': 1894, 'Low': 274}, 'types': 101},
    'WVA': {'total': 91, 'counts': {'Critical': 0, 'High': 7, 'Medium': 72, 'Low': 12}, 'types': 12},
}
for typ in ('VA', 'WVA'):
    parsed = parse_scan_files(cfg, typ)
    data = ReportData(parsed.findings, parsed.discovered_targets, cfg)
    exp = expected[typ]
    assert data.total == exp['total'], (typ, data.total)
    assert data.counts == exp['counts'], (typ, data.counts)
    assert len(data.grouped_vulnerabilities()) == exp['types'], (typ, len(data.grouped_vulnerabilities()))
    if 'targets' in exp:
        assert len(data.all_targets) == exp['targets'], (typ, len(data.all_targets))
    print(f'[OK] {typ}: total={data.total}, counts={data.counts}, types={len(data.grouped_vulnerabilities())}')

# VA dynamic table captions, localization, colors and root-cause bullets.
parsed = parse_scan_files(cfg, 'VA')
data = ReportData(parsed.findings, parsed.discovered_targets, cfg)
va_out = ROOT / 'Projects/Temp/smoke_va.docx'
generate_va(ROOT / 'Projects/Template/VA_Report_Template.docx', va_out, data, cfg)
doc = Document(va_out)
body_text = '\n'.join(paragraph.text for paragraph in doc.paragraphs)
assert 'a表 3' not in body_text and 'a表3' not in body_text
assert all(term not in body_text for term in ('已中文化弱點名稱', '原始弱點說明', '原始修補建議'))

detail_tables = []
for table in doc.tables:
    labels = [''.join(row.cells[0].text.split()) for row in table.rows if row.cells]
    if len(table.rows) == 5 and labels[:5] == ['弱點名稱', '弱點編號', '弱點說明', '修補建議', 'IP清單']:
        detail_tables.append(table)
assert len(detail_tables) == 101, len(detail_tables)
for table in detail_tables:
    assert re.search(r'[\u4e00-\u9fff]', table.rows[0].cells[1].text), table.rows[0].cells[1].text
    assert table.rows[2].cells[1].text.startswith('掃描結果顯示'), table.rows[2].cells[1].text[:80]
    assert table.rows[3].cells[1].text.startswith('請'), table.rows[3].cells[1].text[:80]

captions = []
for p in doc.paragraphs:
    instruction = ''.join((n.text or '') for n in p._p.xpath('.//w:instrText'))
    if re.search(r'SEQ\s*表', instruction) and re.match(r'^表\s*\d+：.+風險等級改善建議', p.text.strip()):
        captions.append(p.text.strip())
assert len(captions) == 101, len(captions)
assert captions[0].startswith('表 15：'), captions[0]
assert captions[-1].startswith('表 115：'), captions[-1]

instructions = [''.join((n.text or '') for n in p._p.xpath('.//w:instrText')).strip() for p in doc.paragraphs]
assert any(re.search(r'TOC.*\\c\s*"表"', x) for x in instructions), instructions[:10]
assert any('REF VA_DetailTable_001' in x and 'REF VA_DetailTable_101' in x for x in instructions)

severity_colors = {'嚴重': 'FF0000', '高': 'ED7D31', '中': '0000FF', '低': '008000'}
map_table = next(t for t in doc.tables if [c.text.strip() for c in t.rows[0].cells] == ['項次', '風險等級', '弱點編號', '弱點名稱', 'IP'])
for row in map_table.rows[1:]:
    label = row.cells[1].text.strip()
    if label in severity_colors:
        colors = {str(run.font.color.rgb) for p in row.cells[1].paragraphs for run in p.runs if run.font.color.rgb}
        assert severity_colors[label] in colors, (label, colors)

root_table = next(t for t in doc.tables if t.rows[0].cells[0].text.strip() == '項目' and '根因分析說明' in t.rows[0].cells[1].text)
for row in root_table.rows[1:4]:
    bullets = [p.text for p in row.cells[1].paragraphs if p.text.strip()]
    assert len(bullets) == 4, (row.cells[0].text, len(bullets))
    assert all(text.startswith('• ') for text in bullets), bullets
print('[OK] VA localization, Table 6 colors, severity bullets, captions and table-list fields')
va_out.unlink(missing_ok=True)

# WVA affected systems must populate vulnerability names by severity.
parsed = parse_scan_files(cfg, 'WVA')
data = ReportData(parsed.findings, parsed.discovered_targets, cfg)
wva_out = ROOT / 'Projects/Temp/smoke_wva.docx'
generate_wva(ROOT / 'Projects/Template/WVA_Report_Template.docx', wva_out, data, cfg)
doc = Document(wva_out)
affected = False
name_paragraphs = []
targets = []
for paragraph in doc.paragraphs:
    if paragraph.text.strip() == '依據受影響系統':
        affected = True
        continue
    if affected and paragraph.style.name == 'Heading 3':
        targets.append(paragraph.text.strip())
    if affected and paragraph.text.startswith('弱點名稱：'):
        name_paragraphs.append(paragraph.text)
assert targets == ['1_pwbmonitor'], targets
assert len(name_paragraphs) == 4, len(name_paragraphs)
assert name_paragraphs[0] == '弱點名稱：N/A', name_paragraphs[0]
assert '整數溢位' in name_paragraphs[1], name_paragraphs[1]
assert 'SameSite' in name_paragraphs[2], name_paragraphs[2]
assert 'JavaScript 強制存取' in name_paragraphs[3], name_paragraphs[3]
wva_out.unlink(missing_ok=True)
print('[OK] WVA affected systems: target and severity vulnerability names are populated')
