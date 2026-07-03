from __future__ import annotations
from pathlib import Path
from lxml import etree
from ..models import Finding, ParseResult, normalize_severity


def _txt(node) -> str:
    return "" if node is None else "\n".join(x.strip() for x in node.itertext() if x and x.strip()).strip()


def _first(node, xpath: str):
    found = node.xpath(xpath)
    return found[0] if found else None


def parse_appscan_xml(path: Path, target_name: str = "") -> ParseResult:
    result = ParseResult()
    tree = etree.parse(str(path), etree.XMLParser(recover=True, huge_tree=True))
    root = tree.getroot()
    url_map = {}
    for item in root.xpath('//*[local-name()="url-group"]/*[local-name()="item"]'):
        ident = str(item.get("id") or "")
        url_map[ident] = _txt(_first(item, './*[local-name()="name"]'))
    name_map, desc_map = {}, {}
    for item in root.xpath('//*[local-name()="issue-type-group"]/*[local-name()="item"]'):
        ident = str(item.get("id") or "")
        name_map[ident] = _txt(_first(item, './*[local-name()="name"]'))
    for item in root.xpath('//*[local-name()="advisory-group"]/*[local-name()="item"]'):
        ident = str(item.get("id") or "")
        desc_map[ident] = _txt(_first(item, './/*[local-name()="testTechnicalDescription"]'))
        if ident not in name_map:
            name_map[ident] = _txt(_first(item, './/*[local-name()="name"]'))
    fix_map = {}
    for item in root.xpath('//*[local-name()="fix-recommendation-group"]/*[local-name()="item"]'):
        ident = str(item.get("id") or "")
        fix_map[ident] = _txt(_first(item, './/*[local-name()="fixRecommendation"]'))

    issues = root.xpath('//*[local-name()="issue-group"]/*[local-name()="item"]')
    for issue in issues:
        plugin = _txt(_first(issue, './*[local-name()="issue-type"]/*[local-name()="ref"]')) or "UnknownPlugin"
        sev = normalize_severity(_txt(_first(issue, './*[local-name()="severity"]')))
        if sev == "None":
            continue
        url_id = _txt(_first(issue, './*[local-name()="url"]/*[local-name()="ref"]'))
        url = url_map.get(url_id, "")
        if url: result.discovered_targets.add(url)
        cvss = _txt(_first(issue, './*[local-name()="cvss-score"]'))
        try: cvss_value = float(cvss or 0)
        except Exception: cvss_value = 0.0
        result.findings.append(Finding(
            plugin_id=plugin, name=name_map.get(plugin, plugin), severity=sev,
            target=url, target_name=target_name or path.stem,
            description=desc_map.get(plugin, ""), solution=fix_map.get(plugin, ""),
            cvss=cvss_value, source_file=path.name,
        ))
    return result
