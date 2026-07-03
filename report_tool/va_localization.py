from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path

from .models import Finding, SEVERITY_TC


@lru_cache(maxsize=1)
def _dictionary() -> dict[str, dict[str, str]]:
    path = Path(__file__).with_name("va_localization.json")
    if not path.exists():
        return {}
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def _clean_name(name: str) -> str:
    text = re.sub(r"\s+", " ", str(name or "")).strip()
    replacements = [
        (r"\bMultiple Vulnerabilities\b", "多重安全弱點"),
        (r"\bmultiple vulnerabilities\b", "多重安全弱點"),
        (r"\bRemote Code Execution\b", "遠端程式碼執行弱點"),
        (r"\bInformation Disclosure\b", "資訊洩露弱點"),
        (r"\bDenial of Service\b", "阻斷服務弱點"),
        (r"\bUnauthenticated Access\b", "允許未經驗證存取"),
        (r"\bUnsupported Version Detection\b", "已停止支援版本偵測"),
        (r"\bUnsupported Version\b", "已停止支援版本"),
        (r"\bDefault Files\b", "預設檔案未移除"),
        (r"\bMethods Allowed\b", "方法已啟用"),
        (r"\bWeak MAC Algorithms Enabled\b", "啟用弱式訊息驗證碼演算法"),
        (r"\bWeak Key Exchange Algorithms Enabled\b", "啟用弱式金鑰交換演算法"),
        (r"\bCBC Mode Ciphers Enabled\b", "啟用 CBC 模式弱式加密套件"),
        (r"\bExpired SSL Certificate\b", "SSL 憑證已過期"),
        (r"\bSSL Certificate Cannot Be Trusted\b", "SSL 憑證不受信任"),
        (r"\bSSL Certificate with Wrong Hostname\b", "SSL 憑證主機名稱不符"),
        (r"\bDetection\b", "偵測"),
        (r"\bVulnerability\b", "弱點"),
        (r"\bVulnerabilities\b", "弱點"),
    ]
    for pattern, repl in replacements:
        text = re.sub(pattern, repl, text, flags=re.I)
    text = text.replace(" / ", "／").replace(" (", "（").replace(")", "）")
    return text


def _category(name: str) -> str:
    low = name.lower()
    if any(k in low for k in ["停止支援", "不支援", "seol", "unsupported", "版本低於", "以前版本"]):
        return "lifecycle"
    if any(k in low for k in ["ssl", "tls", "cipher", "加密", "憑證", "certificate", "terrapin", "fips"]):
        return "crypto"
    if any(k in low for k in ["未經驗證", "unauthenticated", "預設社群", "預設 community", "存取", "權限", "authentication", "nla"]):
        return "access"
    if any(k in low for k in ["遠端程式碼執行", "rce", "緩衝區溢位", "越界", "sql 注入", "cross-site", "xss", "ssrf"]):
        return "code"
    if any(k in low for k in ["阻斷服務", "dos", "反射式"]):
        return "dos"
    if any(k in low for k in ["資訊洩露", "資訊揭露", "時間戳", "目錄", "echo", "qotd", "mdns"]):
        return "disclosure"
    if any(k in low for k in ["危險", "未強制", "未啟用", "預設檔案", "telnet", "trace", "track", "設定"]):
        return "configuration"
    return "patch"


def _description(name: str, severity: str) -> str:
    severity_tc = SEVERITY_TC.get(severity, severity)
    category = _category(name)
    messages = {
        "lifecycle": f"掃描結果顯示受影響主機存在「{name}」。相關作業系統、資料庫、中介軟體或應用元件已停止支援、版本過舊或低於安全版本，可能無法持續取得安全更新，使已知弱點遭利用並造成未授權存取、資料洩露或服務中斷。",
        "crypto": f"掃描結果顯示受影響主機存在「{name}」。此問題表示加密通訊協定、加密套件、金鑰交換或憑證設定未符合現行安全基準，可能降低傳輸機密性與完整性，並增加降級攻擊、中間人攻擊或敏感資訊外洩風險。",
        "access": f"掃描結果顯示受影響主機存在「{name}」。此問題表示服務驗證、存取控制或預設認證資訊設定不當，攻擊者可能在未取得適當授權的情況下存取服務、取得系統資訊或進一步控制受影響主機。",
        "code": f"掃描結果顯示受影響主機存在「{name}」。攻擊者可能利用輸入驗證、記憶體處理或應用程式元件弱點執行未授權程式碼、讀取敏感資料或控制受影響服務，對系統機密性、完整性與可用性造成影響。",
        "dos": f"掃描結果顯示受影響主機存在「{name}」。攻擊者可能傳送特製封包或大量請求耗用系統資源、觸發服務異常或造成程序終止，進而影響服務可用性與業務持續運作。",
        "disclosure": f"掃描結果顯示受影響主機存在「{name}」。遠端使用者可能取得系統時間、設備、服務、版本或其他環境資訊，這些資訊可被用於主機指紋辨識、攻擊面盤點或後續攻擊規劃。",
        "configuration": f"掃描結果顯示受影響主機存在「{name}」。此問題主要源於服務啟用非必要功能、採用預設值或未依安全基準完成強化，可能擴大攻擊面並增加未授權操作、資訊洩露或服務遭濫用的風險。",
        "patch": f"掃描結果顯示受影響主機存在「{name}」。相關元件可能含有已公開的安全弱點或未套用必要修補程式，攻擊者可依弱點條件進行利用，造成資訊洩露、未授權存取、權限提升或服務中斷。",
    }
    return messages[category] + f"本項風險等級為{severity_tc}，應依風險與曝險程度排定處理時程。"


def _solution(name: str) -> str:
    category = _category(name)
    messages = {
        "lifecycle": "請盤點受影響元件與相依服務，依原廠生命週期公告升級或汰換至仍受支援且已套用最新安全修補的版本；升級前應完成相容性測試與備份，完成後重新掃描確認弱點已排除。",
        "crypto": "請停用 SSLv2、SSLv3、TLS 1.0／1.1、RC4、3DES、EXPORT、弱式 Diffie-Hellman 參數及其他不安全加密套件，僅允許 TLS 1.2 以上與組織核准的強式加密設定；同時更新正確、有效且受信任的憑證，完成後重新掃描驗證。",
        "access": "請停用匿名或未經驗證存取，移除預設帳號、密碼與社群字串，啟用強式驗證及最小權限控管，並透過防火牆或存取控制清單限制僅必要管理來源可連線；完成設定後重新掃描驗證。",
        "code": "請依原廠安全公告套用修補程式或升級至安全版本，並檢查輸入驗證、記憶體處理及權限設定；對外服務應搭配網路隔離、WAF、IPS 或端點防護降低利用風險，完成後重新掃描驗證。",
        "dos": "請依原廠公告套用安全更新或調整服務設定，限制不必要來源與查詢功能，並於防火牆、IPS 或負載平衡設備設定連線速率與流量限制；完成後監控服務狀態並重新掃描驗證。",
        "disclosure": "請停用非必要服務與回應功能，限制管理協定及資訊查詢來源，移除可暴露版本或環境資訊的預設頁面與設定；完成後重新掃描確認遠端無法取得不必要資訊。",
        "configuration": "請依 CIS Benchmark、原廠安全基準及組織政策停用非必要服務、危險方法與預設檔案，啟用必要的安全控制並限制存取來源；完成設定與服務驗證後重新掃描確認已改善。",
        "patch": "請查閱原廠安全公告與弱點編號，套用對應安全更新或升級至已修補版本；若無法立即修補，應先限制服務來源、隔離受影響主機並加強監控，完成正式修補後重新掃描驗證。",
    }
    return messages[category]


def localize_finding(finding: Finding) -> None:
    entry = _dictionary().get(str(finding.plugin_id), {})
    name = entry.get("name") or _clean_name(finding.name)
    finding.name = name or f"弱點編號 {finding.plugin_id} 安全問題"
    # VA report intentionally uses generated Chinese content rather than raw
    # scanner prose, avoiding direct output of English original descriptions
    # and original remediation text.
    finding.description = _description(finding.name, finding.severity)
    finding.solution = _solution(finding.name)


def localize_findings(findings: list[Finding]) -> None:
    for finding in findings:
        localize_finding(finding)
