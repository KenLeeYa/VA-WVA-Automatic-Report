from __future__ import annotations

import re
from collections import OrderedDict

from .models import SEVERITY_TC


# The identifiers below cover the VA sample/template supplied with the project.
# Product names, versions, CVE and advisory identifiers are intentionally kept in
# their canonical form; the vulnerability meaning and grammar are localized.
VA_PLUGIN_NAME_ZH: dict[str, str] = {
    "108797": "偵測到不再支援的 Windows 作業系統",
    "55786": "偵測到不再支援的 Oracle Database 版本",
    "73756": "偵測到不再支援的 Microsoft SQL Server 版本（遠端檢查）",
    "20007": "偵測到 SSL 2.0／3.0 通訊協定",
    "201366": "Debian Linux 7.x 已終止支援",
    "171345": "IBM Domino 8.5.x 已終止支援",
    "79638": "MS14-066：Schannel 遠端程式碼執行弱點（未經認證檢查）",
    "19948": "X11 伺服器允許未經驗證存取",
    "66349": "X 伺服器允許未經驗證存取及螢幕擷取",
    "232528": "Apache Tomcat 9.0.99 以前版本弱點",
    "235034": "Apache Tomcat 9.0.104 以前版本多重弱點",
    "125313": "Microsoft RDP BlueKeep 遠端程式碼執行弱點（CVE-2019-0708，未經認證檢查）",
    "208190": "Siemens 使用者管理元件堆積緩衝區溢位弱點（CVE-2024-33698）",
    "69552": "Oracle TNS Listener 遠端投毒弱點",
    "242168": "VMware ESXi 多重弱點（VMSA-2025-0013）",
    "41028": "SNMP 代理程式使用預設社群名稱 public",
    "237304": "VMware ESXi 7.0／8.0 多重弱點（VMSA-2025-0004）",
    "97833": "MS17-010：Microsoft Windows SMB 伺服器遠端程式碼執行弱點（未經認證檢查）",
    "240060": "Apache Tomcat 9.0.106 以前版本多重弱點",
    "26925": "VNC 伺服器允許未經驗證存取",
    "192042": "Apache Tomcat 9.0.86 以前版本多重弱點",
    "58435": "MS12-020：遠端桌面服務遠端程式碼執行弱點（未經認證檢查）",
    "201194": "OpenSSH 9.8 以前版本遠端程式碼執行弱點",
    "10498": "Web 伺服器啟用危險的 HTTP 方法",
    "166906": "Apache Tomcat 9.0.68 以前版本弱點",
    "171657": "Apache Tomcat 9.0.71 以前版本弱點",
    "186365": "Apache Tomcat 9.0.83 以前版本弱點",
    "271691": "Apache Tomcat 9.0.109 以前版本多重弱點",
    "169459": "Apache Tomcat 9.0.69 以前版本弱點",
    "271806": "Apache Tomcat 9.0.109 以前版本多重弱點",
    "265964": "Siemens 使用者管理元件越界讀取阻斷服務弱點（CVE-2025-40797）",
    "34460": "偵測到不再支援的 Web 伺服器版本",
    "104743": "偵測到 TLS 1.0 過時通訊協定",
    "157288": "偵測到 TLS 1.1 過時通訊協定",
    "42873": "伺服器支援中強度 SSL 加密套件（SWEET32）",
    "45411": "SSL 憑證主機名稱不相符",
    "65821": "伺服器支援 SSL RC4 弱式加密套件（Bar Mitzvah）",
    "57608": "SMB 簽章未強制啟用",
    "58453": "遠端桌面服務未強制使用網路層級驗證（NLA）",
    "18405": "遠端桌面通訊協定伺服器存在中間人攻擊弱點",
    "142960": "HTTPS 伺服器未啟用 HSTS（RFC 6797）",
    "57690": "遠端桌面服務使用中或低強度加密層級",
    "187315": "SSH Terrapin 前綴截斷弱點（CVE-2023-48795）",
    "11213": "Web 伺服器允許 HTTP TRACE／TRACK 方法",
    "187201": "OpenSSH 9.6 以前版本多重弱點",
    "10891": "偵測到 X 顯示管理控制通訊協定（XDMCP）服務",
    "191711": "VMware ESXi 7.0／8.0 多重弱點（VMSA-2024-0006）",
    "237246": "VMware ESXi 7.0／8.0 多重弱點（VMSA-2025-0010）",
    "66240": "IBM Lotus Domino 8.5.x 多重弱點",
    "76474": "SNMP GETBULK 反射式阻斷服務弱點",
    "15901": "SSL 憑證即將到期或已過期",
    "78479": "SSLv3 降級加密填補預示攻擊弱點（POODLE）",
    "136929": "jQuery 1.2 至 3.5.0 以前版本多重跨網站指令碼弱點",
    "42263": "Telnet 伺服器使用未加密通訊",
    "182809": "Apache Tomcat 9.0.81 以前版本多重弱點",
    "10061": "偵測到 Echo 回應服務",
    "159491": "OpenSSH 8.0 以前版本弱點",
    "213078": "Apache Tomcat 9.0.98 以前版本多重弱點",
    "241680": "Apache Tomcat 9.0.107 以前版本多重弱點",
    "71177": "IBM Domino Web Administrator 多重弱點",
    "134220": "nginx 1.17.7 以前版本資訊洩露弱點",
    "201125": "VMware ESXi 7.0／8.0 越界讀取弱點（CVE-2024-37086）",
    "299397": "Apache Tomcat 9.0.113 以前版本多重弱點",
    "168828": "VMware ESXi 6.5／6.7／7.0 多重弱點（VMSA-2022-0030）",
    "90510": "MS16-047：SAM 與 LSAD 遠端通訊協定權限提升弱點（Badlock，未經認證檢查）",
    "10198": "偵測到每日名言（QOTD）服務",
    "152182": "Apache Tomcat 9.0.48 以前版本弱點",
    "173251": "Apache Tomcat 9.0.72 以前版本弱點",
    "180194": "Apache Tomcat 9.0.80 以前版本弱點",
    "201848": "Apache Tomcat 9.0.90 以前版本弱點",
    "237498": "Apache Tomcat 9.0.105 以前版本弱點",
    "249235": "Apache Tomcat 9.0.108 以前版本弱點",
    "271694": "Apache Tomcat 9.0.110 以前版本弱點",
    "160894": "Apache Tomcat 9.0.63 以前版本弱點",
    "162498": "Apache Tomcat 9.0.65 以前版本弱點",
    "157117": "Apache Tomcat 9.0.58 以前版本多重弱點",
    "154150": "Apache Tomcat 9.0.54 以前版本弱點",
    "12085": "Apache Tomcat 保留預設檔案與範例程式",
    "10043": "Chargen UDP 服務遠端阻斷服務弱點",
    "14337": "Cisco IOS OSPF 封包處理阻斷服務弱點（CSCec16481）",
    "16217": "Cisco IOS SCCP 控制通訊協定畸形訊息阻斷服務弱點（CSCee08584）",
    "12218": "偵測到遠端網路 mDNS 服務",
    "97861": "NTP 伺服器允許 Mode 6 查詢",
    "159490": "OpenSSH 7.8 以前版本弱點",
    "146272": "SAP BusinessObjects 商業智慧平台伺服器端請求偽造弱點",
    "42880": "SSL／TLS 重新交涉中間人明文資料注入弱點",
    "26928": "伺服器支援 SSL 弱式加密套件",
    "81606": "伺服器支援 512 位元以下 EXPORT_RSA 弱式加密套件（FREAK）",
    "10114": "ICMP 時間戳記請求造成遠端時間資訊洩露",
    "30218": "遠端桌面服務加密層級不符合 FIPS 140",
    "83875": "SSL／TLS Diffie-Hellman 金鑰長度不足 1024 位元（Logjam）",
    "269984": "OpenSSH 10.1／10.1p1 以前版本多重弱點",
    "10969": "SNMP 請求可能洩露 Cisco 路由器資訊",
    "234554": "OpenSSH 10.0 以前版本 DisableForwarding 弱點",
    "153953": "SSH 啟用弱式金鑰交換演算法",
    "71049": "SSH 啟用弱式訊息驗證碼演算法",
    "171353": "HCLTech Domino 9.0.x 已終止支援",
    "70658": "SSH 伺服器啟用 CBC 模式加密套件",
    "10407": "偵測到 X 伺服器服務",
    "159464": "Apache Tomcat 9.0.62 以前版本 Spring4Shell 相關弱點（CVE-2021-43980）",
    "83738": "伺服器支援 512 位元以下 EXPORT_DHE 弱式加密套件（Logjam）",
}

_FORBIDDEN_LABELS = (
    "已中文化弱點名稱",
    "原始弱點說明",
    "原始修補建議",
)


def _sanitize(text: str) -> str:
    value = str(text or "").strip()
    for label in _FORBIDDEN_LABELS:
        value = value.replace(label, "")
    value = re.sub(r"^[：:\s]+", "", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def _has_chinese(text: str) -> bool:
    return bool(re.search(r"[\u3400-\u9fff]", str(text or "")))


def _fallback_name(name: str, plugin_id: str) -> str:
    text = _sanitize(name)
    rules = [
        (r"Apache Tomcat .*?<\s*([\d.]+).*multiple vulnerabilities", r"Apache Tomcat \1 以前版本多重弱點"),
        (r"Apache Tomcat .*?<\s*([\d.]+)", r"Apache Tomcat \1 以前版本弱點"),
        (r"OpenSSH\s*<\s*([^ ]+).*Multiple Vulnerabilities", r"OpenSSH \1 以前版本多重弱點"),
        (r"OpenSSH\s*<\s*([^ ]+).*RCE", r"OpenSSH \1 以前版本遠端程式碼執行弱點"),
        (r"OpenSSH\s*<\s*([^ ]+)", r"OpenSSH \1 以前版本弱點"),
        (r"Unsupported (.+) Detection", r"偵測到不再支援的 \1"),
        (r"(.+) Unsupported Version Detection.*", r"偵測到不再支援的 \1 版本"),
        (r"(.+) Multiple Vulnerabilities.*", r"\1 多重弱點"),
        (r"(.+) Information Disclosure.*", r"\1 資訊洩露弱點"),
        (r"(.+) Unauthenticated Access.*", r"\1 允許未經驗證存取"),
        (r"(.+) Remote DoS.*", r"\1 遠端阻斷服務弱點"),
        (r"(.+) DoS.*", r"\1 阻斷服務弱點"),
        (r"(.+) Detection.*", r"偵測到 \1"),
    ]
    for pattern, repl in rules:
        changed = re.sub(pattern, repl, text, flags=re.I)
        if changed != text and _has_chinese(changed):
            return changed
    replacements = OrderedDict([
        ("Vulnerability", "弱點"),
        ("Vulnerabilities", "多重弱點"),
        ("Remote Code Execution", "遠端程式碼執行弱點"),
        ("Information Disclosure", "資訊洩露弱點"),
        ("Unauthenticated Access", "允許未經驗證存取"),
        ("Weakness", "弱點"),
        ("Detection", "偵測"),
        ("Supported", "已啟用"),
        ("Enabled", "已啟用"),
    ])
    for old, new in replacements.items():
        text = re.sub(re.escape(old), new, text, flags=re.I)
    if _has_chinese(text):
        return text
    return f"弱點編號 {plugin_id}：偵測到需修正的系統安全弱點"


def localize_name(plugin_id: str, name: str) -> str:
    clean = _sanitize(name)
    # A ProjectSetting override written in Chinese takes precedence.
    if _has_chinese(clean) and not any(label in clean for label in _FORBIDDEN_LABELS):
        return clean
    return VA_PLUGIN_NAME_ZH.get(str(plugin_id).strip()) or _fallback_name(clean, str(plugin_id).strip())


def vulnerability_category(name: str) -> str:
    text = str(name or "")
    if re.search(r"終止支援|不再支援|以前版本|版本多重弱點|版本弱點", text):
        return "lifecycle"
    if re.search(r"遠端程式碼執行|緩衝區溢位|權限提升|越界讀取", text):
        return "code_execution"
    if re.search(r"阻斷服務|DDoS", text, re.I):
        return "dos"
    if re.search(r"SSL|TLS|加密|憑證|金鑰交換|CBC|RC4|FIPS|HSTS|POODLE|FREAK|Logjam", text, re.I):
        return "crypto"
    if re.search(r"未經驗證|未經認證|預設社群|危險的 HTTP|TRACE|TRACK|未強制|未加密|Telnet|XDMCP|VNC|X11", text, re.I):
        return "access_control"
    if re.search(r"資訊洩露|時間戳記|Echo|QOTD|mDNS|NTP|偵測到 X 伺服器|目錄|預設檔案", text, re.I):
        return "information"
    return "general"


def chinese_description(name: str, severity: str) -> str:
    risk = SEVERITY_TC.get(severity, severity)
    category = vulnerability_category(name)
    detail = {
        "lifecycle": "該軟體或平台版本已低於安全基準、存在已知弱點或已停止維護，可能無法持續取得安全更新，攻擊者可利用公開弱點造成未授權存取、權限提升、服務中斷或程式碼執行。",
        "code_execution": "此弱點可能因輸入驗證、記憶體處理或通訊協定實作不當，使攻擊者在未充分授權的情況下執行任意程式碼、提升權限或造成系統異常。",
        "dos": "此弱點可能被特製封包或大量請求觸發，造成服務資源耗盡、程序崩潰或網路設備無法正常回應，進而影響系統可用性。",
        "crypto": "此弱點涉及過時通訊協定、弱式加密套件、金鑰長度不足或憑證設定不當，可能降低傳輸機密性與完整性，並增加降級、竊聽或中間人攻擊風險。",
        "access_control": "此弱點顯示服務認證、存取控制或安全組態未妥善設定，可能允許未授權連線、使用預設資訊、呼叫危險功能或以明文方式傳輸敏感資料。",
        "information": "此服務或組態可能揭露系統版本、網路資訊、時間資訊或其他環境細節，攻擊者可利用這些資訊進行主機識別、攻擊面盤點或後續弱點利用。",
        "general": "此弱點反映受影響服務或元件存在安全組態、程式實作或版本管理問題，可能造成資訊洩露、未授權存取、服務中斷或後續攻擊利用。",
    }[category]
    return f"掃描結果顯示受影響主機存在「{name}」，風險等級為{risk}。{detail}"


def chinese_solution(name: str) -> str:
    category = vulnerability_category(name)
    action = {
        "lifecycle": "盤點受影響版本與相依性，依原廠安全公告升級至仍受支援且已完成安全修補的版本；升級前應於測試環境驗證相容性，完成後重新掃描確認弱點已排除。",
        "code_execution": "依原廠安全公告套用修補程式或升級至安全版本，並限制受影響服務僅允許必要來源存取；若無法立即修補，應先隔離服務、停用非必要功能並加強異常行為監控。",
        "dos": "依原廠公告更新設備或服務版本，限制可存取來源與請求速率，關閉不必要的回應功能；完成調整後執行壓力測試與弱點複測，確認服務可正常運作。",
        "crypto": "停用過時的 SSL／TLS 版本與弱式加密套件，採用 TLS 1.2 以上及符合組織政策的強式演算法；更新正確且受信任的憑證與金鑰設定，完成後重新檢測。",
        "access_control": "停用非必要服務與危險功能，移除預設帳號、社群字串或未驗證存取方式，並以防火牆、ACL 與最小權限原則限制來源；完成設定後重新掃描驗證。",
        "information": "關閉非必要的資訊回應與預設服務，限制查詢來源，減少版本與環境資訊揭露；同步檢視防火牆與服務設定，完成後重新掃描確認資訊不再外洩。",
        "general": "依原廠安全公告與安全組態基準修正受影響元件，套用必要更新、限制存取來源並停用非必要功能；完成後重新掃描，確認弱點已改善。",
    }[category]
    return f"針對「{name}」，{action}"


def localize_va_findings(findings) -> None:
    """Normalize all VA display text to grammatical Traditional Chinese.

    English source descriptions and solutions are deliberately not copied into
    the report.  Chinese ProjectSetting overrides are preserved after removing
    prohibited helper labels.
    """
    for finding in findings:
        name = localize_name(finding.plugin_id, finding.name)
        desc = _sanitize(finding.description)
        solution = _sanitize(finding.solution)
        finding.name = name
        finding.description = desc if _has_chinese(desc) else chinese_description(name, finding.severity)
        finding.solution = solution if _has_chinese(solution) else chinese_solution(name)
