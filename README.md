# VA / WVA 整合報告產製工具 v1.0.9

本工具將 Nessus 主機弱點掃描（VA）與 HCL AppScan 網站弱點掃描（WVA）整合為同一套流程。核心設計不再依賴固定 `document.tables[n]`，而是依 Word 表頭、黃色標記與巨集名稱定位資料區塊，因此範本增刪固定段落時較不容易錯位。

## 支援輸入

- Nessus CSV
- Nessus `.nessus`
- HCL AppScan XML
- 舊版 WVA `all.csv`

## 操作方式

1. 執行 `install_requirements.bat`。
2. 將掃描檔放入 `Projects\Input`。
3. 開啟 `Projects\Conf\ProjectSetting.xlsx`，填寫「專案報告參數」、「掃描結果檔」及「VA主機清單」。
4. 執行 `generate_va_wva_report.bat`；也可分別執行 `generate_va_report.bat` 或 `generate_wva_report.bat`。
5. 報告位於 `Projects\Output`；標準化資料與統計檔位於 `Projects\Temp`。

## Word 範本規則

### VA

- 黃色標記代表動態資料區。
- 大型表格以表頭辨識，例如「項次／IP／嚴重／高／中／低／弱點總數」。
- 弱點改善建議表以「弱點名稱、弱點編號、弱點說明、修補建議、IP 清單」辨識並自動複製。
- 嚴重、高、中、低風險各自保留獨立章節；每個弱點各建立一張表格，表格間保留段落避免視覺合併。
- 任一風險章節沒有資料時，仍保留章節標題與表題，並建立一張內容為 `N/A` 的弱點表格。
- 表 6 沒有弱點資料時，保留欄位標題並建立一列 `N/A`。
- 未反黃的固定文字與版面不主動改寫。

### WVA

- 支援 `{CustomerName}`、`{ProjectName}`、`{TitleDate}`、`{TitleName}`、`{Count_*}` 巨集。
- 同時保留舊版 WVA_ReportGenerator 的統計表、弱點摘要、改善建議與附件產製邏輯。
- 「貳、依據受影響系統」依 `WVA範圍與數量` 的網站順序建立系統區段，並在 Critical／High／Medium／Low 下填入該系統對應的弱點名稱與 URL；沒有資料時顯示 `N/A`。

## ProjectSetting 主要工作表

- `專案報告參數`：報告類型、客戶、專案、範本、風險層級與輸出設定。
- `掃描結果檔`：可同時列多個 VA/WVA 輸入檔。
- `VA主機清單`：VA 專用主機範圍，直接對應 Word「弱點掃描範圍列表」；內建 368 筆範例資料與欄位說明。
- `WVA範圍與數量`：WVA 專用服務範圍；程式仍相容舊版「服務範圍與數量」工作表名稱。
- `弱點文字覆寫`：用 Plugin ID 或原始弱點名稱覆寫中文名稱、說明與修補建議。

## 指令列

```bat
python main.py validate --setting Projects\Conf\ProjectSetting.xlsx
python main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type AUTO
python main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type VA
python main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type WVA
```

## 與舊版差異

- 移除 Excel COM、ImageGrab 與固定表格索引依賴。
- 統一資料模型與風險層級，Critical/High/Medium/Low 均原生支援。
- Informational/None 預設不列入報告。
- 可在同一 ProjectSetting 中混合多個 VA/WVA 掃描檔。
- 每次產製會輸出標準化 `all.csv` 與 `summary.xlsx`，便於除錯及後續分析。

## VA/WVA 專屬參數

同一份設定檔可分別指定 `VACustomerName`、`WVACustomerName`、`VAProjectName`、`WVAProjectName`、`VAExecuteDate`、`WVAExecuteDate`。未填寫時會回退到共用參數。

WVA Logo 可在 `CustomerLogoPath` 填入相對路徑，例如 `Projects/Conf/customer_logo.png`；未提供時會移除 `{CustomerLogo}` 佔位文字。

## 內建煙霧測試

範例輸入檔已放在 `Projects\Input`。可執行：

```bat
python tests\smoke_test.py
```

測試會確認 VA/WVA 解析數量、風險統計與弱點種類數是否符合範例資料。


## v1.0.9 修正

- 所有工具與交付檔名均使用英文，ZIP 內不包含中文檔名。
- VA 專案成員表會依 `ProjectSetting.xlsx` 的「專案成員」工作表更新。
- VA/WVA 摘要、版本與執行時程中的日期只顯示日期，不顯示 `00:00:00`。
- VA/WVA 保密宣告中的客戶名稱與「數聯資安股份有限公司」自動加上底線。
- 執行計畫表逐列沿用範本格式，最後一列交付文件不會被改成其他列的字型。
- WVA 結論已支援 `{Count_Critical}`。
- VA/WVA 逐弱點分表、空資料 `N/A` 與 WVA 風險配色已改為內建規則，不再需要 ProjectSetting 參數。
- `VA_Report_Template.docx` 完整採用本次提供的 VA 範本原檔；產製器改以該範本的黃色 Run、表頭與章節標題定位資料，不再套用先前版本的範本。
- 範本中的通用客戶文字僅在黃色標記位置替換，避免誤改固定文字「數聯資安股份有限公司」；封面日期亦依該範本的黃色日期欄位載入。
- 移除「表 3：弱點掃描範圍列表」前方誤植的 `a`，並保留 Word 表題與表目次欄位。
- 表 6 的風險等級字體顏色會參照表 5 的嚴重、高、中、低配色自動套用。
- VA 所有弱點均先套用 Plugin ID 中文名稱字典，再產生符合中文文法的弱點說明與修補建議；不輸出掃描器原始英文說明或原始修補建議。
- 根因分析表依嚴重、高、中、低分別產生原因分析、改善方式及緩解措施的條列內容，並帶入實際數量、弱點種類與受影響 IP。
- 第四章每一個實際弱點表格均有獨立 `SEQ 表` 動態表題；導言使用 `REF`，表目次沿用 `TOC/PAGEREF` 欄位。弱點數量變動後，Microsoft Word 可自動更新表號與表目次。
