# iDRAC Lifecycle Log 分類標色與分析工具

## 使用方法

【工具1】網頁版：https://dustinchen26.github.io/lc_log_marker

【工具2】python版：
```bash
python lc_log_marker.py
```

## 【工具1】網頁版 Lifecycle Log 分類標色與分析工具
一個基於純前端 HTML/JavaScript 開發的輕量化 Web 工具，專門用於解析 Dell PowerEdge 伺服器的 **iDRAC Lifecycle Log (CSV)**。此工具可自動對日誌進行事件分類、樣式標色、重要關鍵字過濾，並進行 **BIOS Recovery** 關聯性分析，最後自動導出格式完美的帶樣式 Excel 檔案（`.xlsx`）。

## 🚀 使用方法

1. **開啟工具**：
   直接雙擊 `index.html` 檔案以瀏覽器開啟（建議使用 Chrome、Edge）。

2. **匯入 Lifecycle Log**：

   * 將從 iDRAC 匯出的 `Lifecycle Log.csv` 檔案**拖曳**至頁面中央的投放區，或點擊投放區手動選擇檔案。

   * *註：CSV 檔案欄位需包含 `Timestamp`, `Sequence`, `Severity`, `Event Code`, `Message`。*

3. **設定選項與下載**：

   * **標記等級**：可切換為「 Level 1（預設，只標關鍵事件）」或「 Level 2（包含開關機與相關事件）」。

   * **自動下載**：預設勾選「上傳後自動下載 XLSX」，分析完成後會自動產生並下載 `[原檔名]_marked.xlsx`。

4. **線上預覽與切換 Tab**：

   * **Summary**：顯示 Service Tag、時間範圍、BIOS Recovery 分析表格與事件統計。

   * **LC Log**：顯示完整排序後的 Lifecycle Log 明細。

   * **Key Events**：僅顯示符合當前標記等級（`Show? = V`）的關鍵事件。

   * **Legend**：查看各顏色群組代表的事件定義與說明。

## 📝 檔案導出結構

導出的 `.xlsx` 檔案包含以下四個頁籤 (Worksheets)：

1. **`Summary`**：包含 Log 基礎資訊、BIOS Recovery 觸發與時間軸分析、事件類別統計表及 `SUP0518` 韌體更新成功紀錄。

2. **`LC Log`**：依 Sequence 排序的完整 Log 清單（具備標頭凍結與自動篩選）。

3. **`Key Events`**：僅過濾並顯示重要關鍵事件。

4. **`Legend`**：顏色說明與注意事項。

# 【工具2】python 版 iDRAC Lifecycle Log 分類標色與分析工具

`lc_log_marker.py` 是一個基於 Python 的自動化命令列工具，專為解析、分類 Dell PowerEdge 伺服器的 **iDRAC Lifecycle Log**（支援 `.csv` 及 `.xlsx` 格式）而設計。此工具會自動分析 log 中的關鍵事件、標記樣式與顏色、追蹤韌體更新歷程，並針對 **BIOS Recovery** 進行前因後果的關聯性分析，最後產出格式完整的帶樣式 Excel 報告（`*_marked.xlsx`）。

## 💻 環境要求與安裝

* **Python 版本**：Python 3.7+
* **依賴套件**：`pandas`, `openpyxl`（**執行腳本時會自動檢查並安裝**，無需手動處理）。

## 🚀 使用方法

### 1. 預設執行（批次處理）
若不帶任何參數，腳本會自動搜尋**同目錄下**所有名稱包含 `*Lifecycle Log*.csv` 或 `.xlsx` 的檔案並進行處理：

```bash
python lc_log_marker.py
```

### 2. 指定單一或多個檔案
您可以傳入一個或多個檔案路徑（支援萬用字元 `*`）：

```bash
# 處理單一檔案
python lc_log_marker.py "2026-11-02_Lifecycle Log.csv"

# 處理資料夾內所有 csv 檔案
python lc_log_marker.py ./logs/*.csv
```

### 3. 指定輸出檔名 (`-o` / `--output`)
*(僅在處理單一檔案時有效)*

```bash
python lc_log_marker.py input_log.csv -o my_analysis_report.xlsx
```

### 4. 調整標記層級 (`--show-level`)

```bash
# 只標記 Level 1 關鍵事件（預設）
python lc_log_marker.py log.csv --show-level 1

# 連同 Level 2 開關機與相關事件一同標記 Show? = V
python lc_log_marker.py log.csv --show-level 2
```

---

## 📊 產出報告頁籤 (Worksheets) 結構

執行完成後會產生 `[原檔名]_marked.xlsx`，內含 4 個工作表：

| 頁籤名稱 | 說明 |
| :--- | :--- |
| **`Summary`** | 包含系統基本資訊 (Service Tag、時間範圍)、**BIOS Recovery 關聯分析表**、基於 Excel 公式連動的**事件計數表**以及**韌體更新歷程 (`SUP0518`)**。 |
| **`LC Log`** | 完整的 Lifecycle Log，以 Sequence 降冪排序（最新到最舊）。自動套用標頭顏色、欄位凍結與自動篩選 (AutoFilter)。 |
| **`Key Events`** | 僅擷取 `Show? = V` 的重點事件，方便直接複製貼至 JIRA、Bug Tracker 或報告中。 |
| **`Legend`** | 說明各顏色群組代表的事件類別與規則定義。 |

