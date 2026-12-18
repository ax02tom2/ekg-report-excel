# EKG 門診報表 Excel 產生器（Streamlit）

透過上傳多個 EKG PDF 檔案，自動依檔名解析執行日與病歷號，再由使用者於表格填入或批次套用「開單日」，自動結合「代班醫師年曆」與星期分配表帶出入賬醫師，一鍵產出標準 4 欄 Excel（`.xlsx`）報表。

## 欄位轉換規則

範例檔名：`EK_00006679_[20261214163631]_____[]_.pdf`

| Excel 欄位 | 來源與轉換規則 | 範例結果 |
| --- | --- | --- |
| **執行日** | 取 `[YYYYMMDD...]` 中的西元日期並轉為民國年 | `1151214` |
| **病歷號** | 取第一組底線後的數字，保留前導零（文字格式） | `00006679` |
| **開單日** | 預設空白，由使用者逐筆輸入或批次套用（支援 `1151214`、`115/12/14`、`2026-12-14`） | `1151216` |
| **入賬醫師** | 依「開單日」優先查詢代班年曆；若未設代班則依開單日星期幾帶入原醫師編號 | `16187` |

### 預設入賬醫師對照表

| 星期 | 醫師 | 編號 |
| --- | --- | --- |
| 星期一 | 宋立勤 | `10204` |
| 星期二 | 高白風 | `12318` |
| 星期三 | 林中行 | `16187` |
| 星期四 | 邱淳志 | `17257` |
| 星期五 | 李文興 | `17546` |
| 星期六 | 邱寬饒（反黑） | `17588` |
| 星期日 | 李文興（反黑） | `17546` |

## 代班醫師年曆・永久保存設定（Streamlit Community Cloud）

Streamlit Community Cloud 休眠或重啟時會清除本機暫存檔。為確保「代班醫師年曆」永久保存，請在 Streamlit Cloud 後台的 **Settings → Secrets** 加入以下設定（建議指向一個**私人 Repo**，避免排班資訊公開）：

```toml
GITHUB_TOKEN = "github_pat_請填入你的FineGrainedToken"
GITHUB_REPO = "ax02tom2/ekg-schedule-data"   # 可改為私人 Repo 或本 Repo
GITHUB_BRANCH = "main"
GITHUB_SCHEDULE_PATH = "data/substitute_schedule.json"

# 選配：若未來希望限制只有知道密碼的人才能修改代班年曆，取消下行註解即可自動啟用
# SCHEDULE_ADMIN_PASSWORD = "請設定強密碼"
```

### 建立最小權限 GitHub Token（資安建議）
1. 前往 GitHub → **Settings → Developer settings → Personal access tokens → Fine-grained tokens**。
2. 點選 **Generate new token**。
3. **Repository access** 選擇 **Only select repositories**，僅勾選用來存放年曆 JSON 的單一 Repo（建議使用私人 Repo）。
4. **Permissions → Repository permissions → Contents** 設為 **Read and write**，其餘權限全部維持 `No access`。
5. 將產生的 Token 貼入 Streamlit Cloud 的 **Secrets**（切勿寫入程式碼或提交至 Git）。

## 資安與隱私防護

- **不讀取病歷內容**：僅解析上傳 PDF 的檔名，不讀取或儲存 PDF 檔案內容。
- **防 Excel 公式注入**：所有匯出儲存格皆設為文字格式（`@`）並進行公式字元防禦。
- **防 XSS 與路徑遍歷**：所有動態文字於 HTML 渲染前均經 `html.escape` 跳脫；檔名與 JSON 路徑均經嚴格白名單驗證。
- **防 SSRF 與機密外洩**：GitHub API 固定指向 `https://api.github.com`，Token 僅由 `st.secrets` / 環境變數讀取，絕不出現在錯誤訊息或介面中。
- **版本衝突保護**：寫入 GitHub 時使用 SHA 樂觀鎖，避免多人同時修改互相覆蓋。

## 本機執行與測試

```bash
pip install -r requirements.txt
python -m unittest discover -s tests -v
streamlit run app.py
```
