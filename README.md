# EKG 門診報表 Excel 產生器（Streamlit）

透過上傳多個 EKG PDF 檔案，自動依檔名解析執行日與病歷號，再由使用者於表格填入或批次套用「開單日」，自動結合「代班醫師年曆」與星期分配表帶出入賬醫師，一鍵產出標準 5 欄 Excel（`.xlsx`）報表。

## 欄位轉換規則

範例檔名：`EK_00006679_[20261214163631]_____[]_.pdf`

| Excel 欄位 | 來源與轉換規則 | 範例結果 |
| --- | --- | --- |
| **執行日** | 取 `[YYYYMMDD...]` 中的西元日期並轉為民國年 | `1151214` |
| **病歷號** | 取第一組底線後的數字，保留前導零（文字格式） | `00006679` |
| **開單日** | 預設空白，由使用者逐筆輸入或批次套用（支援 `1151214`、`115/12/14`、`2026-12-14`） | `1151216` |
| **入賬醫師** | 依「開單日」優先查詢代班年曆；若未設代班則依開單日星期幾帶入原醫師編號 | `16187` |
| **醫師姓名** | 與入賬醫師編號對應的姓名；代班日顯示代班醫師姓名 | `林中行` |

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

Streamlit Community Cloud 休眠或重啟時會清除本機暫存檔。為確保「代班醫師年曆」永久保存，且不影響您 GitHub 帳號的其他專案，請依照以下 3 步驟完成設定（**全程免費、不消耗 AI Token**）：

### 步驟一：建立專屬私人資料 Repo（隔離權限用）
1. 前往 [GitHub 新增 Repo 頁面](https://github.com/new)。
2. **Repository name** 填入例如 `ekg-schedule-data`。
3. 權限務必選擇 **Private（私人）**（避免排班資料公開）。
4. 勾選 **Add a README file**（確保 `main` 分支自動建立）。
5. 點選 **Create repository** 完成建立。

### 步驟二：建立最小權限 GitHub Token
1. 直接開啟 [建立 Fine-grained Token 頁面](https://github.com/settings/personal-access-tokens/new)（或點右上角頭像 → **Settings** → 左側最底部 **`<> Developer settings`** → **Personal access tokens** → **Fine-grained tokens** → **Generate new token**）。
2. **Token name** 填入例如 `ekg-schedule-sync`。
3. **Expiration（有效期限）**：若幫外單位建置且不想定期換發，可選 **No expiration**（因僅限單一私人資料 Repo，風險已隔離）；若偏好定期輪換，可選 90 天或 1 年。
4. **Repository access** 選擇 **Only select repositories** → 僅勾選步驟一建立的 **`ekg-schedule-data`**。
5. **Permissions → Repository permissions**：找到 **Contents**，改為 **Read and write**（其餘全部保持 `No access`）。
6. 拉到最下方點選 **Generate token**，並**立即複製**產生的 `github_pat_...` 字串（離開頁面後無法再次查看）。

### 步驟三：貼入 Streamlit Cloud Secrets
1. 前往 [Streamlit Community Cloud](https://share.streamlit.io/) → 找到本應用程式 → 點選右下角或右上角 **Settings → Secrets**。
2. 貼上以下內容（將 Token 與 Repo 改為您的實際值）並按 **Save**：

```toml
GITHUB_TOKEN = "github_pat_請貼上步驟二複製的字串"
GITHUB_REPO = "ax02tom2/ekg-schedule-data"
GITHUB_BRANCH = "main"
GITHUB_SCHEDULE_PATH = "data/substitute_schedule.json"

# 多人編輯權限（一般人員：可改代班，不可刪除異動紀錄）
# 若人員離職或異動，直接刪除該行即可，不影響其他人
[schedule_users]
"A12345" = "A12345"
"A67890" = "A67890"

# 管理員權限（可改代班，且額外擁有清空網頁異動紀錄權限；建議使用專屬強密碼）
[schedule_admins]
"您的管理員帳號" = "您的專屬強密碼"

# （選配）若希望異動紀錄同時顯示「姓名（員編）」，也可改用以下寫法：
# [schedule_users.A12345]
# name = "林護理師"
# password = "A12345"
```

3. 儲存後回到網頁重新整理，側邊欄顯示 **「☁️ 雲端永久同步已啟用」** 即設定完成（之後休眠或重開網頁，年曆資料皆會永久保留）。

> **安全提醒**：切勿將 `GITHUB_TOKEN` 寫入程式碼或提交至 Git；若未來不再使用或懷疑外洩，隨時至 [GitHub Token 清單頁](https://github.com/settings/personal-access-tokens) 點選 **Revoke** 即可立即撤銷。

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
