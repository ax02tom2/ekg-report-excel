# EKG 門診報表 Excel 產生器（Streamlit）

透過上傳多個 EKG PDF 檔案，自動依檔名解析欄位並產出指定格式的 Excel（`.xlsx`）報表。

## 欄位轉換規則

範例檔名：`EK_00006679_[20261214163631]_____[]_.pdf`

| Excel 欄位 | 來源與轉換規則 | 範例結果 |
| --- | --- | --- |
| **執行日** | 取 `[YYYYMMDD...]` 中的西元日期並轉為民國年 | `1151214` |
| **病歷號** | 取第一組底線後的數字，保留前導零（文字格式） | `00006679` |
| **入賬醫師** | 依執行日判斷星期幾，對應醫師分配表編號 | `10204` |

### 入賬醫師對照表

| 星期 | 醫師 | 編號 |
| --- | --- | --- |
| 星期一 | 宋立勤 | `10204` |
| 星期二 | 高白風 | `12318` |
| 星期三 | 林中行 | `16187` |
| 星期四 | 邱淳志 | `17257` |
| 星期五 | 李文興 | `17546` |
| 星期六 | 邱寬饒（反黑） | `17588` |
| 星期日 | 李文興（反黑） | `17546` |

## 部署到 Streamlit Community Cloud

1. 前往 [Streamlit Community Cloud](https://share.streamlit.io/) 並登入 GitHub。
2. 點選 **Create app** → 選擇此 Repository。
3. **Main file path** 填入 `app.py`。
4. 點選 **Deploy** 即可完成上線。

## 本機執行

```bash
pip install -r requirements.txt
streamlit run app.py
```
