# 報告格式與誤植檢查

上傳 Word 報告、附件 Excel 與過去範例，自動檢查：

- **規則檢查**（不需登入、免費）：圖表編號連續性與重複、內文引用不存在的表／圖、表格下方缺「資料來源」、中文段落半形標點、各樣式的字型／字級／對齊／縮排與範例不一致
- **Claude 深度檢查**（需登入）：內文數字與表格、Excel 對不上，表格加總與成長率驗算，錯字、名稱與單位前後不一致，與範例的寫作慣例差異

結果以 **Word 註解** 標在原文上（高嚴重度另加黃色螢光），可下載標註版 .docx 與問題清單 CSV。

## 連線 Claude 的兩種方式

**1. 本機 Claude Code 模式（用訂閱，不需 API 金鑰）**
在自己電腦安裝 [Claude Code](https://claude.com/claude-code) 並用 Pro/Max 帳號登入（終端機執行 `claude`），
再於本機執行此網站（見下方），側邊欄選「本機 Claude Code（用訂閱）」。會使用你的訂閱額度。
部署在 Streamlit Cloud 的網站沒有這個選項。

**2. API 金鑰模式**
在側邊欄貼上自己的 Anthropic API 金鑰（到 [Claude Console](https://platform.claude.com/settings/keys) 建立），
費用記在各自的帳號。金鑰只存在該使用者的瀏覽工作階段，不寫入伺服器或檔案。

## 本機執行

```bash
python -m venv .venv
.venv\Scripts\activate        # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## 部署到 Streamlit Community Cloud（從 GitHub）

1. 把此資料夾推到 GitHub repo
2. 到 https://share.streamlit.io 用 GitHub 登入 → **Create app** → 選 repo、分支 `main`、主檔 `app.py`
3. （選用）在 **Advanced settings → Secrets** 貼上 `APP_PASSWORD = "..."`，限制只有知道通行碼的人能進站
4. Deploy

## 限制

- 只支援 .docx / .xlsx / .xlsm / .csv；舊版 .doc / .xls 請先另存新格式
- Excel 公式讀的是快取結果，檔案需在 Excel 中存過檔
- 圖片內的文字與圖表數值不會被檢查
- Claude 的判斷可能有誤，請以人工確認為準

## 結構

```
app.py                 Streamlit 介面
checker/docx_parser.py Word 拆成 P#/T# 區塊並取格式
checker/excel_parser.py Excel 轉成含儲存格座標的文字
checker/rules.py       規則檢查
checker/llm.py         Claude 檢查（結構化輸出）
checker/annotate.py    寫入 Word 註解
cli.py                 命令列工具（Claude Code skill 使用）
```
