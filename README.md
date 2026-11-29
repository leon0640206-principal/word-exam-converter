# Word 數學考卷轉換神器

將 AI（ChatGPT、Claude、Gemini、DeepSeek 等）產出的 Markdown + LaTeX 數學試題，一鍵轉換為符合台灣國高中段考／模擬考規範的 Word（`.docx`）考卷。

## 主要功能

- **多規格考卷範本**：支援 **JIS B4（257 × 364 mm）** 與 **A4（210 × 297 mm）**，可自由切換**雙欄考卷**或**單欄詳解**版面，預設中文標楷體 13pt、英數 Times New Roman 13pt。
- **LaTeX 語法清理**：自動統一 `\[...\]`、`\(...\)` 為 `$$...$$` / `$...$`，修正 `\textbf`、`\boldsymbol` 與公式頭尾空白。
- **智慧算式分流（防 Word 卡死）**：僅將分數、根號、次方、幾何符號等複合公式轉為 Word 原生 OMML 方程式；純數字、單一變數則自動脫殼為純文字，徹底避免複製貼上卡頓。
- **考卷排版修復與表格美化**：自動全形化手寫作答括號 `（　　）`、修正表格與清單黏連，並為所有表格加上標準黑色實線框線、置中與跨頁防斷裂。
- **雲端多人安全轉檔**：使用獨立暫存目錄處理輸出檔，避免多人同時轉檔互相覆蓋。

## 本機執行

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 部署至 Streamlit Community Cloud

1. 將本專案推送至 GitHub Repository。
2. 前往 [share.streamlit.io](https://share.streamlit.io/) 登入 GitHub 並點選 **Create app**。
3. 選擇此 Repository、分支 `main`、主程式 `app.py`，點選 **Deploy!** 即可自動安裝 `packages.txt` 中的 `pandoc` 與 Python 套件並上線。
