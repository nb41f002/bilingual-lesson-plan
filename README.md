# 雙語教案產生器（bilingual-lesson-plan）

給師培生與在職教師的免費網頁工具：選版本、填單元資料、一鍵複製，貼到 ChatGPT／Gemini／Claude 就能產出對應格式的完整教案；附三份 Word 空白範本下載。

線上使用：https://nb41f002.github.io/bilingual-lesson-plan/

## 三種版本

| 代號 | 名稱 | 格式依據 | 適用 |
|---|---|---|---|
| A | 雙語教案設計（競賽版 v3） | 林子斌教授團隊格式（國教署官方徵選格式）＋沃土模式 FERTILE 七大原則＋Bloom 認知矩陣 | 教育部國教署優良雙語教學教案徵選、各縣市雙語教案徵選 |
| B | 一般教案設計（中文 v3） | 108 課綱素養導向普通教案格式，含差異化措施欄 | 中文公開授課、實習教案、教案徵選、資源班與特教班 |
| C | 雙語教案設計（臺南版） | 高實玫教授團隊格式（臺南市 109 年 2 月修訂版 CLIL 格式） | 臺南市雙語實驗計畫教案徵選、臺南市雙語教學實驗學校 |

## 給 AI 用（整個 repo 就是一個技能）

這個 repo 除了網頁，也是一個可以直接交給 AI 的技能。把 repo 網址給會讀網頁或跑指令的 AI（Claude Code、Codex、Cursor、或能讀網址的對話），它會讀 `SKILL.md` 的流程，問清欄位後直接寫出教案並轉成 `.docx`。

- `SKILL.md`：技能本體（版本選擇、流程、品質檢核、知識庫位置）
- `AGENTS.md`、`CLAUDE.md`、`.github/copilot-instructions.md`：各家 AI 工具的入口，都指向 `SKILL.md`
- `knowledge/`：原專案知識庫 11 份文字版（課綱綱要、議題融入、沃土模式、CLIL 資源書、官方範例）
- `scripts/md_to_docx.py`：教案 Markdown 轉 Word 腳本（需要 `python-docx`）

起手句（複製貼給 AI）：

> 請先讀 https://raw.githubusercontent.com/nb41f002/bilingual-lesson-plan/main/SKILL.md ，照它的流程幫我設計教案。

## 目錄

- `index.html` — 網頁本體（表單＋組訊息＋複製）
- `SKILL.md` — AI 技能本體
- `prompts/` — 三份指令原文 `.md`（下載用）
- `prompts-data.js` — 由 `prompts/` 產生的指令內嵌資料
- `templates/` — 三份空白範本 `.md` 與 `.docx`
- `knowledge/` — 原專案知識庫文字版
- `scripts/` — `md_to_docx.py` 轉檔腳本
- `references/` — 平台相依句對照與版本日期
- `rwd-base.css`、`wren-sign.css` — 共用跨裝置底稿與開發者署名樣式
- `favicon.svg` — 網站圖示

## 來源

原為 2026 雙語營隊教師版課表網頁（小蚵人冒險公會）上的「雙語教案產生器」按鈕，連往當時建立的 Custom GPT 與 Gemini Gem。平台連結失效後，由 Zoe 的 Claude Projects 備份（2026-05-04 至 2026-05-11 的三個專案）還原三套系統指令、知識庫文字與空白範本。本 repo 只放指令與空白範本，不放學生資料。空白範本的 `.docx` 由文字版重建，欄位順序與表格結構一致，細部字型間距可在 Word 微調。
