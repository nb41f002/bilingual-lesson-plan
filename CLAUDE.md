# CLAUDE.md

這個 repo 是一個 AI 技能：**雙語教案產生器**。

- 先讀 `SKILL.md`，照它的流程做：選版本（A 林子斌競賽版／B 中文 108 課綱／C 臺南高實玫版）→ 讀對應 `prompts/` 指令全文 → 一次問完必填欄位 → 照 `templates/` 空白範本寫出完整教案 Markdown → 用 `scripts/md_to_docx.py` 轉成 `.docx`。
- 需要課綱代碼、官方範例、沃土模式或 CLIL 資料時查 `knowledge/`；查不到就標「待查」，不要編造。
- 不呼叫任何付費 API；整份教案由你直接寫。
- 交付時說明版本、檔案完整路徑，並提醒使用者對照 CIRN（https://cirn.moe.edu.tw/）核對代碼。
- 給人用的網頁在 `index.html`，不用改它。
