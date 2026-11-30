---
name: worship-program-ppt
description: 把中文／粵語基督教主日崇拜程序表（PDF 或 Word）轉成固定格式的本地 .pptx 投影初稿。自動擺放封面、環節分隔頁、RCUV 和合本修訂版（神版）經文、詩歌歌詞頁（對接 Google Drive「03 Lyrics Library」verified/draft/needs_fix 分流庫，新歌自動上網查詞並存 draft Google Doc，於 Speaker Notes 記錄狀態與來源 URL）、內建固定禮文（使徒信經、主禱文、獻禮文、祝福啟應文）、代禱與家事分頁，並套用內嵌通用背景。家事分享只把粗體／標題標註（如【】開頭）嘅事項放上投影，普通字體通告保留喺 PDF 唔入 PPT。當使用者提到崇拜程序表、主日崇拜、教會投影、詩歌／歌詞／經文／家事分享排PPT，或要把一份崇拜通告文件轉成投影片時使用。
---

# 崇拜程序表 → 固定格式 PPTX 生成器

## 用途

輸入一份崇拜程序表（PDF／Word／純文字），輸出 16:9 本地 `.pptx` 初稿：版面、字號、背景、固定禮文、經文排版、詩歌歌詞頁照既有教會慣例；講道圖文頁同詩歌專用背景留待人手處理。

## 工作流程

1. **提取程序表內容**：用 PDF／文件工具讀取程序表，識別崇拜次序、環節、詩名出處、經文參考、代禱事項、家事消息（核對粗體／【】標題）。
2. **處理詩歌歌詞（始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌）**：
   - 序樂（PRELUDE）同退殿奏樂（POSTLUDE）只需分隔頁，唔排歌詞；獻禮文與阿們頌用內建固定禮文／樂譜。
   - **步驟 A — 查共用歌詞庫**：對每首需要歌詞嘅歌，執行 `scripts/lyrics_lib.py lookup --title "<歌名>" --source "<出處>"` 查詢 Google Drive「`03 Lyrics Library`」：
     - 命中 `verified/`：直接採用（`lyrics_status: "verified"`），唔使再上網搵。
     - 命中 `draft/`：暫時採用並標記 `lyrics_status: "draft"`（提醒尚未移至 `verified/`）。
     - 命中 `needs_fix/`：**唔好當正確歌詞使用**，睇清楚檔內備註，按需要重新搵對應詩集／譯本，或留空 `slides` 改出占位頁並把備註寫入 Speaker Notes。
   - **步驟 B — 上網搵新歌（庫內 `missing` 時）**：
     - 如果有 **≥ 2 首新歌**，可開並行 subagent（必須用具備上網能力嘅 `self` subagent，唔好用無網嘅 `research`）每首獨立搜尋歌詞、核對詩集／版權出處與來源 URL，最後由主 Agent 整合；得 1 首就直接查。
     - **雙語詩歌**（例如標題並列中英文）同時搵中文同英文歌詞，分開放入 `slides_zh` 同 `slides_en`，生成器會固定**先出全部中文頁，再出全部英文頁**。
     - 每頁 2–4 句分頁；搵到可靠歌詞後，用 `scripts/lyrics_lib.py save-draft --json <song.json>` 存成 **Google Doc** 放入 `03 Lyrics Library/draft/`，並於 spec 填 `lyrics_status: "draft"` 及 `lyrics_url`。
     - **禁止憑記憶硬作歌詞**：若傳統詩集版本唔確定或網上搵唔到，留空 `slides` 改出占位頁（`lyrics_status: "missing"`），喺 Speaker Notes 寫低搜尋情況俾人手補上。
3. **填寫 spec JSON**：照 `references/spec-schema.md` 結構把內容寫成一份 program JSON。範例：`references/example-program.json`。
   - 經文 `segments` 用繁體書卷全名；跨章／多段拆多個 segment。
   - 家事照程序表原序列出（只放粗體／【】事項，用 `n` 保留原文編號），短項配對由生成器處理，唔好預先自行夾頁。
4. **執行生成器**：
   ```bash
   python3 scripts/build_pptx.py --spec program.json --out "輸出.pptx"
   ```
   選用自訂背景：`--bg <圖片路徑>`（預設 `assets/bg_sunrise.png`）。
5. **核對輸出**：檢查頁數、經文節數、每首歌嘅歌詞狀態（`verified` / `draft` / `missing`）同 Speaker Notes URL、雙語歌次序（先全中後全英）、結尾次序（差遣 → 祝福 → 阿們頌 → 奏樂 → 清潔）、家事配對有冇跨項。
6. **交待人手／Franky 校對**：
   - 列出今週每首歌嘅狀態（邊幾首係 `verified`、邊幾首新入 `draft/` 待核對、邊幾首 `missing` 要補）。
   - 校對完喺 Google Drive 將 `draft/` 內正確歌詞檔拖去 `verified/`，有錯移去 `needs_fix/` 並加備註。
   - 講道圖文頁、詩歌專用背景按需要人手補上。

## 規格參考

- **版面／字號／配色／留白／過濾規則**：`references/format-spec.md`
- **JSON 欄位、環節類型、家事配對規則**：`references/spec-schema.md`
- **歌詞庫資料夾分流、Google Doc 模板與 `lyrics_lib.py` 用法**：`references/lyrics-library-format.md`
- **固定禮文原文（信經、主禱文、獻禮文、祝福）**：`references/liturgy.md`
- **經文 helper**：`scripts/rcuv_bible.py`，書卷對照 `scripts/rcuv_books.json`；來源 RCUV 神版 `https://rcuv.hkbs.org.hk/`。
- **歌詞庫 helper**：`scripts/lyrics_lib.py`，對接 Google Drive「`03 Lyrics Library`」（`verified/`、`draft/`、`needs_fix/`）。

## 重要約束

- 經文固定用和合本修訂版（神版），唔好混用其他譯本；經文由 helper 從 RCUV 抓取，唔好憑記憶填內文。
- 詩歌歌詞先查 `03 Lyrics Library`（`verified` → `draft` → `needs_fix`），唔好憑記憶亂作；版權／詩集出處保留唔好刪；校對狀態同來源 URL 寫入詩歌標題頁 **Speaker Notes**，唔污染投影畫面。
- 雙語詩歌固定**先全部中文頁，再全部英文頁**。
- 始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌配歌詞；序樂與退殿奏樂只出分隔頁。
- 阿們頌固定兩頁：標題頁＋四疊阿們樂譜頁，用專用禱告手背景同內建樂譜圖，唔套用通用日出背景。
- 封面只放主席、講員，唔加讀經／領詩／司琴／招待。
- 家事：**只有粗體／標題標註（如【】開頭）嘅事項先入 PPT**；普通字體通告保留喺 PDF，唔好照單全收。≤20 字短項先可同**相鄰同短項**合頁，按序列就近配對（1+2、3+4…），禁止跨項夾；長項獨佔一頁。
- 留白係設計一部分，唔好為填滿空位而縮細字或硬塞內容。
- 輸出本地 `.pptx`，唔做在線 Slides。

## 已知限制

- 講道內容圖文頁、聖餐禮文長段、詩歌專用背景唔屬自動範圍。
- 經文 helper 目前以單章 segment 為單位；跨章就逐章拆 segment 傳入。
- 依賴 `python-pptx`、`gdrive` CLI（讀寫 `03 Lyrics Library`）與網路存取（RCUV 及新歌查詞）；離線時改用已緩存或占位頁。
