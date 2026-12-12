---
name: worship-program-ppt
description: 把中文／粵語基督教主日崇拜程序表（PDF 或 Word）轉成固定格式的本地 .pptx 投影初稿。自動擺放封面（於 Speaker Notes 記錄所用 Bulletin 檔名）、環節分隔頁、RCUV 和合本修訂版（神版）經文、詩歌歌詞頁（對接 Google Drive「03 Lyrics Library」verified_/draft_/need_fix_ 檔名前綴分流庫，新歌自動上網查詞並存 draft_ Google Doc，於 Speaker Notes 記錄狀態與來源 URL）、內建固定禮文（使徒信經、主禱文、獻禮文、聖餐啟應文、聖餐禮文 33 頁模板、祝福啟應文）、代禱與家事分頁，並套用內嵌通用背景。家事分享只把粗體／標題標註（如【】開頭）嘅事項放上投影，普通字體通告保留喺 PDF 唔入 PPT。當使用者提到崇拜程序表、主日崇拜、教會投影、聖餐主日、詩歌／歌詞／經文／家事分享排PPT，或要把一份崇拜通告文件轉成投影片時使用。
---

# 崇拜程序表 → 固定格式 PPTX 生成器

## 用途

輸入一份粵語主日崇拜程序表（PDF／Word／純文字），輸出 16:9 本地 `.pptx` 初稿：版面、字號、背景、固定禮文（含聖餐主日固定聖餐啟應文與 33 頁聖餐禮文）、經文排版、詩歌歌詞頁照既有教會慣例；講道圖文頁、未預存之特別節期禱文與詩歌專用背景留待人手或向教會同工索取原文補上。

## 工作流程

1. **選取並提取程序表內容（只做粵語崇拜，唔做國語堂）**：
   - **跨月取檔規則**：每逢**星期五 22:00** 後於 Google Drive `Bulletin` 資料夾**同時掃描「本月」同「下月」兩個 `YYYY-MM` 子資料夾**（避免月尾 Bulletin 放咗去下個月）。Bulletin cut-off 為**星期五 22:00**（製作初稿之時），當時是哪個版本就用哪個版本；星期六 00:01 起交由 Franky 校對，之後如 Bulletin 有更新再安排校對出新版。以檔名日期（`DD.MM.YYYY`）篩選**粵語**程序表（`粵_`），揀**版本號最大**嘅一份（`v2` > `v1` > 無版號 > 草稿）；如果搵唔到就喺 `HANDOFF` 寫明。
   - 把完整 Bulletin 檔名填入 `meta.bulletin_file`（會自動寫入第 1 頁封面 Speaker Notes）。
   - 用 PDF／文件工具讀取程序表，識別崇拜次序、環節、詩名出處、經文參考、代禱事項、家事消息（核對粗體／【】標題）。
   - **聖餐主日固定環節（已內建，直接套用）**：
     - 見到「**聖餐啟應文**」（程序表唔會列聖經章節）：喺 spec 放入 `{"type": "communion_call"}`（自動出 1 頁分隔頁＋4 頁固定啟應文：上帝是靈／光／權能／愛，唔加「這是主的話語」）。
     - 見到「**聖餐禮**」或「**聖餐禮文**」：喺 spec 放入 `{"type": "communion"}`（原封不動插入 `assets/communion_liturgy.pptx` 全套 33 頁，保留白底十字架背景、中英雙語禮文及領餐路線圖）。**注意：聖餐禮文第 31–33 頁已包埋主禮祝福與差遣，後面唔使再加 `benediction`（祝福啟應文），直接駁 `amen`（阿們頌）**。
   - **特別節期偵測與主動詢問（年年唔同，唔清楚就問）**：特別節期禮文**每年都會唔同**，絕對唔好將往年禮文直接套落新一年。如發現程序表有任何其他**同平時唔一樣嘅環節**（例如將臨期啓應宣召、燃點將臨期蠟燭、洗禮／入會禮、棕枝主日、受苦節、復活節、聖靈降臨節、聯合崇拜，或任何只有環節名但無正文／唔清楚點處理嘅項目）：
     - 先查 `references/seasonal-liturgy.json` **對應當年同日**有冇預存禮文（例如 `advent_2026` 只限 2026 年這 5 個主日），有就套用並告知 Bryan；
     - 只要係**新一年**、庫內未預存、或者**有任何唔清楚之處**，**必須主動停低問 Bryan** 確認並索取當年原文後先完成最終初稿（特別節期禱文由 Bryan 負責，Franky 唔會處理亦唔會校對）。
2. **處理詩歌歌詞（始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌）**：
   - 序樂（PRELUDE）同退殿奏樂（POSTLUDE）只需分隔頁，唔排歌詞；獻禮文與阿們頌用內建固定禮文／樂譜。
   - **步驟 A — 查共用歌詞庫**：對每首需要歌詞嘅歌，執行 `scripts/lyrics_lib.py lookup --title "<歌名>" --source "<出處>"` 查詢 Google Drive「`03 Lyrics Library`」（單層資料夾，按檔名前綴分辨狀態）：
     - 命中 `verified_`：直接採用（`lyrics_status: "verified"`），唔使再上網搵。
     - 命中 `draft_`：暫時採用並標記 `lyrics_status: "draft"`。
     - 命中 `need_fix_`（或 `needs_fix_`）：**唔好當正確歌詞使用**，睇清楚檔內備註，按需要重新搵對應詩集／譯本，或留空 `slides` 改出占位頁並把備註寫入 Speaker Notes。
   - **步驟 B — 上網搵新歌（庫內 `missing` 時）**：
     - 如果有 **≥ 2 首新歌**，可開並行 subagent（必須用具備上網能力嘅 `self` subagent，唔好用無網嘅 `research`）每首獨立搜尋歌詞、核對詩集／版權出處與來源 URL，最後由主 Agent 整合；得 1 首就直接查。
     - **可靠來源優先次序**：① 各音樂事工官方網站／官方歌詞 MV（讚美之泉、約書亞、ACM、同心圓、共享詩歌等）→ ② `christianstudy.com`（中文傳統詩集常用參考，但非已 verified 來源）／`hymnary.org`（英文聖詩）／CantonHymn（粵語）→ ③ 其他歌詞網交叉比對。
     - **「祢」vs「你」**：跟原詩集／官方歌詞原文，唔強行改字。
     - **雙語詩歌**（例如標題並列中英文）同時搵中文同英文歌詞，分開放入 `slides_zh` 同 `slides_en`，生成器會固定**先出全部中文頁，再出全部英文頁**。
     - 每頁 2–4 句分頁；搵到可靠歌詞後，用 `scripts/lyrics_lib.py save-draft --json <song.json>` 存成 `draft_《歌名》出處` **Google Doc** 放入 `03 Lyrics Library`，並於 spec 填 `lyrics_status: "draft"` 及 `lyrics_url`。
     - **禁止憑記憶硬作歌詞**：若傳統詩集版本唔確定或網上搵唔到，留空 `slides` 改出占位頁（`lyrics_status: "missing"`），喺 Speaker Notes 寫低搜尋情況俾人手補上。
3. **填寫 spec JSON**：照 `references/spec-schema.md` 結構把內容寫成一份 program JSON。範例：`references/example-program.json`。
   - 經文 `segments` 用繁體書卷全名；跨章／多段拆多個 segment。
   - 家事照程序表原序列出（只放粗體／【】事項，用 `n` 保留原文編號），短項配對、超長縮字／拆頁由生成器處理，唔好預先自行夾頁。
4. **執行生成器（含自動出稿檢查）**：
   ```bash
   python3 scripts/build_pptx.py --spec program.json --out "輸出.pptx"
   ```
    選用自訂背景：`--bg <圖片路徑>`（預設 `assets/bg_sunrise.png`）。生成完會自動執行 `verify_pptx` 檢查全份（含匯入模板頁）嘅文字顏色（`#002060`）、字體（`Microsoft JhengHei`）、英文直引號（`'`）、無 `U+2060` 殘留、全份 `eaLnBrk=1／hangingPunct=0`、家事／代禱字號 ≥ 32 pt、右上角 logo 及頁首位置一致性；亦可單獨執行 `python3 scripts/build_pptx.py --verify "輸出.pptx"`。
5. **核對輸出**：確認 `[verify] PASS`，再檢查頁數、第 1 頁 Speaker Notes 有寫 Bulletin 檔名、經文章節號（28 pt 獨立一行）與空行、每首歌嘅歌詞狀態（`verified` / `draft` / `missing`）同 Speaker Notes URL、雙語歌次序（先全中後全英）、結尾次序（一般主日：差遣 → 祝福 → 阿們頌 → 奏樂 → 清潔；聖餐主日：聖餐禮文 33 頁 → 阿們頌 → 奏樂 → 清潔）、家事配對有冇跨項及同則拆頁字號一致。
6. **交待校對**：
   - 列出今週所用 Bulletin 檔名及每首歌狀態（`verified_`、`draft_`、`missing`）。
   - 校對完喺 Google Drive 將 `03 Lyrics Library` 內正確歌詞檔名前綴改為 `verified_`，有錯改為 `need_fix_` 並加備註。
   - 講道圖文頁、未預存之特別節期禱文、詩歌專用背景按需要人手補上。
7. **定稿發佈至 `06 Public Output`**：
   - 每次定稿（包括之後因 Bulletin 更新或校對再出的新版本）上傳最新版本至 Google Drive `06 Public Output`（Folder ID：`1Ip2sJderC9YR9PDPeB2V7iMWx1UJ8VCb`）時，**只保留當日要用的最新一份崇拜 PPT，並同時刪除 `06 Public Output` 內較舊的崇拜 PPT**（`05 Weekly PPT (Private)` 已有留底），令負責播放的同工只會看到當日要用的一份。
   - **不可刪除或改動 `06 Public Output` 內的《`Promotion deck.pptx`》**（崇拜後循環播放的推廣 PPT，由 Franky 負責）。

## 規格參考

- **版面／字號／配色／留白／過濾規則**：`references/format-spec.md`
- **JSON 欄位、環節類型、家事配對規則**：`references/spec-schema.md`
- **歌詞庫檔名前綴規範、可靠來源次序、Google Doc 模板與 `lyrics_lib.py` 用法**：`references/lyrics-library-format.md`
- **固定禮文原文（信經、主禱文、獻禮文、聖餐啟應文、聖餐禮文、祝福）**：`references/liturgy.md` 及 `assets/communion_liturgy.pptx`
- **特別節期禮文庫（2026 將臨期／聖誕期 5 主日與偵測規則）**：`references/seasonal-liturgy.md` 及 `references/seasonal-liturgy.json`
- **經文 helper**：`scripts/rcuv_bible.py`，書卷對照 `scripts/rcuv_books.json`；來源 RCUV 神版 `https://rcuv.hkbs.org.hk/`。
- **歌詞庫 helper**：`scripts/lyrics_lib.py`，對接 Google Drive「`03 Lyrics Library`」（單層資料夾＋`verified_` / `draft_` / `need_fix_` 前綴）。

## 重要約束

- 經文固定用和合本修訂版（神版），唔好混用其他譯本；經文由 helper 從 RCUV 抓取，唔好憑記憶填內文；單語章節號獨立一行（28 pt）置於經文之上、正文 40 pt、每節之間隔一個空行並上下置中。
- 詩歌歌詞先查 `03 Lyrics Library`（`verified_` → `draft_` → `need_fix_`），跟原詩集／官方歌詞原文（唔強行改「祢／你」），唔好憑記憶亂作；版權／詩集出處保留唔好刪；校對狀態同來源 URL 寫入詩歌標題頁 **Speaker Notes**，唔污染投影畫面。
- 雙語詩歌標題拆兩行（中文 56 pt＋英文 36 pt），歌詞固定**先全部中文頁，再全部英文頁**；全首同語種維持同一字號（中文預設 44 pt、英文 38 pt）。
- 始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌配歌詞；序樂與退殿奏樂只出分隔頁。
- 聖餐主日：`communion_call` 出分隔頁＋4 頁固定聖餐啟應文（36 pt，唔加「這是主的話語」）；`communion` 插入 `assets/communion_liturgy.pptx`（33 頁，同步自 Google Drive `02 Template/Layout Guide/聯合崇拜_template.pptx`，依 Layout Guide 第 23–26 條統一頁首位置、中英對齊懸掛縮排、中文 36 pt／英文 28 pt、50% 透明背景、深藍 `#002060` 與英文直引號），因為第 31–33 頁已含主禮祝福與差遣，後面唔再重複加 `benediction`，直接駁 `amen`。
- 什一奉獻：`offering_divider` 出「什一奉獻 / OFFERING」標題頁後，緊接自動插入 1 頁銀行戶口資料頁（`assets/offering_bank_detail.pptx`，同步自 Google Drive `02 Template/Layout Guide/聯合崇拜_template.pptx`，四邊留距 ≥ 1 cm）。
- 聯合崇拜（`meta.joint_service: true`）：排版位置、大小與字號以 `02 Template/Layout Guide/聯合崇拜_template.pptx` 為標準；聖餐禮文、**宣讀主道**、**福音經課**、**使徒信經**、**主禱文**全出中英雙語（宣讀主道、福音經課、使徒信經、主禱文均採**左中右英**雙欄對照；雙語使徒信經及主禱文之中英文內文一律**粗體**；英文聖經固定用 **NIV**）；詩歌歌詞繼續用中文；如程序表列明「粵語翻譯」，封面與宣講主道標題頁一併顯示（`meta.interpreter`）；「宣讀主道」跨多卷書時每轉書卷自動開新頁並切換左上角書卷標題（同一經課內頁首字號保持一致）。
- **中英經文逐節對齊**（所有雙語經文頁強制套用）：保留左中右英雙欄版面，**每一節嘅中英文首行喺同一高度開始**（以透明無邊框三欄表格逐節分列實現）；兩邊各自自然換行，較短嗰邊下方留白；下一節嘅中英文等上一節較長嗰邊完結後，再喺同一高度開始。對齊單位係**每一節**，唔係每一行。
- 排版細節與字體統一（Layout Guide 第 1–26 條）：全份 PPT（含匯入模板與表格）統一採用 Windows 內建繁體字體 **`Microsoft JhengHei`（微軟正黑體）** 及**深藍 `#002060` 字色**（禁止出現黑色或其他顏色）；所有一般頁首統一 **`28 pt`** 粗體左對齊（固定位置不跳動，聖餐頁首維持 `20 pt` 置中）；英文一律使用**直引號 `'`（不用彎引號 `’ ‘`）**；每頁右上角統一加上教會 Logo（`assets/church_logo.png`，`1.69 × 1.69 cm`，`x = 30.73 cm, y = 0.40 cm`）；所有段落設定東亞避頭點（`eaLnBrk=1`、`latinLnBrk=0`、`hangingPunct=0`）並**禁用 `U+2060`**，確保不會拆散「。」與「』／」」或令標點跌落行首；凡有啟應環節（將臨期啟應宣召、讀經回應、聖餐啟應文、祝福啟應文等），會眾讀嘅部分（「**應：**」「**會眾：**」「**一齊：**」「**People:**」「**Congregation:**」）**整段粗體**，主禮／啟部分（「啓：」「啟：」「主席：」「Leader:」「Minister:」）用一般字重；所有以「啓：」「啟：」「應：」「一齊：」「主席：」「會眾：」或數字編號（「1.」「10.」）開頭嘅左對齊段落統一套用**懸掛縮排＋Tab (`\t`)**，同一點內換行用 `Shift+Enter` 軟換行（`<a:br/>`）；代禱內容**靠左、靠頂對齊**（不再置中）。
- 阿們頌固定兩頁：標題頁（56 pt）＋四疊阿們樂譜頁（白框闊 27 cm、36 pt 單行標題），用專用禱告手背景同內建樂譜圖，唔套用通用日出背景。
- 封面只放主席、講員（如有粵語翻譯一併顯示），唔加讀經／領詩／司琴／招待；封面 Speaker Notes 寫明所用 Bulletin 檔名。
- 家事：**只有粗體／標題標註（如【】開頭）嘅事項先入 PPT**；普通字體通告保留喺 PDF，唔好照單全收。≤20 字短項先可同**相鄰同短項**合頁，按序列就近配對（1+2、3+4…），禁止跨項夾；超長項僅於 `36→32 pt` 微調，**取消 26–30 pt**，32 pt 仍超出即自動拆頁加 `（1/N）`（且同一則所有拆頁共用同一字號）。
- 輸出本地 `.pptx`，唔做在線 Slides。

## 已知限制

- 講道內容圖文頁、未預存之特別節期禱文、詩歌專用背景唔屬自動範圍。
- 經文 helper 目前以單章 segment 為單位；跨章就逐章拆 segment 傳入。
- 依賴 `python-pptx`、`gdrive` CLI（讀寫 `03 Lyrics Library`）與網路存取（RCUV 及新歌查詞）；離線時改用已緩存或占位頁。
