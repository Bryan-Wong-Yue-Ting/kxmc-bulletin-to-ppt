# 程序結構 JSON Schema

生成器 `scripts/build_pptx.py` 只讀一份 spec JSON。Agent 從 PDF／Word 程序表提取內容後，照以下結構填好 JSON，再執行生成器。完整範例見 `example-program.json`。

## 頂層結構

```json
{
  "meta": {
    "church_zh": "教會中文名",
    "church_en": "教會英文名",
    "occasion": "崇拜場合，如「粵語主日崇拜」",
    "date": "日期時間，如「二零二六年十月二十五日　下午一時三十分」",
    "chairman": "主席（可省略）",
    "preacher": "講員（可省略）",
    "interpreter": "翻譯（可省略，例如「梁健樂」，封面與講道頁自動顯示「粵語翻譯：梁健樂」）",
    "interpreter_label": "翻譯標籤（可省略，預設「粵語翻譯」）",
    "joint_service": false,
    "bulletin_file": "所用嘅 Bulletin 檔名（例如「29.11.2026 粵_主日崇拜程序表 v2.pdf」，自動寫入第 1 頁 Speaker Notes）"
  },
  "items": [ { "type": "..." } ]
}
```

封面只放主席、講員（如有粵語翻譯一併加喺下面）；讀經、領詩、司琴、招待等不上封面。`joint_service: true` 時，使徒信經同主禱文會自動套用中英雙語版（亦可喺個別環節以 `"bilingual": true/false` 覆蓋）。`bulletin_file` 會寫入第 1 頁（封面）嘅 **Speaker Notes** 供校對核實版本。

## items 環節類型

每個環節一個物件，`type` 決定頁型。

| type | 用途 | 欄位 |
|---|---|---|
| `silence` | 肅靜提示中英頁 | — |
| `divider` | 環節分隔頁 | `zh`、`en`、`extra`（可選，字串或字串陣列，副題／詩名出處／多段經文） |
| `communion_call` | 聖餐啟應文：分隔頁＋固定 4 頁（上帝是靈／光／權能／愛，左對齊上下置中，唔加「這是主的話語」） | `zh`（可選，預設 `"聖餐啟應文"`）、`en`（可選）、`body_size`（可選，預設 `36`） |
| `advent` | 將臨期／聖誕期啓應宣召＋燃點蠟燭頁（自動讀取 `references/seasonal-liturgy.json`） | `week`（`1`–`5`）或 `date`（如 `"2026-12-06"`）、`season`（可選，預設 `"advent_2026"`） |
| `responsive` | 自訂特別節期啓應宣召／禮文頁 | `zh`、`en`、`pages`（每頁字串陣列）、`subtitle`（可選）、`header`（可選）、`body_size`（可選） |
| `reading` | 經文段：分隔頁＋逐頁經文（章節號獨立一行 28 pt＋正文 40 pt）＋回應頁（跨多卷書自動換頁首；聯合崇拜自動出**左中右英**逐節對齊雙語經文） | `zh`、`en`、`ref`（字串或字串陣列）、`segments`、`response`、`bilingual`（可選，聯合崇拜預設 `true`）、`en_translation`（可選，預設 `"NIV"`） |
| `hymn` | 詩歌標題頁＋歌詞頁（無歌詞時退回占位頁） | `title`、`source`（可選）、`slides`（或雙語分開 `slides_zh`＋`slides_en`）、`lyrics_status`（`verified`/`draft`/`need_fix`/`missing`）、`lyrics_url`、`lyrics_note`、`body_size`（可選）、`note`（無歌詞時自訂占位提示） |
| `sermon` | 講道標題頁（講道圖文頁不屬骨架） | `title`、`speaker`、`interpreter`（可選，預設繼承 `meta.interpreter`） |
| `creed` | 使徒信經：分隔頁＋5 頁（內建固定禮文；聯合崇拜出**左中右英**雙語對照） | `bilingual`（可選，聯合崇拜 `meta.joint_service: true` 時預設 `true`） |
| `prayers` | 代禱：分隔頁＋每則一頁（**靠左、靠頂對齊**，編號後用 Tab 懸掛縮排） | `title_zh`、`title_en`、`items[]`、`body_size`（可選） |
| `lord_prayer` | 主禱文：分隔頁＋3 頁（內建固定禮文；聯合崇拜出**左中右英**雙語對照） | `bilingual`（可選，聯合崇拜 `meta.joint_service: true` 時預設 `true`） |
| `offering_divider` | 什一奉獻分隔頁＋銀行戶口資料頁（自動匯入 `assets/offering_bank_detail.pptx`） | `include_bank_detail`（可選，預設 `true`）、`bank_pptx_path`（可選） |
| `doxology` | 獻呈分隔頁＋獻禮文固定頁 | — |
| `announcements` | 家事分享：分隔頁＋分頁 | `title_zh`、`title_en`、`items[]`（**只放粗體／標題標註事項**）、`body_size`（可選）；項目可寫 `{"n": 3, "text": "..."}` 保留程序表原文編號 |
| `communion` | 聖餐禮文固定 33 頁（原封不動複製 `assets/communion_liturgy.pptx`，含白底十字架背景、中英雙語禮文、領餐路線圖，及第 31–33 頁主禮祝福與差遣） | `pptx_path`（可選，覆蓋預設模板路徑） |
| `sending` | 差遣詩歌分隔頁 | `placeholder`（可選；若緊接 `hymn` 項目可設為 `null` 以隱藏「詩歌待補」字樣） |
| `benediction` | 祝福分隔頁＋祝福啟應文 4 頁（聖餐主日若已有 `communion` 則**唔需要加**，生成器亦會自動跳過防重複） | `force`（可選，預設 `false`） |
| `amen` | 阿們頌固定兩頁：標題頁＋四疊阿們樂譜頁（專用禱告手背景、內建樂譜圖） | `extra`（可選，覆蓋預設出處「《四疊阿們》　普天頌讚第675首」） |
| `postlude` | 退殿奏樂分隔頁 | `extra`（可選，詩名出處） |
| `cleanup` | 散場清潔提示中英頁（壓軸） | — |

### hymn 欄位（詩歌與歌詞）

- 始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌都用 `hymn` 物件（前面放對應分隔頁，如 `divider`、`offering_divider`、`sending`）。序樂同退殿奏樂只放 `divider`／`postlude`，唔出歌詞。
- 單語詩歌：填入 `"slides": [["句1", "句2", "句3", "句4"], ["句5", "句6"]]`。
- 雙語詩歌：分開填入 `"slides_zh"` 同 `"slides_en"`，生成器自動**先出全部中文頁，再出全部英文頁**。
- `lyrics_status`：`"verified"`、`"draft"`、`"need_fix"` 或 `"missing"`；連同 `lyrics_url`、`lyrics_note` 一併寫入詩歌標題頁嘅 **Speaker Notes（講者備忘）** 供校對，畫面保持乾淨。
- 若歌詞庫命中 `need_fix_` 或上網搵唔到可靠版本，留空 `slides` 並設定 `lyrics_status` 同 `lyrics_note`，生成器會自動出占位頁並喺 Speaker Notes 註明原因。

### reading 欄位

- `ref`：分隔頁經文標示，如 `"何西阿書 6:1–6 & 10:12"`；跨多卷書時可傳陣列（每卷一行），例如 `["創世記 16:6–13 及 21:13", "哥林多後書 11:32–33", "加拉太書 1:16–17"]`。
- `segments`：經文段列表，跨章／跨書卷就拆成多個 segment：
  ```json
  "segments": [
    {"book": "創世記", "chapter": 16, "v0": 6, "v1": 13},
    {"book": "創世記", "chapter": 21, "v0": 13, "v1": 13},
    {"book": "哥林多後書", "chapter": 11, "v0": 32, "v1": 33}
  ]
  ```
  `book` 用繁體全名，對照表見 `scripts/rcuv_books.json`。跨多卷書時，生成器會按書卷自動開新頁，並將左上角頁首標題切換為該卷章節，最後統一出 1 頁回應頁。
- `response`：`"word"`（這是主的話語）或 `"gospel"`（這是主的福音）；省略預設 `word`。

## 家事分頁規則（篩選＋配對邏輯）

- **先篩選**：只有程序表入面**粗體**，或以 **【】標題**標註嘅事項先放入 `items[]` 上投影；普通字體、純文字通告保留喺 PDF，唔入 PPT。判斷時以來源文件視覺字重／標記為準，唔好照單全收。**注意：PDF 內嵌中文字體嘅 flag／字型名稱未必反映粗體，要放大比對筆畫粗細**（歡迎新朋友一類通告通常係粗體）。若要喺資料留痕，可寫 `{"text": "...", "include": false}` 標記呢項留 PDF，生成器會跳過。
- **編號保留原文**：篩選後**唔好重新由 1 開始編號**；用 `n` 帶返程序表入面嘅原號碼（如 `{"n": 3, "text": "..."}`）。唔填 `n` 先至退回投影順序號碼。
- 盡量一則一頁。
- 字數 **≤ 20** 視為短項；只有**相鄰兩項都係短項**先合頁，按序列就近配對（1+2、3+4…）。
- **禁止跨項夾**：長項旁邊嘅短項唔可以同另一邊短項合并；長項獨佔一頁。
- 配對由生成器 `group_short()` 處理，spec 照程序表順序列出已篩選嘅 `items[]` 即可。

## 程序次序（結尾段固定）

- **一般主日**：差遣詩歌 → 祝福啟應文（`benediction`）→ 阿們頌 → 退殿奏樂 → 清潔提示。
- **聖餐主日**：聖餐禮文（`communion`，第 31–33 頁已含主禮祝福與差遣，**唔再重複加 `benediction`**）→ 阿們頌 → 退殿奏樂 → 清潔提示。
- spec 嘅 `items[]` 必須照實際崇拜次序排列。

## 唔入 PPT 嘅內容

財政報告與戶口、出席人數統計、靈修刊物長文、聯絡地址電郵網址（家事提及除外）、反思問題／筆記欄、聚會海報本身；家事分享入面**非粗體、非標題標註**嘅普通通告（留返喺 PDF）。序樂／退殿奏樂唔出歌詞；講道圖文頁、詩歌專用背景屬人手處理。
