# 歌詞庫規格與協作流程（Google Drive `03 Lyrics Library`）

## 1. 單層資料夾＋檔名前綴分流（校對狀態回饋機制）

所有歌曲 Google Doc 統一放在 Google Drive「`07 PPT Group / 03 Lyrics Library`」（預設 Folder ID：`1--4D59cRniKPCQWby8ldmy7jjtb-7aWR`）**同一層資料夾**（不分子資料夾，保留 Google Doc 完整 version history），以**檔名前綴**分辨校對狀態：

| 檔名前綴 | 狀態 | 自動化行為 | AI／人手校對操作 |
|---|---|---|---|
| `verified_` | 已校對成功 | **最優先讀取**，直接排入 PPT，唔再上網搵 | 校對無誤（或直接改好歌詞）後，將檔名前綴改為 `verified_` |
| `draft_` | 新歌待校對 | 若無 `verified_`，讀取並排入 PPT，同時喺 Speaker Notes 註明 `[DRAFT]` 同來源 URL | 核對 PPT 歌詞及來源；正確或改妥後改前綴為 `verified_` |
| `need_fix_` | 校對失敗／譯本唔啱 | **唔會當正確歌詞直接用**；改出占位頁或提示重新搵過，並顯示備註（同時兼容 `needs_fix_`） | 若發現錯版本或 AI 無法確認，寫備註後改前綴為 `need_fix_` 並通知 Bryan |

## 2. 檔名與內容格式（Google Doc）

每首歌存為一個 **Google Doc**（方便任何人喺瀏覽器／手機直接修改並保留版本紀錄），檔名格式：
- 有出處：`<前綴>_《歌名》出處`（例如：`verified_《本分歌》普天頌讚第 397 首`、`draft_《奇異恩典》美樂頌第 50 首`）
- 無出處：`<前綴>_《歌名》`

文件格式範例（單語）：

```text
歌名：誰是主角
出處：香港基督徒音樂事工協會
語言：中文
狀態：draft
來源：https://...
備註：

=== 中文 ===

---
第一頁第 1 句
第一頁第 2 句
第一頁第 3 句
第一頁第 4 句

---
第二頁第 1 句
第二頁第 2 句
```

文件格式範例（中英雙語 — **先全部中文頁，再全部英文頁**）：

```text
歌名：期望已久主你來臨 Come, Thou Long-Expected Jesus
出處：Singing the Faith 第 169 首
語言：中英雙語
狀態：draft
來源：https://...
備註：先全部中文頁，再全部英文頁

=== 中文 ===

---
期望已久主祢來臨，
...

=== English ===

---
Come, thou long-expected Jesus,
...
```

### 格式與用字要點
- 每個 `---` 代表**新的一頁投影片**（每頁 2–4 句）。
- 雙語歌使用 `=== 中文 ===` 同 `=== English ===` 兩區；生成器一律先排所有中文頁，再排所有英文頁。
- **「祢」vs「你」用字**：跟原詩集／官方歌詞原文，唔強行改字（減少改錯風險）。
- **唔好憑 AI 記憶亂寫歌詞**：若上網都搵唔到對應詩集／譯本，寧可唔存錯誤詞，喺 PPT 保留占位頁並喺 Speaker Notes 註明原因。

## 3. 可靠歌詞來源優先次序

由於教會暫時無固定實體／PDF 詩集，搵新歌同 AI 校對時按以下優先次序搜尋（`christianstudy.com` 係常用起點，但唔當作已 verified 來源，最終以 `03 Lyrics Library` 內嘅 `verified_` 檔案為準）：

1. **各音樂事工官方網站／官方歌詞 MV**（如讚美之泉、約書亞樂團、香港基督徒音樂事工協會 ACM、同心圓、共享詩歌等）
2. **傳統詩集與權威歌詞庫**：
   - 中文傳統詩集（《美樂頌》、《普天頌讚》等）：`https://www.christianstudy.com`
   - 英文傳統聖詩（如《Singing the Faith》）：`https://hymnary.org`
   - 粵語聖詩／敬拜譯詞：CantonHymn（`cantonhymn.net`）
3. **其他歌詞網站／教會資源**（如 KKBOX、教會文章等）：需多來源交叉比對。

## 4. 需要配歌詞嘅環節

- **需要查庫＋排歌詞**：始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌。
- **只出分隔頁（唔排歌詞）**：序樂（PRELUDE）、退殿奏樂（POSTLUDE）。
- **固定禮文／樂譜（唔經歌詞庫）**：獻禮文（`doxology`）、阿們頌（`amen`）。

## 5. 工具用法（`scripts/lyrics_lib.py`）

```bash
# 列出歌詞庫全部歌曲（按檔名前綴分類）
python3 scripts/lyrics_lib.py list

# 查詢歌曲（優先序：verified_ -> draft_ -> need_fix_）
python3 scripts/lyrics_lib.py lookup --title "奇異恩典" --source "美樂頌第 50 首"

# 將新搵到嘅歌詞存成 draft_ Google Doc 放入 03 Lyrics Library
python3 scripts/lyrics_lib.py save-draft --json song.json
```

`song.json` 欄位：`title`、`source`、`language`、`url`、`note`，以及 `slides`（或雙語分開 `slides_zh`、`slides_en`）。
