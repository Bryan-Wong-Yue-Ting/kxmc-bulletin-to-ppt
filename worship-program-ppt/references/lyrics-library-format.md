# 歌詞庫規格與協作流程（Google Drive `03 Lyrics Library`）

## 1. 資料夾分流（校對狀態回饋機制）

Google Drive「`07 PPT Group / 03 Lyrics Library`」（預設 Folder ID：`1--4D59cRniKPCQWby8ldmy7jjtb-7aWR`）分為三個子資料夾：

| 資料夾 | 狀態 | 自動化行為 | 人手／Franky 校對操作 |
|---|---|---|---|
| `verified/` | 已校對成功 | **最優先讀取**，直接排入 PPT，唔再上網搵 | 校對無誤（或直接修改好歌詞）後，將檔案拖入此處 |
| `draft/` | 新歌待校對 | 若 `verified/` 無，讀取並排入 PPT，同時喺 Speaker Notes 註明 `[DRAFT]` 同來源 URL | 校對 PPT 時核對此處檔案；啱就拖去 `verified/` |
| `needs_fix/` | 校對失敗／譯本唔啱 | **唔會當正確歌詞直接用**；改出占位頁或提示重新搵過，並顯示備註 | 若發現錯版本但暫無正確歌詞，寫明備註後拖入此處 |

## 2. 檔案格式（Google Doc，純文字結構）

每首歌存為一個 **Google Doc**（方便任何人喺瀏覽器／手機直接修改），檔名建議：
- 有出處：`歌名（出處）`（例如：`奇異恩典（美樂頌第 50 首）`、`本分歌（普天頌讚第 397 首）`）
- 無出處：`歌名`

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
期望已久主你來臨，
...

=== English ===

---
Come, thou long-expected Jesus,
...
```

### 格式要點
- 每個 `---` 代表**新的一頁投影片**（每頁 2–4 句）。
- 雙語歌使用 `=== 中文 ===` 同 `=== English ===` 兩區；生成器一律先排所有中文頁，再排所有英文頁。
- **唔好憑 AI 記憶亂寫歌詞**：若上網都搵唔到對應詩集／譯本，寧可唔存錯誤詞，喺 PPT 保留占位頁並喺 Speaker Notes 註明原因。

## 3. 需要配歌詞嘅環節

- **需要查庫＋排歌詞**：始禮詩、敬拜與讚美、奉獻詩歌、差遣詩歌。
- **只出分隔頁（唔排歌詞）**：序樂（PRELUDE）、退殿奏樂（POSTLUDE）。
- **固定禮文／樂譜（唔經歌詞庫）**：獻禮文（`doxology`）、阿們頌（`amen`）。

## 4. 工具用法（`scripts/lyrics_lib.py`）

```bash
# 初始化三個子資料夾（verified / draft / needs_fix）
python3 scripts/lyrics_lib.py init

# 列出歌詞庫全部歌曲
python3 scripts/lyrics_lib.py list

# 查詢歌曲（優先序：verified -> draft -> needs_fix）
python3 scripts/lyrics_lib.py lookup --title "奇異恩典" --source "美樂頌第 50 首"

# 將新搵到嘅歌詞存成 Google Doc 草稿放入 draft/
python3 scripts/lyrics_lib.py save-draft --json song.json
```

`song.json` 欄位：`title`、`source`、`language`、`url`、`note`，以及 `slides`（或雙語分開 `slides_zh`、`slides_en`）。
