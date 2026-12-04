"""
RCUV（和合本修訂版・神版）經文擷取 helper
來源：https://rcuv.hkbs.org.hk/

端點：/bb/<书卷代碼>/<章>/  （預設版本 RCUV1 = 和合本2010 (和修) (神版)）
整章喺隱藏 textarea[name=bible] 入面，抓回後按經文範圍截取。

用法：
    from rcuv_bible import fetch_passage
    verses = fetch_passage("馬太福音", 5, 1, 12)
    # -> {1: "...", 2: "..."}
"""

import html
import json
import os
import re
import urllib.request

BASE = "https://rcuv.hkbs.org.hk"
HERE = os.path.dirname(os.path.abspath(__file__))
BOOKS_JSON = os.path.join(HERE, "rcuv_books.json")


def _load_books():
    meta = json.load(open(BOOKS_JSON, encoding="utf-8"))
    by_zh = {b["zh"]: b["code"] for b in meta["books"]}
    return meta, by_zh


META, BY_ZH = _load_books()


def _fetch_chapter(code: str, chapter: int) -> str:
    url = f"{BASE}/bb/{code}/{chapter}/"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    page = urllib.request.urlopen(req, timeout=20).read().decode("utf-8")
    m = re.search(r'<textarea name="bible"[^>]*>(.*?)</textarea>', page, re.S)
    if not m:
        raise RuntimeError(f"抓唔到經文內容：{url}")
    return html.unescape(m.group(1))


def _parse_chapter(chapter_html: str) -> dict:
    # 移除小標題、交叉參考、腳註 sup，保留經文編號 <b>n</b>
    body = re.sub(r"<h3>.*?</h3>|<h5>.*?</h5>", "", chapter_html, flags=re.S)
    body = re.sub(r"<sup[^>]*>.*?</sup>", "", body, flags=re.S)
    parts = re.split(r"<b>(\d+)</b>", body)
    verses: dict[int, str] = {}
    for i in range(1, len(parts), 2):
        num = int(parts[i])
        text = re.sub(r"<[^>]+>", "", parts[i + 1])
        verses[num] = html.unescape(text).strip()
    return verses


def fetch_chapter(book_zh: str, chapter: int) -> dict:
    """取回全章經文 {經號: 經文}。book_zh 用繁體全名，如「馬太福音」。"""
    code = BY_ZH[book_zh]
    return _parse_chapter(_fetch_chapter(code, chapter))


def fetch_passage(book_zh: str, chapter: int, v_start: int | None = None,
                   v_end: int | None = None) -> dict:
    """截取單章範圍經文；v_start/v_end 省略即全章。"""
    verses = fetch_chapter(book_zh, chapter)
    if v_start is None:
        return verses
    v_end = v_end or v_start
    return {k: verses[k] for k in range(v_start, v_end + 1) if k in verses}


EN_BOOK_NAMES = [
    "Genesis", "Exodus", "Leviticus", "Numbers", "Deuteronomy",
    "Joshua", "Judges", "Ruth", "1 Samuel", "2 Samuel",
    "1 Kings", "2 Kings", "1 Chronicles", "2 Chronicles", "Ezra",
    "Nehemiah", "Esther", "Job", "Psalms", "Proverbs",
    "Ecclesiastes", "Song of Songs", "Isaiah", "Jeremiah", "Lamentations",
    "Ezekiel", "Daniel", "Hosea", "Joel", "Amos",
    "Obadiah", "Jonah", "Micah", "Nahum", "Habakkuk",
    "Zephaniah", "Haggai", "Zechariah", "Malachi",
    "Matthew", "Mark", "Luke", "John", "Acts",
    "Romans", "1 Corinthians", "2 Corinthians", "Galatians", "Ephesians",
    "Philippians", "Colossians", "1 Thessalonians", "2 Thessalonians", "1 Timothy",
    "2 Timothy", "Titus", "Philemon", "Hebrews", "James",
    "1 Peter", "2 Peter", "1 John", "2 John", "3 John",
    "Jude", "Revelation",
]

BY_ZH_NUM = {b["zh"]: idx + 1 for idx, b in enumerate(META["books"])}
BY_ZH_EN = {
    b["zh"]: EN_BOOK_NAMES[idx]
    for idx, b in enumerate(META["books"])
    if idx < len(EN_BOOK_NAMES)
}

_EN_CACHE: dict[tuple[str, int, int], dict[int, str]] = {}


def book_en_name(book_zh: str) -> str:
    """將繁體中文書卷全名轉為英文書卷名（如「創世記」->「Genesis」）。"""
    return BY_ZH_EN.get(book_zh, book_zh)


_BIBLEHUB_SLUG_OVERRIDES = {
    "Song of Songs": "songs",
}


def _biblehub_slug(book_zh: str) -> str:
    en = book_en_name(book_zh)
    if en in _BIBLEHUB_SLUG_OVERRIDES:
        return _BIBLEHUB_SLUG_OVERRIDES[en]
    return en.lower().replace(" ", "_")


def _fetch_chapter_niv(book_zh: str, chapter: int) -> dict:
    """從 biblehub.com/niv 抓取 NIV 英文聖經全章經文 {經號: 經文}。"""
    slug = _biblehub_slug(book_zh)
    url = f"https://biblehub.com/niv/{slug}/{chapter}.htm"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    body = urllib.request.urlopen(req, timeout=20).read().decode("utf-8", errors="ignore")
    start = body.find('<div class="chap">')
    chunk = body[start:] if start != -1 else body
    for stop_pat in (
        '<a name="footnotes"',
        '<p class="fn">',
        '<div class="fn"',
        '<div id="botbox"',
        '<div class="vheading"',
        "Footnotes:",
    ):
        pos = chunk.find(stop_pat)
        if pos != -1:
            chunk = chunk[:pos]
    chunk = re.sub(r'<p class="sectionhead"[^>]*>.*?</p>', " ", chunk, flags=re.S)
    chunk = re.sub(r'<span class="nivfootnote"[^>]*>.*?</span>', "", chunk, flags=re.S)
    chunk = re.sub(r"<sup[^>]*>.*?</sup>", "", chunk, flags=re.S)
    parts = re.split(
        r'<span class="reftext"[^>]*>.*?<b>(\d+)</b>.*?</span>', chunk, flags=re.S
    )
    verses: dict[int, str] = {}
    for i in range(1, len(parts), 2):
        num = int(parts[i])
        txt = re.sub(r"<[^>]+>", " ", parts[i + 1])
        txt = html.unescape(txt)
        txt = re.sub(r"\s+", " ", txt).strip()
        txt = re.sub(r"\s+([,.;:!?’”])", r"\1", txt)
        txt = re.sub(r"([‘“])\s+", r"\1", txt)
        verses[num] = txt
    if not verses:
        raise RuntimeError(f"抓唔到 NIV 經文內容：{url}")
    return verses


def fetch_chapter_en(book_zh: str, chapter: int, translation: str = "NIV") -> dict:
    """抓取英文聖經全章經文 {經號: 經文}（預設 NIV；另支援 NRSVCE / ESV / NLT）。"""
    trans = (translation or "NIV").upper()
    book_num = BY_ZH_NUM[book_zh]
    cache_key = (trans, book_num, chapter)
    if cache_key in _EN_CACHE:
        return _EN_CACHE[cache_key]

    if trans == "NIV":
        verses = _fetch_chapter_niv(book_zh, chapter)
    else:
        url = f"https://bolls.life/get-text/{trans}/{book_num}/{chapter}/"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        raw = urllib.request.urlopen(req, timeout=20).read().decode("utf-8")
        items = json.loads(raw)
        verses = {}
        for it in items:
            num = int(it["verse"])
            txt = re.sub(r"<[^>]+>", "", str(it.get("text", "")))
            txt = html.unescape(txt)
            txt = re.sub(r"\s+", " ", txt).strip()
            verses[num] = txt

    _EN_CACHE[cache_key] = verses
    return verses


def fetch_passage_en(book_zh: str, chapter: int, v_start: int | None = None,
                     v_end: int | None = None, translation: str = "NIV") -> dict:
    """截取單章英文聖經範圍經文；v_start/v_end 省略即全章（預設 NIV）。"""
    verses = fetch_chapter_en(book_zh, chapter, translation=translation)
    if v_start is None:
        return verses
    v_end = v_end or v_start
    return {k: verses[k] for k in range(v_start, v_end + 1) if k in verses}


if __name__ == "__main__":
    for ref in [("何西阿書", 11, 1, 11), ("馬太福音", 5, 1, 12),
                ("詩篇", 78, 1, 7), ("以弗所書", 2, 1, 10),
                ("馬太福音", 6, 25, 34)]:
        v = fetch_passage(*ref)
        print(ref, "經文數", len(v))
        for n, t in list(v.items())[:1]:
            print(" ", n, t[:60])
