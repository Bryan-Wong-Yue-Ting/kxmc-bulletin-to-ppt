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


if __name__ == "__main__":
    for ref in [("何西阿書", 11, 1, 11), ("馬太福音", 5, 1, 12),
                ("詩篇", 78, 1, 7), ("以弗所書", 2, 1, 10),
                ("馬太福音", 6, 25, 34)]:
        v = fetch_passage(*ref)
        print(ref, "經文數", len(v))
        for n, t in list(v.items())[:1]:
            print(" ", n, t[:60])
