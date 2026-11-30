#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
崇拜程序表 → 固定格式本地 PPTX 生成器（spec 驅動）。

輸入：一份描述崇拜程序結構的 JSON（schema 見 references/spec-schema.md）。
輸出：16:9 本地 .pptx；經文由 RCUV 和合本修訂版（神版）即時抓取，
詩歌支援直接輸出歌詞頁（配 Speaker Notes 標記校對狀態及來源）或占位頁，固定禮文內建。

用法：
    python3 build_pptx.py --spec program.json --out "output.pptx"
    python3 build_pptx.py --spec program.json --out "output.pptx" --bg ../assets/bg_sunrise.png
"""
import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import rcuv_bible as rb  # noqa: E402

NAVY = RGBColor(0x00, 0x20, 0x60)
FONT = "Microsoft YaHei"
SLIDE_W = Cm(33.87)
SLIDE_H = Cm(19.05)
DEFAULT_BG = os.path.join(HERE, "..", "assets", "bg_sunrise.png")
AMEN_BG = os.path.join(HERE, "..", "assets", "bg_amen.png")
AMEN_SCORE = os.path.join(HERE, "..", "assets", "amen_score.png")

# ── 固定禮文（照手做版本原文；變動時以 references/liturgy.md 為準）─────────────
CREED = [
    ["我信上帝，全能的父，", "創造天地的主；",
     "我信我主耶穌基督，", "上帝獨生的子；"],
    ["因聖靈感孕，", "為童貞女馬利亞所生，",
     "在本丢彼拉多手下受難，", "被釘於十字架，"],
    ["受死，埋葬；降在陰間；", "第三天從死人中復活；",
     "升天，坐在全能父上帝的右邊；", "將來必從那裡降臨，",
     "審判活人死人。"],
    ["我信聖靈；", "我信聖而公之教會；", "我信聖徒相通；",
     "我信罪得赦免；", "我信身體復活；", "我信永生。", "阿們。"],
]

LORD_PRAYER = [
    ["我們在天上的父，願人都尊祢的名為聖，願祢的國降臨，",
     "願祢的旨意行在地上，如同行在天上。"],
    ["我們日用的飲食，今日賜給我們。免我們的債，如同我們免了人的債，",
     "不叫我們遇見試探，救我們脫離兇惡。"],
    ["因為國度、權柄、榮耀，全是祢的，直到永遠。", "阿們！"],
]

DOXOLOGY = ["萬物都是從主而來", "我們把從主而來的獻給主", "阿們"]

BENEDICTION = [
    ["啓：願以馬內利的真神賜福給你，保護你和你所愛的人。",
     "應：感謝上帝的慈愛和信實。"],
    ["啓：願復活的耶穌，差遣你們在人群中，宣告他復活的好消息。",
     "應：主耶穌，我們樂意遵循你的誡命和大使命。"],
    ["啓：願賜恩惠的保惠師，幫助你們去完成任務。",
     "應：感謝三位一體的獨一真神，你是我們的生命，力量和盼望，直到永遠。"],
    ["一齊：阿們！願榮耀、尊貴、權柄，能力歸於獨一的真神，",
     "永世無盡，哈利路亞！"],
]

RESPONSE = {
    "word": ("啟：這是主的話語", "應：感謝上帝"),
    "gospel": ("啟：這是主的福音", "應：感謝上帝"),
}

SHORT_LIMIT = 20  # 字數 ≤ 20 視為短項，可與相鄰同短項合頁


# ── 基礎繪圖 helpers ─────────────────────────────────────────────────────────
def set_run(run, size, bold=False, color=NAVY):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", FONT)


def add_text(slide, lines, left, top, width, height, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, default_size=32, default_bold=False):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Cm(0.5)
    tf.margin_right = Cm(0.5)
    tf.margin_top = Cm(0.5)
    tf.margin_bottom = Cm(0.5)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.1
        text, size, bold = (line if isinstance(line, tuple)
                             else (line, default_size, default_bold))
        run = p.add_run()
        run.text = text
        set_run(run, size, bold)
    return tb


def apply_bg(slide, bg_path, dim=75000):
    img_part, rId = slide.part.get_or_add_image_part(bg_path)
    cSld = slide.element.find(qn("p:cSld"))
    old = cSld.find(qn("p:bg"))
    if old is not None:
        cSld.remove(old)
    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
          "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    bg = etree.SubElement(cSld, qn("p:bg"), nsmap=ns)
    bgPr = etree.SubElement(bg, qn("p:bgPr"))
    blipFill = etree.SubElement(bgPr, qn("a:blipFill"))
    blipFill.set("dpi", "0")
    blipFill.set("rotWithShape", "1")
    blip = etree.SubElement(blipFill, qn("a:blip"))
    blip.set(qn("r:embed"), rId)
    etree.SubElement(blip, qn("a:alphaModFix")).set("amt", str(dim))
    etree.SubElement(blip, qn("a:lum"))
    etree.SubElement(blipFill, qn("a:srcRect"))
    stretch = etree.SubElement(blipFill, qn("a:stretch"))
    fillRect = etree.SubElement(stretch, qn("a:fillRect"))
    fillRect.set("t", "-9000")
    fillRect.set("b", "-9000")
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.insert(0, bg)


# 固定尺寸半透明白色面板：介乎背景與文字之間，提高深藍字可讀度
PANEL_L = Cm(1.71)
PANEL_T = Cm(2.34)
PANEL_W = Cm(30.25)
PANEL_H = Cm(14.78)
PANEL_ALPHA = 55000  # 55% 白色


def filled_rect(slide, left, top, width, height, alpha):
    rect = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    clr = rect.fill.fore_color._xFill.find(qn("a:srgbClr"))
    node = etree.SubElement(clr, qn("a:alpha"))
    node.set("val", str(alpha))
    rect.line.fill.background()
    rect.shadow.inherit = False
    return rect


def add_panel(slide):
    return filled_rect(slide, PANEL_L, PANEL_T, PANEL_W, PANEL_H, PANEL_ALPHA)


def blank(prs, bg_path, panel=True):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    apply_bg(s, bg_path)
    if panel:
        add_panel(s)
    return s


# ── 頁型 ─────────────────────────────────────────────────────────────────────
def divider(prs, zh, en, extra=None, bg_path=None):
    s = blank(prs, bg_path)
    lines = [(zh, 56, True), (en, 28, False)]
    if extra:
        lines.append((extra, 28, True))
    add_text(s, lines, Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0), align=PP_ALIGN.CENTER)
    return s


def set_notes(slide, text):
    if not text:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def _is_mostly_ascii(lines):
    joined = "".join(lines)
    if not joined:
        return False
    ascii_cnt = sum(1 for ch in joined if ord(ch) < 128)
    return ascii_cnt / len(joined) > 0.6


def _build_hymn_notes(title, source, status, url, lyrics_note):
    status = (status or "").lower()
    if status == "verified":
        header = "[LYRICS: VERIFIED — 已校對]"
    elif status == "draft":
        header = "[LYRICS: DRAFT — 新歌待校對]"
    elif status == "needs_fix":
        header = "[LYRICS: NEEDS_FIX — 校對未通過，請人手核對]"
    elif status == "missing":
        header = "[LYRICS: MISSING — 尚未找到可靠歌詞，請人手補上]"
    else:
        return ""

    lines = [header, f"歌名：{title}"]
    if source:
        lines.append(f"出處：{source}")
    if url:
        lines.append(f"來源：{url}")
    if lyrics_note:
        lines.append(f"備註：{lyrics_note}")
    if status == "draft":
        lines.append(
            "校對提示：核對無誤（或直接修改）後，請將 Google Drive "
            "「03 Lyrics Library/draft/」內對應檔案移至「verified/」；"
            "如有版本錯誤請移至「needs_fix/」並留備註。"
        )
    return "\n".join(lines)


def hymn_pages(prs, title, source=None, note=None, slides=None,
               slides_zh=None, slides_en=None, lyrics_status=None,
               lyrics_url=None, lyrics_note=None, body_size=None,
               bg_path=None):
    # 雙語規則：先全部中文頁，再全部英文頁
    if slides_zh or slides_en:
        all_slides = list(slides_zh or []) + list(slides_en or [])
    else:
        all_slides = list(slides or [])

    s = blank(prs, bg_path)
    lines = [(title, 56, True)]
    if source:
        lines.append((source, 18, False))

    if not all_slides:
        placeholder = note or "【歌詞待補：請人手貼上歌詞】"
        lines.append((placeholder, 18, False))
        add_text(s, lines, Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0), align=PP_ALIGN.CENTER)
        effective_status = lyrics_status or "missing"
        set_notes(s, _build_hymn_notes(
            title, source, effective_status, lyrics_url, lyrics_note
        ))
        return s

    add_text(s, lines, Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0), align=PP_ALIGN.CENTER)
    set_notes(s, _build_hymn_notes(
        title, source, lyrics_status, lyrics_url, lyrics_note
    ))

    # 歌詞頁：每頁 2–4 句置中，沿用通用背景與半透明白色面板
    for page in all_slides:
        if isinstance(page, str):
            page_lines = [ln.strip() for ln in page.splitlines() if ln.strip()]
        else:
            page_lines = [str(ln).strip() for ln in page if str(ln).strip()]
        if not page_lines:
            continue
        ps = blank(prs, bg_path)
        add_text(ps, [(title, 24, True)], Cm(1.5), Cm(0.7), Cm(30.87), Cm(1.5),
                 align=PP_ALIGN.LEFT)
        if body_size is not None:
            sz = body_size
        elif _is_mostly_ascii(page_lines):
            max_len = max(len(x) for x in page_lines)
            sz = 32 if (max_len > 42 or len(page_lines) > 4) else 36
        else:
            max_len = max(len(x) for x in page_lines)
            sz = 36 if (max_len > 18 or len(page_lines) > 4) else 38
        add_text(ps, [(ln, sz, False) for ln in page_lines],
                 Cm(2.2), Cm(2.7), Cm(29.4), Cm(14.0),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return s


def amen_pages(prs, source=None):
    """阿們頌固定兩頁：標題頁 + 四疊阿們樂譜頁，專用禱告手背景。"""
    # 第一頁：標題
    s = prs.slides.add_slide(prs.slide_layouts[6])
    apply_bg(s, AMEN_BG, 70000)
    filled_rect(s, Cm(0.18), Cm(5.93), Cm(18.5), Cm(7.2), 56000)
    add_text(s, [("阿們頌", 56, True), ("FOURFOLD AMEN", 50, True)],
             Cm(0.18), Cm(5.93), Cm(18.5), Cm(7.2), align=PP_ALIGN.CENTER)

    # 第二頁：樂譜
    s = prs.slides.add_slide(prs.slide_layouts[6])
    apply_bg(s, AMEN_BG, 70000)
    title = source or "《四疊阿們》　普天頌讚第675首"
    filled_rect(s, Cm(6.66), Cm(0.7), Cm(20.56), Cm(2.2), 84000)
    add_text(s, [(title, 40, True)],
             Cm(6.66), Cm(0.7), Cm(20.56), Cm(2.2), align=PP_ALIGN.CENTER)
    s.shapes.add_picture(AMEN_SCORE, Cm(0.14), Cm(4.48),
                          Cm(33.73), Cm(9.6))


def reading_pages(prs, zh, en, ref_text, segments, response="word",
                  per_page=2, bg_path=None):
    divider(prs, zh, en, ref_text, bg_path)
    verses = []
    for seg in segments:
        v = rb.fetch_passage(seg["book"], seg["chapter"], seg["v0"], seg["v1"])
        for num, text in v.items():
            verses.append((f"{seg['chapter']}:{num}", text))
    for i in range(0, len(verses), per_page):
        chunk = verses[i:i + per_page]
        s = blank(prs, bg_path)
        add_text(s, [(ref_text, 30, True)], Cm(1.2), Cm(0.6), Cm(31.56), Cm(2),
                 align=PP_ALIGN.LEFT)
        add_text(s, [(f"{ref}　{text}", 36, False) for ref, text in chunk],
                 Cm(1.2), Cm(2.8), Cm(31.56), Cm(15.5),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    s = blank(prs, bg_path)
    a, b = RESPONSE.get(response, RESPONSE["word"])
    add_text(s, [(a, 40, False), (b, 40, False)], Cm(2), Cm(6), Cm(29.87), Cm(7),
             align=PP_ALIGN.CENTER)


def liturgy_pages(prs, title, pages, body_size=36, align=PP_ALIGN.LEFT,
                  body_top=3.0, body_height=13.0, bg_path=None):
    for body in pages:
        s = blank(prs, bg_path)
        if title:
            add_text(s, [(title, 28, True)], Cm(1.5), Cm(0.8), Cm(30.87), Cm(2),
                     align=PP_ALIGN.LEFT)
        add_text(s, [(b, body_size, False) for b in body], Cm(1.5), Cm(body_top),
                 Cm(30.87), Cm(body_height), align=align,
                 anchor=MSO_ANCHOR.MIDDLE)


def item_pages(prs, title_zh, title_en, items, body_size=36, bg_path=None):
    divider(prs, title_zh, title_en, bg_path=bg_path)
    for idx, item in enumerate(items, 1):
        s = blank(prs, bg_path)
        add_text(s, [(title_zh, 36, True)], Cm(1.2), Cm(0.6), Cm(31.56), Cm(2),
                 align=PP_ALIGN.LEFT)
        add_text(s, [(f"{idx}. {item}", body_size, False)], Cm(1.2), Cm(3),
                 Cm(31.56), Cm(15.5), align=PP_ALIGN.LEFT,
                 anchor=MSO_ANCHOR.TOP)


def group_short(entries):
    """家事配對：按序列就近合頁；只有相鄰兩項都 ≤ SHORT_LIMIT 先合併，
    禁止跨項夾。entries 為 [(原編號 or None, 文字), ...]。"""
    groups, i = [], 0
    while i < len(entries):
        cur = entries[i]
        nxt = entries[i + 1] if i + 1 < len(entries) else None
        if (nxt is not None and len(cur[1]) <= SHORT_LIMIT
                and len(nxt[1]) <= SHORT_LIMIT):
            groups.append([cur, nxt])
            i += 2
        else:
            groups.append([cur])
            i += 1
    return groups


def announcement_pages(prs, title_zh, title_en, items, body_size=36, bg_path=None):
    divider(prs, title_zh, title_en, bg_path=bg_path)
    # 只保留要上投影嘅事項；可寫 {"text": "...", "include": false} 標記留 PDF。
    # n 保留程序表原文編號；唔填就依投影順序由 1 開始。
    kept = []
    for it in items:
        if isinstance(it, dict):
            if it.get("include", True) is False:
                continue
            kept.append((it.get("n"), it["text"]))
        else:
            kept.append((None, it))
    for seq, group in enumerate(group_short(kept), 1):
        s = blank(prs, bg_path)
        add_text(s, [(title_zh, 36, True)], Cm(1.2), Cm(0.6), Cm(31.56), Cm(2),
                 align=PP_ALIGN.LEFT)
        lines = []
        for n, text in group:
            label = f"{n}. {text}" if n is not None else f"{seq}. {text}"
            lines.append((label, body_size, False))
        add_text(s, lines, Cm(1.2), Cm(3), Cm(31.56), Cm(15.5),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)


# ── 各環節分派 ───────────────────────────────────────────────────────────────
def build(prs, spec, bg_path):
    meta = spec.get("meta", {})

    # 封面
    s = blank(prs, bg_path)
    cover = [
        (meta.get("church_zh", ""), 36, True),
        (meta.get("church_en", ""), 24, False),
        (meta.get("occasion", ""), 40, True),
        (meta.get("date", ""), 28, False),
    ]
    roles = "　　".join(x for x in [
        f"主席：{meta['chairman']}" if meta.get("chairman") else "",
        f"講員：{meta['preacher']}" if meta.get("preacher") else "",
    ] if x)
    if roles:
        cover.append((roles, 24, False))
    add_text(s, cover, Cm(2), Cm(3.5), Cm(29.87), Cm(12), align=PP_ALIGN.CENTER)

    for it in spec["items"]:
        t = it["type"]
        if t == "silence":
            s = blank(prs, bg_path)
            add_text(s, [
                ("崇拜即將開始，懇請大家保持肅靜，", 36, False),
                ("並請將手機撥去靜音，多謝合作。", 36, False),
                ("The worship service will begin shortly. Please remain quiet "
                 "and switch your mobile phones to silent mode. Thank you.", 20, False),
            ], Cm(2), Cm(5), Cm(29.87), Cm(9), align=PP_ALIGN.CENTER)

        elif t == "divider":
            divider(prs, it["zh"], it["en"], it.get("extra"), bg_path)

        elif t == "reading":
            reading_pages(prs, it["zh"], it["en"], it["ref"], it["segments"],
                          it.get("response", "word"), bg_path=bg_path)

        elif t == "hymn":
            hymn_pages(
                prs,
                it["title"],
                source=it.get("source"),
                note=it.get("note"),
                slides=it.get("slides"),
                slides_zh=it.get("slides_zh"),
                slides_en=it.get("slides_en"),
                lyrics_status=it.get("lyrics_status"),
                lyrics_url=it.get("lyrics_url"),
                lyrics_note=it.get("lyrics_note"),
                body_size=it.get("body_size"),
                bg_path=bg_path,
            )

        elif t == "sermon":
            s = blank(prs, bg_path)
            add_text(s, [
                ("宣講主道", 56, True), ("SERMON", 28, False),
                (it["title"], 40, True), (it.get("speaker", ""), 28, False),
            ], Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0), align=PP_ALIGN.CENTER)

        elif t == "creed":
            liturgy_pages(prs, "使徒信經 THE APOSTLES’ CREED", CREED,
                          body_size=40, bg_path=bg_path)

        elif t == "prayers":
            item_pages(prs, it["title_zh"], it["title_en"], it["items"],
                       body_size=it.get("body_size", 36), bg_path=bg_path)

        elif t == "lord_prayer":
            liturgy_pages(prs, "主禱文 THE LORD’S PRAYER", LORD_PRAYER,
                          body_size=36, bg_path=bg_path)

        elif t == "offering_divider":
            divider(prs, "什一奉獻", "OFFERING", bg_path=bg_path)

        elif t == "doxology":
            divider(prs, "獻呈", "DOXOLOGY", bg_path=bg_path)
            liturgy_pages(prs, "《獻禮文》　普天頌讚第644首", [DOXOLOGY],
                           body_size=40, align=PP_ALIGN.CENTER, bg_path=bg_path)

        elif t == "announcements":
            announcement_pages(prs, it["title_zh"], it["title_en"], it["items"],
                               body_size=it.get("body_size", 36), bg_path=bg_path)

        elif t == "sending":
            extra = (it.get("placeholder") if "placeholder" in it
                     else "【詩歌待補：程序表未列明詩名】")
            divider(prs, "差遣詩歌", "SENDING FORTH", extra or None, bg_path)

        elif t == "benediction":
            divider(prs, "祝福", "BENEDICTION", bg_path=bg_path)
            liturgy_pages(prs, None, BENEDICTION, body_size=40, bg_path=bg_path)

        elif t == "amen":
            amen_pages(prs, it.get("extra"))

        elif t == "postlude":
            divider(prs, "退殿奏樂", "POSTLUDE", it.get("extra"), bg_path)

        elif t == "cleanup":
            s = blank(prs, bg_path)
            add_text(s, [
                ("敬請保持座位整齊和清潔。離去前，請帶走一切單張和物品，", 28, False),
                ("謝謝大家合作！", 28, False),
                ("Please keep your seats neat and clean. Please take all your "
                 "personal belongings with you as you leave. Thank you for your "
                 "cooperation!", 18, False),
            ], Cm(2), Cm(6), Cm(29.87), Cm(7), align=PP_ALIGN.CENTER)

        else:
            raise ValueError(f"未知環節類型：{t}")


def main():
    ap = argparse.ArgumentParser(description="崇拜程序表 → PPTX 骨架")
    ap.add_argument("--spec", required=True, help="程序結構 JSON 路徑")
    ap.add_argument("--out", required=True, help="輸出 .pptx 路徑")
    ap.add_argument("--bg", default=DEFAULT_BG, help="通用背景圖路徑")
    args = ap.parse_args()

    spec = json.load(open(args.spec, encoding="utf-8"))
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    build(prs, spec, os.path.abspath(args.bg))
    prs.save(args.out)
    print(f"saved: {args.out}  slides: {len(prs.slides._sldIdLst)}")


if __name__ == "__main__":
    main()
