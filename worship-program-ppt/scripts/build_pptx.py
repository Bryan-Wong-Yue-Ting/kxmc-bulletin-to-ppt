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
import copy
import io
import json
import math
import os
import re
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
FONT = "Microsoft JhengHei"
SLIDE_W = Cm(33.87)
SLIDE_H = Cm(19.05)
DEFAULT_BG = os.path.join(HERE, "..", "assets", "bg_sunrise.png")
AMEN_BG = os.path.join(HERE, "..", "assets", "bg_amen.png")
AMEN_SCORE = os.path.join(HERE, "..", "assets", "amen_score.png")
COMMUNION_PPTX = os.path.join(HERE, "..", "assets", "communion_liturgy.pptx")
OFFERING_BANK_PPTX = os.path.join(HERE, "..", "assets", "offering_bank_detail.pptx")
CHURCH_LOGO = os.path.join(HERE, "..", "assets", "church_logo.png")
SEASONAL_LITURGY_PATH = os.path.join(HERE, "..", "references", "seasonal-liturgy.json")

# 不可出現於行首嘅標點（避頭點 / Kinsoku）
NO_LEAD_PUNCT = "，。、；：！？）」』》〉】”’.,;:!?)]}—…"
_RE_SPACE_BEFORE_PUNCT = re.compile(r"[ \t]+([" + re.escape("，。、；：！？）」』》〉】”.,;:!?)]}") + r"])")
_RE_CONGREGATION_PREFIX = re.compile(
    r"^(應|會眾|一齊|People)([：:])"
)

# ── 固定禮文（照手做版本原文；變動時以 references/liturgy.md 為準）─────────────
CREED = [
    ["我信上帝，全能的父，", "創造天地的主；",
     "我信我主耶穌基督，", "上帝獨生的子；"],
    ["因聖靈感孕，", "為童貞女馬利亞所生，",
     "在本丟彼拉多手下受難，", "被釘於十字架，"],
    ["受死，埋葬；降在陰間；", "第三天從死人中復活；",
     "升天，坐在全能父上帝的右邊；", "將來必從那裡降臨，",
     "審判活人死人。"],
    ["我信聖靈；", "我信聖而公之教會；", "我信聖徒相通；"],
    ["我信罪得赦免；", "我信身體復活；", "我信永生。", "阿們。"],
]

LORD_PRAYER = [
    ["我們在天上的父，",
     "願人都尊祢的名為聖，",
     "願祢的國降臨，",
     "願祢的旨意行在地上，",
     "如同行在天上。"],
    ["我們日用的飲食，",
     "今日賜給我們。",
     "免我們的債，",
     "如同我們免了人的債，",
     "不叫我們遇見試探，",
     "救我們脫離兇惡。"],
    ["因為國度、權柄、榮耀，",
     "全是祢的，",
     "直到永遠。",
     "阿們！"],
]

# 聯合崇拜中英對照版（左中右英）：每頁為 (中文行陣列, 英文行陣列)
CREED_BILINGUAL = [
    (
        [
            "我信上帝，全能的父，",
            "創造天地的主；",
            "我信我主耶穌基督，",
            "上帝獨生的子；",
        ],
        [
            "I believe in God, the Father Almighty,",
            "Creator of heaven and earth.",
            "I believe in Jesus Christ,",
            "His only Son, our Lord,",
        ],
    ),
    (
        [
            "因聖靈感孕，",
            "為童貞女馬利亞所生，",
            "在本丟彼拉多手下受難，",
            "被釘於十字架，",
        ],
        [
            "who was conceived by the Holy Spirit,",
            "born of the Virgin Mary,",
            "suffered under Pontius Pilate,",
            "was crucified,",
        ],
    ),
    (
        [
            "受死，埋葬；降在陰間；",
            "第三天從死人中復活；",
            "升天，",
            "坐在全能父上帝的右邊；",
            "將來必從那裡降臨，",
            "審判活人死人。",
        ],
        [
            "died, and was buried;",
            "He descended to the dead.",
            "On the third day He rose again;",
            "He ascended into heaven,",
            "is seated at the right hand of the Father,",
            "and will come to judge the living and the dead.",
        ],
    ),
    (
        [
            "我信聖靈；",
            "我信聖而公之教會；",
            "我信聖徒相通；",
            "我信罪得赦免；",
            "我信身體復活；",
            "我信永生。阿們。",
        ],
        [
            "I believe in the Holy Spirit,",
            "the holy catholic Church,",
            "the communion of saints,",
            "the forgiveness of sins,",
            "the resurrection of the body,",
            "and the life everlasting. Amen.",
        ],
    ),
]

LORD_PRAYER_BILINGUAL = [
    (
        [
            "我們在天上的父，",
            "願人都尊祢的名為聖，",
            "願祢的國降臨，",
            "願祢的旨意行在地上，",
            "如同行在天上。",
        ],
        [
            "Our Father in heaven,",
            "hallowed be Your name,",
            "Your kingdom come,",
            "Your will be done,",
            "on earth as in heaven.",
        ],
    ),
    (
        [
            "我們日用的飲食，",
            "今日賜給我們。",
            "免我們的債，",
            "如同我們免了人的債，",
            "不叫我們遇見試探，",
            "救我們脫離兇惡。",
        ],
        [
            "Give us today our daily bread.",
            "Forgive us our sins",
            "as we forgive those who sin against us.",
            "Lead us not into temptation",
            "but deliver us from evil.",
        ],
    ),
    (
        [
            "因為國度、權柄、榮耀，",
            "全是祢的，直到永遠。",
            "阿們！",
        ],
        [
            "For the kingdom, the power,",
            "and the glory are Yours",
            "now and for ever.",
            "Amen.",
        ],
    ),
]

DOXOLOGY = ["萬物都是從主而來", "我們把從主而來的獻給主", "阿們"]

COMMUNION_CALL = [
    [
        "主席：上帝是靈。",
        "所以拜祂的，",
        "必須用心靈和誠實拜祂。",
        "",
        "會眾：榮耀歸於至高之處的上帝。",
    ],
    [
        "主席：上帝是光。",
        "我們若在光明中行，",
        "如同上帝在光明中，",
        "就彼此相交；",
        "我們誠然是與父，",
        "並祂兒子耶穌基督相交的。",
        "",
        "會眾：榮耀歸於至高之處的上帝。",
    ],
    [
        "主席：上帝是權能。",
        "凡等待耶和華的，",
        "必重新得力，",
        "他們必如鷹展翅上騰，",
        "他們奔跑卻不困倦，",
        "行走卻不疲乏。",
        "",
        "會眾：榮耀歸於至高之處的上帝。",
    ],
    [
        "主席：上帝是愛。",
        "你看父賜給我們的是何等的慈愛，",
        "使我們得稱為上帝的兒女。",
        "主為我們捨己，",
        "我們從此就知道何為愛。",
        "",
        "會眾：榮耀歸於至高之處的上帝。",
    ],
]

BENEDICTION = [
    ["啓：願以馬內利的真神賜福給你，保護你和你所愛的人。",
     "應：感謝上帝的慈愛和信實。"],
    ["啓：願復活的耶穌，差遣你們在人群中，宣告祂復活的好消息。",
     "應：主耶穌，我們樂意遵循你的誡命和大使命。"],
    ["啓：願賜恩惠的保惠師，幫助你們去完成任務。",
     "應：感謝三位一體的獨一真神，你是我們的生命，力量和盼望，直到永遠。"],
    ["一齊：阿們！願榮耀、尊貴、權柄，能力歸於獨一的真神，",
     "永世無盡，哈利路亞！"],
]

RESPONSE = {
    "word": ("啓：這是主的話語", "應：感謝上帝"),
    "gospel": ("啓：這是主的福音", "應：感謝上帝"),
}

SHORT_LIMIT = 20  # 字數 ≤ 20 視為短項，可與相鄰同短項合頁


# ── 基礎繪圖 helpers ─────────────────────────────────────────────────────────
_RE_EN_APOS = re.compile(r"(?<=[A-Za-z0-9])\u2060?[’‘]|[’‘](?=\u2060?[A-Za-z0-9])")
_RE_HANG_PREFIX = re.compile(
    r"^(啟|啓|應|一齊|主席|會眾|Leader|People|Minister|Congregation)([：:])[ \t]*(.*)$",
    re.DOTALL,
)
_RE_NUM_PREFIX = re.compile(r"^(\d+\.)[ \t]*(.*)$", re.DOTALL)


def _normalize_english_quotes(text):
    """Layout Guide 第 26 條：英文一律使用直引號 '，避免 Microsoft JhengHei 將彎引號 ’ ‘ 顯示成全形空位。"""
    if not text:
        return text
    return _RE_EN_APOS.sub("'", text)


def _protect_no_leading_punct(text):
    """清理文字以免干擾東亞避頭點與直引號排版：
    1) 將英文彎引號 ’ ‘ 轉為直引號 '（Layout Guide 第 26 條）；
    2) 清除任何殘留 U+2060（避免打斷 PowerPoint / 轉圖引擎原生效避頭點相鄰檢查）；
    3) 移除標點前多餘空白。
    """
    if not text or not text.strip():
        return text
    normalized = _normalize_english_quotes(text).replace("\u2060", "")
    return _RE_SPACE_BEFORE_PUNCT.sub(r"\1", normalized)


def _apply_kinsoku(p):
    """開啟東亞避頭尾點斷行規則（eaLnBrk=1, latinLnBrk=0, hangingPunct=0）。
    hangingPunct=0 防止雙重收尾標點（。」/。』/？」）被懸掛拆散而把引號推去下一行行首。"""
    pPr = p._p.get_or_add_pPr()
    pPr.set("eaLnBrk", "1")
    pPr.set("latinLnBrk", "0")
    pPr.set("hangingPunct", "0")


def _set_tab_stop(pPr, pos_emu):
    old = pPr.find(qn("a:tabLst"))
    if old is not None:
        pPr.remove(old)
    tab_lst = etree.Element(qn("a:tabLst"))
    tab = etree.SubElement(tab_lst, qn("a:tab"))
    tab.set("pos", str(pos_emu))
    tab.set("algn", "l")
    # 依 OOXML <a:pPr> 子元素順序插在 defRPr / extLst 之前
    for idx, child in enumerate(list(pPr)):
        if child.tag in (qn("a:defRPr"), qn("a:extLst")):
            pPr.insert(idx, tab_lst)
            return
    pPr.append(tab_lst)


def _hang_em_for_prefix(lbl):
    if lbl in ("啟", "啓", "應"):
        return 2.25
    if lbl in ("一齊", "主席", "會眾"):
        return 3.25
    if any("\u4e00" <= ch <= "\u9fff" for ch in lbl):
        return len(lbl) + 1.25
    return 0.58 * (len(lbl) + 1.5)


def set_run(run, size, bold=False, color=NAVY):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    txt = run.text or ""
    has_cjk = any(
        ("\u4e00" <= ch <= "\u9fff")
        or ("\u3400" <= ch <= "\u4dbf")
        or ("\u3000" <= ch <= "\u303f")
        or ("\uff00" <= ch <= "\uffef")
        for ch in txt
    )
    rPr.set("lang", "zh-HK" if (has_cjk or not txt.strip()) else "en-GB")
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", FONT)


# 固定頁首（headline）位置與尺寸（Layout Guide 第 23 條：轉 slide 不跳動，寬度 28.5 cm 避開右上角 logo）
HEADER_L = Cm(1.71)
HEADER_T = Cm(0.55)
HEADER_W = Cm(28.5)
HEADER_H = Cm(1.7)
HEADER_SIZE = 28


def add_header(slide, text, size=HEADER_SIZE):
    """統一新增頁首文字框，確保位置、尺寸、字重及深藍 #002060 顏色完全一致。"""
    return add_text(
        slide, [(text, size, True)],
        HEADER_L, HEADER_T, HEADER_W, HEADER_H,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.35, 0.15, 0.35, 0.15),
    )


def add_text(slide, lines, left, top, width, height, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, default_size=32, default_bold=False,
             bold_responsive=False, line_spacing=1.1, margins=(0.5, 0.5, 0.5, 0.5)):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    ml, mt, mr, mb = margins
    tf.margin_left = Cm(ml)
    tf.margin_right = Cm(mr)
    tf.margin_top = Cm(mt)
    tf.margin_bottom = Cm(mb)
    prev_hang_emu = None
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        _apply_kinsoku(p)
        text, size, bold = (line if isinstance(line, tuple)
                             else (line, default_size, default_bold))
        # 所有以「啓：」「啟：」「應：」「一齊：」「主席：」「會眾：」或數字編號（「1.」「10.」）
        # 開頭嘅左對齊段落統一套用懸掛縮排＋Tab（Layout Guide 第 8 條）
        if align == PP_ALIGN.LEFT:
            if not text.strip():
                prev_hang_emu = None
            else:
                m_hang = _RE_HANG_PREFIX.match(text)
                m_num = _RE_NUM_PREFIX.match(text) if not m_hang else None
                if m_hang:
                    lbl, colon, rest = m_hang.group(1), m_hang.group(2), m_hang.group(3)
                    text = f"{lbl}{colon}\t{rest}" if rest else f"{lbl}{colon}"
                    hang_emu = int(round(_hang_em_for_prefix(lbl) * size * 12700))
                    pPr = p._p.get_or_add_pPr()
                    pPr.set("marL", str(hang_emu))
                    pPr.set("indent", str(-hang_emu))
                    _set_tab_stop(pPr, hang_emu)
                    prev_hang_emu = hang_emu
                elif m_num:
                    num_lbl, rest = m_num.group(1), m_num.group(2)
                    text = f"{num_lbl}\t{rest}" if rest else num_lbl
                    hang_emu = int(round(0.58 * len(num_lbl) * size * 12700))
                    pPr = p._p.get_or_add_pPr()
                    pPr.set("marL", str(hang_emu))
                    pPr.set("indent", str(-hang_emu))
                    _set_tab_stop(pPr, hang_emu)
                    prev_hang_emu = hang_emu
                elif prev_hang_emu is not None:
                    pPr = p._p.get_or_add_pPr()
                    pPr.set("marL", str(prev_hang_emu))
                    pPr.set("indent", "0")

        is_cong = bool(
            bold_responsive and not bold and _RE_CONGREGATION_PREFIX.match(text)
        )
        # 同一點內如含 \n，改用 Shift+Enter 軟換行（<a:br/>）保留同一段懸掛縮排
        sub_lines = text.split("\n")
        for s_idx, sub in enumerate(sub_lines):
            if s_idx > 0:
                etree.SubElement(p._p, qn("a:br"))
            run = p.add_run()
            run.text = _protect_no_leading_punct(sub)
            set_run(run, size, bold or is_cong)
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
        if isinstance(extra, (list, tuple)):
            for ln in extra:
                if ln:
                    lines.append((str(ln), 28, True))
        else:
            for ln in str(extra).splitlines():
                if ln.strip():
                    lines.append((ln.strip(), 28, True))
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


def _format_hymn_title_lines(title):
    """若歌名同時包含中文與英文（如《期望已久主你來臨 Come, Thou Long-Expected Jesus》
    或《諸天宣揚 / 諸天述說 All Heaven Declares》），
    拆成中文主標題（56pt）＋英文副標題（36pt），避免書名號「》」孤立換行。"""
    raw = title.strip()
    has_book = raw.startswith("《") and raw.endswith("》")
    inner = raw[1:-1].strip() if has_book else raw
    m = re.match(
        r"^([^\x00-\x7F][^\x00-\x7F\s/／·•\-–—]*?(?:\s*[/／]\s*[^\x00-\x7F][^\x00-\x7F\s/／·•\-–—]*?)*)\s+([A-Za-z][A-Za-z0-9\s,'’\-–—!?().]+)$",
        inner,
    )
    if m:
        zh = m.group(1).strip()
        en = m.group(2).strip()
        zh_line = f"《{zh}》" if has_book else zh
        return [(zh_line, 56, True), (en, 36, True)]
    return [(raw, 56, True)]


def _build_hymn_notes(title, source, status, url, lyrics_note):
    status = (status or "").lower()
    if status == "verified":
        header = "[LYRICS: VERIFIED — 已校對]"
    elif status == "draft":
        header = "[LYRICS: DRAFT — 新歌待校對]"
    elif status in ("need_fix", "needs_fix"):
        header = "[LYRICS: NEED_FIX — 校對未通過，請人手核對]"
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
            "「03 Lyrics Library」內對應檔案名稱前綴改為 verified_；"
            "如有版本錯誤請改為 need_fix_ 並留備註。"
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
    lines = _format_hymn_title_lines(title)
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

def _fit_header_size(text, default_sz=HEADER_SIZE):
    usable_w_pt = (28.5 - 0.7) * 28.3465
    est_w = sum((0.60 if ord(ch) < 128 else 1.04) * default_sz for ch in text)
    if est_w <= usable_w_pt:
        return default_sz
    for sz in (26, 24, 22, 20):
        if sz < default_sz and sum((0.60 if ord(ch) < 128 else 1.04) * sz for ch in text) <= usable_w_pt:
            return sz
    return 20


def _pick_hymn_body_size(pages_list, is_en=False):
    if not pages_list:
        return 38 if is_en else 44
    ladder = (38, 36, 34, 32) if is_en else (44, 42, 40, 38, 36)
    # 優先揀令每一句盡量不折行（或整體行數 ≤ 4）且全首頁數均能舒適放入歌詞框嘅最大統一字號
    for sz in ladder:
        if all(
            _est_total_lines(pg, sz, box_w_cm=29.4, mar_lr_cm=1.0) <= max(4, len(pg))
            and _fits_box(pg, sz, box_w_cm=29.4, box_h_cm=14.0)
            for pg in pages_list
        ):
            return sz
    for sz in ladder:
        if all(_fits_box(pg, sz, box_w_cm=29.4, box_h_cm=14.0) for pg in pages_list):
            return sz
    return ladder[-1]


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
    lines = _format_hymn_title_lines(title)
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

    # 歌詞頁：每頁 2–4 句置中，沿用通用背景與半透明白色面板；全首同語種頁面統一字號
    parsed_pages = []
    for page in all_slides:
        if isinstance(page, str):
            page_lines = [ln.strip() for ln in page.splitlines() if ln.strip()]
        else:
            page_lines = [str(ln).strip() for ln in page if str(ln).strip()]
        if page_lines:
            parsed_pages.append((page_lines, _is_mostly_ascii(page_lines)))

    hdr_size = _fit_header_size(title, HEADER_SIZE)
    zh_pages = [pg for pg, is_en in parsed_pages if not is_en]
    en_pages = [pg for pg, is_en in parsed_pages if is_en]
    zh_sz = body_size if body_size is not None else _pick_hymn_body_size(zh_pages, is_en=False)
    en_sz = body_size if body_size is not None else _pick_hymn_body_size(en_pages, is_en=True)

    for page_lines, is_en in parsed_pages:
        ps = blank(prs, bg_path)
        add_header(ps, title, size=hdr_size)
        sz = en_sz if is_en else zh_sz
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

    # 第二頁：樂譜（白色標題框加闊至 27cm＋36pt，避免「675 首」換行爆框）
    s = prs.slides.add_slide(prs.slide_layouts[6])
    apply_bg(s, AMEN_BG, 70000)
    title = source or "《四疊阿們》　普天頌讚第675首"
    filled_rect(s, Cm(3.43), Cm(0.7), Cm(27.0), Cm(2.2), 84000)
    add_text(s, [(title, 36, True)],
             Cm(3.43), Cm(0.7), Cm(27.0), Cm(2.2), align=PP_ALIGN.CENTER)
    s.shapes.add_picture(AMEN_SCORE, Cm(0.14), Cm(4.48),
                          Cm(33.73), Cm(9.6))


# 內容框嚴格收喺白色半透明面板（L=1.71, T=2.34, W=30.25, H=14.78）之內
BOX_L_CM, BOX_T_CM, BOX_W_CM, BOX_H_CM = 2.0, 2.6, 29.6, 14.2
BOX_L, BOX_T, BOX_W, BOX_H = Cm(BOX_L_CM), Cm(BOX_T_CM), Cm(BOX_W_CM), Cm(BOX_H_CM)
FIT_LADDER = (36, 32)


def _infer_hang_cm(paragraphs, font_pt):
    if not paragraphs:
        return 0.0
    p0 = paragraphs[0]
    m_hang = _RE_HANG_PREFIX.match(p0)
    if m_hang:
        return _hang_em_for_prefix(m_hang.group(1)) * font_pt / 28.3465
    m_num = _RE_NUM_PREFIX.match(p0)
    if m_num:
        return 0.58 * len(m_num.group(1)) * font_pt / 28.3465
    return 0.0


def _est_para_lines(text, font_pt, box_w_cm=BOX_W_CM, mar_lr_cm=1.0, hang_cm=0.0):
    if not text or not text.strip():
        return 1
    usable_w_pt = max(font_pt * 4.0, (box_w_cm - mar_lr_cm - hang_cm) * 28.3465)
    body = text
    if hang_cm > 0:
        m_hang = _RE_HANG_PREFIX.match(body)
        if m_hang:
            body = m_hang.group(3)
        else:
            m_num = _RE_NUM_PREFIX.match(body)
            if m_num:
                body = m_num.group(2)
    body = body.replace("\u2060", "").replace("\t", "")
    # 字寬估算（兼顧 Windows Microsoft JhengHei 與雲端預覽字體）
    w = sum((0.60 if ord(ch) < 128 else 1.04) * font_pt for ch in body)
    return max(1, math.ceil(w / usable_w_pt))


def _est_total_lines(paragraphs, font_pt, box_w_cm=BOX_W_CM, mar_lr_cm=1.0, hang_cm=0.0):
    total = 0
    for p in paragraphs:
        for sub in p.split("\n"):
            total += _est_para_lines(sub, font_pt, box_w_cm=box_w_cm, mar_lr_cm=mar_lr_cm, hang_cm=hang_cm)
    return total


def _fits_box(paragraphs, font_pt, box_w_cm=BOX_W_CM, box_h_cm=BOX_H_CM,
              line_spacing=1.1, mar_tb_cm=1.0, mar_lr_cm=1.0, check_hang=False):
    usable_h_pt = (box_h_cm - mar_tb_cm) * 28.3465
    # Microsoft JhengHei 單行實際字框約 1.336 em；乘上 line_spacing 係實際視覺行高
    line_h_pt = font_pt * (1.35 * line_spacing)
    hang_cm = _infer_hang_cm(paragraphs, font_pt) if check_hang else 0.0
    return _est_total_lines(
        paragraphs, font_pt, box_w_cm=box_w_cm, mar_lr_cm=mar_lr_cm, hang_cm=hang_cm
    ) * line_h_pt <= usable_h_pt


def _pick_font_size(paragraphs, start_size=36, ladder=FIT_LADDER,
                    line_spacing=1.1, mar_tb_cm=1.0, check_hang=False):
    candidates = [s for s in ladder if s <= start_size]
    if start_size not in candidates:
        candidates = [start_size] + candidates
    for sz in candidates:
        if _fits_box(
            paragraphs, sz, line_spacing=line_spacing,
            mar_tb_cm=mar_tb_cm, check_hang=check_hang
        ):
            return sz
    return None


def _extract_heading_and_body(prefix_num, text):
    """拆出長項目嘅「編號＋短標題」同「剩餘內文」，用於續頁加上（1/2）。"""
    clean = text.strip()
    lines = [ln.strip() for ln in clean.split("\n") if ln.strip()]
    # 情況 1：首行獨立做標題（例如「【溫馨提示】\n《1》...」）
    if len(lines) >= 2 and len(lines[0]) <= 32:
        return f"{prefix_num}. {lines[0]}", lines[1:]
    # 情況 2：開頭帶【...】括號標題（例如「請留意日期更新了！【摩爾多瓦短宣】...」）
    m_brk = re.match(r"^([^\n]{0,20}【[^】]{1,28}】)\s*(.*)$", clean, flags=re.S)
    if m_brk and m_brk.group(2).strip():
        return f"{prefix_num}. {m_brk.group(1).strip()}", [
            ln.strip() for ln in m_brk.group(2).strip().split("\n") if ln.strip()
        ]
    # 情況 3：開頭 30 字內有冒號標題（例如代禱「為教會……代禱：」）
    m_col = re.match(r"^([^。！？\n:：]{2,30}[:：])\s*(.*)$", clean, flags=re.S)
    if m_col and m_col.group(2).strip():
        return f"{prefix_num}. {m_col.group(1).strip()}", [
            ln.strip() for ln in m_col.group(2).strip().split("\n") if ln.strip()
        ]
    return f"{prefix_num}.", lines


def _split_sentences(para):
    parts = re.findall(r"[^。！？；]+[。！？；]?", para)
    return [p.strip() for p in parts if p.strip()]


def _split_clauses(sent):
    parts = re.findall(r"[^，,：:]+[，,：:]?", sent)
    return [p.strip() for p in parts if p.strip()]


def _layout_long_item(prefix_num, text, start_size=36, ladder=FIT_LADDER):
    """先試 36→32 pt 塞入單頁（不再縮去 26–30 pt）；32 pt 仍放不下則自動拆頁並加（1/N），
    同時強制同一則事項所有拆頁使用完全一致的字號。"""
    raw_lines = [ln.strip() for ln in text.strip().split("\n") if ln.strip()]
    if not raw_lines:
        return [(start_size, [f"{prefix_num}."])]
    first_para = f"{prefix_num}. {raw_lines[0]}"
    full_paras = [first_para] + raw_lines[1:]
    sz = _pick_font_size(full_paras, start_size=start_size, ladder=ladder, check_hang=True)
    if sz is not None:
        return [(sz, full_paras)]

    # 去到下限（32 pt）仍然放唔落 → 拆成多頁，頁首保留原編號＋標題（i/N）
    min_sz = ladder[-1]
    heading, body_paras = _extract_heading_and_body(prefix_num, text)
    # 若單一段落太長，預先按句號（必要時按逗號）拆成可組合嘅單位
    units = []
    for p in body_paras:
        if _fits_box([f"{heading}（9/9）", p], min_sz, check_hang=True):
            units.append((p, True))   # True = 獨立段落
        else:
            for sent in _split_sentences(p):
                if _fits_box([f"{heading}（9/9）", sent], min_sz, check_hang=True):
                    units.append((sent, False))
                else:
                    for cl in _split_clauses(sent):
                        units.append((cl, False))

    pages_units = []
    cur = []

    def render_units(u_list):
        out = []
        buf = ""
        for txt, is_para in u_list:
            if is_para:
                if buf:
                    out.append(buf)
                    buf = ""
                out.append(txt)
            else:
                buf = (buf + txt) if buf else txt
        if buf:
            out.append(buf)
        return out

    split_target = min_sz
    for u in units:
        cand = cur + [u]
        cand_paras = [f"{heading}（9/9）"] + render_units(cand)
        if _fits_box(cand_paras, split_target, check_hang=True):
            cur = cand
        elif not cur:
            cur = [u]
        else:
            if (len(cur) > 1 and cur[-1][1]
                    and len(cur[-1][0]) <= 24
                    and cur[-1][0].rstrip().endswith(("：", ":", "︰"))):
                orphan = cur.pop()
                pages_units.append(render_units(cur))
                cur = [orphan, u]
            else:
                pages_units.append(render_units(cur))
                cur = [u]
    if cur:
        pages_units.append(render_units(cur))

    total_pages = len(pages_units)
    raw_pages = [
        [f"{heading}（{idx}/{total_pages}）"] + p_body
        for idx, p_body in enumerate(pages_units, 1)
    ]
    # 強制同一則事項所有續頁（1/N…N/N）使用完全一致嘅字號
    candidates = [s for s in ladder if s <= start_size] or [min_sz]
    shared_sz = min_sz
    for cand_sz in candidates:
        if all(_fits_box(pg, cand_sz, check_hang=True) for pg in raw_pages):
            shared_sz = cand_sz
            break
    return [(shared_sz, pg) for pg in raw_pages]


def _format_book_group_ref(book, segs, bilingual=False):
    """將同一卷書嘅多個 segment 組成頁首經文標題（如「創世記 16:6–13 及 21:13」；
    雙語時附加英文書卷章節「Genesis 16:6–13 & 21:13」）。"""
    parts = []
    for seg in segs:
        if seg.get("ref") and not bilingual:
            return seg["ref"]
        ch, v0, v1 = seg["chapter"], seg["v0"], seg["v1"]
        parts.append(f"{ch}:{v0}" if v0 == v1 else f"{ch}:{v0}–{v1}")
    zh_ref = f"{book} " + " 及 ".join(parts)
    if bilingual:
        en_book = rb.book_en_name(book)
        en_ref = f"{en_book} " + " & ".join(parts)
        return f"{zh_ref}　{en_ref}"
    return zh_ref


def _add_bilingual_divider_line(slide):
    """左右雙欄中間淡色細豎線分隔。"""
    sep = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Cm(16.82), Cm(3.4), Cm(0.05), Cm(12.6)
    )
    sep.fill.solid()
    sep.fill.fore_color.rgb = NAVY
    clr = sep.fill.fore_color._xFill.find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha")).set("val", "30000")
    sep.line.fill.background()
    sep.shadow.inherit = False


RESPONSE_EN = {
    "word": ("Leader: This is the Word of the Lord.", "People: Thanks be to God."),
    "gospel": ("Leader: This is the Gospel of the Lord.", "People: Praise to you, O Christ."),
}


def _style_transparent_cell(cell, bottom_cm=0.7):
    """將表格儲存格設為完全透明無邊框，並靠頂對齊。"""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:solidFill", "a:noFill"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tcPr, qn(tag))
        etree.SubElement(ln, qn("a:noFill"))
    etree.SubElement(tcPr, qn("a:noFill"))
    cell.vertical_anchor = MSO_ANCHOR.TOP
    cell.margin_left = Cm(0.3)
    cell.margin_right = Cm(0.3)
    cell.margin_top = Cm(0.1)
    cell.margin_bottom = Cm(bottom_cm)


def _fill_cell_text(cell, text, font_pt):
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    p.line_spacing = 1.1
    _apply_kinsoku(p)
    r = p.add_run()
    r.text = _protect_no_leading_punct(text)
    set_run(r, font_pt, False)


def _est_bilingual_verse_h_cm(ref, t_zh, t_en, zh_pt, en_pt, col_w_cm=13.7, gap_cm=0.75):
    zh_lines = _est_para_lines(f"{ref}　{t_zh}", zh_pt, box_w_cm=col_w_cm)
    en_lines = _est_para_lines(f"{ref} {t_en}", en_pt, box_w_cm=col_w_cm)
    zh_h_cm = zh_lines * zh_pt * 1.15 / 28.3465
    en_h_cm = en_lines * en_pt * 1.15 / 28.3465
    return max(zh_h_cm, en_h_cm) + gap_cm


def _add_bilingual_verse_table(slide, chunk, zh_pt, en_pt):
    """用透明無邊框三欄表格（左中 14.3cm｜中距 1.1cm｜右英 14.2cm）排雙語經文：
    每節佔獨立一列，確保每節中英文首行喺同一高度開始，兩邊各自自然換行，
    較短嗰邊下方自動留白，下一節等上一節較長嗰邊完結後再同一高度開始。"""
    n_rows = len(chunk)
    row_heights = [
        _est_bilingual_verse_h_cm(
            ref, t_zh, t_en, zh_pt, en_pt,
            gap_cm=(0.75 if idx < n_rows - 1 else 0.2),
        )
        for idx, (ref, t_zh, t_en) in enumerate(chunk)
    ]
    total_h_cm = min(BOX_H_CM, sum(row_heights))
    top_cm = BOX_T_CM + max(0.0, (BOX_H_CM - total_h_cm) / 2.0)

    tbl_shape = slide.shapes.add_table(
        n_rows, 3, Cm(2.0), Cm(top_cm), Cm(29.6), Cm(total_h_cm)
    )
    tbl = tbl_shape.table
    tblPr = tbl._tbl.tblPr
    for attr in ("firstRow", "bandRow", "firstCol", "lastCol", "lastRow", "bandCol"):
        tblPr.set(attr, "0")
    old_style = tblPr.find(qn("a:tableStyleId"))
    if old_style is not None:
        tblPr.remove(old_style)

    tbl.columns[0].width = Cm(14.3)
    tbl.columns[1].width = Cm(1.1)
    tbl.columns[2].width = Cm(14.2)

    for idx, (ref, t_zh, t_en) in enumerate(chunk):
        tbl.rows[idx].height = Cm(max(1.2, row_heights[idx]))
        bottom_gap = 0.7 if idx < n_rows - 1 else 0.15
        c_zh = tbl.cell(idx, 0)
        c_sp = tbl.cell(idx, 1)
        c_en = tbl.cell(idx, 2)
        _style_transparent_cell(c_zh, bottom_cm=bottom_gap)
        _style_transparent_cell(c_sp, bottom_cm=bottom_gap)
        _style_transparent_cell(c_en, bottom_cm=bottom_gap)
        _fill_cell_text(c_zh, f"{ref}　{t_zh}", zh_pt)
        _fill_cell_text(c_en, f"{ref} {t_en}", en_pt)


def _render_bilingual_reading_group(prs, header_ref, verses, per_page, bg_path,
                                    hdr_sz=None):
    # 左中右英逐節對齊排版：左欄中文 26pt、右欄英文 20pt，每頁最多 per_page 節；
    # 若兩節估算高度總和超出白色面板高度，自動拆成 1 節 1 頁。
    zh_pt, en_pt = 26, 20
    if hdr_sz is None:
        hdr_sz = _fit_header_size(header_ref, HEADER_SIZE)
    i = 0
    while i < len(verses):
        chunk = verses[i:i + per_page]
        if len(chunk) > 1:
            est_sum = sum(
                _est_bilingual_verse_h_cm(
                    ref, t_zh, t_en, zh_pt, en_pt,
                    gap_cm=(0.75 if idx < len(chunk) - 1 else 0.2),
                )
                for idx, (ref, t_zh, t_en) in enumerate(chunk)
            )
            if est_sum > BOX_H_CM:
                chunk = [verses[i]]
        i += len(chunk)

        s = blank(prs, bg_path)
        add_header(s, header_ref, size=hdr_sz)
        _add_bilingual_divider_line(s)
        _add_bilingual_verse_table(s, chunk, zh_pt, en_pt)


def _mono_reading_fits(chunk, body_pt, box_h_cm=BOX_H_CM, line_spacing=1.1, mar_tb_cm=0.7):
    usable_h_pt = (box_h_cm - mar_tb_cm) * 28.3465
    factor = 1.35 * line_spacing
    total_h = 0.0
    for j, (_, txt, _) in enumerate(chunk):
        if j > 0:
            total_h += 24 * factor  # 節與節之間空行
        total_h += 28 * factor      # 獨立一行章節號（28 pt）
        total_h += _est_para_lines(txt, body_pt) * body_pt * factor
    return total_h <= usable_h_pt


def _render_mono_reading_group(prs, header_ref, verses, per_page, bg_path,
                               hdr_sz=HEADER_SIZE, body_pt=40):
    # 單語中文經文排版（Layout Guide 第 14 條）：章節號獨立一行（28 pt）置於經文之上，
    # 正文 40 pt，每節之間隔一個空行；兩節超出面板高度時自動拆成 1 節 1 頁。
    i = 0
    while i < len(verses):
        chunk = verses[i:i + per_page]
        if len(chunk) > 1 and not _mono_reading_fits(chunk, body_pt):
            chunk = [verses[i]]
        i += len(chunk)

        s = blank(prs, bg_path)
        add_header(s, header_ref, size=hdr_sz)
        display_lines = []
        for j, (ref, text, _) in enumerate(chunk):
            if j > 0:
                display_lines.append((" ", 24, False))
            display_lines.append((ref, 28, False))
            display_lines.append((text, body_pt, False))
        add_text(s, display_lines, BOX_L, BOX_T, BOX_W, BOX_H,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                 margins=(0.5, 0.35, 0.5, 0.35))


def reading_pages(prs, zh, en, ref_text, segments, response="word",
                  per_page=2, bg_path=None, bilingual=False,
                  en_translation="NIV"):
    # 按書卷順序分組：同卷書連續段落歸同一組；轉書卷時自動開新頁並換頁首書卷標題
    groups = []
    for seg in segments:
        if groups and groups[-1]["book"] == seg["book"]:
            groups[-1]["segs"].append(seg)
        else:
            groups.append({"book": seg["book"], "segs": [seg]})

    if bilingual:
        div_extra = [_format_book_group_ref(g["book"], g["segs"], bilingual=True)
                     for g in groups]
    else:
        div_extra = ref_text
    divider(prs, zh, en, div_extra, bg_path)

    single_book = len(groups) == 1
    group_headers = []
    for grp in groups:
        if not bilingual and single_book and isinstance(ref_text, str) and "\n" not in ref_text:
            group_headers.append(ref_text)
        else:
            group_headers.append(_format_book_group_ref(
                grp["book"], grp["segs"], bilingual=bilingual
            ))
    # 同一經課內各書卷頁首字號完全一致（Layout Guide 第 23 條）
    reading_hdr_sz = min(_fit_header_size(h, HEADER_SIZE) for h in group_headers) if group_headers else HEADER_SIZE

    grouped_verses = []
    for grp, header_ref in zip(groups, group_headers):
        verses = []
        for seg in grp["segs"]:
            v_zh = rb.fetch_passage(seg["book"], seg["chapter"], seg["v0"], seg["v1"])
            v_en = (
                rb.fetch_passage_en(
                    seg["book"], seg["chapter"], seg["v0"], seg["v1"],
                    translation=en_translation,
                )
                if bilingual else {}
            )
            for num, text_zh in v_zh.items():
                verses.append((f"{seg['chapter']}:{num}", text_zh, v_en.get(num, "")))
        grouped_verses.append((header_ref, verses))

    # 同一經課內所有單語經文頁統一字號（預設 40 pt，極罕見超長單節才降為 36 pt）
    mono_body_pt = 40
    if not bilingual:
        all_vs = [v for _, vs in grouped_verses for v in vs]
        if any(not _mono_reading_fits([v], 40) for v in all_vs):
            mono_body_pt = 36

    for header_ref, verses in grouped_verses:
        if bilingual:
            _render_bilingual_reading_group(
                prs, header_ref, verses, per_page, bg_path, hdr_sz=reading_hdr_sz
            )
        else:
            _render_mono_reading_group(
                prs, header_ref, verses, per_page, bg_path,
                hdr_sz=reading_hdr_sz, body_pt=mono_body_pt
            )

    s = blank(prs, bg_path)
    a, b = RESPONSE.get(response, RESPONSE["word"])
    if bilingual:
        ea, eb = RESPONSE_EN.get(response, RESPONSE_EN["word"])
        add_text(
            s,
            [(a, 36, False), (b, 36, False), (" ", 18, False), (ea, 26, False), (eb, 26, False)],
            Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0),
            align=PP_ALIGN.CENTER,
            bold_responsive=True,
        )
    else:
        add_text(s, [(a, 42, False), (b, 42, False)], Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0),
                 align=PP_ALIGN.CENTER, bold_responsive=True)


def liturgy_pages(prs, title, pages, body_size=40, align=PP_ALIGN.LEFT,
                  body_top=2.6, body_height=14.2, bg_path=None,
                  bold_responsive=False, line_spacing=1.1, margins=(0.5, 0.5, 0.5, 0.5)):
    hdr_sz = _fit_header_size(title, HEADER_SIZE) if title else HEADER_SIZE
    for body in pages:
        s = blank(prs, bg_path)
        if title:
            add_header(s, title, size=hdr_sz)
        formatted = [b if isinstance(b, tuple) else (b, body_size, False) for b in body]
        add_text(s, formatted, BOX_L, Cm(body_top),
                 BOX_W, Cm(body_height), align=align,
                 anchor=MSO_ANCHOR.MIDDLE, bold_responsive=bold_responsive,
                 line_spacing=line_spacing, margins=margins)


def bilingual_liturgy_pages(prs, title, pages, zh_size=30, en_size=22,
                            bg_path=None, bold=True):
    """聯合崇拜中英雙語固定禮文（左中右英對照排版，中英文內文預設粗體）。"""
    hdr_sz = _fit_header_size(title, HEADER_SIZE) if title else HEADER_SIZE
    for zh_lines, en_lines in pages:
        s = blank(prs, bg_path)
        if title:
            add_header(s, title, size=hdr_sz)
        # 左欄：中文
        add_text(
            s,
            [(ln, zh_size, bold) for ln in zh_lines],
            Cm(2.0), Cm(2.6), Cm(14.3), Cm(14.2),
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        # 中間細豎線分隔
        sep = s.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Cm(16.82), Cm(3.4), Cm(0.05), Cm(12.6)
        )
        sep.fill.solid()
        sep.fill.fore_color.rgb = NAVY
        clr = sep.fill.fore_color._xFill.find(qn("a:srgbClr"))
        etree.SubElement(clr, qn("a:alpha")).set("val", "30000")
        sep.line.fill.background()
        sep.shadow.inherit = False
        # 右欄：英文
        add_text(
            s,
            [(ln, en_size, bold) for ln in en_lines],
            Cm(17.4), Cm(2.6), Cm(14.2), Cm(14.2),
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
        )


def item_pages(prs, title_zh, title_en, items, body_size=36, bg_path=None):
    """代禱事項（Layout Guide 第 7、8 條）：靠左、靠頂對齊，編號後用 Tab 懸掛縮排。"""
    divider(prs, title_zh, title_en, bg_path=bg_path)
    hdr_sz = _fit_header_size(title_zh, HEADER_SIZE)
    for idx, item in enumerate(items, 1):
        for page_sz, page_paras in _layout_long_item(idx, item, start_size=body_size):
            s = blank(prs, bg_path)
            add_header(s, title_zh, size=hdr_sz)
            add_text(s, [(p, page_sz, False) for p in page_paras],
                     BOX_L, BOX_T, BOX_W, BOX_H, align=PP_ALIGN.LEFT,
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
    hdr_sz = _fit_header_size(title_zh, HEADER_SIZE)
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
        if len(group) == 1:
            n, text = group[0]
            num = n if n is not None else seq
            for page_sz, page_paras in _layout_long_item(num, text, start_size=body_size):
                s = blank(prs, bg_path)
                add_header(s, title_zh, size=hdr_sz)
                add_text(s, [("\n".join(page_paras), page_sz, False)],
                         BOX_L, BOX_T, BOX_W, BOX_H,
                         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        else:
            s = blank(prs, bg_path)
            add_header(s, title_zh, size=hdr_sz)
            lines = []
            for n, text in group:
                label = f"{n}. {text}" if n is not None else f"{seq}. {text}"
                lines.append((label, body_size, False))
            add_text(s, lines, BOX_L, BOX_T, BOX_W, BOX_H,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def responsive_pages(prs, title_zh, title_en, pages, subtitle=None,
                     header_text=None, body_size=36, bg_path=None):
    """通用啓應宣召／特別節期禮文：分隔頁＋逐頁啓應（全組統一字號、上下置中、啓/應粗體）。"""
    divider(prs, title_zh, title_en, subtitle, bg_path)
    hdr = header_text or (f"{title_zh}（{subtitle}）" if subtitle else title_zh)
    hdr_sz = _fit_header_size(hdr, HEADER_SIZE)
    parsed = [([page] if isinstance(page, str) else list(page)) for page in pages]
    candidates = [s for s in FIT_LADDER if s <= body_size] or [FIT_LADDER[-1]]
    shared_sz = candidates[-1]
    for cand_sz in candidates:
        if all(
            _fits_box(pg, cand_sz, line_spacing=1.05, mar_tb_cm=0.5, check_hang=True)
            for pg in parsed
        ):
            shared_sz = cand_sz
            break
    for page_lines in parsed:
        s = blank(prs, bg_path)
        add_header(s, hdr, size=hdr_sz)
        add_text(s, [(ln, shared_sz, False) for ln in page_lines],
                 BOX_L, BOX_T, BOX_W, BOX_H,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                 bold_responsive=True, line_spacing=1.05,
                 margins=(0.5, 0.25, 0.5, 0.25))


def advent_pages(prs, week=None, date=None, season="advent_2026", bg_path=None):
    """載入 references/seasonal-liturgy.json 內嘅將臨期／聖誕期啓應宣召＋燃點蠟燭頁。"""
    with open(SEASONAL_LITURGY_PATH, encoding="utf-8") as f:
        data = json.load(f)
    entries = data.get(season, [])
    chosen = None
    for entry in entries:
        if week is not None and entry.get("week") == week:
            chosen = entry
            break
        if date is not None and entry.get("date") == date:
            chosen = entry
            break
    if chosen is None:
        raise ValueError(
            f"seasonal-liturgy.json 找不到節期禮文：season={season}, week={week}, date={date}"
        )
    sub = f"{chosen['label']} — {chosen['theme']}"
    responsive_pages(
        prs,
        chosen["title_zh"],
        chosen["title_en"],
        chosen["pages"],
        subtitle=sub,
        header_text=f"{chosen['title_zh']}（{chosen['label']}）",
        body_size=36,
        bg_path=bg_path,
    )
    divider(prs, chosen["candle_zh"], chosen["candle_en"], chosen["candle_desc"], bg_path)


def communion_call_pages(prs, zh="聖餐啟應文", en="COMMUNION CALL TO WORSHIP",
                         body_size=36, bg_path=None):
    """聖餐主日固定 4 頁聖餐啟應文：前面 1 頁分隔頁，跟住 4 頁內容（左對齊上下置中，唔加『這是主的話語』）。"""
    divider(prs, zh, en, bg_path=bg_path)
    hdr_sz = _fit_header_size(zh, HEADER_SIZE)
    for page in COMMUNION_CALL:
        s = blank(prs, bg_path)
        add_header(s, zh, size=hdr_sz)
        display_lines = [
            ((" ", 12, False) if ln == "" else (ln, body_size, False))
            for ln in page
        ]
        add_text(s, display_lines, BOX_L, BOX_T, BOX_W, BOX_H,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                 bold_responsive=True, line_spacing=1.02,
                 margins=(0.5, 0.25, 0.5, 0.25))


def _remap_rids(elem, src_part, dest_part):
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for node in elem.iter():
        for attr in list(node.attrib.keys()):
            if attr.startswith(f"{{{r_ns}}}"):
                old_rid = node.attrib[attr]
                if old_rid not in src_part.rels:
                    continue
                rel = src_part.rels[old_rid]
                if rel.is_external:
                    new_rid = dest_part.relate_to(
                        rel.target_ref, rel.reltype, is_external=True
                    )
                elif "/image" in rel.reltype:
                    _, new_rid = dest_part.get_or_add_image_part(
                        io.BytesIO(rel.target_part.blob)
                    )
                else:
                    new_rid = dest_part.relate_to(rel.target_part, rel.reltype)
                node.attrib[attr] = new_rid


def _is_logo_picture_el(el):
    """判斷某個 shape XML 係咪位於右上角 (30.73, 0.40, 1.69×1.69 cm) 嘅教會 logo 圖片。"""
    if el.tag != qn("p:pic"):
        return False
    xfrm = el.find(f".//{qn('a:xfrm')}")
    if xfrm is None:
        return False
    off = xfrm.find(qn("a:off"))
    ext = xfrm.find(qn("a:ext"))
    if off is None or ext is None:
        return False
    try:
        x_cm = int(off.get("x", "0")) / 360000.0
        y_cm = int(off.get("y", "0")) / 360000.0
        w_cm = int(ext.get("cx", "0")) / 360000.0
        h_cm = int(ext.get("cy", "0")) / 360000.0
    except ValueError:
        return False
    return (
        abs(x_cm - 30.73) < 0.35
        and abs(y_cm - 0.40) < 0.35
        and abs(w_cm - 1.69) < 0.35
        and abs(h_cm - 1.69) < 0.35
    )


def _resolve_placeholder_runs(sp_el):
    """移除 <p:ph> 並統一複製模板文字嘅字體為 Microsoft JhengHei、顏色統一深藍 #002060
    （Layout Guide 第 1、24 條，不讀項目符號 a:buClr 避免誤變黑字）、保留標題置中與開啟避頭點。"""
    ph_type = None
    nvPr = sp_el.find(f".//{qn('p:nvPr')}")
    if nvPr is not None:
        ph = nvPr.find(qn("p:ph"))
        if ph is not None:
            ph_type = ph.get("type")
            nvPr.remove(ph)

    for p in sp_el.findall(f".//{qn('a:p')}"):
        pPr = p.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.Element(qn("a:pPr"))
            p.insert(0, pPr)
        pPr.set("eaLnBrk", "1")
        pPr.set("latinLnBrk", "0")
        pPr.set("hangingPunct", "0")
        if ph_type == "ctrTitle" and pPr.get("algn") is None:
            pPr.set("algn", "ctr")

        def_rPr = pPr.find(qn("a:defRPr"))
        # Layout Guide 第 24 條：一律以深藍 #002060 為預設字色，絕不讀取項目符號 a:buClr
        fallback_hex = "002060"
        def_sz = def_rPr.get("sz") if def_rPr is not None else None
        def_b = def_rPr.get("b") if def_rPr is not None else None

        for r in p.findall(qn("a:r")):
            t_el = r.find(qn("a:t"))
            if t_el is not None and t_el.text:
                t_el.text = _protect_no_leading_punct(t_el.text)
            rPr = r.find(qn("a:rPr"))
            if rPr is None:
                rPr = etree.Element(qn("a:rPr"))
                r.insert(0, rPr)
            if ph_type is not None:
                if rPr.get("sz") is None and def_sz is not None:
                    rPr.set("sz", def_sz)
                if rPr.get("b") is None:
                    rPr.set("b", def_b if def_b is not None else "1")
            # 強制統一文字顏色為深藍 #002060（移除缺色、黑字 #000000 或舊藍 #000066）
            existing_sf = rPr.find(qn("a:solidFill"))
            if existing_sf is not None:
                rPr.remove(existing_sf)
            sf = etree.Element(qn("a:solidFill"))
            clr = etree.SubElement(sf, qn("a:srgbClr"))
            clr.set("val", fallback_hex)
            rPr.insert(0, sf)
            # 統一字體為 Windows 內建 Microsoft JhengHei，避免教會電腦缺字體
            for tag in ("a:latin", "a:ea", "a:cs"):
                f_el = rPr.find(qn(tag))
                if f_el is None:
                    f_el = etree.SubElement(rPr, qn(tag))
                f_el.set("typeface", FONT)


def clone_slides_from_pptx(prs, template_path):
    """原封不動複製指定 .pptx 模板內全部投影片（保留背景、表格、圖片，並統一字體、深藍字色與避頭點）。"""
    src_path = os.path.abspath(template_path)
    if not os.path.exists(src_path):
        raise FileNotFoundError(f"找不到模板檔案：{src_path}")
    src_prs = Presentation(src_path)

    for src_slide in src_prs.slides:
        dest_slide = prs.slides.add_slide(prs.slide_layouts[6])
        dest_cSld = dest_slide.element.find(qn("p:cSld"))
        old_bg = dest_cSld.find(qn("p:bg"))
        if old_bg is not None:
            dest_cSld.remove(old_bg)

        src_bg = src_slide.element.find(qn("p:cSld")).find(qn("p:bg"))
        if src_bg is not None:
            new_bg = copy.deepcopy(src_bg)
            _remap_rids(new_bg, src_slide.part, dest_slide.part)
            dest_cSld.insert(0, new_bg)
        else:
            layout_bg = src_slide.slide_layout.element.find(qn("p:cSld")).find(qn("p:bg"))
            if layout_bg is not None:
                new_bg = copy.deepcopy(layout_bg)
                _remap_rids(new_bg, src_slide.slide_layout.part, dest_slide.part)
                dest_cSld.insert(0, new_bg)

        dest_tree = dest_slide.shapes._spTree
        next_id = 2
        for child in src_slide.shapes._spTree:
            if child.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
                continue
            # 跳過模板內既有嘅右上角 logo，避免尾段統一加 logo 時重疊
            if _is_logo_picture_el(child):
                continue
            new_el = copy.deepcopy(child)
            _resolve_placeholder_runs(new_el)
            _remap_rids(new_el, src_slide.part, dest_slide.part)
            for cNvPr in new_el.findall(f".//{qn('p:cNvPr')}"):
                cNvPr.set("id", str(next_id))
                next_id += 1
            dest_tree.append(new_el)


def communion_pages(prs, template_path=None):
    """複製 assets/communion_liturgy.pptx（33 頁聖餐禮文，同步自 聯合崇拜_template.pptx：
    白底十字架荊棘冠冕 50% 背景、中英對齊懸掛縮排雙語禮文、第 28 頁領餐路線圖，
    以及第 31–33 頁主禮祝福與差遣）。"""
    clone_slides_from_pptx(prs, template_path or COMMUNION_PPTX)


# ── 各環節分派 ───────────────────────────────────────────────────────────────
def build(prs, spec, bg_path):
    meta = spec.get("meta", {})
    has_communion = any(it.get("type") == "communion" for it in spec.get("items", []))
    is_joint = bool(meta.get("joint_service", False))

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
    if meta.get("interpreter"):
        interp_label = meta.get("interpreter_label", "粵語翻譯")
        cover.append((f"{interp_label}：{meta['interpreter']}", 22, False))
    add_text(s, cover, Cm(2), Cm(3.5), Cm(29.87), Cm(12), align=PP_ALIGN.CENTER)
    if meta.get("bulletin_file"):
        set_notes(s, f"Bulletin：{meta['bulletin_file']}")

    for it in spec["items"]:
        t = it["type"]
        if t == "silence":
            s = blank(prs, bg_path)
            add_text(s, [
                ("崇拜即將開始，懇請大家保持肅靜，", 40, False),
                ("並請將手機撥去靜音，多謝合作。", 40, False),
                ("The worship service will begin shortly. Please remain quiet "
                 "and switch your mobile phones to silent mode. Thank you.", 24, False),
            ], Cm(2), Cm(4.5), Cm(29.87), Cm(10), align=PP_ALIGN.CENTER)

        elif t == "divider":
            divider(prs, it["zh"], it["en"], it.get("extra"), bg_path)

        elif t == "communion_call":
            communion_call_pages(
                prs,
                zh=it.get("zh", "聖餐啟應文"),
                en=it.get("en", "COMMUNION CALL TO WORSHIP"),
                body_size=it.get("body_size", 36),
                bg_path=bg_path,
            )

        elif t == "advent":
            advent_pages(
                prs,
                week=it.get("week"),
                date=it.get("date"),
                season=it.get("season", "advent_2026"),
                bg_path=bg_path,
            )

        elif t == "responsive":
            responsive_pages(
                prs,
                it["zh"],
                it["en"],
                it["pages"],
                subtitle=it.get("subtitle"),
                header_text=it.get("header"),
                body_size=it.get("body_size", 36),
                bg_path=bg_path,
            )

        elif t == "reading":
            reading_pages(
                prs,
                it["zh"],
                it["en"],
                it["ref"],
                it["segments"],
                it.get("response", "word"),
                bg_path=bg_path,
                bilingual=it.get("bilingual", is_joint),
                en_translation=it.get("en_translation", meta.get("en_bible", "NIV")),
            )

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
            sermon_lines = [
                ("宣講主道", 56, True),
                ("SERMON", 28, False),
                (it["title"], 40, True),
                (it.get("speaker", ""), 28, False),
            ]
            interp = it.get("interpreter") or meta.get("interpreter")
            if interp:
                interp_label = it.get("interpreter_label") or meta.get("interpreter_label", "粵語翻譯")
                sermon_lines.append((f"{interp_label}：{interp}", 24, False))
            add_text(s, sermon_lines, Cm(2.2), Cm(3.0), Cm(29.4), Cm(13.0),
                     align=PP_ALIGN.CENTER)

        elif t == "creed":
            divider(prs, "使徒信經", "THE APOSTLES' CREED", bg_path=bg_path)
            bilingual = it.get("bilingual", is_joint)
            if bilingual:
                bilingual_liturgy_pages(
                    prs,
                    "使徒信經 THE APOSTLES' CREED",
                    CREED_BILINGUAL,
                    zh_size=30,
                    en_size=22,
                    bg_path=bg_path,
                )
            else:
                liturgy_pages(
                    prs,
                    "使徒信經 THE APOSTLES' CREED",
                    CREED,
                    body_size=42,
                    align=PP_ALIGN.CENTER,
                    bg_path=bg_path,
                )

        elif t == "prayers":
            item_pages(prs, it["title_zh"], it["title_en"], it["items"],
                       body_size=it.get("body_size", 36), bg_path=bg_path)

        elif t == "lord_prayer":
            divider(prs, "主禱文", "THE LORD'S PRAYER", bg_path=bg_path)
            bilingual = it.get("bilingual", is_joint)
            if bilingual:
                bilingual_liturgy_pages(
                    prs,
                    "主禱文 THE LORD'S PRAYER",
                    LORD_PRAYER_BILINGUAL,
                    zh_size=30,
                    en_size=24,
                    bg_path=bg_path,
                )
            else:
                liturgy_pages(
                    prs,
                    "主禱文 THE LORD'S PRAYER",
                    LORD_PRAYER,
                    body_size=40,
                    align=PP_ALIGN.CENTER,
                    bg_path=bg_path,
                )

        elif t == "offering_divider":
            divider(prs, "什一奉獻", "OFFERING", bg_path=bg_path)
            if it.get("include_bank_detail", True):
                clone_slides_from_pptx(
                    prs, it.get("bank_pptx_path") or OFFERING_BANK_PPTX
                )

        elif t == "doxology":
            divider(prs, "獻呈", "DOXOLOGY", bg_path=bg_path)
            liturgy_pages(prs, "《獻禮文》　普天頌讚第 644 首", [DOXOLOGY],
                           body_size=44, align=PP_ALIGN.CENTER, bg_path=bg_path)

        elif t == "announcements":
            announcement_pages(prs, it["title_zh"], it["title_en"], it["items"],
                               body_size=it.get("body_size", 36), bg_path=bg_path)

        elif t == "communion":
            communion_pages(prs, template_path=it.get("pptx_path"))

        elif t == "sending":
            extra = (it.get("placeholder") if "placeholder" in it
                     else "【詩歌待補：程序表未列明詩名】")
            divider(prs, "差遣詩歌", "SENDING FORTH", extra or None, bg_path)

        elif t == "benediction":
            if has_communion and not it.get("force", False):
                print("[info] skipped duplicate benediction (already in communion slides 31-33)")
                continue
            divider(prs, "祝福", "BENEDICTION", bg_path=bg_path)
            liturgy_pages(prs, None, BENEDICTION, body_size=42, bg_path=bg_path,
                          bold_responsive=True)

        elif t == "amen":
            amen_pages(prs, it.get("extra"))

        elif t == "postlude":
            divider(prs, "退殿奏樂", "POSTLUDE", it.get("extra"), bg_path)

        elif t == "cleanup":
            s = blank(prs, bg_path)
            add_text(s, [
                ("敬請保持座位整齊和清潔。離去前，請帶走一切單張和物品，", 36, False),
                ("謝謝大家合作！", 36, False),
                ("Please keep your seats neat and clean. Please take all your "
                 "personal belongings with you as you leave. Thank you for your "
                 "cooperation!", 22, False),
            ], Cm(2), Cm(5.0), Cm(29.87), Cm(9), align=PP_ALIGN.CENTER)

        else:
            raise ValueError(f"未知環節類型：{t}")

    # 每頁右上角統一加教會 Logo（x = 30.73 cm, y = 0.40 cm, 1.69 × 1.69 cm）
    if os.path.exists(CHURCH_LOGO) and meta.get("include_logo", True):
        for s in prs.slides:
            s.shapes.add_picture(
                CHURCH_LOGO, Cm(30.73), Cm(0.40), Cm(1.69), Cm(1.69)
            )

    # 修正 python-pptx 已知 bug：寫入 Speaker Notes 後有 notesMaster 關聯但漏寫
    # <p:notesMasterIdLst>，導致 WhatsApp / iOS QuickLook / Keynote 等嚴格檢視器開唔到檔
    _ensure_notes_master_id_lst(prs)


def _ensure_notes_master_id_lst(prs):
    pres_el = prs.element
    if pres_el.find(qn("p:notesMasterIdLst")) is not None:
        return
    nm_rid = None
    for rel in prs.part.rels.values():
        if rel.reltype.endswith("/notesMaster"):
            nm_rid = rel.rId
            break
    if not nm_rid:
        return
    nm_lst = etree.Element(qn("p:notesMasterIdLst"))
    nm_id = etree.SubElement(nm_lst, qn("p:notesMasterId"))
    nm_id.set(qn("r:id"), nm_rid)
    # 嚴格依 OOXML 順序插入於 <p:sldMasterIdLst> 之後、<p:sldIdLst> 之前
    sld_master = pres_el.find(qn("p:sldMasterIdLst"))
    if sld_master is not None:
        idx = list(pres_el).index(sld_master) + 1
        pres_el.insert(idx, nm_lst)
    else:
        pres_el.insert(0, nm_lst)


def verify_pptx(prs, check_logo=True):
    """出稿後自動檢查（Layout Guide 第 1、2、5、10、22、23、24、26 條）：
    - 文字顏色：全份（含表格與匯入模板頁）一律深藍 #002060，無黑色或其他顏色
    - 字體：全份統一 Microsoft JhengHei
    - 英文引號：不使用彎引號 ’ ‘（須為直引號 '）
    - 避頭點規範：零 U+2060 殘留，全份 eaLnBrk=1、latinLnBrk=0、hangingPunct=0
    - 家事／代禱字號下限：正文 ≥ 32 pt
    - 教會 logo：每頁右上角 (30.73, 0.40, 1.69 × 1.69 cm) 恰有 1 個
    - 頁首位置固定：相同頁首文字在各頁嘅位置、大小、字號與字重完全一致
    """
    issues = []
    header_geom = {}  # headline_text -> (slide_idx, (l, t, w, h, pt, bold))

    for idx, slide in enumerate(prs.slides, 1):
        logo_count = 0
        slide_header = ""
        for sh in slide.shapes:
            if _is_logo_picture_el(sh._element):
                logo_count += 1

            # 檢查頁首框一致性（y < 2.2 cm 且非滿版／非樂譜標題）
            if sh.has_text_frame and sh.top is not None and sh.top.cm < 2.2:
                htxt = sh.text_frame.text.strip()
                if htxt:
                    slide_header = htxt
                    p0 = sh.text_frame.paragraphs[0]
                    pt = bold = None
                    for r in p0.runs:
                        if r.text.strip():
                            pt = round(r.font.size.pt, 1) if r.font.size else None
                            bold = bool(r.font.bold)
                            break
                    geom = (
                        round(sh.left.cm, 2),
                        round(sh.top.cm, 2),
                        round(sh.width.cm, 2),
                        round(sh.height.cm, 2),
                        pt,
                        bold,
                    )
                    if htxt in header_geom:
                        ref_idx, ref_geom = header_geom[htxt]
                        if geom != ref_geom:
                            issues.append(
                                f"Slide {idx}: 頁首位置／字號與 Slide {ref_idx} 不一致 "
                                f"({geom} vs {ref_geom}) [{htxt[:24]}]"
                            )
                    else:
                        header_geom[htxt] = (idx, geom)

        for sh in slide.shapes:
            tfs = []
            if sh.has_text_frame:
                tfs.append(sh.text_frame)
            elif sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        tfs.append(cell.text_frame)
            is_body_long = (
                sh.has_text_frame
                and sh.top is not None
                and sh.top.cm >= 2.2
                and slide_header in ("迎新及家事分享", "代禱事項")
            )
            for tf in tfs:
                for p in tf.paragraphs:
                    has_text = any(r.text and r.text.strip() for r in p.runs)
                    if has_text:
                        pPr = p._p.find(qn("a:pPr"))
                        ea = pPr.get("eaLnBrk") if pPr is not None else None
                        hp = pPr.get("hangingPunct") if pPr is not None else None
                        la = pPr.get("latinLnBrk") if pPr is not None else None
                        if ea != "1" or hp != "0" or la != "0":
                            issues.append(
                                f"Slide {idx}: 避頭點設定異常 "
                                f"(eaLnBrk={ea}, latinLnBrk={la}, hangingPunct={hp}) [{p.text.strip()[:20]}]"
                            )
                    for r in p.runs:
                        if not r.text:
                            continue
                        if "\u2060" in r.text:
                            issues.append(
                                f"Slide {idx}: 含有 U+2060 隱形字元 [{r.text.strip()[:24]}]"
                            )
                        if not r.text.strip():
                            continue
                        if is_body_long and r.font.size and round(r.font.size.pt, 1) < 32.0:
                            issues.append(
                                f"Slide {idx}: {slide_header} 正文字號 {round(r.font.size.pt, 1)} pt 低於下限 32 pt"
                            )
                        # 檢查字色（#002060）
                        clr_hex = None
                        try:
                            if r.font.color and r.font.color.type is not None:
                                clr_hex = str(r.font.color.rgb).upper()
                        except Exception:
                            clr_hex = None
                        if clr_hex != "002060":
                            issues.append(
                                f"Slide {idx}: 文字顏色非 #002060（實為 {clr_hex}）[{r.text.strip()[:24]}]"
                            )
                        # 檢查字體
                        rPr = r._r.find(qn("a:rPr"))
                        ea_el = rPr.find(qn("a:ea")) if rPr is not None else None
                        lat_el = rPr.find(qn("a:latin")) if rPr is not None else None
                        tf_name = (
                            (ea_el.get("typeface") if ea_el is not None else None)
                            or (lat_el.get("typeface") if lat_el is not None else None)
                            or r.font.name
                        )
                        if tf_name != FONT:
                            issues.append(
                                f"Slide {idx}: 字體非 {FONT}（實為 {tf_name}）[{r.text.strip()[:24]}]"
                            )
                        # 檢查英文彎引號
                        if _RE_EN_APOS.search(r.text):
                            issues.append(
                                f"Slide {idx}: 英文含彎引號（應改用直引號 '）[{r.text.strip()[:30]}]"
                            )

        if check_logo and logo_count != 1:
            issues.append(f"Slide {idx}: 右上角教會 logo 數量異常（應為 1，實為 {logo_count}）")

    return issues


def main():
    ap = argparse.ArgumentParser(description="崇拜程序表 → PPTX 骨架")
    ap.add_argument("--spec", help="程序結構 JSON 路徑")
    ap.add_argument("--out", help="輸出 .pptx 路徑")
    ap.add_argument("--bg", default=DEFAULT_BG, help="通用背景圖路徑")
    ap.add_argument("--verify", help="只檢查既有 .pptx（不重新生成）")
    args = ap.parse_args()

    if args.verify:
        prs = Presentation(args.verify)
        issues = verify_pptx(prs)
        if issues:
            print(f"[verify] FOUND {len(issues)} issue(s) in {args.verify}:")
            for msg in issues:
                print(f"  - {msg}")
            sys.exit(1)
        print(f"[verify] PASS ({len(prs.slides)} slides): {args.verify}")
        return

    if not args.spec or not args.out:
        ap.error("生成 PPTX 時必須提供 --spec 及 --out（或改用 --verify 檢查現有檔案）")

    spec = json.load(open(args.spec, encoding="utf-8"))
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    build(prs, spec, os.path.abspath(args.bg))
    prs.save(args.out)
    print(f"saved: {args.out}  slides: {len(prs.slides._sldIdLst)}")

    check_logo = bool(os.path.exists(CHURCH_LOGO) and spec.get("meta", {}).get("include_logo", True))
    issues = verify_pptx(prs, check_logo=check_logo)
    if issues:
        print(f"[verify] WARN {len(issues)} issue(s):")
        for msg in issues:
            print(f"  - {msg}")
    else:
        print(f"[verify] PASS ({len(prs.slides)} slides: #002060, {FONT}, straight quotes, fixed headers, logo OK)")


if __name__ == "__main__":
    main()
