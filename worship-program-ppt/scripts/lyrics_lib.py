#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Google Drive「03 Lyrics Library」歌詞庫讀寫與解析工具。

資料夾結構（位於 03 Lyrics Library 之下）：
  - verified/   已校對成功嘅歌詞（自動化優先讀取，100% 信任）
  - draft/      自動化上網新搵嘅歌詞（待 Franky／人手校對，附來源 URL）
  - needs_fix/  校對失敗／譯本唔啱嘅歌詞（自動化唔會當正確歌詞重用）

每個檔案為 Google Doc（方便人類喺瀏覽器直接修改），格式見
references/lyrics-library-format.md。

用法：
    python3 lyrics_lib.py init
    python3 lyrics_lib.py list
    python3 lyrics_lib.py lookup --title "奇異恩典" --source "美樂頌第 50 首"
    python3 lyrics_lib.py save-draft --json song.json
    python3 lyrics_lib.py parse --file song.txt
"""
import argparse
import json
import os
import re
import subprocess
import sys
import tempfile

DEFAULT_LIBRARY_ID = os.environ.get(
    "LYRICS_LIBRARY_FOLDER_ID", "1--4D59cRniKPCQWby8ldmy7jjtb-7aWR"
)
SUBFOLDERS = ("verified", "draft", "needs_fix")
GDOC_MIME = "application/vnd.google-apps.document"
FOLDER_MIME = "application/vnd.google-apps.folder"


def run_gdrive(args):
    cmd = ["gdrive"] + args
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(
            f"gdrive command failed ({proc.returncode}): {' '.join(cmd)}\n"
            f"stderr: {proc.stderr.strip()}\nstdout: {proc.stdout.strip()}"
        )
    return proc.stdout


def gdrive_ls(folder_id):
    out = run_gdrive(["readonly", "ls", folder_id, "--json"])
    text = out.strip()
    if not text:
        return []
    return json.loads(text)


def ensure_subfolders(library_id=DEFAULT_LIBRARY_ID, create_missing=False):
    entries = gdrive_ls(library_id)
    folders = {}
    loose_files = []
    for item in entries:
        if item.get("mimeType") == FOLDER_MIME:
            name = item.get("name", "").strip().lower()
            if name in SUBFOLDERS:
                folders[name] = item["id"]
        else:
            loose_files.append(item)

    if create_missing:
        created_any = False
        for name in SUBFOLDERS:
            if name not in folders:
                run_gdrive(["mutate", "mkdir", name, "--parent", library_id])
                created_any = True
        if created_any:
            entries = gdrive_ls(library_id)
            for item in entries:
                if item.get("mimeType") == FOLDER_MIME:
                    name = item.get("name", "").strip().lower()
                    if name in SUBFOLDERS:
                        folders[name] = item["id"]

    return folders, loose_files


def normalize_key(text):
    if not text:
        return ""
    s = text.strip()
    # 移除書名號、括號裝飾與空白，統一小寫
    s = re.sub(r"[《》〈〉「」『』\[\]()（）\s　·•,，.。:：;；!！?？\-–—_]+", "", s)
    return s.lower()


def strip_book_marks(text):
    if not text:
        return ""
    s = text.strip()
    if s.startswith("《") and s.endswith("》"):
        s = s[1:-1].strip()
    return s


def make_doc_name(title, source=None):
    clean_title = strip_book_marks(title)
    clean_source = (source or "").strip()
    # 避免檔名出現斜線
    clean_title = clean_title.replace("/", "／")
    clean_source = clean_source.replace("/", "／")
    if clean_source:
        return f"{clean_title}（{clean_source}）"
    return clean_title


def split_doc_name(name):
    """從檔名拆出 (title, source)，支援「歌名（出處）」或純「歌名」。"""
    base = re.sub(r"\.(txt|md)$", "", name.strip(), flags=re.IGNORECASE)
    m = re.match(r"^(.*?)[（(]([^（）()]+)[）)]$", base)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return base, ""


def parse_lyrics_text(raw_text):
    """解析標準歌詞文件文字為結構化 dict。

    規則：
    - 頂部 Metadata 行（支援全形／半形冒號）：歌名、出處、語言、狀態、來源、備註
    - 語言分區標記：`=== 中文 ===`、`=== English ===`（可選；唔寫就當單語言）
    - 每頁之間用 `---` 分隔（如果無 `---`，就用空行分段）
    - 雙語歌曲合併輸出 `slides` 時固定：先全部中文頁，再全部英文頁。
    """
    text = raw_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")

    meta = {
        "title": "",
        "source": "",
        "language": "",
        "status": "",
        "url": "",
        "note": "",
    }
    key_map = {
        "歌名": "title",
        "title": "title",
        "出處": "source",
        "source": "source",
        "語言": "language",
        "language": "language",
        "狀態": "status",
        "status": "status",
        "來源": "url",
        "url": "url",
        "備註": "note",
        "note": "note",
    }

    body_start = 0
    in_header = True
    for i, raw_line in enumerate(lines):
        line = raw_line.strip()
        if not line:
            if any(meta.values()):
                body_start = i + 1
                in_header = False
                break
            continue
        if line.startswith("===") or line.startswith("---"):
            body_start = i
            in_header = False
            break
        m = re.match(r"^([^:：]{1,16})[:：]\s*(.*)$", line)
        if m and m.group(1).strip().lower() in key_map:
            field = key_map[m.group(1).strip().lower()]
            meta[field] = m.group(2).strip()
            body_start = i + 1
        else:
            body_start = i
            in_header = False
            break
    if in_header:
        body_start = len(lines)

    body_lines = lines[body_start:]

    sections = {"zh": [], "en": [], "default": []}
    current_sec = "default"
    for raw_line in body_lines:
        s = raw_line.strip()
        m_sec = re.match(r"^={2,}\s*(.+?)\s*={2,}$", s)
        if m_sec:
            label = m_sec.group(1).strip().lower()
            if any(k in label for k in ("中", "zh", "chinese", "粵", "國")):
                current_sec = "zh"
            elif any(k in label for k in ("en", "english", "英")):
                current_sec = "en"
            else:
                current_sec = "default"
            continue
        sections[current_sec].append(raw_line)

    def split_slides(sec_lines):
        joined = "\n".join(sec_lines).strip()
        if not joined:
            return []
        has_delim = any(re.match(r"^-{3,}$", ln.strip()) for ln in sec_lines)
        chunks = []
        buf = []
        if has_delim:
            for ln in sec_lines:
                if re.match(r"^-{3,}$", ln.strip()):
                    if buf:
                        chunks.append(buf)
                        buf = []
                else:
                    s = ln.strip()
                    if s:
                        buf.append(s)
            if buf:
                chunks.append(buf)
        else:
            for ln in sec_lines:
                s = ln.strip()
                if not s:
                    if buf:
                        chunks.append(buf)
                        buf = []
                else:
                    buf.append(s)
            if buf:
                chunks.append(buf)
        return chunks

    slides_zh = split_slides(sections["zh"])
    slides_en = split_slides(sections["en"])
    slides_default = split_slides(sections["default"])

    if slides_zh or slides_en:
        # 規則：雙語歌曲先全部中文頁，再全部英文頁
        slides = slides_zh + slides_en
    else:
        slides = slides_default
        lang = meta["language"].lower()
        if any(k in lang for k in ("en", "英")) and "中" not in lang:
            slides_en = slides_default
        else:
            slides_zh = slides_default

    return {
        "title": meta["title"],
        "source": meta["source"],
        "language": meta["language"] or (
            "中英雙語" if (slides_zh and slides_en) else
            ("English" if slides_en and not slides_zh else "中文")
        ),
        "doc_status": meta["status"],
        "url": meta["url"],
        "note": meta["note"],
        "slides_zh": slides_zh,
        "slides_en": slides_en,
        "slides": slides,
    }


def format_lyrics_text(song):
    """將結構化 song dict 格式化為適合 Google Doc 編輯嘅純文字模板。"""
    title = strip_book_marks(song.get("title", ""))
    source = (song.get("source") or "").strip()
    slides_zh = song.get("slides_zh") or []
    slides_en = song.get("slides_en") or []
    slides = song.get("slides") or []
    if not slides_zh and not slides_en and slides:
        slides_zh = slides

    language = song.get("language") or (
        "中英雙語" if (slides_zh and slides_en) else
        ("English" if slides_en and not slides_zh else "中文")
    )
    status = song.get("status") or "draft"
    url = (song.get("url") or "").strip()
    note = (song.get("note") or "").strip()

    out = [
        f"歌名：{title}",
        f"出處：{source}",
        f"語言：{language}",
        f"狀態：{status}",
        f"來源：{url}",
        f"備註：{note}",
        "",
    ]

    if slides_zh and slides_en:
        out.append("=== 中文 ===")
        out.append("")
        for page in slides_zh:
            out.append("---")
            out.extend(page)
            out.append("")
        out.append("=== English ===")
        out.append("")
        for page in slides_en:
            out.append("---")
            out.extend(page)
            out.append("")
    else:
        target = slides_zh if slides_zh else slides_en
        header = "=== English ===" if (slides_en and not slides_zh) else "=== 中文 ==="
        out.append(header)
        out.append("")
        for page in target:
            out.append("---")
            out.extend(page)
            out.append("")

    return "\n".join(out).rstrip() + "\n"


def fetch_file_text(file_id, mime_type):
    with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as tf:
        tmp_path = tf.name
    try:
        if mime_type == GDOC_MIME:
            run_gdrive([
                "readonly", "export", file_id, tmp_path, "--format", "txt"
            ])
        else:
            run_gdrive([
                "readonly", "download", file_id, "--out", tmp_path
            ])
        with open(tmp_path, "r", encoding="utf-8", errors="replace") as f:
            return f.read()
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def list_all_songs(library_id=DEFAULT_LIBRARY_ID):
    folders, loose_files = ensure_subfolders(library_id, create_missing=False)
    result = {name: [] for name in SUBFOLDERS}
    result["root"] = loose_files
    for name in SUBFOLDERS:
        fid = folders.get(name)
        if fid:
            items = gdrive_ls(fid)
            result[name] = [
                it for it in items if it.get("mimeType") != FOLDER_MIME
            ]
    return folders, result


def match_candidates(files, target_title, target_source):
    t_key = normalize_key(strip_book_marks(target_title))
    s_key = normalize_key(target_source)
    exact_both = []
    title_only = []
    for f in files:
        fname = f.get("name", "")
        ft, fs = split_doc_name(fname)
        ft_key = normalize_key(ft)
        fs_key = normalize_key(fs)
        if not ft_key:
            continue
        # 支援完整歌名符合，或者雙語檔名包含純中文歌名
        title_hit = (ft_key == t_key) or (t_key and t_key in ft_key) or (ft_key in t_key)
        if not title_hit:
            continue
        if s_key and fs_key and (s_key == fs_key or s_key in fs_key or fs_key in s_key):
            exact_both.append((f, False))
        elif not s_key and not fs_key:
            exact_both.append((f, False))
        else:
            title_only.append((f, bool(s_key and fs_key and s_key != fs_key)))
    return exact_both + title_only


def lookup_song(title, source=None, library_id=DEFAULT_LIBRARY_ID):
    _, all_songs = list_all_songs(library_id)

    search_order = ["verified", "draft", "needs_fix", "root"]
    for bucket in search_order:
        matches = match_candidates(all_songs.get(bucket, []), title, source)
        if not matches:
            continue
        chosen, source_mismatch = matches[0]
        raw_text = fetch_file_text(chosen["id"], chosen.get("mimeType", ""))
        parsed = parse_lyrics_text(raw_text)

        # 資料夾位置為主狀態；若位於 root 就按檔內狀態決定
        if bucket in SUBFOLDERS:
            status = bucket
        else:
            ds = (parsed.get("doc_status") or "").lower()
            status = ds if ds in SUBFOLDERS else "draft"

        return {
            "found": True,
            "status": status,
            "folder": bucket,
            "file_id": chosen["id"],
            "file_name": chosen["name"],
            "source_mismatch": source_mismatch,
            "title": parsed["title"] or strip_book_marks(title),
            "source": parsed["source"] or (source or ""),
            "language": parsed["language"],
            "url": parsed["url"],
            "note": parsed["note"],
            "slides_zh": parsed["slides_zh"],
            "slides_en": parsed["slides_en"],
            "slides": parsed["slides"],
        }

    return {
        "found": False,
        "status": "missing",
        "title": strip_book_marks(title),
        "source": source or "",
        "slides_zh": [],
        "slides_en": [],
        "slides": [],
    }


def save_draft(song, library_id=DEFAULT_LIBRARY_ID):
    folders, _ = ensure_subfolders(library_id, create_missing=True)
    draft_id = folders["draft"]
    doc_name = make_doc_name(song.get("title", ""), song.get("source"))
    song_copy = dict(song)
    song_copy["status"] = "draft"
    content = format_lyrics_text(song_copy)

    # 檢查 draft/ 入面係咪已經有同名檔案，有就原地 update，避免重複
    existing = gdrive_ls(draft_id)
    existing_match = None
    for item in existing:
        if item.get("name") == doc_name and item.get("mimeType") != FOLDER_MIME:
            existing_match = item
            break

    tmp_dir = tempfile.mkdtemp(prefix="lyrics_upload_")
    tmp_path = os.path.join(tmp_dir, f"{doc_name}.txt")
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            f.write(content)

        if existing_match:
            run_gdrive([
                "mutate", "update", existing_match["id"], tmp_path,
                "--mime-type", GDOC_MIME,
            ])
            res = existing_match
            action = "updated"
        else:
            run_gdrive([
                "mutate", "upload", tmp_path,
                "--parent", draft_id,
                "--mime-type", GDOC_MIME,
            ])
            # 重新列出 draft/ 搵返啱啱上傳嘅檔案 ID
            after = gdrive_ls(draft_id)
            res = None
            for item in after:
                if item.get("name") in (doc_name, f"{doc_name}.txt"):
                    res = item
                    break
            if res is None:
                raise RuntimeError(f"Uploaded draft not found in folder: {doc_name}")
            if res.get("name", "").endswith(".txt"):
                run_gdrive(["mutate", "rename", res["id"], doc_name])
                res["name"] = doc_name
            action = "created"

        return {
            "action": action,
            "folder": "draft",
            "file_id": res["id"],
            "file_name": res.get("name", doc_name),
            "mime_type": res.get("mimeType", GDOC_MIME),
        }
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        if os.path.isdir(tmp_dir):
            os.rmdir(tmp_dir)


def main():
    ap = argparse.ArgumentParser(description="03 Lyrics Library 歌詞庫管理工具")
    ap.add_argument(
        "--folder-id", default=DEFAULT_LIBRARY_ID,
        help="Google Drive 03 Lyrics Library folder ID",
    )
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("init", help="建立 verified / draft / needs_fix 子資料夾")
    sub.add_parser("list", help="列出歌詞庫內所有歌曲")

    p_lookup = sub.add_parser("lookup", help="按歌名及出處查詢歌詞庫")
    p_lookup.add_argument("--title", required=True, help="歌名")
    p_lookup.add_argument("--source", default="", help="詩集／版權出處")

    p_save = sub.add_parser("save-draft", help="將新歌草稿存成 Google Doc 放入 draft/")
    p_save.add_argument("--json", required=True, help="歌曲 JSON 檔路徑")

    p_parse = sub.add_parser("parse", help="解析本地歌詞純文字檔為 JSON")
    p_parse.add_argument("--file", required=True, help="本地純文字歌詞檔")

    p_fmt = sub.add_parser("format", help="將歌曲 JSON 格式化為 Google Doc 模板")
    p_fmt.add_argument("--json", required=True, help="歌曲 JSON 檔路徑")

    args = ap.parse_args()

    if args.cmd == "init":
        folders, _ = ensure_subfolders(args.folder_id, create_missing=True)
        print(json.dumps({"library_id": args.folder_id, "subfolders": folders},
                         ensure_ascii=False, indent=2))

    elif args.cmd == "list":
        folders, songs = list_all_songs(args.folder_id)
        summary = {
            k: [{"id": x["id"], "name": x["name"], "mimeType": x.get("mimeType")}
                for x in v]
            for k, v in songs.items()
        }
        print(json.dumps({"library_id": args.folder_id, "subfolders": folders,
                          "songs": summary}, ensure_ascii=False, indent=2))

    elif args.cmd == "lookup":
        res = lookup_song(args.title, args.source, library_id=args.folder_id)
        print(json.dumps(res, ensure_ascii=False, indent=2))

    elif args.cmd == "save-draft":
        with open(args.json, "r", encoding="utf-8") as f:
            song = json.load(f)
        res = save_draft(song, library_id=args.folder_id)
        print(json.dumps(res, ensure_ascii=False, indent=2))

    elif args.cmd == "parse":
        with open(args.file, "r", encoding="utf-8") as f:
            raw = f.read()
        print(json.dumps(parse_lyrics_text(raw), ensure_ascii=False, indent=2))

    elif args.cmd == "format":
        with open(args.json, "r", encoding="utf-8") as f:
            song = json.load(f)
        print(format_lyrics_text(song))


if __name__ == "__main__":
    main()
