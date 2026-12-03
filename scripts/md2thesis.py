#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Markdown の卒業論文原稿を、藤村ゼミの卒業論文 Word テンプレート形式の .docx に変換する。

Python 3.8 以上の標準ライブラリだけで動く（Claude Code でも Codex でも同じ）。

使い方:
  python3 md2thesis.py 原稿.md [-o 出力.docx] [--template template.docx]
                       [--start-chapter N] [--no-cover] [--no-toc]
                       [--keep-punct] [--no-indent] [--no-update-fields]

書き方は ../references/markdown-format.md を参照。
"""
import argparse
import math
import os
import re
import struct
import sys
import zipfile
from xml.dom import minidom
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.normpath(os.path.join(HERE, "..", "assets", "template.docx"))

TEXT_W = 8400                       # 本文の幅（twip）
EMU_PER_CM = 360000
MAX_FIG_W = TEXT_W * 635            # 本文の幅（EMU）= 約14.8cm
MAX_FIG_H = 18 * EMU_PER_CM         # 図の高さの上限
GOTHIC = "ＭＳ ゴシック"

UNNUMBERED = {"謝辞", "参考文献", "引用文献", "文献", "要旨", "概要",
              "References", "Acknowledgments", "Acknowledgements", "Abstract"}
REFERENCE_HEADINGS = {"参考文献", "引用文献", "文献", "References"}
TOC_HEADINGS = {"目次", "Contents", "Table of Contents"}

FM_KEYS = {"年度": "year", "year": "year",
           "タイトル": "title", "題名": "title", "主題": "title", "title": "title",
           "副タイトル": "subtitle", "副題": "subtitle", "subtitle": "subtitle",
           "指導教員": "advisor", "advisor": "advisor",
           "著者": "author", "author": "author",
           "共同研究者": "coauthor", "coauthor": "coauthor",
           "開始章": "start_chapter", "start_chapter": "start_chapter"}

WARN = []
STATS = {"punct": 0, "indent": 0}


def warn(msg):
    if msg not in WARN:
        WARN.append(msg)


# ====================================================================
# 解析
# ====================================================================
LIST_RE = re.compile(r"^(\s*)([-*+]|\d{1,3}[.)])\s+(.*)$")
TABLE_SEP_RE = re.compile(r"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")
IMAGE_RE = re.compile(r'^!\[(.*?)\]\(\s*<?([^)>]*?)>?(?:\s+"[^"]*")?\s*\)\s*(\{[^}]*\})?\s*$')
CAPTION_RE = re.compile(r"^(Table|表|Listing|リスト|コード|Code|Figure|図)\s*[:：]\s*(.+?)\s*"
                        r"(?:\{#((?:tbl|lst|fig):[\w-]+)\})?\s*$")
CAPTION_KIND = {"Table": "table", "表": "table", "Listing": "code", "リスト": "code", "コード": "code",
                "Code": "code", "Figure": "figure", "図": "figure"}
HEAD_NUM_RE = re.compile(r"^(?:第\s*[0-9０-９一二三四五六七八九十]+\s*章[\s　]*"
                         r"|[0-9０-９]+(?:[.．][0-9０-９]+)*[.．]?[\s　]+)")


def front_matter(text):
    meta = {}
    if not text.startswith("---\n"):
        return meta, text
    end = re.search(r"^(---|\.\.\.)\s*$", text[4:], re.M)
    if not end:
        return meta, text
    for line in text[4:4 + end.start()].split("\n"):
        m = re.match(r"^\s*([^:：#]+?)\s*[:：]\s*(.*?)\s*$", line)
        if m and m.group(1) in FM_KEYS:
            v = m.group(2)
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            if v:
                meta[FM_KEYS[m.group(1)]] = v
        elif line.strip(" \t") and not line.lstrip().startswith("#"):
            warn(f"表紙の情報として使えない行を無視した：{line.strip()}")
    return meta, text[4 + end.end():].lstrip("\n")


def split_row(line):
    s = line.strip(" \t")
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.strip(" \t").replace("\\|", "|") for c in cells]


def parse_align(line):
    out = []
    for c in split_row(line):
        c = c.strip()
        if c.startswith(":") and c.endswith(":"):
            out.append("center")
        elif c.endswith(":"):
            out.append("right")
        else:
            out.append("left")
    return out


def parse_attrs(s):
    a = {}
    if not s:
        return a
    for tok in s.strip("{} ").split():
        if tok.startswith("#"):
            a["id"] = tok[1:]
        elif "=" in tok:
            k, v = tok.split("=", 1)
            a[k] = v.strip("\"'")
    return a


def parse_blocks(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"<!--\s*pagebreak\s*-->", "\n\\\\newpage\n", text, flags=re.I)
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    lines = text.split("\n")
    blocks, para = [], []

    def flush():
        if para:
            blocks.append({"type": "para", "lines": para[:]})
            para.clear()

    i = 0
    while i < len(lines):
        line = lines[i]
        s = line.strip(" \t")
        mf = re.match(r"^\s*(`{3,}|~{3,})\s*(.*)$", line)
        if mf:
            flush()
            fence = mf.group(1)
            close = re.compile(r"^\s*" + re.escape(fence[0]) + "{" + str(len(fence)) + r",}\s*$")
            code = []
            i += 1
            while i < len(lines) and not close.match(lines[i]):
                code.append(lines[i])
                i += 1
            if i >= len(lines):
                warn("コードブロックの終わり（```）が見つからないので、最後までをコードとした")
            i += 1
            blocks.append({"type": "code", "lines": code, "info": mf.group(2).strip()})
            continue
        if not s:
            flush()
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*?)\s*#*\s*$", line)
        if m:
            flush()
            blocks.append({"type": "heading", "level": len(m.group(1)), "text": m.group(2)})
            i += 1
            continue
        if s in ("\\newpage", "\\pagebreak"):
            flush()
            blocks.append({"type": "pagebreak"})
            i += 1
            continue
        if re.match(r"^(\*\s*){3,}$|^(-\s*){3,}$|^(_\s*){3,}$", s):
            flush()
            i += 1
            continue
        mc = CAPTION_RE.match(s)
        if mc and not para:
            blocks.append({"type": "caption", "kind": CAPTION_KIND[mc.group(1)], "text": mc.group(2),
                           "id": mc.group(3), "raw": s})
            i += 1
            continue
        if "|" in s and i + 1 < len(lines) and TABLE_SEP_RE.match(lines[i + 1].strip()):
            flush()
            header, align = split_row(line), parse_align(lines[i + 1])
            i += 2
            rows = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(split_row(lines[i]))
                i += 1
            blocks.append({"type": "table", "header": header, "align": align, "rows": rows})
            continue
        mi = IMAGE_RE.match(s)
        if mi and not para:
            alt, attrs = mi.group(1), parse_attrs(mi.group(3))
            mid = re.search(r"\s*\{#((?:fig):[\w-]+)\}\s*$", alt)
            if mid:                      # ![題名 {#fig:id}](画像) の書き方にも対応
                alt = alt[:mid.start()]
                attrs.setdefault("id", mid.group(1))
            blocks.append({"type": "figure", "alt": alt, "path": mi.group(2).strip(), "attrs": attrs})
            i += 1
            continue
        ml = LIST_RE.match(line)
        if ml:
            flush()
            items = []
            base = None
            while i < len(lines):
                l = lines[i]
                m2 = LIST_RE.match(l)
                if m2:
                    ind = len(m2.group(1).expandtabs(4))
                    base = ind if base is None else base
                    if ind > base:
                        warn("入れ子の箇条書きは1段にそろえた")
                    mark = m2.group(2)
                    items.append({"ordered": mark[0].isdigit(),
                                  "num": int(mark[:-1]) if mark[0].isdigit() else None,
                                  "lines": [m2.group(3)]})
                    i += 1
                    continue
                if not l.strip():
                    j = i
                    while j < len(lines) and not lines[j].strip():
                        j += 1
                    if j < len(lines) and LIST_RE.match(lines[j]):
                        i = j
                        continue
                    break
                if l[:1] in (" ", "\t") and items:
                    items[-1]["lines"].append(l.strip(" \t"))
                    i += 1
                    continue
                break
            cur = None
            for it in items:
                if cur is None or cur["ordered"] != it["ordered"]:
                    cur = {"type": "list", "ordered": it["ordered"], "start": it["num"] or 1, "items": []}
                    blocks.append(cur)
                cur["items"].append(it["lines"])
            continue
        mq = re.match(r"^\s*>\s?(.*)$", line)
        if mq:
            flush()
            q = []
            while i < len(lines) and re.match(r"^\s*>", lines[i]):
                q.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            blocks.append({"type": "quote", "lines": q})
            continue
        para.append(line)
        i += 1
    flush()
    return attach_captions(blocks)


def attach_captions(blocks):
    out = []
    for k, b in enumerate(blocks):
        if b["type"] != "caption":
            continue
        target = None
        want = b["kind"]
        nxt = blocks[k + 1] if k + 1 < len(blocks) else None
        prv = blocks[k - 1] if k > 0 else None
        for cand in (nxt, prv):
            if cand and cand["type"] == want and not cand.get("caption"):
                target = cand
                break
        if target:
            target["caption"] = b["text"]
            if b["id"]:
                target["id"] = b["id"]
            b["used"] = True
        else:
            warn(f"題名の行に対応する図・表・コードが隣にないので、本文として扱った：{b['raw']}")
            b["type"] = "para"
            b["lines"] = [b["raw"]]
    for b in blocks:
        if b["type"] == "caption" and b.get("used"):
            continue
        out.append(b)
    return out


def not_cjk(c):
    return not c.isspace() and ord(c) < 0x2E80


def join_lines(lines):
    out = ""
    for idx, l in enumerate(lines):
        hard = l.endswith("  ") or l.rstrip(" \t").endswith("\\")
        t = l.strip(" \t")
        if t.endswith("\\"):
            t = t[:-1]
        if out and t and not out.endswith("\n") and not_cjk(out[-1]) and not_cjk(t[0]):
            out += " "
        out += t
        if hard and idx < len(lines) - 1:
            out += "\n"
    return out


# ====================================================================
# 番号付け（1回目の走査）
# ====================================================================
def strip_heading_number(t):
    return HEAD_NUM_RE.sub("", t, count=1).strip(" \t　")


def number_blocks(blocks, start_chapter):
    ch = start_chapter - 1
    sec = sub = 0
    numbered = True
    counts = {"figure": 0, "table": 0, "code": 0}
    labels = {}
    skipping = False
    seen_heading = False
    for b in blocks:
        t = b["type"]
        if t == "heading":
            text = strip_heading_number(b["text"])
            b["clean"] = text
            if b["level"] == 1:
                seen_heading = True
                skipping = text in TOC_HEADINGS
                if skipping:
                    b["skip"] = True
                    warn("原稿の「目次」は使わず、見出しから自動で目次を作った")
                    continue
                if text in UNNUMBERED or text.startswith("付録") or text.lower().startswith("appendix"):
                    numbered = False
                    b["kind"] = "nonum"
                else:
                    numbered = True
                    ch += 1
                    sec = sub = 0
                    counts = {"figure": 0, "table": 0, "code": 0}
                    b["kind"] = "chapter"
                    b["num"] = f"第{ch}章　"
                b["ref"] = text in REFERENCE_HEADINGS
            elif skipping:
                b["skip"] = True
            elif b["level"] == 2 and numbered:
                sec += 1
                sub = 0
                b["num"] = f"{ch}.{sec}　"
            elif b["level"] == 3 and numbered:
                sub += 1
                b["num"] = f"{ch}.{sec}.{sub}　"
            b["numbered"] = numbered
            continue
        if skipping:
            b["skip"] = True
            continue
        kind = {"figure": "figure", "table": "table", "code": "code"}.get(t)
        if kind is None or (kind == "code" and not b.get("caption")):
            continue
        if not seen_heading:
            warn("最初の章の見出し（#）より前に図・表・コードがある。番号が正しく付かない")
        if not numbered:
            warn("番号なしの見出し（謝辞・参考文献・付録）の中に図・表・コードがある。番号は直前の章に続けて付けた")
        counts[kind] += 1
        label = {"figure": "図", "table": "表", "code": "リスト"}[kind]
        b["label"], b["chapter"], b["n"] = label, ch, counts[kind]
        b["display"] = f"{label}{ch}.{counts[kind]}"
        ident = b.get("id") or (b.get("attrs") or {}).get("id")
        if ident:
            if ident in labels:
                warn(f"同じ名前の参照先が二つある：{ident}")
            bm = "_Ref_" + re.sub(r"[^A-Za-z0-9_]", "_", ident)[:30]
            labels[ident] = (b["display"], bm)
            b["bookmark"] = bm
    return labels


# ====================================================================
# XML の部品
# ====================================================================
class Ctx:
    def __init__(self, labels, convert_punct, md_dir):
        self.labels = labels
        self.convert = convert_punct
        self.md_dir = md_dir
        self.bm_id = 0
        self.doc_pr = 0
        self.images = []          # (rId, 名前, バイト列)
        self.num_lists = []       # (numId, 開始番号)
        self.links = 0


def kuten(s, count=True):
    def rep(m):
        if count:
            STATS["punct"] += 1
        return "、" if m.group(0) == "，" else "。"
    return re.sub(r"(?<![0-9０-９])[，．]|[，．](?![0-9０-９])", rep, s)


def rpr(fmt):
    parts = []
    if fmt.get("code"):
        parts.append(f'<w:rFonts w:ascii="Consolas" w:eastAsia="{GOTHIC}" w:hAnsi="Consolas" w:cs="Consolas"/>')
    elif fmt.get("gothic"):
        parts.append(f'<w:rFonts w:ascii="Arial" w:eastAsia="{GOTHIC}" w:hAnsi="Arial" w:cs="Arial"/>')
    if fmt.get("b"):
        parts.append("<w:b/><w:bCs/>")
    if fmt.get("i"):
        parts.append("<w:i/><w:iCs/>")
    if fmt.get("noproof"):
        parts.append("<w:noProof/>")
    return "<w:rPr>" + "".join(parts) + "</w:rPr>" if parts else ""


def run(text, fmt=None):
    if not text:
        return ""
    return f'<w:r>{rpr(fmt or {})}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def field(instr, result, fmt=None):
    rp = rpr(fmt or {})
    return (f'<w:r>{rp}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{rp}<w:instrText xml:space="preserve"> {escape(instr)} </w:instrText></w:r>'
            f'<w:r>{rp}<w:fldChar w:fldCharType="separate"/></w:r>'
            + run(result, dict(fmt or {}, noproof=True)) +
            f'<w:r>{rp}<w:fldChar w:fldCharType="end"/></w:r>')


def para(content, style=None, ppr=""):
    st = f'<w:pStyle w:val="{style}"/>' if style else ""
    pp = f"<w:pPr>{st}{ppr}</w:pPr>" if (st or ppr) else ""
    return f"<w:p>{pp}{content}</w:p>"


INLINE_RE = re.compile(
    r"\\([\\`*_{}\[\]()#+\-.!|>~@])"                       # 1 エスケープ
    r"|(`+)(.+?)\2"                                         # 2,3 コード
    r"|\[?@(fig|tbl|lst):([A-Za-z0-9_\-]+)\]?"              # 4,5 図表の参照
    r"|!\[([^\]]*)\]\(([^)]*)\)"                            # 6,7 文中の画像
    r"|\[([^\]]+)\]\(([^)\s]*)(?:\s+\"[^\"]*\")?\)"         # 8,9 リンク
    r"|<(https?://[^>\s]+)>"                                # 10 URL
    r"|\*\*(.+?)\*\*"                                       # 11 太字
    r"|(?<![*\\])\*(?![\s*])(.+?)(?<![\s*])\*(?!\*)"       # 12 斜体
    r"|<br\s*/?>|\n"                                        # 改行
)


def inline(text, ctx, fmt=None, convert=None):
    fmt = fmt or {}
    convert = ctx.convert if convert is None else convert
    text = re.sub(r"(?<=[^\x00-\x7f]) (?=\[?@(?:fig|tbl|lst):)", "", text)
    text = re.sub(r"(@(?:fig|tbl|lst):[A-Za-z0-9_\-]+\]?) (?=[^\x00-\x7f])", r"\1", text)
    out, pos = [], 0

    def plain(s):
        return run(kuten(s) if convert else s, fmt)

    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(plain(text[pos:m.start()]))
        g = m.group
        if g(1) is not None:
            out.append(run(g(1), fmt))
        elif g(2):
            out.append(run(g(3), dict(fmt, code=True)))
        elif g(4):
            ident = f"{g(4)}:{g(5)}"
            if ident in ctx.labels:
                disp, bm = ctx.labels[ident]
                out.append(field(f"REF {bm} \\h", disp, fmt))
            else:
                warn(f"参照先が見つからない：@{ident}")
                out.append(run({"fig": "図", "tbl": "表", "lst": "リスト"}[g(4)] + "??", fmt))
        elif g(6) is not None:
            warn("文中の画像は使えないので、代わりの文字にした（画像は1行に単独で書く）")
            out.append(plain(g(6)))
        elif g(8) is not None:
            ctx.links += 1
            out.append(inline(g(8), ctx, fmt, convert))
        elif g(10):
            out.append(run(g(10), fmt))
        elif g(11) is not None:
            out.append(inline(g(11), ctx, dict(fmt, b=True), convert))
        elif g(12) is not None:
            out.append(inline(g(12), ctx, dict(fmt, i=True), convert))
        else:
            out.append("<w:r><w:br/></w:r>")
        pos = m.end()
    if pos < len(text):
        out.append(plain(text[pos:]))
    return "".join(out)


def caption_para(b, title, style, ctx):
    runs = ""
    if b.get("bookmark"):
        ctx.bm_id += 1
        runs += f'<w:bookmarkStart w:id="{ctx.bm_id}" w:name="{b["bookmark"]}"/>'
    runs += (run(b["label"]) + field("STYLEREF 1 \\s", str(b["chapter"])) + run(".")
             + field(f"SEQ {b['label']} \\* ARABIC \\s 1", str(b["n"])))
    if b.get("bookmark"):
        runs += f'<w:bookmarkEnd w:id="{ctx.bm_id}"/>'
    runs += run("　") + inline(title, ctx)
    return para(runs, style)


# ---------- 画像 ----------
def image_info(data):
    """(幅px, 高さpx, 横dpi, 縦dpi, 拡張子) を返す。対応しない形式は None。"""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        dx = dy = 96.0
        p = 8
        while p + 8 <= len(data):
            ln, typ = struct.unpack(">I4s", data[p:p + 8])
            if typ == b"pHYs" and ln == 9:
                px, py, unit = struct.unpack(">IIB", data[p + 8:p + 17])
                if unit == 1 and px and py:
                    dx, dy = px * 0.0254, py * 0.0254
                break
            if typ in (b"IDAT", b"IEND"):
                break
            p += 12 + ln
        return w, h, dx, dy, "png"
    if data[:2] == b"\xff\xd8":
        dx = dy = 96.0
        p = 2
        w = h = None
        while p + 4 <= len(data):
            if data[p] != 0xFF:
                p += 1
                continue
            marker = data[p + 1]
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                p += 2
                continue
            ln = struct.unpack(">H", data[p + 2:p + 4])[0]
            if marker == 0xE0 and data[p + 4:p + 9] == b"JFIF\x00":
                unit = data[p + 11]
                xd, yd = struct.unpack(">HH", data[p + 12:p + 16])
                if unit == 1 and xd and yd:
                    dx, dy = float(xd), float(yd)
                elif unit == 2 and xd and yd:
                    dx, dy = xd * 2.54, yd * 2.54
            if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
                h, w = struct.unpack(">HH", data[p + 5:p + 9])
                break
            p += 2 + ln
        if w and h:
            return w, h, dx, dy, "jpeg"
        return None
    if data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        return w, h, 96.0, 96.0, "gif"
    return None


def figure_size(info, attrs):
    w_px, h_px, dx, dy, _ = info
    w = w_px / dx * 2.54 * EMU_PER_CM
    h = h_px / dy * 2.54 * EMU_PER_CM
    want = attrs.get("width")
    if want:
        m = re.match(r"^([\d.]+)\s*(%|cm|mm|in)?$", want)
        if m:
            v, unit = float(m.group(1)), m.group(2) or "%"
            target = {"%": MAX_FIG_W * v / 100, "cm": v * EMU_PER_CM, "mm": v * EMU_PER_CM / 10,
                      "in": v * 2.54 * EMU_PER_CM}[unit]
            h, w = h * target / w, target
        else:
            warn(f"図の幅の指定が読めない：width={want}")
    scale = min(1.0, MAX_FIG_W / w, MAX_FIG_H / h)
    return int(w * scale), int(h * scale)


def figure_para(b, ctx):
    path = b["path"]
    full = path if os.path.isabs(path) else os.path.join(ctx.md_dir, path)
    data = info = None
    if path and os.path.isfile(full):
        with open(full, "rb") as f:
            data = f.read()
        info = image_info(data)
        if info is None:
            warn(f"画像の形式に対応していない（PNG・JPEG・GIFに変換する）：{path}")
    else:
        warn(f"画像が見つからないので、仮の画像を入れた：{path or '（指定なし）'}")
    if info is None:
        name, cx, cy = "media/figure-sample.png", int(11 * EMU_PER_CM), int(6.05 * EMU_PER_CM)
        rid = "rIdImg1"
    else:
        cx, cy = figure_size(info, b.get("attrs") or {})
        ext = info[4]
        rid = f"rIdMd{len(ctx.images) + 1}"
        name = f"media/md-image{len(ctx.images) + 1}.{ext}"
        ctx.images.append((rid, name, data))
    ctx.doc_pr += 1
    n = ctx.doc_pr
    desc = escape(b.get("caption") or b["alt"] or "", {'"': "&quot;"})
    return para(
        '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{n}" name="図 {n}" descr="{desc}"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="{os.path.basename(name)}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>', "Figure")


# ---------- 表 ----------
def disp_width(s):
    return sum(2 if ord(c) > 0xFF else 1 for c in s)


def table_xml(b, ctx):
    ncol = max([len(b["header"])] + [len(r) for r in b["rows"]])
    rows = [b["header"] + [""] * (ncol - len(b["header"]))] + [r + [""] * (ncol - len(r)) for r in b["rows"]]
    align = (b["align"] + ["left"] * ncol)[:ncol]
    natural = [max(disp_width(r[c]) for r in rows) * 110 + 400 for c in range(ncol)]
    natural = [max(900, w) for w in natural]
    total = sum(natural)
    if total > TEXT_W:
        natural = [int(w * TEXT_W / total) for w in natural]
    cols = natural
    out = [f'<w:tbl><w:tblPr><w:tblStyle w:val="ThesisTable"/><w:tblW w:w="{sum(cols)}" w:type="dxa"/>'
           '<w:jc w:val="center"/><w:tblLayout w:type="fixed"/>'
           '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" '
           'w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>'
           + "".join(f'<w:gridCol w:w="{w}"/>' for w in cols) + "</w:tblGrid>"]
    for ri, row in enumerate(rows):
        head, last = ri == 0, ri == len(rows) - 1
        cells = ""
        for c, (w, text) in enumerate(zip(cols, row)):
            ppr = ("" if last else "<w:keepNext/>") + ("" if align[c] == "left" else f'<w:jc w:val="{align[c]}"/>')
            fmt = {"gothic": True} if head else {}
            cells += (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'
                      + para(inline(text, ctx, fmt), "TableText", ppr) + "</w:tc>")
        trpr = "<w:cantSplit/>" + ("<w:tblHeader/>" if head else "")
        out.append(f"<w:tr><w:trPr>{trpr}</w:trPr>{cells}</w:tr>")
    out.append("</w:tbl>")
    return "".join(out)


# ====================================================================
# 本文の組み立て（2回目の走査）
# ====================================================================
def render(blocks, ctx, indent):
    out, toc = [], []
    in_refs = False
    numbered = True
    for b in blocks:
        if b.get("skip"):
            continue
        t = b["type"]
        if t == "heading":
            lv = b["level"]
            text = b["clean"]
            if lv == 1:
                in_refs = b.get("ref", False)
                numbered = b["kind"] == "chapter"
                style = "Heading1" if numbered else "Heading1NoNum"
                out.append(para(inline(text, ctx), style))
                toc.append((1, b.get("num", "") + (kuten(text, False) if ctx.convert else text)))
            elif lv <= 3:
                style = "Heading2" if lv == 2 else "Heading3"
                ppr = "" if b["numbered"] else '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>'
                out.append(para(inline(text, ctx), style, ppr))
                toc.append((lv, b.get("num", "") + (kuten(text, False) if ctx.convert else text)))
            else:
                warn("4段目以下の見出し（####）は、太字のゴシックの段落にした")
                out.append(para(inline(text, ctx, {"gothic": True}), None, "<w:keepNext/>"))
            continue
        if in_refs and t in ("para", "list"):
            entries = reference_entries(b["lines"]) if t == "para" else [join_lines(it) for it in b["items"]]
            for e in entries:
                e = REF_MARK_RE.sub("", e.strip(" \t"))
                if e:
                    out.append(para(inline(e, ctx, convert=False), "Reference"))
            continue
        if t == "para":
            text = join_lines(b["lines"])
            if indent and not text.startswith("　"):
                text = "　" + text.lstrip(" ")
                STATS["indent"] += 1
            out.append(para(inline(text, ctx)))
        elif t == "list":
            if b["ordered"]:
                num_id = 101 + len(ctx.num_lists)
                ctx.num_lists.append((num_id, b["start"]))
                ppr = f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>'
                for it in b["items"]:
                    out.append(para(inline(join_lines(it), ctx), "NumberedList", ppr))
            else:
                for it in b["items"]:
                    out.append(para(inline(join_lines(it), ctx), "ListBullet"))
        elif t == "quote":
            out.append(para(inline(join_lines(b["lines"]), ctx), None, '<w:ind w:left="420"/>'))
        elif t == "pagebreak":
            out.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        elif t == "figure":
            title = b.get("caption") or re.sub(r"^図\s*[0-9０-９.．\-]*[\s　]*", "", b["alt"]).strip()
            if not title:
                warn(f"図に題名がないので「（図の題名）」とした：{b['path']}")
                title = "（図の題名）"
            out.append(figure_para(b, ctx))
            out.append(caption_para(b, title, "FigureCaption", ctx))
        elif t == "table":
            title = b.get("caption")
            if title is None:
                warn("題名のない表があるので「（表の題名）」とした（表の直前に「表: 題名」と書く）")
                title = "（表の題名）"
            title = re.sub(r"^表\s*[0-9０-９.．\-]*[\s　]*", "", title).strip() or title
            out.append(caption_para(b, title, "TableCaption", ctx))
            out.append(table_xml(b, ctx))
            out.append(para(""))
        elif t == "code":
            lines = [l.expandtabs(4) for l in b["lines"]]
            while lines and not lines[-1].strip():
                lines.pop()
            if not lines:
                continue
            if b.get("caption"):
                title = re.sub(r"^リスト\s*[0-9０-９.．\-]*[\s　]*", "", b["caption"]).strip()
                out.append(caption_para(b, title, "CodeCaption", ctx))
            for k, l in enumerate(lines):
                keep = "" if k == len(lines) - 1 else "<w:keepNext/>"
                out.append(para(run(l), "Code", keep))
            out.append(para(""))
    return out, toc


REF_MARK_RE = re.compile(r"^\s*(?:\[\d+\]|［[0-9０-９]+］|\d+[.)．]|[-*+・])\s*")


def reference_entries(lines):
    """参考文献の段落を1件ずつに分ける。行頭に[1]などがあれば、ない行は前の件の続きとみなす。"""
    lines = [l for l in lines if l.strip(" \t")]
    if not any(REF_MARK_RE.match(l) for l in lines):
        return lines
    out = []
    for l in lines:
        if REF_MARK_RE.match(l) or not out:
            out.append([l])
        else:
            out[-1].append(l)
    return [join_lines(e) for e in out]


def toc_paras(toc):
    out = [para(run("目次"), "TOCHeading")]
    begin = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
             '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    if not toc:
        return out + [para(begin + end, "TOC1")]
    for k, (lv, text) in enumerate(toc):
        runs = (begin if k == 0 else "") + run(text) + "<w:r><w:tab/></w:r>" + (end if k == len(toc) - 1 else "")
        out.append(para(runs, f"TOC{lv}"))
    return out


# ====================================================================
# 表紙
# ====================================================================
def p_text(x):
    return "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", x))


def fill_cover(paras, meta):
    if not any(k in meta for k in ("year", "title", "subtitle", "advisor", "author", "coauthor")):
        warn("表紙の情報（年度・題名など）がないので、表紙はテンプレートのまま。Wordで記入する")
        return paras
    out = []
    for x in paras:
        # 赤字・青字の注記の run を除く
        x = re.sub(r"<w:r>(?:(?!</w:r>).)*?<w:color w:val=\"(?!000000|auto)[0-9A-Fa-f]{6}\"/>(?:(?!</w:r>).)*?</w:r>",
                   "", x, flags=re.S)
        text = p_text(x)
        new = None
        if "年度" in text and "year" in meta:
            new = f"{meta['year']}年度"
        elif text == "卒業研究主タイトル":
            new = meta.get("title", text)
        elif "卒業研究副タイトル" in text:
            new = f"－{meta['subtitle']}－" if meta.get("subtitle") else ""
        elif text.startswith("指導教員") and "advisor" in meta:
            new = f"指導教員　{meta['advisor']}"
        elif text.startswith("4年A組") and "author" in meta:
            new = meta["author"]
        elif text.startswith("共同研究者"):
            if not meta.get("coauthor"):
                continue
            new = f"共同研究者　{meta['coauthor']}"
        if new is not None:
            m = re.search(r"<w:r>(<w:rPr>.*?</w:rPr>)?<w:t", x, re.S)
            rp = re.sub(r"<w:rFonts [^>]*/>", "", (m.group(1) or "") if m else "")
            ppr = re.search(r"<w:pPr>.*?</w:pPr>", x, re.S)
            ppr = ppr.group(0) if ppr else ""
            body = f'<w:r>{rp}<w:t xml:space="preserve">{escape(new)}</w:t></w:r>' if new else ""
            x = f"<w:p>{ppr}{body}</w:p>"
        out.append(x)
    for k, name in (("year", "年度"), ("title", "題名"), ("advisor", "指導教員"), ("author", "著者")):
        if k not in meta:
            warn(f"表紙の{name}がないので、テンプレートのまま（○○）にした")

    # 長い題名で表紙が2ページにならないよう、題名の行が増えた分だけ空行を減らす
    def lines(s, size):
        return max(1, math.ceil(disp_width(s) / 2 * size / 368.5))
    extra = 0
    if meta.get("title"):
        extra += (lines(meta["title"], 20) - 1) * 2
    if meta.get("subtitle"):
        extra += (lines("－" + meta["subtitle"] + "－", 18) - 1) * 2
    if extra:
        adv = next((i for i, x in enumerate(out) if p_text(x).startswith("指導教員")), None)
        if adv is not None:
            k = adv - 1
            removable = []
            while k >= 0 and p_text(out[k]) == "" and "<w:sectPr" not in out[k]:
                removable.append(k)
                k -= 1
            for idx in removable[:max(0, min(extra, len(removable) - 3))]:
                out[idx] = None
            out = [x for x in out if x is not None]
    return out


# ====================================================================
# 出力
# ====================================================================
def build(md_path, out_path, template, opts):
    with open(md_path, encoding="utf-8-sig") as f:
        text = f.read()
    meta, text = front_matter(text)
    start = opts.start_chapter or int(meta.get("start_chapter", 1) or 1)
    blocks = parse_blocks(text)
    labels = number_blocks(blocks, start)
    ctx = Ctx(labels, not opts.keep_punct, os.path.dirname(os.path.abspath(md_path)))
    body, toc = render(blocks, ctx, not opts.no_indent)

    z = zipfile.ZipFile(template)
    doc = z.read("word/document.xml").decode("utf-8")
    head = doc[:doc.index("<w:body>") + len("<w:body>")]
    inner = doc[doc.index("<w:body>") + len("<w:body>"):doc.rindex("</w:body>")]
    final_sect = inner[inner.rindex("<w:sectPr"):]
    cut = inner.index("</w:p>", inner.index("<w:sectPr")) + len("</w:p>")
    cover = re.findall(r"<w:p[ >].*?</w:p>", inner[:cut], re.S)

    parts = []
    if not opts.no_cover:
        parts += fill_cover(cover, meta)
    if not opts.no_toc:
        parts += toc_paras(toc)
    parts += body
    document = head + "".join(parts) + final_sect + "</w:body></w:document>"

    numbering = z.read("word/numbering.xml").decode("utf-8")
    if start != 1:
        numbering, n = re.subn(r'<w:num w:numId="1">\s*<w:abstractNumId w:val="0"/>\s*</w:num>',
                               '<w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0">'
                               f'<w:startOverride w:val="{start}"/></w:lvlOverride></w:num>', numbering)
        if not n:
            warn("テンプレートの章番号の定義が見つからず、開始章を設定できなかった")
    extra_nums = "".join(f'<w:num w:numId="{nid}"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0">'
                         f'<w:startOverride w:val="{st}"/></w:lvlOverride></w:num>' for nid, st in ctx.num_lists)
    numbering = numbering.replace("</w:numbering>", extra_nums + "</w:numbering>")
    if ctx.num_lists and 'w:abstractNumId="3"' not in numbering.split("<w:num ")[0]:
        warn("テンプレートに番号付き箇条書きの定義がない。テンプレートを新しくする")

    settings = z.read("word/settings.xml").decode("utf-8")
    if not opts.no_update_fields and "<w:updateFields" not in settings:
        settings = settings.replace("<w:compat>", '<w:updateFields w:val="true"/><w:compat>', 1)

    rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
    rels = rels.replace("</Relationships>", "".join(
        f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
        f'Target="{name}"/>' for rid, name, _ in ctx.images) + "</Relationships>")

    ctypes = z.read("[Content_Types].xml").decode("utf-8")
    for ext, ct in (("png", "image/png"), ("jpeg", "image/jpeg"), ("gif", "image/gif")):
        if f'Extension="{ext}"' not in ctypes:
            ctypes = ctypes.replace("</Types>", f'<Default Extension="{ext}" ContentType="{ct}"/></Types>')

    core = z.read("docProps/core.xml").decode("utf-8")
    if meta.get("title"):
        core = re.sub(r"<dc:title>.*?</dc:title>", f"<dc:title>{escape(meta['title'])}</dc:title>", core)

    replaced = {"word/document.xml": document, "word/numbering.xml": numbering,
                "word/settings.xml": settings, "word/_rels/document.xml.rels": rels,
                "[Content_Types].xml": ctypes, "docProps/core.xml": core}
    for name, xml in replaced.items():
        try:
            minidom.parseString(xml.encode("utf-8"))
        except Exception as e:  # 生成したXMLが壊れていたら書き出さない
            sys.exit(f"内部エラー：{name} のXMLが正しくない（{e}）")
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for item in z.infolist():
            if item.filename.endswith("/"):
                continue
            if item.filename in replaced:
                out.writestr(item.filename, replaced[item.filename])
            else:
                out.writestr(item.filename, z.read(item.filename))
        for _, name, data in ctx.images:
            out.writestr("word/" + name, data)
    os.replace(tmp, out_path)

    n = lambda t: sum(1 for b in blocks if b["type"] == t and not b.get("skip"))
    chapters = sum(1 for b in blocks if b.get("kind") == "chapter")
    refs = sum(1 for x in body if 'w:val="Reference"' in x)
    print(f"出力：{out_path}")
    print(f"章 {chapters}（第{start}章から）、図 {n('figure')}、表 {n('table')}、"
          f"コード {n('code')}、参考文献 {refs} 件")
    if not opts.keep_punct:
        print(f"句読点「，．」→「、。」：{STATS['punct']} か所")
    if not opts.no_indent:
        print(f"段落の先頭に全角スペースを加えた：{STATS['indent']} 段落")
    if ctx.links:
        print(f"リンク {ctx.links} 件は文字だけにした（URLは本文に残らない）")
    if WARN:
        print("注意：")
        for w in WARN:
            print("  - " + w)


def main():
    ap = argparse.ArgumentParser(description="Markdown の卒業論文原稿を、ゼミのWordテンプレート形式の.docxにする")
    ap.add_argument("markdown")
    ap.add_argument("-o", "--output", help="出力する .docx（省略時は原稿と同じ名前）")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help="テンプレートの .docx")
    ap.add_argument("--start-chapter", type=int, help="最初の章の番号（原稿が第2章からのときは 2）")
    ap.add_argument("--no-cover", action="store_true", help="表紙を付けない")
    ap.add_argument("--no-toc", action="store_true", help="目次を付けない")
    ap.add_argument("--keep-punct", action="store_true", help="句読点「，．」を「、。」に変えない")
    ap.add_argument("--no-indent", action="store_true", help="段落の先頭に全角スペースを加えない")
    ap.add_argument("--no-update-fields", action="store_true",
                    help="Wordで開いたときに目次などを更新するよう求めない")
    opts = ap.parse_args()
    out = opts.output or os.path.splitext(opts.markdown)[0] + ".docx"
    if os.path.abspath(out) == os.path.abspath(opts.markdown):
        sys.exit("出力先が原稿と同じファイルになっている")
    if not os.path.isfile(opts.template):
        sys.exit(f"テンプレートが見つからない：{opts.template}")
    build(opts.markdown, out, opts.template, opts)


if __name__ == "__main__":
    main()
