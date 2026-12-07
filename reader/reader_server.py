# -*- coding: utf-8 -*-
"""文档阅读器：盯着“书稿”目录，拖进 docx / txt / md 就自动解析并刷新页面。

- 本地 HTTP 服务（127.0.0.1:8770），浏览器打开即用，不需要联网
- 支持 .docx（按样式识别标题）、.txt / .md（按“第X章 / 第X部 / # 标题”识别）
- 章节自动编号：有卷时为 卷.章（如 1.1），无卷时为 1、2、3
- 目录三级：书 → 卷 → 章（章下还有小标题）
- 检索支持 书: / 卷: / 章: 前缀，结果按 书 → 卷 → 章 分层列出
- 大文件（>12 万字）自动切换为“单章阅读”，避免一次渲染几十万字
"""
import json
import os
import re
import socket
import threading
import time
import traceback
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

from docx import Document
from docx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
BOOKS_DIR = os.path.join(BASE, "书稿")
PORT = int(os.environ.get("READER_PORT", "8770"))
LOG_PATH = os.path.join(BASE, "运行日志.txt")
SUPPORTED = (".docx", ".txt", ".md")

DATA = {"version": 0, "books": []}
LOCK = threading.Lock()
JSON_CACHE = {"v": -1, "s": "", "gz": b""}
PARSE_CACHE = {}          # path -> (stamp, book)


def log(msg):
    line = time.strftime("[%H:%M:%S] ") + str(msg)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass
    try:
        print(line)
    except Exception:
        pass


# ---------------- docx 解析 ----------------
def _has_border(p, side):
    pPr = p._p.pPr
    if pPr is None:
        return False
    bdr = pPr.find(qn("w:pBdr"))
    if bdr is None:
        return False
    return bdr.find(qn("w:" + side)) is not None


def _size(p):
    for r in p.runs:
        if r.font.size is not None:
            return r.font.size.pt
    return None


def _kind(p):
    txt = p.text.strip()
    if not txt:
        return None, None
    name = (p.style.name or "")
    if name in ("Heading 1", "标题 1"):
        return "h1", txt
    if name in ("Heading 2", "标题 2", "Heading 3", "标题 3"):
        return "h2", txt
    s = _size(p)
    bold = any(r.bold for r in p.runs if r.bold)
    if _has_border(p, "bottom") and bold:
        return "h1", txt
    if _has_border(p, "left"):
        return "brk", txt
    if bold and s and s <= 11.5:
        return "h2", txt
    if s and s >= 18:
        return "title", txt
    if s and 12 <= s < 18:
        return "subtitle", txt
    if s and s <= 9.5:
        return "small", txt
    return "p", txt


CN_RE = re.compile(r"^([一二三四五六七八九十百]+|附[一二三四五六七八九十]?|第[一二三四五六七八九十]+[章节]|Chapter\s*\d+|[0-9]{1,2}[.、]?)\s*[、.]?\s*(.*)$")


def parse_docx(path):
    doc = Document(path)
    book = {"title": "", "subtitle": "", "meta": "", "name": os.path.basename(path),
            "kind": "docx", "intro": [], "sections": [], "chars": 0}
    cur = None
    head = 0
    for p in doc.paragraphs:
        k, t = _kind(p)
        if not k:
            continue
        book["chars"] += len(t)
        if k == "title" and not book["title"]:
            book["title"] = t
            head = 1
            continue
        if k == "subtitle" and head == 1:
            book["subtitle"] = t
            head = 2
            continue
        if k == "small" and head == 2 and not book["meta"]:
            book["meta"] = t
            head = 3
            continue
        if k == "h1":
            m = CN_RE.match(t)
            if m and m.group(2):
                num, title = m.group(1), m.group(2).strip()
            else:
                num, title = "", t
            cur = {"num": num, "title": title, "vol": "", "blocks": []}
            book["sections"].append(cur)
            continue
        blk = {"t": k if k in ("h2", "brk", "small") else "p", "x": t}
        (book["intro"] if cur is None else cur["blocks"]).append(blk)

    if not book["title"]:
        book["title"] = os.path.splitext(book["name"])[0]
    if not book["sections"]:
        book["sections"].append({"num": "", "title": "全文", "vol": "", "blocks": book["intro"]})
        book["intro"] = []
    for i, s in enumerate(book["sections"], 1):
        if not s.get("num"):
            s["num"] = str(i)
    return book


# ---------------- txt / md 解析 ----------------
def read_text(path):
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("gb18030", "replace")


VOL_RE = re.compile(r"^\s*(第[一二三四五六七八九十百千零〇0-9]+[部卷]|卷[一二三四五六七八九十百千零〇0-9]+)(\s|$)")
CHAP_RE = re.compile(r"^\s*(第[一二三四五六七八九十百千零〇0-9]+[章回节]|序章|楔子|引子|尾声|后记|番外[一二三四五六七八九十0-9]{0,6})(\s|$|[:：])")
AUTHOR_RE = re.compile(r"^\s*(作者|著者)\s*[:：]\s*(.+)$")
HEAD_END = "。！？，、；：…—·\"”]】"


def soft_head(lines, i, raw):
    """手工排版的小标题：上一行空、自身不缩进、下一行缩进、短且不带句末标点。

    用来接住「完本感言（上）」「一个普通人的日常（一）」这类第X章之外的小节。
    """
    if raw[:1] in ("\u3000", " ", "\t"):
        return False
    s = raw.strip()
    if not s or len(s) > 26:
        return False
    if any(c in s for c in HEAD_END):
        return False
    prev_blank = (i == 0) or not lines[i - 1].strip()
    nxt = lines[i + 1] if i + 1 < len(lines) else ""
    return bool(prev_blank and nxt[:1] in ("\u3000", " ", "\t"))


def clean_title(name):
    s = os.path.splitext(os.path.basename(name))[0]
    s = s.replace("《", "").replace("》", "")
    s = re.sub(r"作者\s*[:：].*$", "", s)
    s = re.sub(r"[\(（][^)）]*[\)）]\s*$", "", s)
    return s.strip() or os.path.splitext(os.path.basename(name))[0]


def parse_txt(path):
    text = read_text(path)
    lines = text.splitlines()
    book = {"title": clean_title(path), "subtitle": "", "meta": "", "name": os.path.basename(path),
            "kind": os.path.splitext(path)[1].lstrip(".").lower(), "intro": [], "sections": [], "chars": 0}
    cur = None
    vol_title = ""
    vol_i = 0
    chap_i = 0
    head_lines = 0
    for i, raw in enumerate(lines):
        line = raw.strip().replace("\u3000", " ")
        if not line:
            continue
        if head_lines < 8:
            m = AUTHOR_RE.match(line)
            if m and not book["meta"]:
                book["meta"] = "作者：" + m.group(2).strip()
                head_lines += 1
                continue
            if ("内容简介" in line or line.strip(":：") == "简介") and not book["subtitle"]:
                book["subtitle"] = "内容简介"
                head_lines += 1
                continue
            if head_lines == 0 and line.replace(" ", "") == book["title"]:
                head_lines += 1
                continue
        head_lines += 1

        mv = VOL_RE.match(line)
        if mv and len(line) <= 30:
            vol_i += 1
            chap_i = 0
            vol_title = line
            continue

        mc = CHAP_RE.match(line)
        if mc and len(line) <= 60:
            chap_i += 1
            num = ("%d.%d" % (vol_i, chap_i)) if vol_i else str(chap_i)
            cur = {"num": num, "title": line, "vol": vol_title, "blocks": []}
            book["sections"].append(cur)
            continue

        if cur is not None and soft_head(lines, i, raw):
            chap_i += 1
            num = ("%d.%d" % (vol_i, chap_i)) if vol_i else str(chap_i)
            cur = {"num": num, "title": line, "vol": vol_title, "blocks": []}
            book["sections"].append(cur)
            continue

        book["chars"] += len(line)
        blk = {"t": "p", "x": line}
        if cur is None:
            book["intro"].append(blk)
        else:
            cur["blocks"].append(blk)

    if not book["sections"]:
        book["sections"].append({"num": "1", "title": "全文", "vol": "", "blocks": book["intro"]})
        book["intro"] = []
    return book


def parse_book(path):
    st = os.stat(path)
    stamp = (int(st.st_mtime), st.st_size)
    hit = PARSE_CACHE.get(path)
    if hit and hit[0] == stamp:
        return hit[1]
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        book = parse_docx(path)
    elif ext in (".txt", ".md"):
        book = parse_txt(path)
    else:
        raise ValueError("unsupported: " + ext)
    PARSE_CACHE[path] = (stamp, book)
    return book


def scan_books():
    if not os.path.isdir(BOOKS_DIR):
        os.makedirs(BOOKS_DIR, exist_ok=True)
    files = [f for f in os.listdir(BOOKS_DIR)
             if f.lower().endswith(SUPPORTED) and not f.startswith("~$")]
    files.sort()
    books, stamp = [], []
    for f in files:
        p = os.path.join(BOOKS_DIR, f)
        try:
            st = os.stat(p)
            stamp.append((f, int(st.st_mtime), st.st_size))
            books.append(parse_book(p))
        except Exception:
            log("解析失败 " + f + "\n" + traceback.format_exc())
    return books, tuple(stamp)


# ---------------- 页面 ----------------
PAGE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>文档阅读器</title>
<link rel="icon" href="/assets/logo.png">
<style>
:root{
  --paper:#f5f3ee; --card:#fffefb;
  --ink:#191817; --ink-2:#3c3934; --ink-3:#7c7770; --ink-4:#a9a39a;
  --line:#d9d4c8; --line-soft:#eae6dc; --acc:#1f4b57; --hit:#f2e3b6;
}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{
  margin:0; color:var(--ink); background:var(--paper);
  font-family:"Songti SC","Source Han Serif SC","Noto Serif SC","SimSun",serif;
  font-size:16.5px; line-height:2.02; letter-spacing:.012em;
  -webkit-font-smoothing:antialiased;
}
body::before{
  content:""; position:fixed; inset:0; z-index:-2;
  background:url("/assets/wallpaper.jpg") center top / cover no-repeat;
  opacity:.22; filter:grayscale(1) contrast(.94);
}
body::after{
  content:""; position:fixed; inset:0; z-index:-1;
  background:linear-gradient(180deg, rgba(245,243,238,.55), rgba(245,243,238,.78) 45%, rgba(245,243,238,.86));
}
#side{
  position:fixed; left:0; top:0; bottom:0; width:300px; z-index:20;
  display:flex; flex-direction:column;
  background:rgba(252,250,246,.95); backdrop-filter:blur(6px);
  border-right:1px solid var(--line);
  font-family:"PingFang SC","Microsoft YaHei",sans-serif;
}
#brand{display:flex; align-items:center; gap:12px; padding:18px 20px 14px; border-bottom:1px solid var(--line-soft)}
#brand .logo{width:40px; height:40px; border-radius:50%; object-fit:cover; flex:none; border:1px solid var(--line)}
#brand b{display:block; font-size:13.5px; font-weight:600; letter-spacing:.16em}
#brand small{display:block; margin-top:4px; font-size:10px; letter-spacing:.12em; color:var(--ink-4); font-family:"PingFang SC",sans-serif}
#q{
  margin:12px 18px 2px; padding:7px 1px; font-size:12.5px; letter-spacing:.03em;
  border:none; border-bottom:1px solid var(--line); background:transparent;
  color:var(--ink); outline:none; font-family:inherit;
}
#q:focus{border-bottom-color:var(--acc)}
#q::placeholder{color:var(--ink-4); letter-spacing:.04em}
#count{margin:6px 20px 4px; min-height:13px; font-size:10px; letter-spacing:.1em; color:var(--ink-4)}
#hits{max-height:34vh; overflow:auto; padding:0 12px 6px; font-family:"PingFang SC",sans-serif}
#hits::-webkit-scrollbar{width:5px}
#hits::-webkit-scrollbar-thumb{background:#dcd7cb; border-radius:3px}
#hits .hbook{font-size:11px; color:var(--acc); letter-spacing:.05em; margin:7px 0 3px; font-weight:600}
#hits .hrow{
  display:flex; gap:6px; padding:3px 6px; border-radius:2px; cursor:pointer;
  font-size:11.5px; line-height:1.55; color:var(--ink-2);
}
#hits .hrow:hover{background:rgba(31,75,87,.07)}
#hits .hrow .hn{flex:none; min-width:2.6em; color:var(--ink-4); font-variant-numeric:tabular-nums; font-size:10.5px}
#hits .hrow .ht{flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap}
#hits .hrow .hc{flex:none; color:#8a6d3b; font-size:10px}
#tree{overflow:auto; flex:1; padding:0 10px 22px; scrollbar-width:thin}
#tree::-webkit-scrollbar{width:5px}
#tree::-webkit-scrollbar-thumb{background:#dcd7cb; border-radius:3px}
.book{margin:10px 0 2px}
.book>b{
  display:flex; gap:6px; align-items:baseline; padding:8px 10px 6px; cursor:pointer;
  font-size:12.5px; font-weight:600; letter-spacing:.04em; color:var(--ink-2);
  border-top:1px solid var(--line-soft);
}
.book>b .cnt{font-weight:400; font-size:10px; color:var(--ink-4)}
.book>b:hover, .book>b.on{color:var(--acc)}
.book ul{list-style:none; margin:0; padding:0}
.sec{
  display:flex; gap:8px; padding:4px 10px 4px 14px; cursor:pointer;
  font-size:12.5px; line-height:1.65; color:var(--ink-3); letter-spacing:.01em;
}
.sec:hover{background:rgba(31,75,87,.05); color:var(--ink)}
.sec.on{color:var(--acc); background:rgba(31,75,87,.07); box-shadow:inset 2px 0 0 var(--acc)}
.sec .n{flex:none; min-width:2.6em; font-size:10.5px; color:var(--ink-4); letter-spacing:0; font-variant-numeric:tabular-nums}
.sec.on .n{color:var(--acc)}
.sec .t{flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap}
.vol>div.volrow{
  display:flex; gap:6px; align-items:center; padding:5px 8px; cursor:pointer;
  font-size:12px; font-weight:600; color:var(--ink-2); letter-spacing:.03em;
  background:rgba(31,75,87,.045); border-radius:2px; margin:4px 0 2px;
}
.vol>div.volrow:hover{color:var(--acc)}
.vol>div.volrow .car{font-size:8.5px; color:var(--ink-4); transition:transform .18s}
.vol.open>div.volrow .car{transform:rotate(90deg)}
.vol ul.secs{display:none; padding-left:6px}
.vol.open ul.secs{display:block}
#foot{display:flex; gap:8px; padding:10px 16px 12px; border-top:1px solid var(--line-soft)}
#foot button{
  flex:1; padding:8px 0; cursor:pointer; font-family:inherit;
  font-size:10px; letter-spacing:.12em; color:var(--ink-3);
  background:transparent; border:1px solid var(--line); border-radius:2px;
}
#foot button:hover{color:var(--acc); border-color:var(--acc)}
#progress{position:fixed; top:0; left:300px; right:0; height:2px; z-index:25; pointer-events:none}
#progress i{display:block; height:100%; width:0; background:var(--acc); opacity:.5; transition:width .12s linear}
#main{margin-left:300px; padding:0 0 130px}
article{
  max-width:772px; margin:44px auto 0; padding:58px 70px 76px;
  background:var(--card); border:1px solid rgba(60,45,20,.07); border-radius:3px;
  box-shadow:0 1px 1px rgba(60,45,20,.03), 0 26px 60px -28px rgba(60,45,20,.20);
}
.booktitle{margin:0 0 10px; font-size:32px; line-height:1.45; font-weight:700; letter-spacing:.03em; color:var(--ink)}
.booksub{margin:0 0 10px; font-size:14.5px; letter-spacing:.05em; color:var(--ink-3); font-family:"Kaiti SC",KaiTi,serif}
.bookmeta{
  margin:0 0 34px; padding-bottom:22px; border-bottom:1px solid var(--line-soft);
  font-size:10px; letter-spacing:.18em; color:var(--ink-4);
  font-family:"PingFang SC","Microsoft YaHei",sans-serif;
}
h2.s{
  display:flex; gap:8px; align-items:baseline;
  margin:48px 0 18px; padding-bottom:12px; border-bottom:1px solid var(--ink);
  font-size:19.5px; font-weight:700; letter-spacing:.04em; scroll-margin-top:22px;
}
h2.s .n{flex:none; min-width:2.2em; font-size:12.5px; font-weight:600; letter-spacing:0; color:var(--acc); font-family:"PingFang SC",sans-serif}
h3.ss{
  position:relative; margin:30px 0 10px; padding-left:15px;
  font-size:14px; font-weight:600; letter-spacing:.1em; color:var(--ink);
  font-family:"PingFang SC","Microsoft YaHei",sans-serif; scroll-margin-top:22px;
}
h3.ss::before{content:""; position:absolute; left:0; top:.72em; width:7px; height:1px; background:var(--acc)}
p{margin:0 0 14px; text-indent:2em; text-align:justify; text-justify:inter-ideograph}
p.brk{
  margin:28px 0; padding:16px 20px 14px; text-indent:0;
  background:rgba(31,75,87,.045); border-left:2px solid var(--acc);
  color:var(--ink-2); font-family:"Kaiti SC",KaiTi,serif; font-size:15px; line-height:1.95;
}
p.brk b{
  display:block; margin-bottom:3px; color:var(--acc); font-weight:600;
  font-family:"PingFang SC",sans-serif; font-size:10px; letter-spacing:.2em;
}
p.small{font-size:13.5px; color:var(--ink-3); line-height:1.9}
mark{background:var(--hit); color:inherit; padding:0 1px}
.chnav{display:flex; gap:10px; justify-content:center; margin:40px 0 0; font-family:"PingFang SC",sans-serif}
.chnav button{
  padding:8px 18px; font-size:11px; letter-spacing:.1em; cursor:pointer;
  color:var(--ink-3); background:transparent; border:1px solid var(--line); border-radius:2px;
}
.chnav button:hover:not(:disabled){color:var(--acc); border-color:var(--acc)}
.chnav button:disabled{opacity:.35; cursor:default}
.chnav .pos{font-size:10.5px; color:var(--ink-4); align-self:center; letter-spacing:.1em}
.loading,.empty{padding:56px 8px; color:var(--ink-4); font-size:13px; letter-spacing:.06em; font-family:"PingFang SC",sans-serif; line-height:2}
.empty code{background:rgba(31,75,87,.07); padding:1px 5px; border-radius:2px; font-size:12px}
#fab{position:fixed; right:24px; bottom:22px; z-index:30; display:flex; gap:6px; font-family:"PingFang SC",sans-serif}
#fab button{
  padding:7px 11px; font-size:10px; letter-spacing:.1em; cursor:pointer; color:var(--ink-3); font-family:inherit;
  background:rgba(255,254,251,.9); border:1px solid var(--line); border-radius:2px;
}
#fab button:hover{color:var(--acc); border-color:var(--acc)}
#histMask{position:fixed; inset:0; background:rgba(20,25,30,.42); z-index:60; display:none; align-items:flex-start; justify-content:center; padding-top:8vh; font-family:"PingFang SC",sans-serif}
#histMask.on{display:flex}
#histBox{width:min(640px, 92vw); max-height:76vh; background:#fffefb; border-radius:4px; box-shadow:0 30px 80px -30px rgba(0,0,0,.55); display:flex; flex-direction:column; overflow:hidden}
#histHead{display:flex; align-items:center; gap:10px; padding:14px 18px; border-bottom:1px solid var(--line-soft)}
#histHead b{font-size:13px; letter-spacing:.16em; color:var(--ink)}
#histHead .sp{flex:1}
#histHead button{font-size:10.5px; letter-spacing:.1em; padding:5px 10px; cursor:pointer; color:var(--ink-3); background:transparent; border:1px solid var(--line); border-radius:2px; font-family:inherit}
#histHead button:hover{color:var(--acc); border-color:var(--acc)}
#histList{overflow:auto; padding:6px 0 10px}
#histList::-webkit-scrollbar{width:6px}
#histList::-webkit-scrollbar-thumb{background:#dcd7cb; border-radius:3px}
#histList .day{font-size:10px; letter-spacing:.14em; color:var(--ink-4); padding:11px 20px 4px}
#histList .hitem{display:flex; gap:10px; align-items:baseline; padding:7px 20px; cursor:pointer; font-size:12.5px; color:var(--ink-2)}
#histList .hitem:hover{background:rgba(31,75,87,.06)}
#histList .hitem .num{flex:none; min-width:3.2em; color:var(--acc); font-size:10.5px; font-variant-numeric:tabular-nums}
#histList .hitem .ttl{flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap}
#histList .hitem .bk{flex:none; max-width:9em; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; font-size:10px; color:var(--ink-4)}
#histList .hitem .tm{flex:none; font-size:10px; color:var(--ink-4); font-variant-numeric:tabular-nums}
#histList .hempty{padding:38px 20px; font-size:12px; color:var(--ink-4); text-align:center; letter-spacing:.06em; line-height:2}
#toast{
  position:fixed; left:50%; bottom:26px; transform:translateX(-50%) translateY(12px);
  padding:8px 18px; border-radius:2px; font-size:11.5px; letter-spacing:.08em;
  background:#1f4b57; color:#f6f4ef; opacity:0; transition:.28s; pointer-events:none; z-index:40;
  font-family:"PingFang SC",sans-serif;
}
#toast.on{opacity:.94; transform:translateX(-50%) translateY(0)}
@media (max-width:900px){
  #side{width:100%; position:static; border-right:none; border-bottom:1px solid var(--line)}
  #main{margin-left:0; padding:0 12px 80px} #tree{max-height:240px}
  #progress{left:0}
  article{margin:18px 0 0; padding:32px 22px 44px; border-radius:2px}
  .booktitle{font-size:25px}
}
@media print{
  #side,#fab,#toast,#progress,#hits{display:none} #main{margin:0; padding:0}
  body::before,body::after{display:none}
  article{max-width:none; margin:0; padding:0; border:none; box-shadow:none; background:#fff; border-radius:0}
  h2.s{page-break-after:avoid}
}
</style>
</head>
<body>
<nav id="side">
  <div id="brand">
    <img class="logo" src="/assets/logo.png" alt="">
    <div><b>文档阅读器</b><small id="vlabel">正在加载</small></div>
  </div>
  <input id="q" placeholder="检索：关键词 / 书: / 卷: / 章:" autocomplete="off">
  <div id="count"></div>
  <div id="hits"></div>
  <div id="tree"><div class="empty">正在读取书稿…</div></div>
  <div id="foot">
    <button id="histBtn">历史</button>
    <button id="openDir">书稿文件夹</button>
    <button id="rescan">重新扫描</button>
  </div>
</nav>
<div id="progress"><i></i></div>
<div id="main"><article id="art"><div class="loading">正在加载…</div></article></div>
<div id="fab">
  <button id="nextHit">↓ 命中</button>
  <button id="top">顶</button>
</div>
<div id="toast"></div>

<div id="histMask">
  <div id="histBox">
    <div id="histHead">
      <b>阅读历史</b>
      <span class="sp"></span>
      <button id="histClear">清空</button>
      <button id="histClose">关闭</button>
    </div>
    <div id="histList"></div>
  </div>
</div>
<script>
const art = document.getElementById('art');
const tree = document.getElementById('tree');
const q = document.getElementById('q');
const countEl = document.getElementById('count');
const hitsEl = document.getElementById('hits');
const vlabel = document.getElementById('vlabel');
const toastEl = document.getElementById('toast');

const BIG = 120000;          // 超过这个字数，按单章阅读
let DATA = {version:-1, books:[]};
let activeBook = 0, activeSec = 0;
let term = '', scope = '', hits = [], hitIdx = -1;

function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function el(tag, cls, html){ const e=document.createElement(tag); if(cls)e.className=cls; if(html!==undefined)e.innerHTML=html; return e; }
function toast(msg){ toastEl.textContent=msg; toastEl.classList.add('on'); setTimeout(()=>toastEl.classList.remove('on'), 1800); }
function isBig(book){ return (book.chars||0) > BIG; }

/* ---------------- 目录 ---------------- */
function renderTree(){
  tree.innerHTML = '';
  if(!DATA.books.length){
    tree.appendChild(el('div','empty','<b>书稿目录是空的。</b><br>把 .docx / .txt 拖进 <code>书稿</code> 文件夹，这里会自动出现。'));
    return;
  }
  DATA.books.forEach(function(book, bi){
    const wrap = el('div','book');
    const b = el('b');
    b.innerHTML = '<span>'+esc(book.title)+'</span><span class="cnt">'+book.sections.length+' 章</span>';
    b.dataset.b = bi;
    b.onclick = function(){ openBook(bi); };
    wrap.appendChild(b);

    const ul = el('ul');
    let curVol = null, sul = null, volLi = null;
    book.sections.forEach(function(sec, si){
      if(sec.vol && sec.vol !== curVol){
        curVol = sec.vol;
        volLi = el('li','vol');
        const row = el('div','volrow');
        row.innerHTML = '<span class="car">▸</span><span>'+esc(sec.vol)+'</span>';
        const sub = el('ul','secs');
        row.onclick = function(){ volLi.classList.toggle('open'); };
        volLi.appendChild(row); volLi.appendChild(sub);
        ul.appendChild(volLi);
        sul = sub;
      }
      const row = el('div','sec');
      row.id = 'tree-'+bi+'-'+si;
      row.innerHTML = '<span class="n">'+esc(sec.num||'')+'</span><span class="t">'+esc(sec.title)+'</span>';
      row.onclick = function(){ jumpTo(bi, si); };
      (sul || ul).appendChild(row);
    });
    wrap.appendChild(ul);
    tree.appendChild(wrap);
  });
  updateActive();
}

function updateActive(){
  document.querySelectorAll('#tree .sec.on').forEach(function(n){ n.classList.remove('on'); });
  document.querySelectorAll('#tree .book>b.on').forEach(function(n){ n.classList.remove('on'); });
  const bookRow = document.querySelector('#tree .book:nth-child('+(activeBook+1)+')>b');
  if(bookRow) bookRow.classList.add('on');
  const r = document.getElementById('tree-'+activeBook+'-'+activeSec);
  if(r){
    r.classList.add('on');
    const v = r.closest('.vol');
    if(v) v.classList.add('open');
  }
}

/* ---------------- 正文 ---------------- */
function markText(s){
  const t = esc(s);
  if(!term || scope) return t;
  const re = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'), 'gi');
  return t.replace(re, function(m){ return '<mark>'+m+'</mark>'; });
}

function renderBlock(blk){
  if(blk.t === 'h2') return el('h3','ss', esc(blk.x));
  if(blk.t === 'brk') return el('p','brk', '<b>〔断点〕</b>' + esc(blk.x));
  if(blk.t === 'small') return el('p','small', esc(blk.x));
  return el('p', null, markText(blk.x));
}

function renderSec(sec, si){
  const box = el('div','secblock');
  box.id = 'sec-'+activeBook+'-'+si;
  box.appendChild(el('h2','s', '<span class="n">'+esc(sec.num||'')+'</span>'+esc(sec.title)));
  sec.blocks.forEach(function(blk){ box.appendChild(renderBlock(blk)); });
  return box;
}

function renderBody(){
  const book = DATA.books[activeBook];
  if(!book){ art.innerHTML = '<div class="loading">没有可显示的内容。</div>'; return; }
  art.innerHTML = '';
  art.appendChild(el('h1','booktitle', esc(book.title)));
  if(book.subtitle) art.appendChild(el('p','booksub', esc(book.subtitle)));
  const meta = (book.meta ? esc(book.meta)+'　·　' : '') + book.sections.length + ' 章 · '
             + (book.chars||0).toLocaleString() + ' 字';
  art.appendChild(el('p','bookmeta', meta));
  book.intro.forEach(function(blk){ art.appendChild(renderBlock(blk)); });

  if(isBig(book)){
    const sec = book.sections[activeSec] || book.sections[0];
    art.appendChild(renderSec(sec, activeSec));
    const nav = el('div','chnav');
    const prev = el('button', null, '← 上一章');
    const next = el('button', null, '下一章 →');
    prev.disabled = activeSec <= 0;
    next.disabled = activeSec >= book.sections.length-1;
    prev.onclick = function(){ if(activeSec>0){ activeSec--; renderBody(); updateActive(); window.scrollTo({top:0}); } };
    next.onclick = function(){ if(activeSec<book.sections.length-1){ activeSec++; renderBody(); updateActive(); window.scrollTo({top:0}); } };
    nav.appendChild(prev);
    nav.appendChild(el('span','pos', (activeSec+1)+' / '+book.sections.length));
    nav.appendChild(next);
    art.appendChild(nav);
  } else {
    book.sections.forEach(function(sec, si){ art.appendChild(renderSec(sec, si)); });
  }
  recordHist(book, isBig(book) ? book.sections[activeSec] : book.sections[0]);
}

function openBook(bi){
  activeBook = bi; activeSec = 0;
  renderBody(); updateActive();
  window.scrollTo({top:0, behavior:'smooth'});
}

function jumpTo(bi, si){
  const book = DATA.books[bi];
  if(!book) return;
  activeBook = bi;
  if(isBig(book)) activeSec = si;
  renderBody(); updateActive();
  requestAnimationFrame(function(){
    if(isBig(book)){ window.scrollTo({top:0}); return; }
    const target = document.getElementById('sec-'+bi+'-'+si);
    if(target) target.scrollIntoView({behavior:'smooth', block:'start'});
  });
}

/* ---------------- 阅读历史 ---------------- */
const HKEY = 'reader.history.v1';

function loadHist(){
  try{ return JSON.parse(localStorage.getItem(HKEY) || '[]') || []; }catch(e){ return []; }
}
function saveHist(h){
  try{ localStorage.setItem(HKEY, JSON.stringify(h)); }catch(e){}
}
function recordHist(book, sec){
  if(!book || !sec) return;
  let h = loadHist().filter(function(r){
    return !(r.bt === book.title && r.sn === (sec.num||'') && r.st === sec.title);
  });
  h.unshift({bt: book.title, sn: sec.num||'', st: sec.title, ts: Date.now()});
  saveHist(h.slice(0, 200));
}
function resolveHist(r){
  const bi = DATA.books.findIndex(function(b){ return b.title === r.bt; });
  if(bi < 0) return null;
  const book = DATA.books[bi];
  let si = book.sections.findIndex(function(s){ return (s.num||'') === r.sn && s.title === r.st; });
  if(si < 0) si = book.sections.findIndex(function(s){ return (s.num||'') === r.sn; });
  if(si < 0) return null;
  return {bi: bi, si: si};
}
function dayLabel(d){
  const t = new Date(); const today = new Date(t.getFullYear(), t.getMonth(), t.getDate()).getTime();
  const y = new Date(today - 86400000).getTime();
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  if(x === today) return '今天';
  if(x === y) return '昨天';
  return (d.getMonth()+1) + ' 月 ' + d.getDate() + ' 日';
}
function timeLabel(d){
  const hh = ('0'+d.getHours()).slice(-2), mm = ('0'+d.getMinutes()).slice(-2);
  return hh + ':' + mm;
}
function renderHist(){
  const list = document.getElementById('histList');
  list.innerHTML = '';
  const h = loadHist();
  if(!h.length){
    list.appendChild(el('div','hempty','还没有阅读记录。<br>打开任意一章，这里会自动记下来。'));
    return;
  }
  let lastDay = '';
  h.forEach(function(r){
    const d = new Date(r.ts);
    const day = dayLabel(d);
    if(day !== lastDay){ lastDay = day; list.appendChild(el('div','day', day)); }
    const row = el('div','hitem');
    row.innerHTML = '<span class="num">'+esc(r.sn||'·')+'</span>'
                  + '<span class="ttl">'+esc(r.st)+'</span>'
                  + '<span class="bk">'+esc(r.bt)+'</span>'
                  + '<span class="tm">'+timeLabel(d)+'</span>';
    row.title = r.bt + ' · ' + (r.sn ? r.sn + ' ' : '') + r.st;
    row.onclick = function(){
      const pos = resolveHist(r);
      if(!pos){ toast('这一章已不在书稿里了'); return; }
      closeHist(); jumpTo(pos.bi, pos.si);
    };
    list.appendChild(row);
  });
}
function openHist(){ renderHist(); document.getElementById('histMask').classList.add('on'); }
function closeHist(){ document.getElementById('histMask').classList.remove('on'); }

/* ---------------- 检索 ---------------- */
function countIn(text, t){
  if(!t) return 0;
  let n = 0, i = 0;
  const low = text.toLowerCase();
  while((i = low.indexOf(t, i)) !== -1){ n++; i += t.length; }
  return n;
}

function doSearch(){
  term = q.value.trim();
  scope = '';
  const m = term.match(/^(书|卷|章)\s*[:：]\s*/);
  if(m){ scope = m[1]; term = term.slice(m[0].length).trim(); }
  hits = []; hitIdx = -1;

  if(!term){
    hitsEl.innerHTML = ''; countEl.textContent = '';
    renderBody(); return;
  }
  const t = term.toLowerCase();
  let total = 0;

  DATA.books.forEach(function(book, bi){
    if(scope === '书'){
      if(book.title.toLowerCase().indexOf(t) !== -1){
        hits.push({b:bi, si:-1, n:book.sections.length, kind:'book'});
        total++;
      }
      return;
    }
    let lastVol = null;
    book.sections.forEach(function(sec, si){
      if(scope === '卷'){
        if(sec.vol && sec.vol.toLowerCase().indexOf(t) !== -1 && sec.vol !== lastVol){
          lastVol = sec.vol;
          hits.push({b:bi, si:si, n:0, kind:'vol'});
          total++;
        }
        return;
      }
      if(scope === '章'){
        if(sec.title.toLowerCase().indexOf(t) !== -1){
          hits.push({b:bi, si:si, n:0, kind:'sec'});
          total++;
        }
        return;
      }
      let n = sec.title.toLowerCase().indexOf(t) !== -1 ? 1 : 0;
      let body = '';
      for(let i=0;i<sec.blocks.length;i++) body += sec.blocks[i].x + '\n';
      n += countIn(body.toLowerCase(), t);
      if(n > 0){ hits.push({b:bi, si:si, n:n, kind:'sec'}); total += n; }
    });
  });

  renderHits(total);
  renderBody();
}

function renderHits(total){
  hitsEl.innerHTML = '';
  if(!hits.length){ countEl.textContent = '无匹配'; return; }
  countEl.textContent = '命中 ' + total + ' 处 · ' + hits.length + ' 条';
  let lastBook = -1, shown = 0;
  hits.forEach(function(h){
    if(shown >= 80) return;
    const book = DATA.books[h.b];
    if(h.b !== lastBook){
      lastBook = h.b;
      hitsEl.appendChild(el('div','hbook', esc(book.title)));
    }
    const row = el('div','hrow');
    let num = '', title = '';
    if(h.kind === 'book'){ num = '书'; title = book.title; }
    else {
      const sec = book.sections[h.si];
      num = sec.num || '';
      title = (h.kind === 'vol') ? sec.vol : sec.title;
    }
    row.innerHTML = '<span class="hn">'+esc(num)+'</span><span class="ht">'+esc(title)+'</span>'
                  + (h.n > 1 ? '<span class="hc">'+h.n+' 处</span>' : '');
    row.onclick = function(){ jumpTo(h.b, Math.max(h.si, 0)); };
    hitsEl.appendChild(row);
    shown++;
  });
  if(hits.length > shown) hitsEl.appendChild(el('div','hbook', '…… 还有 ' + (hits.length-shown) + ' 条'));
}

function nextHit(){
  if(!hits.length) return;
  hitIdx = (hitIdx + 1) % hits.length;
  const h = hits[hitIdx];
  jumpTo(h.b, Math.max(h.si, 0));
}

let timer = null;
q.addEventListener('input', function(){ clearTimeout(timer); timer = setTimeout(doSearch, 250); });
q.addEventListener('keydown', function(e){
  if(e.key === 'Enter'){ e.preventDefault(); nextHit(); }
  if(e.key === 'Escape'){ q.value=''; clearTimeout(timer); doSearch(); q.blur(); }
});
document.getElementById('histBtn').onclick = openHist;
document.getElementById('histClose').onclick = closeHist;
document.getElementById('histMask').onclick = function(e){ if(e.target.id === 'histMask') closeHist(); };
document.getElementById('histClear').onclick = function(){
  if(!loadHist().length) return;
  if(confirm('清空全部阅读历史？')){ saveHist([]); renderHist(); toast('历史已清空'); }
};
document.getElementById('nextHit').onclick = nextHit;
document.getElementById('top').onclick = function(){ window.scrollTo({top:0, behavior:'smooth'}); };
document.addEventListener('keydown', function(e){
  if(e.key === 'Escape' && document.getElementById('histMask').classList.contains('on')){
    closeHist(); return;
  }
  if(e.key === '/' && document.activeElement !== q){ e.preventDefault(); q.focus(); q.select(); }
});

/* ---------------- 数据 ---------------- */
function apply(d, first){
  DATA = d;
  if(activeBook >= DATA.books.length) activeBook = 0;
  const book = DATA.books[activeBook] || {sections:[]};
  if(activeSec >= book.sections.length) activeSec = 0;
  renderTree();
  renderBody();
  vlabel.textContent = DATA.books.length + ' 部 · 版本 ' + DATA.version;
  const iq = new URLSearchParams(location.search).get('q');
  if(iq && !q.value) q.value = iq;
  if(q.value.trim()) doSearch();
  if(!first) toast('已载入新内容 · 版本 ' + DATA.version);
}

function poll(){
  fetch('/api/data?since=' + DATA.version, {cache:'no-store'})
    .then(function(r){ return r.json(); })
    .then(function(d){
      if(d.unchanged) return;
      apply(d, DATA.version < 0);
    })
    .catch(function(){})
    .then(function(){ setTimeout(poll, 3000); });
}

document.getElementById('openDir').onclick = function(){ fetch('/api/open-folder').catch(function(){}); };
document.getElementById('rescan').onclick = function(){ fetch('/api/rescan').then(function(){ toast('已开始扫描'); }).catch(function(){}); };

const progBar = document.querySelector('#progress i');
function tickProgress(){
  const h = document.documentElement.scrollHeight - window.innerHeight;
  progBar.style.width = (h > 0 ? Math.min(100, window.scrollY / h * 100) : 0) + '%';
}
window.addEventListener('scroll', tickProgress, {passive:true});
window.addEventListener('resize', tickProgress);
tickProgress();

poll();
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            self.wfile.write(data)
        except Exception:
            pass

    def do_GET(self):
        u = urlparse(self.path)
        path = u.path
        if path in ("/", "/index.html"):
            self._send(200, PAGE, "text/html; charset=utf-8")
        elif path == "/api/data":
            qs = parse_qs(u.query)
            since = qs.get("since", [""])[0]
            with LOCK:
                v = DATA["version"]
                if since.isdigit() and int(since) == v:
                    self._send(200, json.dumps({"version": v, "unchanged": True}))
                    return
                if JSON_CACHE["v"] != v:
                    JSON_CACHE["s"] = json.dumps(DATA, ensure_ascii=False)
                    JSON_CACHE["v"] = v
                payload = JSON_CACHE["s"]
            self._send(200, payload)
        elif path == "/api/health":
            with LOCK:
                v = DATA["version"]
                n = len(DATA["books"])
            self._send(200, json.dumps({"ok": True, "port": PORT, "version": v, "books": n},
                                       ensure_ascii=False))
        elif path == "/api/open-folder":
            try:
                os.startfile(BOOKS_DIR)
                self._send(200, '{"ok":true}')
            except Exception:
                self._send(500, '{"ok":false}')
        elif path == "/api/rescan":
            PARSE_CACHE.clear()
            threading.Thread(target=_force_scan, daemon=True).start()
            self._send(200, '{"ok":true}')
        elif path.startswith("/assets/"):
            name = os.path.basename(path)
            fp = os.path.join(BASE, "assets", name)
            if os.path.isfile(fp):
                ctype = "image/jpeg" if name.lower().endswith((".jpg", ".jpeg")) else "image/png"
                with open(fp, "rb") as f:
                    self._send(200, f.read(), ctype)
            else:
                self._send(404, "not found", "text/plain; charset=utf-8")
        else:
            self._send(404, "not found", "text/plain; charset=utf-8")


_LAST_STAMP = None


def _force_scan():
    global _LAST_STAMP
    _LAST_STAMP = None


def watcher_loop():
    global _LAST_STAMP
    while True:
        try:
            books, stamp = scan_books()
            if stamp != _LAST_STAMP:
                with LOCK:
                    DATA["books"] = books
                    DATA["version"] += 1
                    v = DATA["version"]
                _LAST_STAMP = stamp
                log("已加载 %d 部，版本 %d" % (len(books), v))
        except Exception:
            log("扫描出错\n" + traceback.format_exc())
        time.sleep(2)


class V6Server(ThreadingHTTPServer):
    address_family = socket.AF_INET6


def main():
    os.makedirs(BOOKS_DIR, exist_ok=True)
    log("文档阅读器启动，端口 %d，书稿目录 %s" % (PORT, BOOKS_DIR))

    servers = []
    # IPv4 回环：http://127.0.0.1:8770/
    try:
        servers.append(ThreadingHTTPServer(("127.0.0.1", PORT), Handler))
    except OSError as e:
        log("IPv4 绑定失败：%s" % e)
    # IPv6 回环：http://[::1]:8770/ 与 http://localhost:8770/
    try:
        servers.append(V6Server(("::1", PORT), Handler))
    except OSError as e:
        log("IPv6 绑定失败（可忽略）：%s" % e)

    if not servers:
        log("端口 %d 无法绑定，可能已经在运行，直接退出。" % PORT)
        return
    log("监听地址：%s" % ", ".join(
        "%s:%d" % (s.server_address[0], s.server_address[1]) for s in servers))

    threading.Thread(target=watcher_loop, daemon=True).start()
    for s in servers[1:]:
        threading.Thread(target=s.serve_forever, daemon=True).start()
    try:
        servers[0].serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
