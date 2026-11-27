# -*- coding: utf-8 -*-
"""文档阅读器：盯着“书稿”目录，拖进 docx 就自动解析并刷新页面。

- 本地 HTTP 服务（127.0.0.1:8770），浏览器打开即用，不需要联网
- 目录里任何 .docx 的新增/修改都会在 2 秒内被捕获，页面自动更新
- 解析标题（样式标题 / 加粗+下边框）、小标题、断点块
"""
import json
import os
import re
import sys
import threading
import time
import traceback
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse

from docx import Document
from docx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
BOOKS_DIR = os.path.join(BASE, "书稿")
PORT = int(os.environ.get("READER_PORT", "8770"))
LOG_PATH = os.path.join(BASE, "运行日志.txt")

DATA = {"version": 0, "books": []}
LOCK = threading.Lock()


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
            "intro": [], "sections": [], "chars": 0}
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
            cur = {"num": num, "title": title, "blocks": []}
            book["sections"].append(cur)
            continue
        blk = {"t": k if k in ("h2", "brk", "small") else "p", "x": t}
        (book["intro"] if cur is None else cur["blocks"]).append(blk)

    if not book["title"]:
        book["title"] = os.path.splitext(book["name"])[0]
    if not book["sections"]:
        book["sections"].append({"num": "", "title": "全文", "blocks": book["intro"]})
        book["intro"] = []
    return book


def scan_books():
    if not os.path.isdir(BOOKS_DIR):
        os.makedirs(BOOKS_DIR, exist_ok=True)
    files = [f for f in os.listdir(BOOKS_DIR) if f.lower().endswith(".docx") and not f.startswith("~$")]
    files.sort()
    books, stamp = [], []
    for f in files:
        p = os.path.join(BOOKS_DIR, f)
        try:
            st = os.stat(p)
            stamp.append((f, int(st.st_mtime), st.st_size))
            books.append(parse_docx(p))
        except Exception:
            log("解析失败 " + f + "\n" + traceback.format_exc())
    return books, tuple(stamp)


def watcher():
    last = None
    while True:
        try:
            books, stamp = scan_books()
            if stamp != last:
                with LOCK:
                    DATA["books"] = books
                    DATA["version"] += 1
                last = stamp
                log("已加载 %d 篇，版本 %d" % (len(books), DATA["version"]))
        except Exception:
            log("扫描出错\n" + traceback.format_exc())
        time.sleep(2)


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
/* 目录 */
#side{
  position:fixed; left:0; top:0; bottom:0; width:296px; z-index:20;
  display:flex; flex-direction:column;
  background:rgba(252,250,246,.93); backdrop-filter:blur(6px);
  border-right:1px solid var(--line);
  font-family:"PingFang SC","Microsoft YaHei",sans-serif;
}
#brand{display:flex; align-items:center; gap:12px; padding:20px 20px 16px; border-bottom:1px solid var(--line-soft)}
#brand .logo{width:40px; height:40px; border-radius:50%; object-fit:cover; flex:none; border:1px solid var(--line)}
#brand b{display:block; font-size:13.5px; font-weight:600; letter-spacing:.16em}
#brand small{display:block; margin-top:4px; font-size:10px; letter-spacing:.14em; color:var(--ink-4); font-family:"PingFang SC",sans-serif}
#q{
  margin:14px 18px 2px; padding:7px 1px; font-size:12.5px; letter-spacing:.03em;
  border:none; border-bottom:1px solid var(--line); background:transparent;
  color:var(--ink); outline:none; font-family:inherit;
}
#q:focus{border-bottom-color:var(--acc)}
#q::placeholder{color:var(--ink-4); letter-spacing:.06em}
#count{margin:8px 20px 10px; min-height:13px; font-size:10px; letter-spacing:.12em; color:var(--ink-4)}
#tree{overflow:auto; flex:1; padding:0 10px 22px; scrollbar-width:thin}
#tree::-webkit-scrollbar{width:5px}
#tree::-webkit-scrollbar-thumb{background:#dcd7cb; border-radius:3px}
.book{margin:12px 0 2px}
.book>b{
  display:block; padding:9px 10px 7px; cursor:pointer;
  font-size:12.5px; font-weight:600; letter-spacing:.05em; color:var(--ink-2);
  border-top:1px solid var(--line-soft);
}
.book>b:hover{color:var(--acc)}
.book ul{list-style:none; margin:0; padding:0}
.sec{
  display:flex; gap:8px; padding:5px 10px 5px 14px; cursor:pointer;
  font-size:12.5px; line-height:1.7; color:var(--ink-3); letter-spacing:.01em;
}
.sec:hover{background:rgba(31,75,87,.05); color:var(--ink)}
.sec.on{color:var(--acc); background:rgba(31,75,87,.07); box-shadow:inset 2px 0 0 var(--acc)}
.sec .n{flex:none; min-width:1.5em; font-size:10.5px; color:var(--ink-4); letter-spacing:0; font-variant-numeric:tabular-nums}
.sec.on .n{color:var(--acc)}
.sec .t{flex:1}
.sec .car{flex:none; width:11px; text-align:center; font-size:8.5px; color:var(--ink-4); transition:transform .18s}
.sec.open .car{transform:rotate(90deg)}
.book ul.subs{list-style:none; margin:0; padding:0 0 6px 34px; display:none}
.book ul.subs.open{display:block}
.subs li{padding:3px 8px; font-size:11.5px; line-height:1.7; color:var(--ink-3); cursor:pointer; border-left:1px solid transparent}
.subs li:hover{color:var(--ink-2); border-left-color:var(--line)}
.subs li.on{color:var(--acc); border-left-color:var(--acc)}
#foot{display:flex; gap:8px; padding:12px 16px 14px; border-top:1px solid var(--line-soft)}
#foot button{
  flex:1; padding:8px 0; cursor:pointer; font-family:inherit;
  font-size:10px; letter-spacing:.14em; color:var(--ink-3);
  background:transparent; border:1px solid var(--line); border-radius:2px;
}
#foot button:hover{color:var(--acc); border-color:var(--acc)}
/* 正文 */
#progress{position:fixed; top:0; left:296px; right:0; height:2px; z-index:25; pointer-events:none}
#progress i{display:block; height:100%; width:0; background:var(--acc); opacity:.5; transition:width .12s linear}
#main{margin-left:296px; padding:0 0 130px}
article{
  max-width:772px; margin:44px auto 0; padding:58px 70px 76px;
  background:var(--card); border:1px solid rgba(60,45,20,.07); border-radius:3px;
  box-shadow:0 1px 1px rgba(60,45,20,.03), 0 26px 60px -28px rgba(60,45,20,.20);
}
.booktitle{margin:0 0 10px; font-size:32px; line-height:1.45; font-weight:700; letter-spacing:.03em; color:var(--ink)}
.booksub{margin:0 0 10px; font-size:14.5px; letter-spacing:.05em; color:var(--ink-3); font-family:"Kaiti SC",KaiTi,serif}
.bookmeta{
  margin:0 0 44px; padding-bottom:26px; border-bottom:1px solid var(--line-soft);
  font-size:10px; letter-spacing:.18em; color:var(--ink-4);
  font-family:"PingFang SC","Microsoft YaHei",sans-serif;
}
h2.s{
  display:flex; gap:8px; align-items:baseline;
  margin:54px 0 20px; padding-bottom:12px; border-bottom:1px solid var(--ink);
  font-size:19.5px; font-weight:700; letter-spacing:.04em; scroll-margin-top:22px;
}
h2.s .n{flex:none; min-width:1.9em; font-size:12.5px; font-weight:600; letter-spacing:0; color:var(--acc); font-family:"PingFang SC",sans-serif}
h3.ss{
  position:relative; margin:32px 0 10px; padding-left:15px;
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
.secblock.hit h2.s .n{color:#8a6d3b}
.loading,.empty{padding:56px 8px; color:var(--ink-4); font-size:13px; letter-spacing:.06em; font-family:"PingFang SC",sans-serif; line-height:2}
.empty code{background:rgba(31,75,87,.07); padding:1px 5px; border-radius:2px; font-size:12px}
/* 右下 */
#fab{position:fixed; right:24px; bottom:22px; z-index:30; display:flex; gap:6px; font-family:"PingFang SC",sans-serif}
#fab button{
  padding:7px 11px; font-size:10px; letter-spacing:.1em; cursor:pointer; color:var(--ink-3); font-family:inherit;
  background:rgba(255,254,251,.9); border:1px solid var(--line); border-radius:2px;
}
#fab button:hover{color:var(--acc); border-color:var(--acc)}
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
  #side,#fab,#toast,#progress{display:none} #main{margin:0; padding:0}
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
  <input id="q" placeholder="检索全文（/ 聚焦，Esc 清空）" autocomplete="off">
  <div id="count"></div>
  <div id="tree"><div class="empty">正在读取书稿…</div></div>
  <div id="foot">
    <button id="openDir">打开书稿文件夹</button>
    <button id="rescan">重新扫描</button>
  </div>
</nav>
<div id="progress"><i></i></div>
<div id="main"><article id="art"><div class="loading">正在加载…</div></article></div>
<div id="fab">
  <button id="prevHit">↑ 命中</button>
  <button id="nextHit">↓ 命中</button>
  <button id="top">顶</button>
</div>
<div id="toast"></div>
<script>
const art = document.getElementById('art');
const tree = document.getElementById('tree');
const q = document.getElementById('q');
const countEl = document.getElementById('count');
const vlabel = document.getElementById('vlabel');
const toastEl = document.getElementById('toast');

let CURRENT = {version: -1, books: []};
let allLi = [], allSubs = [], secBlocks = [], obs = null;
let currentId = null, lastScroll = 0;

function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function el(tag, cls, html){ const e=document.createElement(tag); if(cls)e.className=cls; if(html!==undefined)e.innerHTML=html; return e; }
function toast(msg){ toastEl.textContent=msg; toastEl.classList.add('on'); setTimeout(()=>toastEl.classList.remove('on'), 1800); }

function render(books){
  art.innerHTML = ''; tree.innerHTML = '';
  if(!books.length){
    tree.appendChild(el('div','empty','<b>书稿目录是空的。</b><br>把 .docx 拖进 <code>书稿</code> 文件夹，这里会自动出现。'));
    art.appendChild(el('div','loading','把 Word 文档拖进「书稿」文件夹即可阅读。'));
    return;
  }
  let secIndex = 0;
  books.forEach(function(book, bi){
    // 目录
    const wrap = el('div','book');
    const b = el('b', null, '<span>' + esc(book.title) + '</span>');
    b.onclick = function(){ const t = document.getElementById('book-' + bi); if(t) t.scrollIntoView({behavior:'smooth', block:'start'}); };
    wrap.appendChild(b);
    const ul = el('ul');

    // 正文
    const holder = el('div');
    holder.id = 'book-' + bi;
    const h1 = el('h1','booktitle', esc(book.title));
    holder.appendChild(h1);
    if(book.subtitle) holder.appendChild(el('p','booksub', esc(book.subtitle)));
    if(book.meta) holder.appendChild(el('p','bookmeta', esc(book.meta)));
    book.intro.forEach(function(blk){ holder.appendChild(renderBlock(blk)); });

    book.sections.forEach(function(sec){
      const id = 'sec-' + (++secIndex);
      const subs = sec.blocks.filter(function(x){ return x.t === 'h2'; });

      const row = el('div','sec' + (subs.length ? ' hasSub' : ''));
      row.dataset.id = id;
      row.appendChild(el('span','n', esc(sec.num || '')));
      row.appendChild(el('span','t', esc(sec.title)));
      if(subs.length) row.appendChild(el('span','car','▸'));
      row.onclick = function(e){
        if(subs.length && e.target.classList.contains('car')){ toggleSubs(id); return; }
        jump(id);
        if(subs.length) toggleSubs(id, true);
      };
      ul.appendChild(row);

      if(subs.length){
        const sul = el('ul','subs open');
        sul.id = 'subs-' + id;
        row.classList.add('open');
        subs.forEach(function(sb, si){
          const sid = id + '-sub-' + si;
          const li = el('li', null, esc(sb.x));
          li.dataset.id = sid;
          li.onclick = function(e){ e.stopPropagation(); jump(sid); };
          sul.appendChild(li);
        });
        ul.appendChild(sul);
      }

      const box = el('div','secblock');
      box.id = id;
      box.appendChild(el('h2','s', (sec.num ? '<span class="n">'+esc(sec.num)+'、</span>' : '') + esc(sec.title)));
      sec.blocks.forEach(function(blk, bi2){ box.appendChild(renderBlock(blk, id + '-sub-')); });
      holder.appendChild(box);
    });

    // 给小标题块补 id
    Array.prototype.forEach.call(holder.querySelectorAll('h3.ss'), function(node, i){
      const secId = node.closest('.secblock').id;
      node.id = secId + '-sub-' + i;
    });

    wrap.appendChild(ul);
    tree.appendChild(wrap);
    art.appendChild(holder);
    art.appendChild(el('div', null, '<hr style="border:none;border-top:1px solid rgba(120,180,200,.22);margin:66px 0 0">'));
  });

  allLi = Array.prototype.slice.call(tree.querySelectorAll('.sec'));
  allSubs = Array.prototype.slice.call(tree.querySelectorAll('.subs li'));
  secBlocks = Array.prototype.slice.call(art.querySelectorAll('.secblock'));
  bindObserver();
}

function renderBlock(blk){
  if(blk.t === 'h2') return el('h3','ss', esc(blk.x));
  if(blk.t === 'brk') return el('p','brk', '<b>〔断点〕</b>' + esc(blk.x));
  if(blk.t === 'small') return el('p','small', esc(blk.x));
  return el('p', null, esc(blk.x));
}

function toggleSubs(id, force){
  const row = allLi.find(function(x){ return x.dataset.id === id; });
  const sul = document.getElementById('subs-' + id);
  if(!sul) return;
  const open = force === true ? true : !sul.classList.contains('open');
  sul.classList.toggle('open', open);
  if(row) row.classList.toggle('open', open);
}

function jump(id){
  const e = document.getElementById(id);
  if(e) e.scrollIntoView({behavior:'smooth', block:'start'});
}

function bindObserver(){
  if(obs) obs.disconnect();
  obs = new IntersectionObserver(function(ents){
    ents.forEach(function(en){
      if(!en.isIntersecting) return;
      currentId = en.target.id;
      allLi.forEach(function(li){ li.classList.toggle('on', li.dataset.id === currentId); });
      allSubs.forEach(function(li){ li.classList.toggle('on', li.dataset.id === currentId); });
    });
  }, {rootMargin:'-12% 0px -72% 0px', threshold:0});
  secBlocks.forEach(function(s){ obs.observe(s); });
  art.querySelectorAll('h3.ss').forEach(function(h){ obs.observe(h); });
}

// ---------- 检索 ----------
let rawText = [], hits = [], hitIdx = -1;

function snapshotText(){
  rawText = [];
  art.querySelectorAll('p, h3.ss, h2.s').forEach(function(n){ rawText.push([n, n.innerHTML]); });
}
function clearMarks(){
  rawText.forEach(function(x){ x[0].innerHTML = x[1]; });
  secBlocks.forEach(function(s){ s.classList.remove('hit'); });
  allLi.forEach(function(li){ li.classList.remove('hide'); });
  hits = []; hitIdx = -1;
}
function runSearch(){
  const term = q.value.trim();
  clearMarks();
  if(!term){ countEl.textContent = ''; return; }
  const re = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  let total = 0;
  rawText.forEach(function(pair){
    const node = pair[0], src = pair[1];
    re.lastIndex = 0;
    if(!re.test(src)) return;
    re.lastIndex = 0;
    total += (src.match(re) || []).length;
    node.innerHTML = src.replace(re, function(m){ return '<mark>' + m + '</mark>'; });
    const sb = node.closest('.secblock');
    if(sb) sb.classList.add('hit');
  });
  allLi.forEach(function(li){
    const sec = document.getElementById(li.dataset.id);
    li.classList.toggle('hide', !(sec && sec.classList.contains('hit')));
    const sul = document.getElementById('subs-' + li.dataset.id);
    if(sul && sec && sec.classList.contains('hit')){ sul.classList.add('open'); li.classList.add('open'); }
  });
  hits = Array.prototype.slice.call(art.querySelectorAll('mark'));
  const nsec = art.querySelectorAll('.secblock.hit').length;
  countEl.textContent = total ? ('命中 ' + total + ' 处 · ' + nsec + ' 节') : '无匹配';
  hitIdx = -1;
  if(hits.length) nextHit(1);
}
function nextHit(dir){
  if(!hits.length) return;
  hitIdx = (hitIdx + dir + hits.length) % hits.length;
  hits[hitIdx].scrollIntoView({behavior:'smooth', block:'center'});
}
let timer = null;
q.addEventListener('input', function(){ clearTimeout(timer); timer = setTimeout(runSearch, 150); });
q.addEventListener('keydown', function(e){
  if(e.key === 'Enter'){ e.preventDefault(); nextHit(e.shiftKey ? -1 : 1); }
  if(e.key === 'Escape'){ q.value=''; clearMarks(); countEl.textContent=''; q.blur(); }
});
document.getElementById('nextHit').onclick = function(){ nextHit(1); };
document.getElementById('prevHit').onclick = function(){ nextHit(-1); };
document.getElementById('top').onclick = function(){ window.scrollTo({top:0, behavior:'smooth'}); };
document.addEventListener('keydown', function(e){
  if(e.key === '/' && document.activeElement !== q){ e.preventDefault(); q.focus(); q.select(); }
});

// ---------- 数据与自动刷新 ----------
function apply(data, keep){
  const anchor = keep ? currentId : null;
  CURRENT = data;
  render(data.books);
  snapshotText();
  vlabel.textContent = data.books.length + ' 篇 · 版本 ' + data.version;
  const iq = new URLSearchParams(location.search).get('q');
  if(iq && !q.value) q.value = iq;
  if(q.value.trim()) runSearch();
  if(anchor){
    const t = document.getElementById(anchor);
    if(t) t.scrollIntoView({block:'start'});
  }
}

function poll(){
  fetch('/api/data', {cache:'no-store'})
    .then(function(r){ return r.json(); })
    .then(function(d){
      if(d.version !== CURRENT.version){
        const isFirst = CURRENT.version < 0;
        apply(d, !isFirst);
        if(!isFirst) toast('已载入新内容 · 版本 ' + d.version);
      }
    })
    .catch(function(){})
    .then(function(){ setTimeout(poll, 2000); });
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
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self._send(200, PAGE, "text/html; charset=utf-8")
        elif path == "/api/data":
            with LOCK:
                payload = json.dumps(DATA, ensure_ascii=False)
            self._send(200, payload)
        elif path == "/api/open-folder":
            try:
                os.startfile(BOOKS_DIR)
                self._send(200, '{"ok":true}')
            except Exception:
                self._send(500, '{"ok":false}')
        elif path == "/api/rescan":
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


def _force_scan():
    global _LAST_STAMP
    _LAST_STAMP = None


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
                log("已加载 %d 篇，版本 %d" % (len(books), v))
        except Exception:
            log("扫描出错\n" + traceback.format_exc())
        time.sleep(2)


def main():
    os.makedirs(BOOKS_DIR, exist_ok=True)
    log("文档阅读器启动，端口 %d，书稿目录 %s" % (PORT, BOOKS_DIR))
    try:
        httpd = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError:
        log("端口 %d 已被占用，可能已经在运行，直接退出。" % PORT)
        return
    threading.Thread(target=watcher_loop, daemon=True).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
