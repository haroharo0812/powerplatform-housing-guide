# -*- coding: utf-8 -*-
"""
調査報告書 HTML -> 中間 JSON 変換
  powerplatform-housing-guide の main.html / integration.html を解析し、
  Word 生成スクリプト(json2docx.js)が読む中間表現へ変換する。

出力ブロック種別:
  h1/h2/h3   見出し(HTML の h2/h3/h4 に対応)
  p          段落
  ul / ol    箇条書き / 番号付き箇条書き
  steps      手順(ol.steps)
  table      表
  box        留意事項ボックス(div.box.note/warn/ng/ok)
  pre        コード/設定例
  cards      カード(div.cards > div.card)
  legend     凡例(div.legend)
  srclist    出典リスト(ul.src)
"""
import json
import re
import sys
import io
from html.parser import HTMLParser

VOID = {"br", "img", "hr", "meta", "link", "input", "col"}
SKIP_TREE = {"script", "style", "nav", "header"}


class Node:
    __slots__ = ("tag", "attrs", "children", "parent", "text")

    def __init__(self, tag, attrs=None, parent=None):
        self.tag = tag
        self.attrs = attrs or {}
        self.children = []
        self.parent = parent
        self.text = None

    def cls(self):
        return (self.attrs.get("class") or "").split()

    def has_cls(self, c):
        return c in self.cls()


class TreeBuilder(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = Node("#root")
        self.cur = self.root

    def handle_starttag(self, tag, attrs):
        node = Node(tag, dict(attrs), self.cur)
        self.cur.children.append(node)
        if tag not in VOID:
            self.cur = node

    def handle_startendtag(self, tag, attrs):
        node = Node(tag, dict(attrs), self.cur)
        self.cur.children.append(node)

    def handle_endtag(self, tag):
        if tag in VOID:
            return
        n = self.cur
        while n is not None and n.tag != tag:
            n = n.parent
        if n is not None and n.parent is not None:
            self.cur = n.parent

    def handle_data(self, data):
        if data.strip() == "" and "\n" in data:
            # 要素間の整形用改行は捨てる。ただし <pre> 内は保持
            p = self.cur
            inside_pre = False
            while p is not None:
                if p.tag == "pre":
                    inside_pre = True
                    break
                p = p.parent
            if not inside_pre:
                return
        node = Node("#text", {}, self.cur)
        node.text = data
        self.cur.children.append(node)


# ---------------------------------------------------------------- inline runs
TAG_LABEL = {"fact": "確定", "guess": "推測", "unk": "未確認"}


def inline_runs(node, state=None):
    """インライン要素を run の配列へ。state は {b, code, href, tagkind}"""
    state = state or {}
    out = []
    for ch in node.children:
        if ch.tag == "#text":
            t = ch.text
            if t is None:
                continue
            t = t.replace(" ", " ")
            if not state.get("pre"):
                t = re.sub(r"[ \t]*\n[ \t]*", "", t)
            if t == "":
                continue
            r = {"text": t}
            if state.get("b"):
                r["b"] = True
            if state.get("code"):
                r["code"] = True
            if state.get("href"):
                r["href"] = state["href"]
            if state.get("tagkind"):
                r["tagkind"] = state["tagkind"]
            out.append(r)
        elif ch.tag == "br":
            out.append({"break": True})
        elif ch.tag in ("strong", "b"):
            s = dict(state)
            s["b"] = True
            out.extend(inline_runs(ch, s))
        elif ch.tag in ("em", "i"):
            s = dict(state)
            s["i"] = True
            out.extend(inline_runs(ch, s))
        elif ch.tag == "code":
            s = dict(state)
            s["code"] = True
            out.extend(inline_runs(ch, s))
        elif ch.tag == "a":
            s = dict(state)
            href = ch.attrs.get("href", "")
            if href.startswith("http"):
                s["href"] = href
            out.extend(inline_runs(ch, s))
        elif ch.tag == "span":
            kind = None
            for c in ch.cls():
                if c in TAG_LABEL:
                    kind = c
            s = dict(state)
            if kind:
                s["tagkind"] = kind
            if ch.has_cls("t"):
                s["b"] = True
            out.extend(inline_runs(ch, s))
        else:
            out.extend(inline_runs(ch, dict(state)))
    return out


def runs_text(runs):
    return "".join(r.get("text", "") for r in runs)


def clean_runs(runs):
    """タグ span を 【確定】 形式に整え、空 run を落とす"""
    out = []
    for r in runs:
        if r.get("break"):
            out.append(r)
            continue
        txt = r.get("text", "")
        if r.get("tagkind"):
            label = TAG_LABEL[r["tagkind"]]
            s = txt.strip()
            if s == label:
                out.append({"text": "【" + label + "】", "b": True, "tagkind": r["tagkind"]})
                continue
            if s.startswith(label):
                out.append({"text": "【" + label + "】", "b": True, "tagkind": r["tagkind"]})
                rest = s[len(label):]
                if rest:
                    out.append({"text": rest})
                continue
        if txt == "":
            continue
        out.append(r)
    # 先頭・末尾の空白整理
    while out and not out[0].get("break") and out[0].get("text", "").strip() == "":
        out.pop(0)
    while out and not out[-1].get("break") and out[-1].get("text", "").strip() == "":
        out.pop()
    return out


# ---------------------------------------------------------------- block walk
def walk_blocks(node, ctx):
    blocks = []
    for ch in node.children:
        if ch.tag in SKIP_TREE:
            continue
        blocks.extend(block_of(ch, ctx))
    return blocks


def block_of(n, ctx):
    tag = n.tag
    if tag == "#text":
        if n.text and n.text.strip():
            return [{"t": "p", "runs": [{"text": n.text.strip()}]}]
        return []

    if tag in ("h2", "h3", "h4"):
        lvl = {"h2": 1, "h3": 2, "h4": 3}[tag]
        text = runs_text(clean_runs(inline_runs(n))).strip()
        text = re.sub(r"\s+", " ", text)
        if lvl == 1:
            ctx["chapter"] = chapter_num(text)
            ctx["tblno"] = 0
        ctx["last_heading"] = text
        return [{"t": "h%d" % lvl, "text": text}]

    if tag == "p":
        if n.has_cls("backlink"):
            return []
        runs = clean_runs(inline_runs(n))
        if not runs:
            return []
        kind = "note" if n.has_cls("src") else "p"
        return [{"t": "p", "runs": runs, "small": n.has_cls("src")}]

    if tag == "ul":
        if n.has_cls("src"):
            items = []
            for li in [c for c in n.children if c.tag == "li"]:
                items.append(clean_runs(inline_runs(li)))
            return [{"t": "srclist", "items": items}]
        return [{"t": "ul", "items": list_items(n, ctx)}]

    if tag == "ol":
        if n.has_cls("steps"):
            return [{"t": "steps", "items": step_items(n, ctx)}]
        return [{"t": "ol", "items": list_items(n, ctx)}]

    if tag == "pre":
        txt = collect_text(n)
        txt = txt.replace("\r\n", "\n").strip("\n")
        return [{"t": "pre", "text": txt}]

    if tag == "table":
        return [table_of(n, ctx)]

    if tag == "div":
        if n.has_cls("scroll"):
            return walk_blocks(n, ctx)
        if n.has_cls("box"):
            kind = "note"
            for k in ("note", "warn", "ng", "ok"):
                if n.has_cls(k):
                    kind = k
            title = None
            children = []
            for c in n.children:
                if c.tag == "span" and c.has_cls("t"):
                    title = runs_text(clean_runs(inline_runs(c))).strip()
                    continue
                children.extend(block_of(c, ctx))
            # <span class="t"> が <p> の中にある場合の救済
            if title is None and children:
                first = children[0]
                if first.get("t") == "p" and first["runs"] and first["runs"][0].get("b"):
                    pass
            return [{"t": "box", "kind": kind, "title": title, "children": children}]
        if n.has_cls("cards"):
            items = []
            for c in [x for x in n.children if x.tag == "div" and x.has_cls("card")]:
                h = ""
                ps = []
                for cc in c.children:
                    if cc.tag == "h4":
                        h = runs_text(inline_runs(cc)).strip()
                    elif cc.tag == "p":
                        ps.append(clean_runs(inline_runs(cc)))
                items.append({"h": h, "ps": ps})
            return [{"t": "cards", "items": items}]
        if n.has_cls("legend"):
            items = []
            for c in [x for x in n.children if x.tag == "span"]:
                items.append(clean_runs(inline_runs(c)))
            return [{"t": "legend", "items": items}]
        if n.has_cls("inner") or n.has_cls("wrap"):
            return walk_blocks(n, ctx)
        return walk_blocks(n, ctx)

    if tag in ("section", "footer", "body", "html", "#root", "main"):
        if tag == "footer":
            return [{"t": "footnote", "children": walk_blocks(n, ctx)}]
        return walk_blocks(n, ctx)

    if tag in ("head", "title", "meta", "link", "style", "script"):
        return []

    return walk_blocks(n, ctx)


def list_items(n, ctx):
    items = []
    for li in [c for c in n.children if c.tag == "li"]:
        runs = []
        sub = []
        for c in li.children:
            if c.tag in ("ul", "ol", "table", "pre", "div"):
                sub.extend(block_of(c, ctx))
            else:
                runs.extend(inline_runs(c) if c.tag != "#text" else inline_runs_text(c))
        items.append({"runs": clean_runs(runs), "sub": sub})
    return items


def inline_runs_text(textnode):
    t = textnode.text or ""
    t = re.sub(r"[ \t]*\n[ \t]*", "", t).replace(" ", " ")
    return [{"text": t}] if t else []


def step_items(n, ctx):
    items = []
    for li in [c for c in n.children if c.tag == "li"]:
        head = ""
        runs = []
        sub = []
        for c in li.children:
            if c.tag == "span" and c.has_cls("h"):
                head = runs_text(inline_runs(c)).strip()
            elif c.tag in ("ul", "ol", "table", "pre", "div"):
                sub.extend(block_of(c, ctx))
            elif c.tag == "#text":
                runs.extend(inline_runs_text(c))
            else:
                runs.extend(inline_runs(c))
        items.append({"h": head, "runs": clean_runs(runs), "sub": sub})
    return items


def collect_text(n):
    if n.tag == "#text":
        return n.text or ""
    return "".join(collect_text(c) for c in n.children)


def chapter_num(text):
    m = re.match(r"^\s*(\d+)[\.．]", text)
    return m.group(1) if m else None


def table_of(n, ctx):
    rows = []
    ncol = 0
    for part in n.children:
        if part.tag in ("thead", "tbody", "tfoot"):
            trs = [c for c in part.children if c.tag == "tr"]
            is_head = part.tag == "thead"
        elif part.tag == "tr":
            trs = [part]
            is_head = False
        else:
            continue
        for tr in trs:
            cells = []
            header_row = is_head
            for td in [c for c in tr.children if c.tag in ("td", "th")]:
                runs = clean_runs(inline_runs(td))
                span = int(td.attrs.get("colspan", "1") or 1)
                cells.append({
                    "runs": runs,
                    "th": td.tag == "th",
                    "span": span,
                    "num": td.has_cls("num"),
                })
                if td.tag == "th":
                    header_row = True
            if not cells:
                continue
            ncol = max(ncol, sum(c["span"] for c in cells))
            rows.append({"header": header_row and is_head, "cells": cells})
    ctx["tblno"] = ctx.get("tblno", 0) + 1
    ch = ctx.get("chapter") or "0"
    cap_base = ctx.get("last_heading") or ""
    cap_base = re.sub(r"^\s*[\d\-－\.．]+\s*", "", cap_base)
    cap_base = re.sub(r"^\s*[\(（]\s*\d+\s*[\)）]\s*", "", cap_base)
    cap_base = re.sub(r"\s*【[^】]*】\s*", "", cap_base).strip()
    cap_base = re.sub(r"\s*[―—\-]\s*$", "", cap_base).strip()
    used = ctx.setdefault("capused", {})
    key = (ch, cap_base)
    used[key] = used.get(key, 0) + 1
    if used[key] > 1:
        cap_base = "%s（その%d）" % (cap_base, used[key])
    caption = "表 %s-%d　%s" % (ch, ctx["tblno"], cap_base)
    return {"t": "table", "rows": rows, "ncol": ncol, "caption": caption}


# ---------------------------------------------------------------- main
def parse(path):
    src = io.open(path, encoding="utf-8").read()
    tb = TreeBuilder()
    tb.feed(src)
    m = re.search(r"<title>(.*?)</title>", src, re.S)
    title = (m.group(1).strip() if m else "")
    ctx = {"chapter": None, "tblno": 0, "last_heading": None, "capused": {}}
    # body 配下のみ
    body = find(tb.root, "body") or tb.root
    blocks = []
    for ch in body.children:
        if ch.tag == "header":
            continue
        blocks.extend(block_of(ch, ctx))
    return {"title": title, "blocks": blocks}


def find(node, tag):
    if node.tag == tag:
        return node
    for c in node.children:
        r = find(c, tag)
        if r is not None:
            return r
    return None


if __name__ == "__main__":
    src, dst = sys.argv[1], sys.argv[2]
    data = parse(src)
    io.open(dst, "w", encoding="utf-8").write(
        json.dumps(data, ensure_ascii=False, indent=1))
    kinds = {}
    for b in data["blocks"]:
        kinds[b["t"]] = kinds.get(b["t"], 0) + 1
    print(src, "->", dst)
    print("  blocks:", len(data["blocks"]), kinds)
