/*
 * 中間JSON -> Word(.docx) 変換
 *   usage: node tools/json2docx.js tools/main.json tools/meta_main.json out.docx
 *
 * SIer 標準的な調査報告書の体裁で出力する。
 *   表紙 / 改訂履歴 / 目次 / 本文 / 奥付
 *   ヘッダー(文書名・文書番号) / フッター(ページ番号)
 *   章-節-項の3階層見出し、表キャプション(表 X-N)、留意事項ボックス
 */
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle, ShadingType,
  TableOfContents, PageNumber, Header, Footer, PageBreak, LevelFormat,
  ExternalHyperlink, VerticalAlign, PositionalTab, PositionalTabAlignment,
  PositionalTabRelativeTo, PositionalTabLeader, TabStopType, TabStopPosition,
  convertMillimetersToTwip, StyleLevel, SectionType, Tab,
} = require("docx");

// ------------------------------------------------------------------ 体裁定義
const F_JA = { ascii: "Arial", eastAsia: "Yu Gothic", hAnsi: "Arial", cs: "Arial" };
const F_MN = { ascii: "Consolas", eastAsia: "Yu Gothic", hAnsi: "Consolas", cs: "Consolas" };
const C_ACC = "12486B";
const C_AC2 = "1F6F9C";
const C_LINE = "9AA7B1";
const C_SUB = "5A6470";
const SZ = { body: 21, table: 18, cap: 18, code: 17, h1: 28, h2: 24, h3: 22, small: 18 };
const TAGCOLOR = { fact: "186A3B", guess: "8A5A00", unk: "96271F" };
const BOXSTYLE = {
  note: { fill: "EAF2F7", bar: C_AC2, label: "参考" },
  warn: { fill: "FDF3E0", bar: "C08A1E", label: "留意事項" },
  ng: { fill: "FCECEB", bar: "B03A30", label: "重要" },
  ok: { fill: "E8F5EC", bar: "2E8B57", label: "参考" },
};

const PAGE_W = convertMillimetersToTwip(210);
const PAGE_H = convertMillimetersToTwip(297);
const MARGIN_LR = convertMillimetersToTwip(20);
const CONTENT_W = PAGE_W - MARGIN_LR * 2; // 本文の印字幅

// Word は「表の直後／セルの末尾／本文の末尾」に段落が無い文書を破損として扱う。
// 表で終わる要素列には必ず空段落を補う。
function endWithParagraph(els) {
  const out = els.slice();
  if (!out.length || out[out.length - 1] instanceof Table) {
    out.push(new Paragraph({ children: [], spacing: { after: 0, line: 200 } }));
  }
  return out;
}

const thinBorder = { style: BorderStyle.SINGLE, size: 4, color: C_LINE };
const TBL_BORDERS = {
  top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder,
  insideHorizontal: thinBorder, insideVertical: thinBorder,
};
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };

let numInstance = 0;

// ------------------------------------------------------------------ inline
function mkRuns(runs, o) {
  o = o || {};
  const size = o.size || SZ.body;
  const out = [];
  for (const r of runs || []) {
    if (r.break) { out.push(new TextRun({ break: 1 })); continue; }
    if (!r.text) continue;
    const base = {
      text: r.text,
      bold: !!r.b || !!o.bold,
      italics: !!r.i,
      font: r.code ? F_MN : F_JA,
      size: r.code ? Math.max(size - 2, 15) : size,
    };
    if (o.color) base.color = o.color;
    if (r.code) base.shading = { type: ShadingType.CLEAR, color: "auto", fill: "F1F3F5" };
    if (r.tagkind) { base.color = TAGCOLOR[r.tagkind]; base.bold = true; }
    if (r.href) {
      out.push(new ExternalHyperlink({
        link: r.href,
        children: [new TextRun(Object.assign({}, base, { style: "HyperlinkChar" }))],
      }));
    } else {
      out.push(new TextRun(base));
    }
  }
  return out;
}

function para(runs, o) {
  o = o || {};
  return new Paragraph(Object.assign({
    children: mkRuns(runs, o),
    spacing: o.spacing || { after: 110, line: 290 },
    alignment: o.alignment,
    indent: o.indent,
    keepNext: o.keepNext,
    border: o.border,
    shading: o.shading,
    style: o.style,
  }));
}

function txt(s, o) { return para([{ text: s }], o); }

// ------------------------------------------------------------------ 表
function colWidths(rows, ncol, totalW) {
  const w = new Array(ncol).fill(0);
  const cnt = new Array(ncol).fill(0);
  for (const r of rows) {
    let ci = 0;
    for (const c of r.cells) {
      if (c.span > 1) { ci += c.span; continue; }
      const len = (c.runs || []).reduce((a, x) => a + (x.text ? x.text.length : 0), 0);
      if (ci < ncol) { w[ci] = Math.max(w[ci], Math.min(len, 46)); cnt[ci] += len; }
      ci += 1;
    }
  }
  for (let i = 0; i < ncol; i++) {
    const avg = cnt[i] / Math.max(rows.length, 1);
    w[i] = Math.max(w[i] * 0.55 + avg * 0.45, 5);
  }
  const sum = w.reduce((a, b) => a + b, 0);
  const min = Math.floor(totalW / (ncol * 3.2));
  let out = w.map((x) => Math.max(Math.round((x / sum) * totalW), min));
  const diff = totalW - out.reduce((a, b) => a + b, 0);
  out[out.length - 1] += diff;
  return out;
}

function mkTable(b, availW) {
  const total = availW || CONTENT_W;
  const ncol = b.ncol || Math.max.apply(null, b.rows.map((r) => r.cells.length));
  const widths = colWidths(b.rows, ncol, total);
  const rows = b.rows.map((r) => {
    let ci = 0;
    const cells = r.cells.map((c) => {
      let w = 0;
      for (let k = 0; k < c.span; k++) w += widths[Math.min(ci + k, ncol - 1)] || 0;
      ci += c.span;
      const isHead = r.header || c.th;
      const p = new Paragraph({
        children: mkRuns(c.runs, { size: SZ.table, bold: isHead }),
        spacing: { before: 30, after: 30, line: 250 },
        alignment: c.num ? AlignmentType.RIGHT : (isHead ? AlignmentType.LEFT : undefined),
      });
      return new TableCell({
        children: [p],
        width: { size: w, type: WidthType.DXA },
        columnSpan: c.span > 1 ? c.span : undefined,
        shading: isHead ? { type: ShadingType.CLEAR, color: "auto", fill: "EAF2F7" } : undefined,
        verticalAlign: VerticalAlign.TOP,
        margins: { top: 40, bottom: 40, left: 90, right: 90 },
      });
    });
    return new TableRow({ children: cells, tableHeader: !!r.header, cantSplit: false });
  });
  return new Table({
    rows,
    columnWidths: widths,
    width: { size: total, type: WidthType.DXA },
    borders: TBL_BORDERS,
    layout: "fixed",
  });
}

// ------------------------------------------------------------------ ブロック
function blocksToEls(blocks, availW) {
  const els = [];
  for (const b of blocks || []) els.push.apply(els, blockToEls(b, availW));
  return els;
}

function blockToEls(b, availW) {
  const W = availW || CONTENT_W;
  switch (b.t) {
    case "h1":
      return [new Paragraph({
        children: mkRuns([{ text: b.text }], { size: SZ.h1, bold: true, color: C_ACC }),
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 320, after: 170 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C_ACC, space: 4 } },
        keepNext: true,
      })];
    case "h2":
      return [new Paragraph({
        children: mkRuns([{ text: b.text }], { size: SZ.h2, bold: true, color: C_ACC }),
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 280, after: 130 },
        keepNext: true,
      })];
    case "h3":
      return [new Paragraph({
        children: mkRuns([{ text: b.text }], { size: SZ.h3, bold: true, color: C_AC2 }),
        heading: HeadingLevel.HEADING_3,
        spacing: { before: 210, after: 100 },
        keepNext: true,
      })];
    case "p":
      return [para(b.runs, b.small ? { size: SZ.small, color: C_SUB } : {})];
    case "ul":
      return listEls(b.items, "bullets", 0, W);
    case "ol":
      return listEls(b.items, "ordered", 0, W);
    case "steps":
      return stepEls(b.items, W);
    case "table": {
      const out = [];
      out.push(new Paragraph({
        children: mkRuns([{ text: b.caption }], { size: SZ.cap, bold: true, color: C_ACC }),
        spacing: { before: 170, after: 60 },
        keepNext: true,
      }));
      out.push(mkTable(b, W));
      out.push(new Paragraph({ children: [], spacing: { after: 110 } }));
      return out;
    }
    case "pre":
      return preEls(b.text, W);
    case "box":
      return boxEls(b, W);
    case "cards":
      return cardEls(b, W);
    case "legend":
      return legendEls(b, W);
    case "srclist":
      return srcEls(b.items);
    case "footnote":
      return [new Paragraph({
        children: [],
        border: { top: { style: BorderStyle.SINGLE, size: 6, color: C_LINE, space: 6 } },
        spacing: { before: 260, after: 90 },
      })].concat(blocksToEls(b.children, W).map((e) => e));
    default:
      return [];
  }
}

function listEls(items, ref, level, W) {
  const inst = ++numInstance;
  const out = [];
  for (const it of items) {
    out.push(new Paragraph({
      children: mkRuns(it.runs, {}),
      numbering: { reference: ref, level: level, instance: inst },
      spacing: { after: 60, line: 285 },
    }));
    if (it.sub && it.sub.length) {
      for (const s of it.sub) {
        if (s.t === "ul") out.push.apply(out, listEls(s.items, "bullets", Math.min(level + 1, 2), W - 400));
        else if (s.t === "ol") out.push.apply(out, listEls(s.items, "ordered", Math.min(level + 1, 2), W - 400));
        else out.push.apply(out, indent(blockToEls(s, W - 400), 400));
      }
    }
  }
  return out;
}

function stepEls(items, W) {
  const inst = ++numInstance;
  const out = [];
  for (const it of items) {
    const runs = [];
    if (it.h) runs.push({ text: it.h, b: true });
    if (it.h && it.runs && it.runs.length) runs.push({ break: true });
    runs.push.apply(runs, it.runs || []);
    out.push(new Paragraph({
      children: mkRuns(runs, {}),
      numbering: { reference: "steps", level: 0, instance: inst },
      spacing: { before: 70, after: 70, line: 285 },
    }));
    if (it.sub && it.sub.length) {
      for (const s of it.sub) {
        if (s.t === "ul") out.push.apply(out, indent(listEls(s.items, "bullets", 1, W - 600), 200));
        else out.push.apply(out, indent(blockToEls(s, W - 600), 600));
      }
    }
  }
  return out;
}

function indent(els, left) {
  return els.map((e) => {
    if (e instanceof Table) return e;
    return e;
  });
}

function preEls(text, W) {
  const lines = String(text).split("\n");
  const paras = lines.map((ln, i) => new Paragraph({
    children: [new TextRun({ text: ln.length ? ln : " ", font: F_MN, size: SZ.code })],
    spacing: { before: 0, after: 0, line: 240 },
    keepLines: true,
    keepNext: i < lines.length - 1,
  }));
  const cell = new TableCell({
    children: paras,
    width: { size: W, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, color: "auto", fill: "F4F6F8" },
    margins: { top: 90, bottom: 90, left: 140, right: 140 },
  });
  return [
    new Table({
      rows: [new TableRow({ children: [cell] })],
      columnWidths: [W],
      width: { size: W, type: WidthType.DXA },
      borders: {
        top: thinBorder, bottom: thinBorder, right: thinBorder,
        left: { style: BorderStyle.SINGLE, size: 12, color: C_SUB },
        insideHorizontal: NONE, insideVertical: NONE,
      },
      layout: "fixed",
    }),
    new Paragraph({ children: [], spacing: { after: 110 } }),
  ];
}

function boxEls(b, W) {
  const st = BOXSTYLE[b.kind] || BOXSTYLE.note;
  const inner = [];
  const label = b.title || st.label;
  inner.push(new Paragraph({
    children: mkRuns([{ text: "■ " + label }], { size: SZ.body, bold: true, color: st.bar }),
    spacing: { after: 80, line: 285 },
  }));
  const kids = blocksToEls(b.children, W - 500);
  inner.push.apply(inner, kids.length ? kids : [txt("")]);
  const cell = new TableCell({
    children: endWithParagraph(inner),
    width: { size: W, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, color: "auto", fill: st.fill },
    margins: { top: 110, bottom: 110, left: 160, right: 160 },
  });
  return [
    new Table({
      rows: [new TableRow({ children: [cell] })],
      columnWidths: [W],
      width: { size: W, type: WidthType.DXA },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: st.bar },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: st.bar },
        right: { style: BorderStyle.SINGLE, size: 4, color: st.bar },
        left: { style: BorderStyle.SINGLE, size: 18, color: st.bar },
        insideHorizontal: NONE, insideVertical: NONE,
      },
      layout: "fixed",
    }),
    new Paragraph({ children: [], spacing: { after: 130 } }),
  ];
}

function cardEls(b, W) {
  const rows = b.items.map((it) => {
    const kids = [new Paragraph({
      children: mkRuns([{ text: it.h }], { size: SZ.h3, bold: true, color: C_ACC }),
      spacing: { after: 70, line: 285 },
    })];
    for (const p of it.ps) kids.push(para(p, { size: SZ.table }));
    return new TableRow({
      children: [new TableCell({
        children: kids,
        width: { size: W, type: WidthType.DXA },
        margins: { top: 110, bottom: 110, left: 150, right: 150 },
      })],
    });
  });
  return [
    new Table({
      rows, columnWidths: [W], width: { size: W, type: WidthType.DXA },
      borders: TBL_BORDERS, layout: "fixed",
    }),
    new Paragraph({ children: [], spacing: { after: 130 } }),
  ];
}

function legendEls(b, W) {
  const rows = b.items.map((runs) => new TableRow({
    children: [new TableCell({
      children: [para(runs, { size: SZ.table })],
      width: { size: W, type: WidthType.DXA },
      margins: { top: 50, bottom: 50, left: 130, right: 130 },
    })],
  }));
  return [
    new Table({
      rows, columnWidths: [W], width: { size: W, type: WidthType.DXA },
      borders: TBL_BORDERS, layout: "fixed",
    }),
    new Paragraph({ children: [], spacing: { after: 130 } }),
  ];
}

function srcEls(items) {
  const inst = ++numInstance;
  return items.map((runs) => new Paragraph({
    children: mkRuns(runs, { size: SZ.small }),
    numbering: { reference: "srcnum", level: 0, instance: inst },
    spacing: { after: 40, line: 275 },
  }));
}

// ------------------------------------------------------------------ 前付け
function coverEls(m) {
  const line = (label, value, bold) => new TableRow({
    children: [
      new TableCell({
        children: [para([{ text: label }], { size: SZ.body, bold: true, color: C_ACC })],
        width: { size: 2600, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, color: "auto", fill: "EAF2F7" },
        margins: { top: 90, bottom: 90, left: 130, right: 130 },
      }),
      new TableCell({
        children: [para([{ text: value, b: !!bold }], { size: SZ.body })],
        width: { size: 5400, type: WidthType.DXA },
        margins: { top: 90, bottom: 90, left: 130, right: 130 },
      }),
    ],
  });
  const els = [];
  els.push(new Paragraph({ children: [], spacing: { after: 700 } }));
  els.push(new Paragraph({
    children: mkRuns([{ text: m.docNoLabel }], { size: 22, color: C_SUB }),
    alignment: AlignmentType.RIGHT, spacing: { after: 520 },
  }));
  for (const t of m.coverTitle) {
    els.push(new Paragraph({
      children: mkRuns([{ text: t.text }], { size: t.size, bold: true, color: t.color || C_ACC }),
      alignment: AlignmentType.CENTER, spacing: { after: t.after || 200 },
    }));
  }
  els.push(new Paragraph({
    children: [],
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C_ACC, space: 6 } },
    spacing: { after: 620 },
  }));
  els.push(new Table({
    rows: m.coverRows.map((r) => line(r[0], r[1], r[2])),
    columnWidths: [2600, 5400],
    width: { size: 8000, type: WidthType.DXA },
    borders: TBL_BORDERS,
    layout: "fixed",
    alignment: AlignmentType.CENTER,
  }));
  els.push(new Paragraph({ children: [], spacing: { after: 400 } }));
  els.push(new Paragraph({
    children: mkRuns([{ text: m.coverNote }], { size: SZ.small, color: C_SUB }),
    alignment: AlignmentType.CENTER,
  }));
  // 次セクションが NEXT_PAGE で改ページするため、ここで PageBreak は入れない
  // （入れると表紙の後に白紙ページが1枚できる）
  return els;
}

function revisionEls(m) {
  const head = ["版数", "改訂日", "改訂内容", "作成", "確認"];
  const widths = [900, 1500, 4838, 1200, 1200];
  const rows = [new TableRow({
    tableHeader: true,
    children: head.map((h, i) => new TableCell({
      children: [para([{ text: h }], { size: SZ.table, bold: true, alignment: AlignmentType.CENTER })],
      width: { size: widths[i], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: "EAF2F7" },
      margins: { top: 50, bottom: 50, left: 90, right: 90 },
    })),
  })];
  for (const r of m.revisions) {
    rows.push(new TableRow({
      children: r.map((v, i) => new TableCell({
        children: [para([{ text: v }], { size: SZ.table })],
        width: { size: widths[i], type: WidthType.DXA },
        margins: { top: 50, bottom: 50, left: 90, right: 90 },
      })),
    }));
  }
  return [
    new Paragraph({
      children: mkRuns([{ text: "改訂履歴" }], { size: SZ.h1, bold: true, color: C_ACC }),
      spacing: { before: 0, after: 170 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C_ACC, space: 4 } },
    }),
    new Table({
      rows, columnWidths: widths,
      width: { size: CONTENT_W, type: WidthType.DXA },
      borders: TBL_BORDERS, layout: "fixed",
    }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

function tocEls() {
  return [
    new Paragraph({
      children: mkRuns([{ text: "目次" }], { size: SZ.h1, bold: true, color: C_ACC }),
      spacing: { before: 0, after: 170 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C_ACC, space: 4 } },
    }),
    new TableOfContents("目次", {
      hyperlink: true,
      headingStyleRange: "1-3",
      stylesWithLevels: [],
    }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

// ------------------------------------------------------------------ 組み立て
function build(data, meta, outPath) {
  const body = blocksToEls(data.blocks, CONTENT_W);

  // 文書名（左）と文書番号（右）を右揃えタブで分ける。
  // PositionalTab は出力されないため、右タブストップ + Tab を使う。
  const header = new Header({
    children: [new Paragraph({
      tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_W }],
      children: [
        new TextRun({ text: meta.headerLeft, font: F_JA, size: 16, color: C_SUB }),
        new TextRun({ children: [new Tab()] }),
        new TextRun({ text: meta.headerRight, font: F_JA, size: 16, color: C_SUB }),
      ],
      border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C_LINE, space: 3 } },
      spacing: { after: 60 },
    })],
  });

  const footer = new Footer({
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: "- ", font: F_JA, size: 16, color: C_SUB }),
        new TextRun({ children: [PageNumber.CURRENT], font: F_JA, size: 16, color: C_SUB }),
        new TextRun({ text: " / ", font: F_JA, size: 16, color: C_SUB }),
        new TextRun({ children: [PageNumber.TOTAL_PAGES], font: F_JA, size: 16, color: C_SUB }),
        new TextRun({ text: " -", font: F_JA, size: 16, color: C_SUB }),
      ],
      spacing: { before: 60 },
    })],
  });

  const pageProps = {
    page: {
      size: { width: PAGE_W, height: PAGE_H },
      margin: {
        top: convertMillimetersToTwip(25), bottom: convertMillimetersToTwip(22),
        left: MARGIN_LR, right: MARGIN_LR,
        header: convertMillimetersToTwip(13), footer: convertMillimetersToTwip(13),
      },
    },
  };

  const doc = new Document({
    creator: meta.author,
    title: meta.docTitle,
    description: meta.docDesc,
    styles: {
      default: {
        document: {
          run: { font: F_JA, size: SZ.body, color: "1B1F24" },
          paragraph: { spacing: { line: 290, after: 110 } },
        },
        heading1: { run: { font: F_JA, size: SZ.h1, bold: true, color: C_ACC } },
        heading2: { run: { font: F_JA, size: SZ.h2, bold: true, color: C_ACC } },
        heading3: { run: { font: F_JA, size: SZ.h3, bold: true, color: C_AC2 } },
      },
      characterStyles: [{
        id: "HyperlinkChar", name: "Hyperlink Char", basedOn: "DefaultParagraphFont",
        run: { color: "1F6F9C", underline: {} },
      }],
    },
    numbering: {
      config: [
        {
          reference: "steps",
          levels: [{
            level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.START,
            style: {
              paragraph: { indent: { left: 540, hanging: 400 } },
              run: { bold: true, color: C_AC2, font: F_JA, size: SZ.body },
            },
          }],
        },
        {
          reference: "bullets",
          levels: [
            { level: 0, format: LevelFormat.BULLET, text: "■", alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 400, hanging: 250 } }, run: { color: C_AC2, size: 16 } } },
            { level: 1, format: LevelFormat.BULLET, text: "○", alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 820, hanging: 250 } }, run: { color: C_AC2, size: 16 } } },
            { level: 2, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 1240, hanging: 250 } }, run: { color: C_AC2 } } },
          ],
        },
        {
          reference: "ordered",
          levels: [
            { level: 0, format: LevelFormat.DECIMAL, text: "(%1)", alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 480, hanging: 340 } } } },
            { level: 1, format: LevelFormat.LOWER_LETTER, text: "%2)", alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 900, hanging: 340 } } } },
          ],
        },
        {
          reference: "srcnum",
          levels: [{
            level: 0, format: LevelFormat.DECIMAL, text: "[%1]", alignment: AlignmentType.START,
            style: { paragraph: { indent: { left: 560, hanging: 470 } }, run: { color: C_SUB, size: SZ.small } },
          }],
        },
      ],
    },
    sections: [
      {
        properties: pageProps,
        children: endWithParagraph(coverEls(meta)),
      },
      {
        properties: Object.assign({ type: SectionType.NEXT_PAGE }, pageProps),
        headers: { default: header },
        footers: { default: footer },
        children: endWithParagraph(
          [].concat(revisionEls(meta), tocEls(), body, closingEls(meta))),
      },
    ],
  });

  return Packer.toBuffer(doc).then((buf) => {
    fs.writeFileSync(outPath, buf);
    return outPath;
  });
}

function closingEls(m) {
  return [
    new Paragraph({ children: [new PageBreak()] }),
    new Paragraph({
      children: mkRuns([{ text: "奥付" }], { size: SZ.h1, bold: true, color: C_ACC }),
      spacing: { after: 170 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C_ACC, space: 4 } },
    }),
    new Table({
      rows: m.colophon.map((r) => new TableRow({
        children: [
          new TableCell({
            children: [para([{ text: r[0] }], { size: SZ.table, bold: true, color: C_ACC })],
            width: { size: 2600, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, color: "auto", fill: "EAF2F7" },
            margins: { top: 60, bottom: 60, left: 110, right: 110 },
          }),
          new TableCell({
            children: [para([{ text: r[1] }], { size: SZ.table })],
            width: { size: CONTENT_W - 2600, type: WidthType.DXA },
            margins: { top: 60, bottom: 60, left: 110, right: 110 },
          }),
        ],
      })),
      columnWidths: [2600, CONTENT_W - 2600],
      width: { size: CONTENT_W, type: WidthType.DXA },
      borders: TBL_BORDERS, layout: "fixed",
    }),
  ];
}

// ------------------------------------------------------------------ entry
const [, , jsonPath, metaPath, outPath] = process.argv;
const data = JSON.parse(fs.readFileSync(jsonPath, "utf8"));
const meta = JSON.parse(fs.readFileSync(metaPath, "utf8"));
build(data, meta, outPath).then((p) => {
  const kb = (fs.statSync(p).size / 1024).toFixed(0);
  console.log("written:", path.basename(p), kb + " KB");
}).catch((e) => { console.error(e); process.exit(1); });
