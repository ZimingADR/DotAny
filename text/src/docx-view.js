// A Word file on one side, the article view on the other. Rust reads and writes the file; here its blocks become
// the editor's document and back. Blocks that come back unchanged are written as their original bytes, so this must
// give back exactly what it was given for anything not edited. Pure, so it can be tested under Node.
import { schema, COLOR_HEX, ALERT_TITLE } from './schema.js';

const N = schema.nodes,
  M = schema.marks;
const HEX_NAME = Object.fromEntries(Object.entries(COLOR_HEX).map(([k, v]) => [v, k]));

// the file counts places in characters (code points); a JavaScript string's length counts UTF-16 units
const count = (s) => {
  let n = 0;
  for (const _ of s) n++;
  return n;
};
const slice = (s, from, to) => [...s].slice(from, to).join('');

function inline(runs, spans = []) {
  const out = [];
  const cuts = new Set();
  for (const s of spans) cuts.add(s.from).add(s.to);
  const over = (a, b) => spans.filter((s) => s.from <= a && s.to >= b).map((s) => M.comment.create({ id: s.id }));
  let at = 0;
  for (const run of runs || []) {
    const marks = [];
    if (run.b) marks.push(M.strong.create());
    if (run.i) marks.push(M.em.create());
    if (run.u) marks.push(M.underline.create());
    if (run.sz != null) marks.push(M.size.create({ px: (run.sz * 2) / 3 }));
    if (run.color != null) marks.push(M.color.create({ c: HEX_NAME[run.color] || '#' + run.color }));
    if (run.extra != null) marks.push(M.rx.create({ id: run.extra }));
    // the run in pieces wherever a comment starts or ends, each piece with the comments over it
    const len = count(run.t);
    const inside = [...cuts].filter((c) => c > at && c < at + len).map((c) => c - at);
    const edges = [0, ...inside.sort((a, b) => a - b), len];
    for (let k = 0; k + 1 < edges.length; k++) {
      const [a, b] = [edges[k], edges[k + 1]];
      if (a === b) continue;
      const withComments = spans.length ? [...marks, ...over(at + a, at + b)] : marks;
      const pieces = (spans.length ? slice(run.t, a, b) : run.t).split('\n');
      pieces.forEach((piece, i) => {
        if (piece) out.push(schema.text(piece, withComments));
        if (i < pieces.length - 1) out.push(N.hard_break.create(null, null, withComments));
      });
    }
    at += len;
  }
  return out;
}

const blockAttrs = (p) => ({
  align: p.align || null,
  lh: p.line != null ? p.line / 240 : null,
  pid: p.id ?? null,
  ppr: p.ppr || '',
  pageBreak: !!p.page_break,
});
function textblock(p) {
  const attrs = blockAttrs(p);
  return p.style
    ? N.heading.create({ ...attrs, level: +p.style[1] }, inline(p.runs, p.comments))
    : N.paragraph.create(attrs, inline(p.runs, p.comments));
}

// list paragraphs nest by level; a change of kind or number starts another list at that level
function nest(paras, from, level) {
  const lists = [];
  let i = from;
  while (i < paras.length && paras[i].list && paras[i].list.level >= level) {
    const head = paras[i].list;
    const type = head.kind === 'bullet' ? N.bullet_list : N.ordered_list;
    const items = [];
    while (
      i < paras.length
      && paras[i].list
      && paras[i].list.level >= level
      && (paras[i].list.level > level || (paras[i].list.kind === head.kind && paras[i].list.num === head.num))
    ) {
      const kids = [textblock(paras[i])];
      i++;
      if (i < paras.length && paras[i].list && paras[i].list.level > level) {
        const inner = nest(paras, i, level + 1);
        kids.push(...inner.lists);
        i = inner.next;
      }
      items.push(N.list_item.create(null, kids));
    }
    lists.push(type.create({ num: head.num ?? null }, items));
  }
  return { lists, next: i };
}

const lockedLabel = (b, T) =>
  b.text || (b.kind === 'picture' ? T('图像') : b.rows && b.rows.length ? '' : T('暂不支持渲染的元素'));

// a table, each cell holding its paragraphs and, in their places among them, the tables inside it
function tableNode(b, tid) {
  const rows = b.rows.map((r) =>
    N.table_row.create(
      { trpr: r.trpr || '', prex: r.prex || '' },
      r.cells.map((c) => {
        const kids = [];
        const tables = c.tables || [];
        let t = 0;
        c.paras.forEach((p, i) => {
          while (t < tables.length && tables[t].at <= i) kids.push(tableNode(tables[t++], null));
          kids.push(textblock(p));
        });
        while (t < tables.length) kids.push(tableNode(tables[t++], null));
        return (c.head ? N.table_header : N.table_cell).create(
          {
            tcpr: c.tcpr || '',
            colspan: c.colspan || 1,
            rowspan: c.rowspan || 1,
            below: c.below && c.below.length ? c.below : null,
          },
          kids.length ? kids : [N.paragraph.create()]
        );
      })
    )
  );
  return N.table.create({ tid, tblpr: b.tblpr || '', grid: b.grid || '' }, rows);
}

/** The document from the file's blocks, with the comments the file shows (`Opened.comments`). */
export function blocksToDoc(blocks, T = (s) => s, comments = []) {
  const out = [];
  for (let i = 0; i < blocks.length;) {
    const b = blocks[i];
    if (b.type === 'para' && b.list) {
      const run = [];
      let j = i;
      while (j < blocks.length && blocks[j].type === 'para' && blocks[j].list) run.push(blocks[j++]);
      out.push(...nest(run, 0, 0).lists);
      i = j;
      continue;
    }
    i++;
    if (b.type === 'para') out.push(textblock(b));
    else if (b.type === 'image')
      out.push(
        N.image.create({
          src: b.src || 'docx:' + b.rel,
          alt: b.alt || '',
          iid: b.id ?? null,
          rel: b.rel ?? null,
          w: b.width ?? null,
          h: b.height ?? null,
          ppr: b.ppr || '',
        })
      );
    else if (b.type === 'locked')
      out.push(
        N.doc_locked.create({
          lid: b.id,
          kind: b.kind,
          text: lockedLabel(b, T),
          style: b.style || null,
          rows: b.rows && b.rows.length ? b.rows : null,
          pageBreak: !!b.page_break,
          ppr: b.ppr || '',
        })
      );
    else if (b.type === 'table') out.push(tableNode(b, b.id ?? null));
  }
  if (!out.length) out.push(N.paragraph.create());
  return N.doc.create({ comments }, out);
}

/** The words each comment is on in this paragraph, in characters, in the order the file keeps them. */
function spansOf(block) {
  const spans = [];
  let at = 0;
  block.forEach((child) => {
    const len = child.isText ? count(child.text) : 1;
    for (const m of child.marks) {
      if (m.type !== M.comment) continue;
      const last = spans.findLast((s) => s.id === m.attrs.id);
      if (last && last.to === at) last.to = at + len;
      else spans.push({ id: m.attrs.id, from: at, to: at + len });
    }
    at += len;
  });
  return spans.sort((a, b) => a.from - b.from || a.to - b.to || a.id - b.id);
}

function runsOf(block) {
  const runs = [];
  const add = (t, marks) => {
    const run = { t };
    for (const m of marks) {
      if (m.type === M.strong) run.b = true;
      else if (m.type === M.em) run.i = true;
      else if (m.type === M.underline) run.u = true;
      else if (m.type === M.size) run.sz = Math.round(m.attrs.px * 1.5);
      else if (m.type === M.color) run.color = COLOR_HEX[m.attrs.c] || m.attrs.c.replace(/^#/, '');
      else if (m.type === M.rx) run.extra = m.attrs.id;
    }
    const last = runs[runs.length - 1];
    if (last && ['b', 'i', 'u', 'sz', 'color', 'extra'].every((k) => last[k] === run[k])) last.t += t;
    else runs.push(run);
  };
  block.forEach((child) => {
    if (child.isText) add(child.text, child.marks);
    else if (child.type === N.hard_break) add('\n', child.marks);
  });
  return runs;
}

function paraOf(node, list) {
  const a = node.attrs,
    p = { type: 'para', runs: runsOf(node) };
  if (a.pid != null) p.id = a.pid;
  if (node.type === N.heading) p.style = 'h' + a.level;
  if (a.align) p.align = a.align;
  if (a.lh != null) p.line = Math.round(a.lh * 240);
  if (list) p.list = list;
  if (a.ppr) p.ppr = a.ppr;
  if (a.pageBreak) p.page_break = true;
  const spans = spansOf(node);
  if (spans.length) p.comments = spans;
  return p;
}

// a table cell's paragraphs carry no comments: a comment's words are in the document's own paragraphs
function plainPara(node) {
  const { type, comments, ...p } = paraOf(node, null);
  return p;
}

function cellOf(node) {
  // a cell holds paragraphs and tables; anything else nested in one reads as its paragraphs
  const paras = [],
    tables = [];
  node.descendants((n) => {
    if (n.type === N.table) {
      tables.push({ at: paras.length, ...tableOf(n) });
      return false;
    }
    if (n.isTextblock) {
      paras.push(plainPara(n));
      return false;
    }
    return true;
  });
  if (!paras.length && !tables.length) paras.push({ runs: [] });
  return tables.length ? { paras, tables } : { paras };
}

function tableOf(n) {
  const b = { rows: [] };
  if (n.attrs.tblpr) b.tblpr = n.attrs.tblpr;
  if (n.attrs.grid) b.grid = n.attrs.grid;
  n.forEach((row) => {
    const r = { cells: [] };
    if (row.attrs.trpr) r.trpr = row.attrs.trpr;
    if (row.attrs.prex) r.prex = row.attrs.prex;
    row.forEach((cell) => {
      const { paras, tables } = cellOf(cell);
      const c = { paras };
      if (cell.attrs.tcpr) c.tcpr = cell.attrs.tcpr;
      if (cell.type === N.table_header) c.head = true;
      if (cell.attrs.colspan > 1) c.colspan = cell.attrs.colspan;
      if (cell.attrs.rowspan > 1) c.rowspan = cell.attrs.rowspan;
      if (cell.attrs.below) c.below = cell.attrs.below;
      if (tables) c.tables = tables;
      r.cells.push(c);
    });
    b.rows.push(r);
  });
  return b;
}

// Markdown's quotes and code blocks have no Word style of their own here: a quote is indented by the list's half inch, a
// code block is one paragraph, its lines broken, on the light grey the article draws it on
const QUOTE_PPR = '<w:ind w:left="720"/>',
  CODE_PPR = '<w:shd w:val="clear" w:color="auto" w:fill="E2E0DA"/>';

/** The document as blocks. `T` gives the words Text draws itself (an alert's title) in the language on screen. */
export function docToBlocks(doc, T = (s) => s) {
  const out = [];
  let nextKey = 1;
  const walkList = (node, level) => {
    const kind = node.type === N.bullet_list ? 'bullet' : 'ordered';
    const ref = { kind, level };
    if (node.attrs.num != null) ref.num = node.attrs.num;
    else ref.new = nextKey++;
    node.forEach((item) => {
      let first = true;
      item.forEach((kid) => {
        if (first && kid.isTextblock) {
          const p = paraOf(kid, { ...ref });
          // a task's box, as the character Word's own checkboxes show
          if (item.attrs.task != null) p.runs.unshift({ t: item.attrs.task === ' ' ? '☐ ' : '☑ ' });
          out.push(p);
          first = false;
        } else if (kid.type === N.bullet_list || kid.type === N.ordered_list) walkList(kid, level + 1);
        else block(kid);
      });
    });
  };
  const block = (n) => {
    if (n.type === N.code_block) out.push({ ...paraOf(n, null), ppr: CODE_PPR });
    else if (n.isTextblock) out.push(paraOf(n, null));
    else if (n.type === N.blockquote) {
      if (n.attrs.alert)
        out.push({ type: 'para', runs: [{ t: T(ALERT_TITLE[n.attrs.alert]), b: true }], ppr: QUOTE_PPR });
      n.forEach((kid) => out.push({ ...paraOf(kid, null), ppr: QUOTE_PPR }));
    } else if (n.type === N.bullet_list || n.type === N.ordered_list) walkList(n, 0);
    else if (n.type === N.image) {
      const b = { type: 'image', alt: n.attrs.alt };
      if (n.attrs.iid != null) b.id = n.attrs.iid;
      if (n.attrs.rel != null) b.rel = n.attrs.rel;
      else b.src = n.attrs.src;
      if (n.attrs.w) {
        b.width = n.attrs.w;
        b.height = n.attrs.h;
      }
      if (n.attrs.ppr) b.ppr = n.attrs.ppr;
      out.push(b);
    } else if (n.type === N.doc_locked) out.push({ type: 'locked', id: n.attrs.lid, kind: n.attrs.kind });
    // a Markdown divider: in Word, an empty paragraph with a line under it
    else if (n.type === N.horizontal_rule)
      out.push({
        type: 'para',
        runs: [],
        ppr: '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>',
      });
    else if (n.type === N.table) {
      const b = { type: 'table' };
      if (n.attrs.tid != null) b.id = n.attrs.tid;
      out.push(Object.assign(b, tableOf(n)));
      // a cell keeps words and tables only; a picture that got into one, by a paste say, comes out after the table and isn't lost
      n.descendants((kid) => {
        if (kid.type === N.image) block(kid);
        return true;
      });
    }
  };
  doc.forEach(block);
  return out;
}

/** The comments to save with the document: every one still here, the ones new to the file in full. */
export function commentsOf(doc) {
  return doc.attrs.comments.map((c) => {
    const out = { id: c.id };
    for (const k of ['author', 'initials', 'date', 'utc', 'text']) if (c[k]) out[k] = c[k];
    if (c.parent != null) out.parent = c.parent;
    return out;
  });
}

/** After a save: lists that got numbers keep them, so the next save doesn't make new ones. */
export function assignListNumbers(state, assigned) {
  if (!assigned || !assigned.length) return null;
  const numbers = new Map(assigned);
  const tr = state.tr;
  let nextKey = 1;
  state.doc.descendants((node, pos) => {
    if (node.type === N.table) return false;
    if ((node.type === N.bullet_list || node.type === N.ordered_list) && node.attrs.num == null) {
      const key = nextKey++;
      if (numbers.has(key)) tr.setNodeMarkup(pos, null, { ...node.attrs, num: numbers.get(key) });
    }
    return true;
  });
  return tr.docChanged ? tr.setMeta('addToHistory', false) : null;
}

/** Plain words, for saving as text: one line per paragraph, table cells separated by tabs. */
export function docToPlain(doc) {
  const lines = [];
  const walk = (n) => {
    if (n.isTextblock) {
      lines.push(n.textBetween(0, n.content.size, '', (leaf) => (leaf.type === N.hard_break ? '\n' : '')));
      return;
    }
    if (n.type === N.table) {
      n.forEach((row) => {
        const cells = [];
        row.forEach((c) => cells.push(c.textContent));
        lines.push(cells.join('\t'));
      });
      return;
    }
    if (n.type === N.doc_locked) {
      if (n.attrs.rows) n.attrs.rows.forEach((r) => lines.push(r.join('\t')));
      else lines.push(n.attrs.text);
      return;
    }
    if (n.type === N.image) return;
    n.forEach(walk);
  };
  doc.forEach(walk);
  return lines.join('\n') + '\n';
}
