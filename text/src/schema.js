// The document's shape: only what the toolbar groups can make. No DOM at import time, so tests can use it under Node.
import { Schema } from 'prosemirror-model';
import { tableNodes } from 'prosemirror-tables';
import { paraInlineStyle, rxInlineStyle, readableColor } from './word-layout.js';

export const DEFAULT_SIZE = 17,
  DEFAULT_LH = 1.7;
// GitHub's alerts, in the order its documentation gives them
export const ALERTS = ['note', 'tip', 'important', 'warning', 'caution'];
// an alert's title, which Text draws (and writes into Word) rather than keeping in the words; the keys are i18n keys
export const ALERT_TITLE = {
  note: '说明::提示框',
  tip: '提示::提示框',
  important: '重要::提示框',
  warning: '警告::提示框',
  caution: '注意::提示框',
};
// `pid` and `ppr`: which paragraph of a Word file this is, and its properties the toolbar doesn't know about, carried unread
const blockAttrs = {
  align: { default: null },
  lh: { default: null },
  pid: { default: null },
  ppr: { default: '' },
  pageBreak: { default: false },
};
const readBlock = (dom) => ({ align: dom.style.textAlign || null, lh: parseFloat(dom.style.lineHeight) || null });
const blockStyle = (a, isHeading = false) => {
  const s = paraInlineStyle(a, isHeading);
  const out = {};
  if (s) out.style = s;
  if (a.pageBreak) out['data-page-break'] = '1';
  return out;
};

// a picture's address stays as the file wrote it; only what the page loads goes through this
let showImage = (src) => src;
export const setImageResolver = (fn) => {
  showImage = fn;
};

// the toolbar's colours, and any other a Word file brings; black follows the theme so it stays readable at night
export const COLOR_HEX = { gray: '75716B', red: 'B3261E', blue: '1F4FA8', green: '2C6E49' };
const colorCss = (c) => {
  if (!c.startsWith('#')) return `var(--c-${c})`;
  return readableColor(c);
};

// a Word cell's properties travel unread; a cell merged down also keeps, as the file has them, the cells that continue
// it in the rows below (Word writes one in each), so an edit elsewhere doesn't change them
const baseTables = tableNodes({
  tableGroup: 'block',
  cellContent: 'block+',
  cellAttributes: { tcpr: { default: '' }, below: { default: null } },
});
const wordTables = {
  ...baseTables,
  table: { ...baseTables.table, attrs: { tid: { default: null }, tblpr: { default: '' }, grid: { default: '' } } },
  table_row: { ...baseTables.table_row, attrs: { trpr: { default: '' }, prex: { default: '' } } },
};

/** Each column's share of the table's width, from a Word table's grid, when it has one for every column; else null. */
export function columnShares(grid, columns) {
  const widths = [...(grid || '').matchAll(/<w:gridCol\b[^>]*\bw:w="(\d+)"/g)].map((m) => +m[1]);
  const total = widths.reduce((a, b) => a + b, 0);
  if (!columns || widths.length !== columns || !(total > 0)) return null;
  return widths.map((w) => w / total);
}

export const schema = new Schema({
  nodes: {
    // a Word file's comments, as the page has them: `docx-view.js` keeps them, the comment marks place them
    doc: { content: 'block+', attrs: { comments: { default: [] } } },
    paragraph: {
      group: 'block',
      content: 'inline*',
      attrs: blockAttrs,
      parseDOM: [{ tag: 'p', getAttrs: readBlock }],
      toDOM: (n) => ['p', blockStyle(n.attrs), 0],
    },
    heading: {
      group: 'block',
      content: 'inline*',
      defining: true,
      attrs: { ...blockAttrs, level: { default: 1 } },
      // 1-3 are what the toolbar makes; a Markdown file may also have 4-6
      parseDOM: [1, 2, 3, 4, 5, 6].map((level) => ({
        tag: 'h' + level,
        getAttrs: (d) => ({ ...readBlock(d), level }),
      })),
      toDOM: (n) => ['h' + n.attrs.level, blockStyle(n.attrs, true), 0],
    },
    // how a Markdown file wrote its list (marker, first number, blank lines between items) travels with the list
    bullet_list: {
      group: 'block',
      content: 'list_item+',
      attrs: { marker: { default: '-' }, loose: { default: false }, num: { default: null }, key: { default: null } },
      parseDOM: [{ tag: 'ul' }],
      toDOM: () => ['ul', 0],
    },
    ordered_list: {
      group: 'block',
      content: 'list_item+',
      attrs: { start: { default: 1 }, loose: { default: false }, num: { default: null }, key: { default: null } },
      parseDOM: [{ tag: 'ol', getAttrs: (d) => ({ start: +d.getAttribute('start') || 1 }) }],
      toDOM: (n) => ['ol', n.attrs.start === 1 ? {} : { start: n.attrs.start }, 0],
    },
    // `task`: a Markdown task item's box as the file writes it, ' ' empty, 'x' or 'X' ticked; null for a plain item
    list_item: {
      content: 'paragraph block*',
      defining: true,
      attrs: { task: { default: null } },
      parseDOM: [{ tag: 'li' }],
      toDOM: (n) => ['li', n.attrs.task == null ? {} : { class: n.attrs.task === ' ' ? 'task' : 'task done' }, 0],
    },
    // a Markdown divider (---)
    horizontal_rule: { group: 'block', parseDOM: [{ tag: 'hr' }], toDOM: () => ['hr'] },
    // a Markdown quote (>). `alert` is one of GitHub's five ([!NOTE] and the rest, see ALERTS), `tag` that first line as
    // the file spells it. The editor draws an alert's title; it is not part of the content.
    blockquote: {
      group: 'block',
      content: 'paragraph+',
      defining: true,
      attrs: { alert: { default: null }, tag: { default: null } },
      parseDOM: [
        { tag: 'blockquote', getAttrs: (d) => ({ alert: ALERTS.includes(d.dataset.alert) ? d.dataset.alert : null }) },
      ],
      toDOM: (n) => ['blockquote', n.attrs.alert ? { class: 'alert', 'data-alert': n.attrs.alert } : {}, 0],
    },
    // a fenced Markdown code block: `info` is what follows the opening fence (the language first), `fence` the fence
    code_block: {
      group: 'block',
      content: 'text*',
      marks: '',
      code: true,
      defining: true,
      attrs: { info: { default: '' }, fence: { default: '```' } },
      parseDOM: [{ tag: 'pre', preserveWhitespace: 'full' }],
      toDOM: () => ['pre', ['code', 0]],
    },
    image: {
      group: 'block',
      atom: true,
      draggable: true,
      attrs: {
        src: {},
        alt: { default: '' },
        iid: { default: null },
        rel: { default: null },
        w: { default: null },
        h: { default: null },
        ppr: { default: '' },
      },
      parseDOM: [
        {
          tag: 'img[src]',
          getAttrs: (d) => ({ src: d.dataset.src || d.getAttribute('src'), alt: d.getAttribute('alt') || '' }),
        },
      ],
      toDOM: (n) => {
        const attrs = { src: showImage(n.attrs.src), alt: n.attrs.alt, 'data-src': n.attrs.src };
        const styleParts = [];
        if (n.attrs.w) styleParts.push(`width:min(100%, ${n.attrs.w}px)`);
        const ps = n.attrs.ppr ? paraInlineStyle({ ppr: n.attrs.ppr }, false) : '';
        if (ps.includes('text-align:center')) styleParts.push('margin-left:auto;margin-right:auto');
        else if (ps.includes('text-align:right')) styleParts.push('margin-left:auto;margin-right:0');
        if (styleParts.length) attrs.style = styleParts.join(';');
        return ['img', attrs];
      },
    },
    ...wordTables,
    // what a Word file holds that can't be edited here: shown, kept exactly, and never removed
    doc_locked: {
      group: 'block',
      atom: true,
      selectable: true,
      attrs: {
        lid: {},
        kind: { default: 'paragraph' },
        text: { default: '' },
        style: { default: null },
        rows: { default: null },
        pageBreak: { default: false },
        ppr: { default: '' },
      },
      leafText: (n) => n.attrs.text || '',
      toDOM: (n) => {
        const cls = 'doc-locked' + (n.attrs.style ? ' ' + n.attrs.style : '');
        const domAttrs = { class: cls };
        if (n.attrs.pageBreak) domAttrs['data-page-break'] = '1';
        const s = n.attrs.ppr ? paraInlineStyle({ ppr: n.attrs.ppr }, !!n.attrs.style) : '';
        if (s) domAttrs.style = s;
        if (n.attrs.rows)
          return [
            'div',
            domAttrs,
            ['table', ['tbody', ...n.attrs.rows.map((r) => ['tr', ...r.map((c) => ['td', c])])]],
          ];
        return ['div', domAttrs, n.attrs.text];
      },
    },
    text: { group: 'inline' },
    hard_break: {
      group: 'inline',
      inline: true,
      selectable: false,
      parseDOM: [{ tag: 'br' }],
      toDOM: () => ['br'],
      leafText: () => '\n',
    },
  },
  marks: {
    strong: { parseDOM: [{ tag: 'strong' }, { tag: 'b' }], toDOM: () => ['strong', 0] },
    em: { parseDOM: [{ tag: 'em' }, { tag: 'i' }], toDOM: () => ['em', 0] },
    // Markdown's inline code; words typed right after it are not code
    code: { code: true, inclusive: false, parseDOM: [{ tag: 'code' }], toDOM: () => ['code', 0] },
    underline: { parseDOM: [{ tag: 'u' }], toDOM: () => ['u', 0] },
    // run properties the toolbar doesn't know about, by their place in the document's table
    rx: {
      attrs: { id: {} },
      excludes: '',
      parseDOM: [{ tag: 'span[data-rx]', getAttrs: (d) => ({ id: +d.dataset.rx }) }],
      toDOM: (m) => {
        const s = rxInlineStyle(m.attrs.id);
        return ['span', s ? { 'data-rx': m.attrs.id, style: s } : { 'data-rx': m.attrs.id }, 0];
      },
    },
    size: {
      attrs: { px: {} },
      parseDOM: [{ tag: 'span[data-size]', getAttrs: (d) => ({ px: +d.dataset.size }) }],
      toDOM: (m) => ['span', { 'data-size': m.attrs.px, style: `font-size:${m.attrs.px}px` }, 0],
    },
    color: {
      attrs: { c: {} },
      parseDOM: [{ tag: 'span[data-color]', getAttrs: (d) => ({ c: d.dataset.color }) }],
      toDOM: (m) => ['span', { 'data-color': m.attrs.c, style: `color:${colorCss(m.attrs.c)}` }, 0],
    },
    // the words a Word comment is on, by the comment's number; comments may overlap, and words typed at either edge
    // stay outside. Nothing parses one from HTML, so a paste never brings a comment's mark along.
    comment: {
      attrs: { id: {} },
      excludes: '',
      inclusive: false,
      toDOM: (m) => ['span', { class: 'cmt', 'data-cmt': m.attrs.id }, 0],
    },
  },
});
