//! DotAny Text's article view, in Rust: `text/src/docx-view.js` (Word blocks to the document and back, plain words) and
//! `text/src/markdown.js` (Markdown to the document and back, plain text), ported line for line so the converter writes
//! what Text's Save As writes. The document is ProseMirror's in Text; here it is the same shape as plain data.
//!
//! Text's rule carries over: a Markdown file is only read as an article when every part of it is something the article
//! view can really show (headings, paragraphs and their lines, bold, italic, inline code, lists and task lists, simple
//! tables, dividers, pictures alone on a line, quotes of paragraphs and GitHub's alerts, fenced code blocks); anything
//! else (reference links, HTML, front matter, …) is not guessed at. `parse_markdown` says None then.

use super::docx::{Block, Cell, Inner, ListRef, Para, Row, Run};
use regex::Regex;
use std::sync::OnceLock;

// ---------- the document (text/src/schema.js) ----------

#[derive(Clone, Debug, PartialEq, Default)]
pub struct Marks {
    pub strong: bool,
    pub em: bool,
    /// Markdown's inline code; Word has none, so it goes there as plain words
    pub code: bool,
    pub underline: bool,
    /// px, as the page shows it: half-points × 2/3
    pub size: Option<String>,
    pub color: Option<String>,
    pub rx: Option<usize>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Inline {
    Text(String, Marks),
    Break(Marks),
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct Textblock {
    /// 0 for a paragraph, 1–6 for a heading
    pub level: u32,
    pub align: Option<String>,
    pub lh: Option<u32>,
    pub pid: Option<u32>,
    pub ppr: String,
    pub kids: Vec<Inline>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct TCell {
    pub head: bool,
    pub tcpr: String,
    pub kids: Vec<Node>,
    pub colspan: u32,
    pub rowspan: u32,
    pub below: Vec<String>,
}

impl TCell {
    fn new(head: bool, kids: Vec<Node>) -> Self {
        TCell { head, tcpr: String::new(), kids, colspan: 1, rowspan: 1, below: Vec::new() }
    }
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct TRow {
    pub trpr: String,
    pub prex: String,
    pub cells: Vec<TCell>,
}

/// A list's item: its blocks, and for a task its box (`' '` empty, `'x'` or `'X'` ticked).
#[derive(Clone, Debug, PartialEq, Default)]
pub struct Item {
    pub task: Option<char>,
    pub kids: Vec<Node>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Node {
    Text(Textblock),
    Bullet {
        marker: String,
        loose: bool,
        num: Option<u32>,
        items: Vec<Item>,
    },
    Ordered {
        start: u64,
        loose: bool,
        num: Option<u32>,
        items: Vec<Item>,
    },
    Image {
        src: String,
        alt: String,
        iid: Option<u32>,
        rel: Option<String>,
    },
    Table {
        tid: Option<u32>,
        tblpr: String,
        grid: String,
        rows: Vec<TRow>,
    },
    Locked {
        lid: u32,
        kind: String,
        text: String,
        rows: Option<Vec<Vec<String>>>,
    },
    /// Markdown's divider
    Rule,
    /// A fenced code block: the words after its fence (`info`), the fence as written, the code
    Code {
        info: String,
        fence: String,
        text: String,
    },
    /// A quote of paragraphs; an alert (`> [!NOTE]` and GitHub's four others) has its kind and its tag as written
    Quote {
        alert: Option<String>,
        tag: Option<String>,
        kids: Vec<Node>,
    },
}

fn para(kids: Vec<Inline>) -> Node {
    Node::Text(Textblock { kids: join_texts(kids), ..Default::default() })
}

/// ProseMirror joins neighbouring text with the same marks into one node.
fn join_texts(kids: Vec<Inline>) -> Vec<Inline> {
    let mut out: Vec<Inline> = Vec::new();
    for k in kids {
        if let (Some(Inline::Text(t, m)), Inline::Text(t2, m2)) = (out.last_mut(), &k) {
            if m == m2 {
                t.push_str(t2);
                continue;
            }
        }
        if let Inline::Text(t, _) = &k {
            if t.is_empty() {
                continue;
            }
        }
        out.push(k);
    }
    out
}

/// What a node reads as, as ProseMirror's textContent: a line break is its leafText, a new line; a locked block its label.
fn text_content(n: &Node) -> String {
    match n {
        Node::Text(t) => t.kids.iter().map(|k| if let Inline::Text(s, _) = k { s.as_str() } else { "\n" }).collect(),
        Node::Bullet { items, .. } | Node::Ordered { items, .. } => {
            items.iter().flat_map(|i| &i.kids).map(text_content).collect()
        }
        Node::Image { .. } | Node::Rule => String::new(),
        Node::Code { text, .. } => text.clone(),
        Node::Quote { kids, .. } => kids.iter().map(text_content).collect(),
        Node::Table { rows, .. } => {
            rows.iter().flat_map(|r| r.cells.iter()).flat_map(|c| c.kids.iter()).map(text_content).collect()
        }
        Node::Locked { text, .. } => text.clone(),
    }
}

// ---------- docx-view.js: Word blocks to the document ----------

const COLOR_HEX: [(&str, &str); 4] = [("gray", "75716B"), ("red", "B3261E"), ("blue", "1F4FA8"), ("green", "2C6E49")];

fn js_number(v: f64) -> String {
    if v.fract() == 0.0 { format!("{}", v as i64) } else { format!("{v}") }
}

fn inline(runs: &[Run]) -> Vec<Inline> {
    let mut out = Vec::new();
    for run in runs {
        let marks = Marks {
            strong: run.b,
            em: run.i,
            code: false,
            underline: run.u,
            size: run.sz.map(|sz| js_number(sz as f64 * 2.0 / 3.0)),
            color: run.color.as_ref().map(|c| {
                COLOR_HEX.iter().find(|(_, h)| h == c).map(|(n, _)| n.to_string()).unwrap_or_else(|| format!("#{c}"))
            }),
            rx: run.extra,
        };
        let pieces: Vec<&str> = run.t.split('\n').collect();
        for (i, piece) in pieces.iter().enumerate() {
            if !piece.is_empty() {
                out.push(Inline::Text(piece.to_string(), marks.clone()));
            }
            if i < pieces.len() - 1 {
                out.push(Inline::Break(marks.clone()));
            }
        }
    }
    join_texts(out)
}

fn textblock(p: &Para) -> Node {
    let level = p.style.as_ref().and_then(|s| s.get(1..2)).and_then(|d| d.parse().ok()).unwrap_or(0);
    Node::Text(Textblock {
        level,
        align: p.align.clone(),
        lh: p.line,
        pid: p.id,
        ppr: p.ppr.clone(),
        kids: inline(&p.runs),
    })
}

fn nest(paras: &[&Para], from: usize, level: u32) -> (Vec<Node>, usize) {
    let mut lists = Vec::new();
    let mut i = from;
    while i < paras.len() && paras[i].list.as_ref().is_some_and(|l| l.level >= level) {
        let head = paras[i].list.clone().unwrap();
        let mut items = Vec::new();
        while i < paras.len() {
            let Some(l) = &paras[i].list else { break };
            if !(l.level >= level && (l.level > level || (l.kind == head.kind && l.num == head.num))) {
                break;
            }
            let mut kids = vec![textblock(paras[i])];
            i += 1;
            if i < paras.len() && paras[i].list.as_ref().is_some_and(|l| l.level > level) {
                let (inner, next) = nest(paras, i, level + 1);
                kids.extend(inner);
                i = next;
            }
            items.push(Item { task: None, kids });
        }
        lists.push(if head.kind == "bullet" {
            Node::Bullet { marker: "-".into(), loose: false, num: head.num, items }
        } else {
            Node::Ordered { start: 1, loose: false, num: head.num, items }
        });
    }
    (lists, i)
}

/// What a locked block shows: its words, or what it is, in the language of the interface that asked (`lang`, see
/// `locked::label`).
fn locked_label(text: &str, kind: &str, rows: &[Vec<String>], lang: &str) -> String {
    if !text.is_empty() {
        text.to_string()
    } else if kind == "picture" {
        super::locked::label(lang, true).into()
    } else if !rows.is_empty() {
        String::new()
    } else {
        super::locked::label(lang, false).into()
    }
}

pub fn blocks_to_doc(blocks: &[Block], lang: &str) -> Vec<Node> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < blocks.len() {
        if let Block::Para(p) = &blocks[i] {
            if p.list.is_some() {
                let mut run = Vec::new();
                while let Some(Block::Para(q)) = blocks.get(i) {
                    if q.list.is_none() {
                        break;
                    }
                    run.push(q);
                    i += 1;
                }
                out.extend(nest(&run, 0, 0).0);
                continue;
            }
        }
        match &blocks[i] {
            Block::Para(p) => out.push(textblock(p)),
            Block::Image { id, rel, src, alt, .. } => out.push(Node::Image {
                src: src.clone().unwrap_or_else(|| format!("docx:{}", rel.clone().unwrap_or_default())),
                alt: alt.clone(),
                iid: *id,
                rel: rel.clone(),
            }),
            Block::Locked { id, kind, text, rows, .. } => out.push(Node::Locked {
                lid: *id,
                kind: kind.clone(),
                text: locked_label(text, kind, rows, lang),
                rows: if rows.is_empty() { None } else { Some(rows.clone()) },
            }),
            Block::Table { id, rows, tblpr, grid } => out.push(table_node(*id, rows, tblpr, grid)),
        }
        i += 1;
    }
    if out.is_empty() {
        out.push(para(Vec::new()));
    }
    out
}

// ---------- docx-view.js: the document to Word blocks ----------

fn runs_of(t: &Textblock) -> Vec<Run> {
    let mut runs: Vec<Run> = Vec::new();
    let mut add = |text: &str, m: &Marks| {
        let run = Run {
            t: text.to_string(),
            b: m.strong,
            i: m.em,
            u: m.underline,
            sz: m.size.as_ref().and_then(|px| px.parse::<f64>().ok()).map(|px| (px * 1.5).round() as u32),
            color: m.color.as_ref().map(|c| {
                COLOR_HEX
                    .iter()
                    .find(|(n, _)| n == c)
                    .map(|(_, h)| h.to_string())
                    .unwrap_or_else(|| c.trim_start_matches('#').to_string())
            }),
            extra: m.rx,
        };
        if let Some(last) = runs.last_mut() {
            if last.b == run.b
                && last.i == run.i
                && last.u == run.u
                && last.sz == run.sz
                && last.color == run.color
                && last.extra == run.extra
            {
                last.t.push_str(&run.t);
                return;
            }
        }
        runs.push(run);
    };
    for k in &t.kids {
        match k {
            Inline::Text(s, m) => add(s, m),
            Inline::Break(m) => add("\n", m),
        }
    }
    runs
}

fn para_of(t: &Textblock, list: Option<ListRef>) -> Para {
    Para {
        id: t.pid,
        style: (t.level > 0).then(|| format!("h{}", t.level)),
        align: t.align.clone(),
        line: t.lh,
        list,
        runs: runs_of(t),
        ppr: t.ppr.clone(),
        ..Default::default()
    }
}

/// A code block as a paragraph: its words in one run, its lines broken.
fn code_para(text: &str) -> Para {
    let runs = if text.is_empty() { Vec::new() } else { vec![Run { t: text.to_string(), ..Default::default() }] };
    Para { runs, ..Default::default() }
}

/// A table, each cell holding its paragraphs and, in their places among them, the tables inside it
/// (docx-view.js's `tableNode`).
fn table_node(tid: Option<u32>, rows: &[Row], tblpr: &str, grid: &str) -> Node {
    Node::Table {
        tid,
        tblpr: tblpr.to_string(),
        grid: grid.to_string(),
        rows: rows
            .iter()
            .map(|r| TRow {
                trpr: r.trpr.clone(),
                prex: r.prex.clone(),
                cells: r
                    .cells
                    .iter()
                    .map(|c| {
                        let mut kids = Vec::new();
                        let mut tables = c.tables.iter().peekable();
                        for (i, p) in c.paras.iter().enumerate() {
                            while let Some(t) = tables.next_if(|t| t.at <= i) {
                                kids.push(table_node(None, &t.rows, &t.tblpr, &t.grid));
                            }
                            kids.push(textblock(p));
                        }
                        kids.extend(tables.map(|t| table_node(None, &t.rows, &t.tblpr, &t.grid)));
                        if kids.is_empty() {
                            kids.push(para(Vec::new()));
                        }
                        TCell {
                            head: c.head,
                            tcpr: c.tcpr.clone(),
                            kids,
                            colspan: c.colspan,
                            rowspan: c.rowspan,
                            below: c.below.clone(),
                        }
                    })
                    .collect(),
            })
            .collect(),
    }
}

/// The rows of a table as Word's (docx-view.js's `tableOf`).
fn table_rows(rows: &[TRow]) -> Vec<Row> {
    rows.iter()
        .map(|r| Row {
            trpr: r.trpr.clone(),
            prex: r.prex.clone(),
            cells: r
                .cells
                .iter()
                .map(|c| {
                    let (paras, tables) = cell_of(&c.kids);
                    Cell {
                        paras,
                        tcpr: c.tcpr.clone(),
                        head: c.head,
                        colspan: c.colspan,
                        rowspan: c.rowspan,
                        below: c.below.clone(),
                        tables,
                    }
                })
                .collect(),
        })
        .collect()
}

/// A cell holds paragraphs and tables; anything else nested in one reads as its paragraphs (docx-view.js's `cellOf`).
fn cell_of(kids: &[Node]) -> (Vec<Para>, Vec<Inner>) {
    let (mut paras, mut tables) = (Vec::new(), Vec::new());
    fn walk(n: &Node, paras: &mut Vec<Para>, tables: &mut Vec<Inner>) {
        match n {
            Node::Text(t) => paras.push(para_of(t, None)),
            Node::Code { text, .. } => paras.push(code_para(text)),
            Node::Quote { kids, .. } => kids.iter().for_each(|k| walk(k, paras, tables)),
            Node::Bullet { items, .. } | Node::Ordered { items, .. } => {
                items.iter().flat_map(|i| &i.kids).for_each(|k| walk(k, paras, tables))
            }
            Node::Table { rows, tblpr, grid, .. } => {
                tables.push(Inner { at: paras.len(), rows: table_rows(rows), tblpr: tblpr.clone(), grid: grid.clone() })
            }
            _ => {}
        }
    }
    kids.iter().for_each(|k| walk(k, &mut paras, &mut tables));
    if paras.is_empty() && tables.is_empty() {
        paras.push(Para::default());
    }
    (paras, tables)
}

// Markdown's quotes and code blocks have no Word style of their own: a quote is indented by a list's half inch, a code
// block is one paragraph, its lines broken, on the light grey the article view draws it on.
const QUOTE_PPR: &str = r#"<w:ind w:left="720"/>"#;
const CODE_PPR: &str = r#"<w:shd w:val="clear" w:color="auto" w:fill="E2E0DA"/>"#;
// a divider: an empty paragraph with a line under it, Word's own way of drawing one
const RULE_PPR: &str = r#"<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>"#;

/// The document as Word blocks. `lang`: the language of the interface that asked, for an alert's title.
pub fn doc_to_blocks(doc: &[Node], lang: &str) -> Vec<Block> {
    let mut out = Vec::new();
    let mut next_key = 1u32;
    fn block(n: &Node, out: &mut Vec<Block>, next_key: &mut u32, lang: &str) {
        match n {
            Node::Text(t) => out.push(Block::Para(para_of(t, None))),
            Node::Rule => out.push(Block::Para(Para { ppr: RULE_PPR.into(), ..Default::default() })),
            Node::Code { text, .. } => out.push(Block::Para(Para { ppr: CODE_PPR.into(), ..code_para(text) })),
            Node::Quote { alert, kids, .. } => {
                if let Some(kind) = alert {
                    let title = Run { t: super::locked::alert_title(lang, kind).into(), b: true, ..Default::default() };
                    out.push(Block::Para(Para { runs: vec![title], ppr: QUOTE_PPR.into(), ..Default::default() }));
                }
                for k in kids {
                    if let Node::Text(t) = k {
                        out.push(Block::Para(Para { ppr: QUOTE_PPR.into(), ..para_of(t, None) }));
                    }
                }
            }
            Node::Bullet { .. } | Node::Ordered { .. } => walk_list(n, 0, out, next_key, lang),
            Node::Image { src, alt, iid, rel } => out.push(Block::Image {
                id: *iid,
                rel: rel.clone(),
                src: if rel.is_some() { None } else { Some(src.clone()) },
                alt: alt.clone(),
                width: None,
                height: None,
                ppr: String::new(),
            }),
            Node::Locked { lid, kind, .. } => out.push(Block::Locked {
                id: *lid,
                kind: kind.clone(),
                text: String::new(),
                style: None,
                rows: Vec::new(),
                page_break: false,
                ppr: String::new(),
            }),
            Node::Table { tid, tblpr, grid, rows } => {
                out.push(Block::Table { id: *tid, tblpr: tblpr.clone(), grid: grid.clone(), rows: table_rows(rows) })
            }
        }
    }
    fn walk_list(n: &Node, level: u32, out: &mut Vec<Block>, next_key: &mut u32, lang: &str) {
        let (kind, num, items) = match n {
            Node::Bullet { num, items, .. } => ("bullet", *num, items),
            Node::Ordered { num, items, .. } => ("ordered", *num, items),
            _ => return,
        };
        let r = ListRef {
            kind: kind.into(),
            level,
            num,
            new: if num.is_none() {
                let k = *next_key;
                *next_key += 1;
                Some(k)
            } else {
                None
            },
        };
        for item in items {
            let mut first = true;
            for kid in &item.kids {
                match kid {
                    Node::Text(t) if first => {
                        let mut p = para_of(t, Some(r.clone()));
                        // a task's box, as the character Word's own checkboxes show
                        if let Some(task) = item.task {
                            let t = if task == ' ' { "\u{2610} " } else { "\u{2611} " };
                            p.runs.insert(0, Run { t: t.into(), ..Default::default() });
                        }
                        out.push(Block::Para(p));
                        first = false;
                    }
                    Node::Bullet { .. } | Node::Ordered { .. } => walk_list(kid, level + 1, out, next_key, lang),
                    other => block(other, out, next_key, lang),
                }
            }
        }
    }
    for n in doc {
        block(n, &mut out, &mut next_key, lang);
    }
    out
}

/// docToPlain: one line per paragraph, table cells separated by tabs.
pub fn doc_to_plain(doc: &[Node]) -> String {
    let mut lines = Vec::new();
    fn walk(n: &Node, lines: &mut Vec<String>) {
        match n {
            Node::Text(t) => lines.push(
                t.kids
                    .iter()
                    .map(|k| match k {
                        Inline::Text(s, _) => s.clone(),
                        Inline::Break(_) => "\n".into(),
                    })
                    .collect(),
            ),
            Node::Table { rows, .. } => {
                for TRow { cells, .. } in rows {
                    lines.push(
                        cells
                            .iter()
                            .map(|c| c.kids.iter().map(text_content).collect::<String>())
                            .collect::<Vec<_>>()
                            .join("\t"),
                    );
                }
            }
            Node::Locked { text, rows, .. } => match rows {
                Some(rs) => rs.iter().for_each(|r| lines.push(r.join("\t"))),
                None => lines.push(text.clone()),
            },
            Node::Code { text, .. } => lines.push(text.clone()),
            Node::Quote { kids, .. } => kids.iter().for_each(|k| walk(k, lines)),
            Node::Image { .. } | Node::Rule => {}
            Node::Bullet { items, .. } | Node::Ordered { items, .. } => {
                items.iter().flat_map(|i| &i.kids).for_each(|k| walk(k, lines))
            }
        }
    }
    doc.iter().for_each(|n| walk(n, &mut lines));
    lines.join("\n") + "\n"
}

// ---------- markdown.js: plain text ----------

pub fn parse_text(text: &str) -> Vec<Node> {
    text.split('\n')
        .map(|line| para(if line.is_empty() { Vec::new() } else { vec![Inline::Text(line.into(), Marks::default())] }))
        .collect()
}

pub fn serialize_text(doc: &[Node]) -> String {
    doc.iter().map(text_content).collect::<Vec<_>>().join("\n")
}

// ---------- markdown.js: what JavaScript means by a space, a letter, a mark ----------
// Text reads Markdown with JavaScript's regular expressions, so the port follows their rules rather than Rust's: `\s` and
// trim() take a slightly different set of characters than char::is_whitespace, `.` stops at U+2028 and U+2029 as well
// as at a line break, and a string is indexed in UTF-16 units, so a character outside the Basic Multilingual Plane is
// looked at one half at a time: neither half is a letter, a digit, a punctuation mark or a space.

fn re(cell: &'static OnceLock<Regex>, src: &str) -> &'static Regex {
    cell.get_or_init(|| Regex::new(src).unwrap())
}

/// JavaScript's `\s`.
fn ws(c: char) -> bool {
    matches!(
        c,
        '\t' | '\n' | '\u{b}' | '\u{c}' | '\r' | ' ' | '\u{a0}' | '\u{1680}' | '\u{2000}'
            ..='\u{200a}' | '\u{2028}' | '\u{2029}' | '\u{202f}' | '\u{205f}' | '\u{3000}' | '\u{feff}'
    )
}

/// The same set inside a regular expression's brackets.
const WS: &str = r"\t\n\x0B\x0C\r \x{a0}\x{1680}\x{2000}-\x{200a}\x{2028}\x{2029}\x{202f}\x{205f}\x{3000}\x{feff}";
/// JavaScript's `.`: anything but a line terminator.
const DOT: &str = r"[^\n\r\x{2028}\x{2029}]";

fn trim(s: &str) -> &str {
    s.trim_matches(ws)
}

fn line_end(c: char) -> bool {
    matches!(c, '\n' | '\r' | '\u{2028}' | '\u{2029}')
}

fn bmp(c: char) -> bool {
    (c as u32) < 0x10000
}

static WORD_RE: OnceLock<Regex> = OnceLock::new();
static ANY_PUNCT_RE: OnceLock<Regex> = OnceLock::new();

/// `[\p{L}\p{N}]`
fn is_word(c: char) -> bool {
    bmp(c) && re(&WORD_RE, r"^[\p{L}\p{N}]$").is_match(c.encode_utf8(&mut [0; 4]))
}

/// What CommonMark counts as punctuation when it decides whether a star can open or close: `[\p{P}\p{S}]`.
fn any_punct(c: char) -> bool {
    bmp(c) && re(&ANY_PUNCT_RE, r"^[\p{P}\p{S}]$").is_match(c.encode_utf8(&mut [0; 4]))
}

/// ASCII punctuation, which a backslash escapes.
fn is_punct(c: char) -> bool {
    matches!(c, '!'..='/' | ':'..='@' | '['..='`' | '{'..='~')
}

fn loose(c: Option<char>) -> bool {
    c.is_none_or(|c| ws(c) || any_punct(c))
}

/// `s.replace(/\\./g, with)`: each escaped character, with its backslash, as `with`. Text's page code counts a character
/// outside the Basic Multilingual Plane as two (UTF-16), and `.` takes only the first: the second stays, as a character
/// that is no letter, digit, space or punctuation.
fn unescaped(s: &[char], with: char) -> Vec<char> {
    let mut out = Vec::with_capacity(s.len());
    let mut i = 0;
    while i < s.len() {
        if s[i] == '\\' && s.get(i + 1).is_some_and(|&c| !line_end(c)) {
            out.push(with);
            if !bmp(s[i + 1]) {
                out.push(SECOND_HALF);
            }
            i += 2;
            continue;
        }
        out.push(s[i]);
        i += 1;
    }
    out
}

struct Foreign;
type Res<T> = Result<T, Foreign>;

// ---------- markdown.js: one line of text ----------
// A link is kept as the exact characters that spell it: nothing inside one is read as formatting or ever escaped.

static LINK: OnceLock<Regex> = OnceLock::new();
static BARE_URL: OnceLock<Regex> = OnceLock::new();

/// The length in characters of a link or bare URL starting at `i`, or 0.
fn token_at(s: &[char], i: usize) -> usize {
    let r = match s.get(i) {
        Some('[') => LINK.get_or_init(|| {
            let (d, w) = (DOT, WS);
            let esc = format!(r"\\{d}");
            Regex::new(&format!(
                r#"^\[(?:[^\[\]\\\n]|{esc})*\]\((?:<[^<>\n]*>|(?:[^{w}()\\]|{esc}|\((?:[^{w}()\\]|{esc})*\))*)(?:[ \t]+(?:"(?:[^"\\\n]|{esc})*"|'(?:[^'\\\n]|{esc})*'))?\)"#
            ))
            .unwrap()
        }),
        Some('h') if s[i..].starts_with(&['h', 't', 't', 'p']) => {
            BARE_URL.get_or_init(|| Regex::new(&format!(r"^https?://[^{WS}<>\[\]`\\]+")).unwrap())
        }
        _ => return 0,
    };
    let rest: String = s[i..].iter().collect();
    r.find(&rest).map(|m| rest[..m.end()].chars().count()).unwrap_or(0)
}

/// A code span: a run of backticks, the text after it, and the next run of exactly as many. (its run's length, where it
/// ends or 0 when nothing closes it)
fn code_end(s: &[char], i: usize) -> (usize, usize) {
    let mut n = 1;
    while s.get(i + n) == Some(&'`') {
        n += 1;
    }
    let mut j = i + n;
    while j < s.len() {
        if s[j] != '`' {
            j += 1;
            continue;
        }
        let mut m = 1;
        while s.get(j + m) == Some(&'`') {
            m += 1;
        }
        if m == n {
            return (n, j + m);
        }
        j += m;
    }
    (n, 0)
}

/// A link's own text may hold code spans, as long as each closes inside it. A backtick that would pair with one outside
/// the link, or in its address, could make CommonMark read the line another way.
fn check_link_ticks(t: &[char]) -> Res<()> {
    let mut close = 1;
    while t.get(close).is_some_and(|&c| c != ']') {
        close += if t[close] == '\\' { 2 } else { 1 };
    }
    if t.get(close..).is_some_and(|r| r.contains(&'`')) {
        return Err(Foreign);
    }
    let text = &t[1..close.min(t.len())];
    let mut i = 0;
    while i < text.len() {
        if text[i] == '\\' {
            i += 2;
        } else if text[i] == '`' {
            let (_, end) = code_end(text, i);
            if end == 0 {
                return Err(Foreign);
            }
            i = end;
        } else {
            i += 1;
        }
    }
    Ok(())
}

/// A code span (`code`) or a link (no code) in a paragraph's text, from `a` to `b`.
struct Span {
    a: usize,
    b: usize,
    code: Option<String>,
}

/// Code spans and links, left to right. CommonMark reads code spans before anything else, so a span opened first takes
/// precedence over a link or a star that starts inside it.
fn spans_of(s: &[char], cell: bool) -> Res<Vec<Span>> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < s.len() {
        if s[i] == '\\' && s.get(i + 1).is_some_and(|&c| is_punct(c)) {
            i += 2;
            continue;
        }
        if s[i] == '`' {
            let (n, end) = code_end(s, i);
            if end == 0 {
                i += n;
                continue;
            }
            let mut code: String = s[i + n..end - n].iter().collect();
            if code.contains('\n') {
                return Err(Foreign);
            }
            // in a table, a pipe in code is written \| like everywhere else in a cell
            if cell {
                code = code.replace("\\|", "|");
            }
            let c: Vec<char> = code.chars().collect();
            if c.len() > 2 && c[0] == ' ' && c[c.len() - 1] == ' ' && c.iter().any(|&x| x != ' ') {
                code = c[1..c.len() - 1].iter().collect();
            }
            if code.is_empty() {
                return Err(Foreign);
            }
            out.push(Span { a: i, b: end, code: Some(code) });
            i = end;
            continue;
        }
        let link = token_at(s, i);
        if link > 0 {
            if s[i..i + link].contains(&'`') {
                check_link_ticks(&s[i..i + link])?;
            }
            out.push(Span { a: i, b: i + link, code: None });
            i += link;
            continue;
        }
        i += 1;
    }
    Ok(out)
}

const HOLE: char = '\u{E000}';
const CODE_HOLE: char = '\u{E001}';
const ESCAPE_HOLE: char = '\u{E002}';
/// What is left of an escaped character outside the Basic Multilingual Plane (see `unescaped`).
const SECOND_HALF: char = '\u{E003}';

fn without_spans(s: &[char], spans: &[Span]) -> Vec<char> {
    let mut out = Vec::new();
    let mut at = 0;
    for t in spans {
        out.extend_from_slice(&s[at..t.a]);
        out.push(if t.code.is_some() { CODE_HOLE } else { HOLE });
        at = t.b;
    }
    out.extend_from_slice(&s[at..]);
    out
}

static REF_LINK: OnceLock<Regex> = OnceLock::new();
static HTML: OnceLock<Regex> = OnceLock::new();
static ENTITY: OnceLock<Regex> = OnceLock::new();

fn entity_re() -> &'static Regex {
    re(&ENTITY, r"&(#\d+|#[xX][0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]*);")
}

/// Things that would mean something the article view can't show.
fn check_inline(raw: &[char], spans: &[Span]) -> Res<()> {
    let s = without_spans(raw, spans);
    // an escaped character stands in its place as something that means nothing: [a]\*(b) is no link, ~\~ no strikethrough
    let bare: String = unescaped(&s, ESCAPE_HOLE).into_iter().collect();
    let refs = REF_LINK.get_or_init(|| Regex::new(&format!(r"!\[|\[[^\]]*\][{WS}]*[(\[]|\[\^")).unwrap());
    if bare.contains(&format!("!{HOLE}"))
        || refs.is_match(&bare)
        || re(&HTML, r"<[a-zA-Z/!?]").is_match(&bare)
        || entity_re().is_match(&bare)
        || bare.contains("~~")
    {
        return Err(Foreign);
    }
    // a line ending in an odd number of backslashes: a hard break
    for line in s.split(|&c| c == '\n') {
        if line.iter().rev().take_while(|&&c| c == '\\').count() % 2 == 1 {
            return Err(Foreign);
        }
    }
    let plain = unescaped(&s, 'x');
    let mut i = 0;
    while i < plain.len() {
        if plain[i] != '_' {
            i += 1;
            continue;
        }
        let mut a = i;
        while a > 0 && plain[a - 1] == '_' {
            a -= 1;
        }
        let mut b = i;
        while b + 1 < plain.len() && plain[b + 1] == '_' {
            b += 1;
        }
        let before = if a > 0 { Some(plain[a - 1]) } else { None };
        let after = plain.get(b + 1).copied();
        // inside a word it is just a character (snake_case); at a word's edge it would be emphasis
        let inside = before.is_some_and(is_word) && after.is_some_and(is_word);
        if !inside && (after.is_some_and(|c| !ws(c)) || before.is_some_and(|c| !ws(c))) {
            return Err(Foreign);
        }
        i = b + 1;
    }
    Ok(())
}

/// A piece of a line: its text, bold, italic, code.
type Piece = (String, bool, bool, bool);

/// The pieces of a line, with escapes resolved; each code span is a piece of its own. `first_stars`: a long run of
/// stars ends what is open with its first stars (find_close).
fn runs_of_md(s: &[char], spans: &[Span], first_stars: bool) -> Res<Vec<Piece>> {
    let at: std::collections::HashMap<usize, &Span> = spans.iter().map(|t| (t.a, t)).collect();
    let code_ends: std::collections::HashSet<usize> = spans.iter().filter(|t| t.code.is_some()).map(|t| t.b).collect();
    struct Walk<'a> {
        s: &'a [char],
        at: std::collections::HashMap<usize, &'a Span>,
        code_ends: std::collections::HashSet<usize>,
        first_stars: bool,
        out: Vec<Piece>,
    }
    impl Walk<'_> {
        fn push(&mut self, t: &str, strong: bool, em: bool, code: bool) {
            if t.is_empty() {
                return;
            }
            if let Some(l) = self.out.last_mut() {
                if !code && !l.3 && l.1 == strong && l.2 == em {
                    l.0.push_str(t);
                    return;
                }
            }
            self.out.push((t.to_string(), strong, em, code));
        }
        fn walk(&mut self, from: usize, to: usize, strong: bool, em: bool) -> Res<()> {
            let s = self.s;
            let mut i = from;
            let mut text = String::new();
            while i < to {
                let c = s[i];
                if c == '\\' && i + 1 < to && is_punct(s[i + 1]) {
                    text.push(s[i + 1]);
                    i += 2;
                    continue;
                }
                if let Some(span) = self.at.get(&i) {
                    let (b, code) = (span.b, span.code.clone());
                    match code {
                        Some(code) => {
                            self.push(&text, strong, em, false);
                            text.clear();
                            self.push(&code, strong, em, true);
                        }
                        None => text.extend(&s[i..b]),
                    }
                    i = b;
                    continue;
                }
                if c != '*' {
                    text.push(c);
                    i += 1;
                    continue;
                }
                let mut n = 1;
                while i + n < to && s[i + n] == '*' {
                    n += 1;
                }
                let next = if i + n < to { Some(s[i + n]) } else { None };
                let close = match next {
                    Some(c) if !ws(c) => {
                        find_close(s, i + n, to, n.min(3), &self.at, &self.code_ends, self.first_stars)?
                    }
                    _ => None,
                };
                let Some(close) = close else {
                    text.extend(&s[i..i + n]);
                    i += n;
                    continue;
                };
                // next to a code span a star follows CommonMark's rule for punctuation: a**`x`** is not bold there
                if self.at.get(&(i + n)).is_some_and(|t| t.code.is_some()) && !loose(i.checked_sub(1).map(|p| s[p])) {
                    return Err(Foreign);
                }
                self.push(&text, strong, em, false);
                text.clear();
                let k = n.min(3);
                let lead: String = s[i..i + n - k].iter().collect();
                self.push(&lead, strong, em, false);
                match k {
                    3 => self.walk(i + n, close, true, true)?,
                    2 => self.walk(i + n, close, true, em)?,
                    _ => self.walk(i + n, close, strong, true)?,
                }
                i = close + k;
            }
            self.push(&text, strong, em, false);
            Ok(())
        }
    }
    let mut w = Walk { s, at, code_ends, first_stars, out: Vec::new() };
    w.walk(0, s.len(), false, false)?;
    Ok(w.out)
}

fn find_close(
    s: &[char],
    from: usize,
    to: usize,
    k: usize,
    at: &std::collections::HashMap<usize, &Span>,
    code_ends: &std::collections::HashSet<usize>,
    first_stars: bool,
) -> Res<Option<usize>> {
    let mut i = from;
    while i < to {
        if s[i] == '\\' {
            i += 2;
            continue;
        }
        if let Some(span) = at.get(&i) {
            i = span.b;
            continue;
        }
        if s[i] != '*' {
            i += 1;
            continue;
        }
        let mut n = 1;
        while i + n < to && s[i + n] == '*' {
            n += 1;
        }
        let closes = !ws(s[i - 1]);
        // a run of exactly this length ends it; a longer run ends it with its last stars (**a *b***: its first star
        // ends the italic inside), or with its first ones when the rest open what comes next (**bold***italic*)
        let found = if closes && n == k {
            Some(i)
        } else if closes && n > k && first_stars {
            Some(i)
        } else if closes && n > k && n == 3 {
            Some(i + n - k)
        } else {
            None
        };
        if let Some(found) = found {
            if code_ends.contains(&i) && !loose(s.get(i + n).copied()) {
                return Err(Foreign);
            }
            return Ok(Some(found));
        }
        i += n;
    }
    Ok(None)
}

fn inline_nodes(s: &str, cell: bool) -> Res<Vec<Inline>> {
    let chars: Vec<char> = s.chars().collect();
    let spans = spans_of(&chars, cell)?;
    check_inline(&chars, &spans)?;
    let read = |first_stars: bool| -> Res<Vec<Inline>> {
        let mut nodes = Vec::new();
        for (t, strong, em, code) in runs_of_md(&chars, &spans, first_stars)? {
            let marks = Marks { strong, em, code, ..Default::default() };
            // a paragraph's lines: a line break between them
            for (k, part) in t.split('\n').enumerate() {
                if k > 0 {
                    nodes.push(Inline::Break(Marks::default()));
                }
                if !part.is_empty() {
                    nodes.push(Inline::Text(part.into(), marks.clone()));
                }
            }
        }
        Ok(join_texts(nodes))
    };
    // stars have many tricky readings; only the plain, unambiguous way of writing them is trusted. Bold right before
    // italic (**bold***italic*) is the one run of stars that both ends and starts, read the other way when the first
    // reading doesn't write back the same
    let same = |nodes: &[Inline]| !s.contains('*') || inline_text(nodes, cell, true) == s;
    let nodes = read(false)?;
    if same(&nodes) {
        return Ok(nodes);
    }
    if s.contains("***") {
        let other = read(true)?;
        if same(&other) {
            return Ok(other);
        }
    }
    Err(Foreign)
}

// ---------- markdown.js: the document to Markdown ----------

static LINK_LIKE: OnceLock<Regex> = OnceLock::new();

/// A link the way it is read: one with a backtick that would pair outside it isn't a link, its characters are escaped.
fn link_at(t: &[char], i: usize) -> usize {
    let n = token_at(t, i);
    if n == 0 || !t[i..i + n].contains(&'`') {
        return n;
    }
    if check_link_ticks(&t[i..i + n]).is_ok() { n } else { 0 }
}

fn escape_text(t: &str, cell: bool) -> String {
    let t: Vec<char> = t.chars().collect();
    let link_like = LINK_LIKE.get_or_init(|| Regex::new(&format!(r"\[[^\]]*\][{WS}]*[(\[:]")).unwrap());
    let mut out = String::new();
    let mut i = 0;
    while i < t.len() {
        let c = t[i];
        let prev = if i > 0 { Some(t[i - 1]) } else { None };
        let next = t.get(i + 1).copied();
        let link = if c == '\\' { 0 } else { link_at(&t, i) };
        if link > 0 {
            out.extend(&t[i..i + link]);
            i += link;
            continue;
        }
        let rest = || t[i..].iter().collect::<String>();
        match c {
            '\\' => out.push_str(if next.is_none_or(is_punct) { "\\\\" } else { "\\" }),
            '*' => out.push_str(if prev.is_some_and(ws) && next.is_some_and(ws) { "*" } else { "\\*" }),
            '`' => out.push_str("\\`"),
            '[' => out.push_str(if link_like.is_match(&rest()) || next == Some('^') { "\\[" } else { "[" }),
            '!' if next == Some('[') => out.push_str("\\!"),
            '<' => out.push_str(if next.is_some_and(|n| n.is_ascii_alphabetic() || "/!?".contains(n)) {
                "\\<"
            } else {
                "<"
            }),
            '&' => out.push_str(if entity_re().find(&rest()).is_some_and(|m| m.start() == 0) { "\\&" } else { "&" }),
            '~' if next == Some('~') || prev == Some('~') => out.push_str("\\~"),
            '_' => out.push_str(if prev.is_some_and(is_word) && next.is_some_and(is_word) {
                "_"
            } else if prev.is_some_and(|p| !ws(p)) || next.is_some_and(|n| !ws(n)) {
                "\\_"
            } else {
                "_"
            }),
            '|' if cell => out.push_str("\\|"),
            c => out.push(c),
        }
        i += 1;
    }
    out
}

static ANY_DELIM: OnceLock<Regex> = OnceLock::new();

/// Any delimiter row GFM takes, aligned ones too: a line like this under another makes that one a table's header.
fn any_delim(l: &str) -> bool {
    re(&ANY_DELIM, r"^\|?[ \t]*:?-+:?[ \t]*(\|[ \t]*:?-+:?[ \t]*)*\|?$").is_match(l)
}

/// JavaScript's lookahead `(?=\s|$)`: what follows `end` is a space or nothing.
fn space_or_end(s: &str, end: usize) -> bool {
    s[end..].chars().next().is_none_or(ws)
}

/// What would start another block at the beginning of a line, escaped.
fn text_start(src: &str) -> String {
    let mut s = src.to_string();
    let hashes = s.chars().take_while(|&c| c == '#').count();
    if (1..=6).contains(&hashes) && space_or_end(&s, hashes) {
        s.insert(0, '\\');
    }
    if s.starts_with(['-', '+']) && space_or_end(&s, 1) {
        s.insert(0, '\\');
    }
    let digits = s.chars().take_while(char::is_ascii_digit).count();
    if (1..=9).contains(&digits) && s[digits..].starts_with(['.', ')']) && space_or_end(&s, digits + 1) {
        s.insert(digits, '\\');
    }
    if s.starts_with('>') {
        s.insert(0, '\\');
    }
    // /^(-{3,}|=+)\s*$/ -> '\\$1'
    let run = |c: char| s.chars().take_while(|&x| x == c).count();
    let (dashes, equals) = (run('-'), run('='));
    let mark = if dashes >= 3 { dashes } else { equals };
    if mark > 0 && s[mark..].chars().all(ws) {
        s = format!("\\{}", &s[..mark]);
    }
    // a table's delimiter row, which would make the line above it a table's header
    if s.starts_with(['-', '|', ':']) && any_delim(src) {
        s.insert(0, '\\');
    }
    s
}

/// Code as a span: fenced by the shortest run of backticks that isn't in it, with a space inside each fence when the
/// code starts or ends with a backtick, or with a space at both ends (CommonMark takes one off each side).
fn code_span(t: &str, cell: bool) -> String {
    // a cell's pipes are written \| even in code; a backslash right before one can't be written there
    if cell && t.contains("\\|") {
        return escape_text(t, cell);
    }
    let t = if cell { t.replace('|', "\\|") } else { t.to_string() };
    let mut runs = std::collections::HashSet::new();
    let mut n = 0;
    for c in t.chars().chain(std::iter::once('\0')) {
        if c == '`' {
            n += 1;
        } else if n > 0 {
            runs.insert(n);
            n = 0;
        }
    }
    let mut n = 1;
    while runs.contains(&n) {
        n += 1;
    }
    let fence = "`".repeat(n);
    let pad = if t.starts_with('`')
        || t.ends_with('`')
        || (t.starts_with(' ') && t.ends_with(' ') && t.chars().any(|c| c != ' '))
    {
        " "
    } else {
        ""
    };
    format!("{fence}{pad}{t}{pad}{fence}")
}

/// A piece to write: words, code, or a line break.
struct Kid {
    text: String,
    strong: bool,
    em: bool,
    code: bool,
    br: bool,
}

fn delims(k: Option<&Kid>) -> Vec<&'static str> {
    let mut d = Vec::new();
    if let Some(k) = k {
        if k.strong {
            d.push("**");
        }
        if k.em {
            d.push("*");
        }
    }
    d
}

/// `breaks`: a line break is written as one (a paragraph); elsewhere (a heading, a cell) it becomes a space.
fn inline_text(nodes: &[Inline], cell: bool, breaks: bool) -> String {
    let mut kids: Vec<Kid> = Vec::new();
    for n in nodes {
        match n {
            Inline::Break(_) if !breaks => {
                kids.push(Kid { text: " ".into(), strong: false, em: false, code: false, br: false })
            }
            Inline::Break(_) => kids.push(Kid { text: String::new(), strong: false, em: false, code: false, br: true }),
            Inline::Text(t, m) => {
                // next pieces of code with the same bold and italic are written as one
                if let Some(last) = kids.last_mut() {
                    if m.code && last.code && last.strong == m.strong && last.em == m.em {
                        last.text.push_str(t);
                        continue;
                    }
                }
                kids.push(Kid { text: t.clone(), strong: m.strong, em: m.em, code: m.code, br: false });
            }
        }
    }
    let mut open: Vec<&'static str> = Vec::new();
    let mut out = String::new();
    fn close_to(open: &mut Vec<&'static str>, out: &mut String, keep: usize) {
        while open.len() > keep {
            out.push_str(open.pop().unwrap());
        }
    }
    let common = |open: &[&str], want: &[&str]| open.iter().take_while(|o| want.contains(o)).count();
    // the next piece that isn't a line break: emphasis stays open over a break only if the words after it have it too
    let after = |i: usize| kids[i + 1..].iter().find(|k| !k.br);
    let mut line_start = false;
    for (i, child) in kids.iter().enumerate() {
        if child.br {
            let keep = out.trim_end_matches([' ', '\t']).len();
            out.truncate(keep);
            let c = common(&open, &delims(after(i)));
            close_to(&mut open, &mut out, c);
            out.push('\n');
            line_start = true;
            continue;
        }
        let want = delims(Some(child));
        // a mark can't start or end against a space, so spaces at a mark's edge stay outside it; code keeps its own
        let text = child.text.as_str();
        let (lead, mid, trail) = if child.code {
            ("", text, "")
        } else {
            let lead_end = text.len() - text.trim_start_matches(ws).len();
            let core = text.trim_matches(ws);
            let trail_start = if core.is_empty() { text.len() } else { lead_end + core.len() };
            (&text[..lead_end], core, &text[trail_start..])
        };
        let c = common(&open, &want);
        close_to(&mut open, &mut out, c);
        // a line starts with its words: spaces there would be read as indentation
        if !line_start {
            out.push_str(lead);
        }
        if !mid.is_empty() {
            for d in want {
                if !open.contains(&d) {
                    out.push_str(d);
                    open.push(d);
                }
            }
            out.push_str(&if child.code { code_span(mid, cell) } else { escape_text(mid, cell) });
            line_start = false;
        }
        if !trail.is_empty() {
            let c = common(&open, &delims(after(i)));
            close_to(&mut open, &mut out, c);
            out.push_str(trail);
        }
    }
    close_to(&mut open, &mut out, 0);
    out
}

/// A paragraph: each of its lines must not read as the start of another block.
fn line_of(kids: &[Inline]) -> String {
    trim(&inline_text(kids, false, true)).split('\n').map(text_start).collect::<Vec<_>>().join("\n")
}

/// A table's words in its grid: a merged cell's words where it starts, and nothing in the other places it covers, so
/// every row has a place for each column (markdown.js's `tableGrid`).
fn laid_out(rows: &[TRow]) -> Vec<Vec<String>> {
    let mut out: Vec<Vec<Option<String>>> = vec![Vec::new(); rows.len()];
    for (r, row) in rows.iter().enumerate() {
        let mut col = 0;
        for c in &row.cells {
            while out[r].get(col).is_some_and(Option::is_some) {
                col += 1;
            }
            let (w, h) = (c.colspan.max(1) as usize, (c.rowspan.max(1) as usize).min(rows.len() - r));
            for (dr, line) in out[r..r + h].iter_mut().enumerate() {
                if line.len() < col + w {
                    line.resize(col + w, None);
                }
                for (dc, place) in line[col..col + w].iter_mut().enumerate() {
                    *place = Some(if dr == 0 && dc == 0 { cell_text(c) } else { String::new() });
                }
            }
            col += w;
        }
    }
    let width = out.iter().map(Vec::len).max().unwrap_or(0);
    out.into_iter()
        .map(|mut line| {
            line.resize(width, None);
            line.into_iter().map(Option::unwrap_or_default).collect()
        })
        .collect()
}

fn cell_text(c: &TCell) -> String {
    c.kids
        .iter()
        .map(|b| match b {
            Node::Text(t) => trim(&inline_text(&t.kids, true, false)).to_string(),
            Node::Code { text, .. } => {
                trim(&inline_text(&[Inline::Text(text.clone(), Marks::default())], true, false)).to_string()
            }
            other => text_content(other).replace('|', "\\|"),
        })
        .collect::<Vec<_>>()
        .join("<br>")
}

static BOX_START: OnceLock<Regex> = OnceLock::new();

/// A code block: the code between two fences. A line of the code that CommonMark would read as the closing fence makes
/// the fence one longer.
fn fence_text(info: &str, fence: &str, code: &str) -> String {
    // a backtick fence can't have a backtick after it
    let mut fence = if fence.starts_with('`') && info.contains('`') { "~~~".to_string() } else { fence.to_string() };
    let lines: Vec<&str> = code.split('\n').collect();
    let closes = |f: &str| {
        let mark = f.chars().next().unwrap();
        lines.iter().any(|l| closing(l).is_some_and(|(c, n)| c == mark && n >= f.chars().count()))
    };
    while closes(&fence) {
        let mark = fence.chars().next().unwrap();
        fence.push(mark);
    }
    let body = if code.is_empty() { String::new() } else { format!("{code}\n") };
    format!("{fence}{info}\n{body}{fence}")
}

/// A line CommonMark reads as a closing fence: up to three spaces, three or more of one mark, only spaces or tabs after.
/// (the mark, how many)
fn closing(l: &str) -> Option<(char, usize)> {
    let spaces = l.chars().take_while(|&c| c == ' ').count();
    if spaces > 3 {
        return None;
    }
    let rest = &l[spaces..];
    let mark = rest.chars().next().filter(|c| *c == '`' || *c == '~')?;
    let n = rest.chars().take_while(|&c| c == mark).count();
    (n >= 3 && rest[n..].chars().all(|c| c == ' ' || c == '\t')).then_some((mark, n))
}

static ALERT_TAG: OnceLock<Regex> = OnceLock::new();
const ALERTS: [&str; 5] = ["note", "tip", "important", "warning", "caution"];

/// `[!NOTE]` and GitHub's four others, alone on a quote's first line.
fn alert_of(l: &str) -> Option<String> {
    let m = re(&ALERT_TAG, r"^\[!([a-zA-Z]+)\]$").captures(l)?;
    let kind = m[1].to_lowercase();
    ALERTS.contains(&kind.as_str()).then_some(kind)
}

/// A quote: each line behind "> ", an empty one behind ">" alone, a blank line between paragraphs. An alert starts with
/// its tag; a plain quote whose words start like one is escaped, or it would read as an alert.
fn quote_text(alert: &Option<String>, tag: &Option<String>, kids: &[Node]) -> String {
    let mut lines: Vec<String> = Vec::new();
    if let Some(a) = alert {
        lines.push(tag.clone().unwrap_or_else(|| format!("[!{}]", a.to_uppercase())));
    }
    for p in kids {
        // a paragraph emptied has nothing to write
        if matches!(p, Node::Text(t) if t.kids.is_empty()) {
            continue;
        }
        let mut text = block_text(p, "");
        if lines.is_empty() && alert_of(text.split('\n').next().unwrap_or("")).is_some() {
            text.insert(0, '\\');
        }
        if !lines.is_empty() && alert.is_none() || lines.len() > 1 {
            lines.push(String::new());
        }
        lines.extend(text.split('\n').map(str::to_string));
    }
    lines.iter().map(|l| if l.is_empty() { ">".to_string() } else { format!("> {l}") }).collect::<Vec<_>>().join("\n")
}

fn block_text(node: &Node, indent: &str) -> String {
    match node {
        Node::Text(t) if t.level == 0 => line_of(&t.kids),
        Node::Text(t) => format!("{} {}", "#".repeat(t.level as usize), trim(&inline_text(&t.kids, false, false))),
        Node::Rule => "---".into(),
        Node::Code { info, fence, text } => fence_text(info, fence, text),
        Node::Quote { alert, tag, kids } => quote_text(alert, tag, kids),
        Node::Image { src, alt, .. } => format!("![{}]({src})", escape_text(alt, false)),
        Node::Bullet { .. } | Node::Ordered { .. } => {
            let (ordered, start, marker, loose, items) = match node {
                Node::Bullet { marker, loose, items, .. } => (false, 0, marker.clone(), *loose, items),
                Node::Ordered { start, loose, items, .. } => (true, *start, String::new(), *loose, items),
                _ => unreachable!(),
            };
            let mut lines = Vec::new();
            for (i, item) in items.iter().enumerate() {
                let mark = if ordered { format!("{}. ", start + i as u64) } else { format!("{marker} ") };
                // a task's box goes before its words; the article view has boxes in bullet lists only
                let task = if ordered { None } else { item.task };
                let bx = task.map(|t| format!("[{t}] ")).unwrap_or_default();
                let pad = format!("{indent}{}", " ".repeat(mark.chars().count()));
                let mut first = true;
                let mut body = Vec::new();
                for b in &item.kids {
                    let text = block_text(b, &pad);
                    if first {
                        // words that start like a box are escaped, or they would read as one; after a box they can't
                        let words = if task.is_some() {
                            text
                        } else {
                            re(&BOX_START, r"^\[([ xX])\]").replace(&text, "\\[$1]").into_owned()
                        };
                        body.push(format!("{indent}{mark}{bx}{}", words.replace('\n', &format!("\n{pad}"))));
                        first = false;
                    } else if matches!(b, Node::Bullet { .. } | Node::Ordered { .. }) {
                        body.push(text);
                    } else {
                        body.push(text.split('\n').map(|l| format!("{pad}{l}")).collect::<Vec<_>>().join("\n"));
                    }
                }
                lines.push(body.join("\n"));
            }
            lines.join(if loose { "\n\n" } else { "\n" })
        }
        Node::Table { rows, .. } => {
            let rows = laid_out(rows);
            let line = |cells: &[String]| format!("| {} |", cells.join(" | "));
            let Some(head) = rows.first() else { return String::new() };
            let mut out = vec![line(head), line(&head.iter().map(|_| "---".to_string()).collect::<Vec<_>>())];
            out.extend(rows[1..].iter().map(|r| line(r)));
            out.join("\n")
        }
        // Text writes a locked table as nothing at all; its words are known, so here they go in as a plain table
        Node::Locked { rows: Some(rows), .. } if !rows.is_empty() => {
            let line = |cells: &[String]| {
                format!(
                    "| {} |",
                    cells.iter().map(|c| escape_text(&c.replace('\n', " "), true)).collect::<Vec<_>>().join(" | ")
                )
            };
            let width = rows.iter().map(Vec::len).max().unwrap_or(1);
            let pad = |r: &Vec<String>| {
                let mut r = r.clone();
                r.resize(width, String::new());
                r
            };
            let mut out = vec![line(&pad(&rows[0])), line(&vec!["---".to_string(); width])];
            out.extend(rows[1..].iter().map(|r| line(&pad(r))));
            out.join("\n")
        }
        other => text_content(other),
    }
}

/// Every picture the document shows at block level (in lists too), in its order: `f` gets its address and gives the
/// new one, or None to leave the picture out.
pub fn each_image(doc: &mut Vec<Node>, f: &mut dyn FnMut(&str) -> Option<String>) {
    doc.retain_mut(|n| match n {
        Node::Image { src, .. } => match f(src) {
            Some(new) => {
                *src = new;
                true
            }
            None => false,
        },
        Node::Bullet { items, .. } | Node::Ordered { items, .. } => {
            for item in items.iter_mut() {
                each_image(&mut item.kids, f);
            }
            true
        }
        _ => true,
    });
}

/// serializeMarkdown(doc, null): new Markdown for every block, a blank line between blocks.
pub fn serialize_markdown(doc: &[Node]) -> String {
    let parts: Vec<String> = doc
        .iter()
        .filter(|n| !matches!(n, Node::Text(t) if t.level == 0 && t.kids.is_empty()))
        // a quote whose words were all deleted goes with them
        .filter(|n| !matches!(n, Node::Quote { .. }) || !text_content(n).is_empty())
        .map(|n| block_text(n, ""))
        .collect();
    if parts.is_empty() {
        return String::new();
    }
    parts.join("\n\n") + "\n"
}

// ---------- markdown.js: Markdown to the document ----------

static LIST: OnceLock<Regex> = OnceLock::new();
static DELIM: OnceLock<Regex> = OnceLock::new();

fn list_re() -> &'static Regex {
    LIST.get_or_init(|| Regex::new(&format!(r"^(?:([-*+])|(\d{{1,9}})\.) ({DOT}*)$")).unwrap())
}

fn delim_re() -> &'static Regex {
    DELIM.get_or_init(|| Regex::new(&format!(r"^\|?[{WS}]*-+[{WS}]*(\|[{WS}]*-+[{WS}]*)*\|?$")).unwrap())
}

fn split_row(line: &str) -> Vec<String> {
    let mut s = trim(line);
    if let Some(r) = s.strip_prefix('|') {
        s = r;
    }
    if s.ends_with('|') && !s.ends_with("\\|") {
        s = &s[..s.len() - 1];
    }
    let chars: Vec<char> = s.chars().collect();
    let mut cells = Vec::new();
    let mut cur = String::new();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '\\' && i + 1 < chars.len() {
            cur.push(chars[i]);
            cur.push(chars[i + 1]);
            i += 2;
            continue;
        }
        if chars[i] == '|' {
            cells.push(std::mem::take(&mut cur));
        } else {
            cur.push(chars[i]);
        }
        i += 1;
    }
    cells.push(cur);
    cells.into_iter().map(|c| trim(&c).to_string()).collect()
}

/// A divider as the article view takes one: three or more of one mark, spaces between (`^([-*_])( *\1){2,}$`).
fn is_rule(l: &str) -> bool {
    let Some(mark) = l.chars().next().filter(|c| matches!(c, '-' | '*' | '_')) else { return false };
    l.chars().all(|c| c == mark || c == ' ') && l.ends_with(mark) && l.chars().filter(|&c| c == mark).count() >= 3
}

/// Any line CommonMark reads as a divider (`^ {0,3}([-*_])[ \t]*(\1[ \t]*){2,}$`).
fn any_rule(l: &str) -> bool {
    let spaces = l.chars().take_while(|&c| c == ' ').count();
    if spaces > 3 {
        return false;
    }
    let rest = &l[spaces..];
    let Some(mark) = rest.chars().next().filter(|c| matches!(c, '-' | '*' | '_')) else { return false };
    rest.chars().all(|c| c == mark || c == ' ' || c == '\t') && rest.chars().filter(|&c| c == mark).count() >= 3
}

/// `^#{1,6}(\s|$)`
fn heading_start(l: &str) -> bool {
    let n = l.chars().take_while(|&c| c == '#').count();
    (1..=6).contains(&n) && space_or_end(l, n)
}

fn check_line(l: &str) -> Res<()> {
    let bad = l.ends_with(ws)
        || l.starts_with(ws)
        || l.starts_with('>')
        || l.starts_with("~~~")
        || l.starts_with('<')
        || l.starts_with(":::")
        || l.starts_with("$$")
        // three backticks start a code block unless another backtick follows on the line (then it is inline code)
        || (l.starts_with("```") && !l.trim_start_matches('`').contains('`'))
        || {
            let n = l.chars().take_while(|&c| c == '#').count();
            (1..=6).contains(&n) && l[n..].starts_with('\t')
        }
        || any_rule(l)
        || (!l.is_empty() && (l.chars().all(|c| c == '=') || l.chars().all(|c| c == '-')))
        || l.strip_prefix('[').and_then(|r| r.find(']')).is_some_and(|e| e > 0 && l[1 + e + 1..].starts_with(':'))
        || {
            let n = l.chars().take_while(char::is_ascii_digit).count();
            (1..=9).contains(&n) && l[n..].starts_with(')') && l[n + 1..].chars().next().is_some_and(ws)
        };
    if bad { Err(Foreign) } else { Ok(()) }
}

/// A paragraph's next line, which CommonMark would read as the start of something else, or as its underline.
fn check_next_line(l: &str) -> Res<()> {
    check_line(l)?;
    if heading_start(l) || list_re().is_match(l) || any_delim(l) { Err(Foreign) } else { Ok(()) }
}

/// An item's words, which would be another block inside the item.
fn check_item_start(t: &str) -> Res<()> {
    if heading_start(t) || list_re().is_match(t) || any_rule(t) {
        return Err(Foreign);
    }
    check_line(t)
}

/// `lines[i].slice(n)`, by characters
fn after(line: &str, n: usize) -> &str {
    let at = line.char_indices().nth(n).map(|(b, _)| b).unwrap_or(line.len());
    &line[at..]
}

static BOX: OnceLock<Regex> = OnceLock::new();

fn parse_list(lines: &[&str], start: usize, indent: usize) -> Res<(Node, usize)> {
    let first = list_re().captures(after(lines[start], indent)).ok_or(Foreign)?;
    let ordered = first.get(1).is_none();
    let marker = first.get(1).map(|m| m.as_str().to_string()).unwrap_or_default();
    let first_num: u64 = first.get(2).map(|m| m.as_str().parse().unwrap_or(1)).unwrap_or(1);
    let mut items = Vec::new();
    let mut i = start;
    let mut loose: Option<bool> = None;
    let pad = " ".repeat(indent);
    loop {
        let m = list_re().captures(after(lines[i], indent)).ok_or(Foreign)?;
        let words0 = m.get(3).unwrap().as_str();
        // the item's further lines sit under its words, a task's box included
        let content_indent = indent + (lines[i].chars().count() - indent - words0.chars().count());
        // a task: a box, one space, then the words (GFM). Any other way of writing a box is left to the code view
        let bx = if ordered {
            None
        } else {
            BOX.get_or_init(|| Regex::new(&format!(r"^\[([ xX])\] ({DOT}*)$")).unwrap()).captures(words0)
        };
        let task = bx.as_ref().map(|b| b[1].chars().next().unwrap());
        let text = bx.as_ref().map_or(words0, |b| b.get(2).unwrap().as_str());
        if bx.is_none() && ["[ ]", "[x]", "[X]"].iter().any(|b| words0.starts_with(b)) {
            return Err(Foreign);
        }
        if text.is_empty() || text.ends_with(ws) || text.starts_with(ws) {
            return Err(Foreign);
        }
        check_item_start(text)?;
        // the item's words, its further lines under them, then any lists nested in it
        let mut words = vec![text.to_string()];
        let mut kids = Vec::new();
        let cpad = " ".repeat(content_indent);
        i += 1;
        while i < lines.len()
            && lines[i].starts_with(&cpad)
            && after(lines[i], content_indent).chars().next() != Some(' ')
            && !lines[i].is_empty()
        {
            let rest = after(lines[i], content_indent);
            let Some(nest) = list_re().captures(rest) else {
                if !kids.is_empty() {
                    return Err(Foreign);
                }
                check_next_line(rest)?;
                words.push(rest.to_string());
                i += 1;
                continue;
            };
            // right after words, a numbered list has to start at 1, or CommonMark reads it as more of the words
            if kids.is_empty() && nest.get(2).is_some_and(|n| n.as_str().parse::<u64>() != Ok(1)) {
                return Err(Foreign);
            }
            let (node, end) = parse_list(lines, i, content_indent)?;
            kids.push(node);
            i = end;
        }
        let mut all = vec![para(inline_nodes(&words.join("\n"), false)?)];
        all.extend(kids);
        items.push(Item { task, kids: all });
        if i >= lines.len() {
            break;
        }
        if !lines[i].is_empty() {
            let peek = if lines[i].starts_with(&pad) { list_re().captures(after(lines[i], indent)) } else { None };
            if let Some(peek) = peek.filter(|_| after(lines[i], indent).chars().next() != Some(' ')) {
                if if ordered {
                    peek.get(1).is_some()
                } else {
                    peek.get(1).map(|m| m.as_str()) != Some(marker.as_str())
                } {
                    return Err(Foreign);
                }
                if loose == Some(true) {
                    return Err(Foreign);
                }
                loose = Some(false);
                continue;
            }
            if indent > 0 && !lines[i].starts_with(&pad) {
                break;
            }
            if indent > 0 && list_re().is_match(lines[i].trim_start_matches(ws)) {
                break;
            }
            return Err(Foreign);
        }
        // one blank line, then another item of the same list: a loose list
        let mut j = i;
        while j < lines.len() && lines[j].is_empty() {
            j += 1;
        }
        let again =
            if j < lines.len() && lines[j].starts_with(&pad) && after(lines[j], indent).chars().next() != Some(' ') {
                list_re().captures(after(lines[j], indent))
            } else {
                None
            };
        let same = again.as_ref().is_some_and(|a| {
            if ordered { a.get(1).is_none() } else { a.get(1).map(|m| m.as_str()) == Some(marker.as_str()) }
        });
        if same {
            if j - i != 1 || indent > 0 || loose == Some(false) {
                return Err(Foreign);
            }
            loose = Some(true);
            i = j;
            continue;
        }
        if j < lines.len() && lines[j].starts_with(' ') {
            return Err(Foreign);
        }
        break;
    }
    let loose = loose.unwrap_or(false);
    let node = if ordered {
        Node::Ordered { start: first_num, loose, num: None, items }
    } else {
        Node::Bullet { marker, loose, num: None, items }
    };
    Ok((node, i))
}

/// An opening fence at the line's start: three or more backticks or tildes, then the info. After backticks the info has
/// none (then the line is inline code). (the fence, the info as written)
fn fence_at(l: &str) -> Option<(&str, &str)> {
    let mark = l.chars().next().filter(|c| *c == '`' || *c == '~')?;
    let n = l.chars().take_while(|&c| c == mark).count();
    if n < 3 || l.contains(['\u{2028}', '\u{2029}']) {
        return None;
    }
    let (fence, info) = l.split_at(n);
    (!(mark == '`' && info.contains('`'))).then_some((fence, info))
}

/// Lines that end a paragraph without a blank line before them, as CommonMark has it.
fn interrupts(l: &str) -> bool {
    l.starts_with('>') || fence_at(l).is_some()
}

fn parse_fence(lines: &[&str], i: usize, fence: &str, raw_info: &str) -> Res<(Node, usize)> {
    let info = trim(raw_info);
    if info.contains(['\\', '&']) {
        return Err(Foreign);
    }
    let mark = fence.chars().next().unwrap();
    for (j, l) in lines.iter().enumerate().skip(i + 1) {
        let Some((c, n)) = closing(l) else { continue };
        if c != mark || n < fence.len() {
            continue;
        }
        // the code ends at the first line that closes it; one written any other way than the opening fence is not kept
        if *l != fence {
            return Err(Foreign);
        }
        let text = lines[i + 1..j].join("\n");
        return Ok((Node::Code { info: info.to_string(), fence: fence.to_string(), text }, j + 1));
    }
    // CommonMark runs an unclosed block to the end of the file; that is almost always a mistake, so it is left alone
    Err(Foreign)
}

/// A quote: its lines start with ">" and one optional space; its paragraphs are read as paragraphs are anywhere. A line
/// right after it without ">" would still belong to its last paragraph (CommonMark's lazy continuation), and a quote
/// holding anything but paragraphs is more than the article view shows.
fn parse_quote(lines: &[&str], i: usize) -> Res<(Node, usize)> {
    let mut inner: Vec<&str> = Vec::new();
    let mut end = i;
    while end < lines.len() && lines[end].starts_with('>') {
        let l = &lines[end][1..];
        inner.push(l.strip_prefix(' ').unwrap_or(l));
        end += 1;
    }
    if end < lines.len() && !lines[end].is_empty() {
        return Err(Foreign);
    }
    let (mut k, mut alert, mut tag) = (0, None, None);
    if let Some(kind) = alert_of(inner[0]) {
        tag = Some(inner[0].to_string());
        alert = Some(kind);
        k = 1;
    }
    let mut kids = Vec::new();
    while k < inner.len() {
        if inner[k].is_empty() {
            k += 1;
            continue;
        }
        let (node, e) = parse_block(&inner, k)?;
        if !matches!(&node, Node::Text(t) if t.level == 0) {
            return Err(Foreign);
        }
        kids.push(node);
        k = e;
    }
    if kids.is_empty() {
        return Err(Foreign);
    }
    Ok((Node::Quote { alert, tag, kids }, end))
}

static HEADING: OnceLock<Regex> = OnceLock::new();
static HEADING_CLOSE: OnceLock<Regex> = OnceLock::new();
static PIC: OnceLock<Regex> = OnceLock::new();
static REMOTE: OnceLock<Regex> = OnceLock::new();

fn parse_block(lines: &[&str], i: usize) -> Res<(Node, usize)> {
    let l = lines[i];
    if is_rule(l) {
        return Ok((Node::Rule, i + 1));
    }
    if let Some((fence, info)) = fence_at(l) {
        return parse_fence(lines, i, fence, info);
    }
    if l.starts_with('>') {
        return parse_quote(lines, i);
    }
    check_line(l)?;
    if let Some(h) = HEADING.get_or_init(|| Regex::new(&format!(r"^(#{{1,6}}) ({DOT}+)$")).unwrap()).captures(l) {
        let body = h.get(2).unwrap().as_str();
        let close = HEADING_CLOSE.get_or_init(|| Regex::new(&format!(r"[{WS}]#+$")).unwrap());
        if close.is_match(body) || body.starts_with(ws) {
            return Err(Foreign);
        }
        let level = h[1].len() as u32;
        return Ok((Node::Text(Textblock { level, kids: inline_nodes(body, false)?, ..Default::default() }), i + 1));
    }
    if !l.is_empty() && l.len() <= 6 && l.chars().all(|c| c == '#') {
        return Err(Foreign);
    }
    if list_re().is_match(l) {
        return parse_list(lines, i, 0);
    }
    if let Some(p) = PIC.get_or_init(|| Regex::new(&format!(r"^!\[([^\]\\]*)\]\(([^(){WS}]+)\)$")).unwrap()).captures(l)
    {
        if re(&REMOTE, r"(?i)^(https?:)?//").is_match(&p[2]) {
            return Err(Foreign);
        }
        if i + 1 < lines.len() && !lines[i + 1].is_empty() {
            return Err(Foreign);
        }
        return Ok((Node::Image { alt: p[1].to_string(), src: p[2].to_string(), iid: None, rel: None }, i + 1));
    }
    if l.contains('|') && i + 1 < lines.len() && delim_re().is_match(lines[i + 1]) && lines[i + 1].contains('-') {
        let head = split_row(l);
        let width = head.len();
        if split_row(lines[i + 1]).len() != width {
            return Err(Foreign);
        }
        let cell = |head: bool, s: &str| -> Res<TCell> { Ok(TCell::new(head, vec![para(inline_nodes(s, true)?)])) };
        let mut rows =
            vec![TRow { cells: head.iter().map(|c| cell(true, c)).collect::<Res<Vec<_>>>()?, ..TRow::default() }];
        let mut j = i + 2;
        while j < lines.len() && !lines[j].is_empty() {
            if !lines[j].contains('|') || lines[j].ends_with(ws) {
                return Err(Foreign);
            }
            let cells = split_row(lines[j]);
            if cells.len() != width {
                return Err(Foreign);
            }
            rows.push(TRow {
                cells: cells.iter().map(|c| cell(false, c)).collect::<Res<Vec<_>>>()?,
                ..TRow::default()
            });
            j += 1;
        }
        return Ok((Node::Table { tid: None, tblpr: String::new(), grid: String::new(), rows }, j));
    }
    if any_delim(l) {
        return Err(Foreign);
    }
    // a paragraph runs to the next blank line, a line break between each of its lines
    let mut end = i + 1;
    while end < lines.len() && !lines[end].is_empty() && !interrupts(lines[end]) {
        check_next_line(lines[end])?;
        end += 1;
    }
    Ok((para(inline_nodes(&lines[i..end].join("\n"), false)?), end))
}

/// The article view of a Markdown file, or None: Text would show this file in its code view, where it is only text.
pub fn parse_markdown(src: &str) -> Option<Vec<Node>> {
    if src.contains('\r') || src.contains('\0') {
        return None;
    }
    let lines: Vec<&str> = src.split('\n').collect();
    let mut i = 0;
    while i < lines.len() && lines[i].is_empty() {
        i += 1;
    }
    if i == lines.len() {
        return Some(vec![para(Vec::new())]);
    }
    if lines[i] == "---" && i == 0 {
        return None;
    }
    let mut nodes = Vec::new();
    while i < lines.len() {
        let (node, end) = parse_block(&lines, i).ok()?;
        // new Markdown for this block must mean the same thing, or the file's meaning could change
        let again_text = block_text(&node, "");
        let again_lines: Vec<&str> = again_text.split('\n').collect();
        let (again, _) = parse_block(&again_lines, 0).ok()?;
        if again != node {
            return None;
        }
        let mut j = end;
        while j < lines.len() && lines[j].is_empty() {
            j += 1;
        }
        nodes.push(node);
        i = j;
    }
    Some(nodes)
}
