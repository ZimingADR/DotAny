//! Other word-processor formats, only ever read: Word 97–2003 (.doc), RTF and OpenDocument text (.odt).
//!
//! Each reader turns the file into the editor's blocks: paragraphs with their runs, headings, lists, tables and pictures.
//! Those blocks become a new Word package in memory, which is what the window shows, read-only, and what Save As writes.
//! The original file is never written. What a reader can't carry over (footnotes, comments, text boxes, links, nested
//! tables and the like) is never guessed at: the file says so with `missing`, and the page tells the person.

/// Something can't be shown or carried over; where it was noticed is kept for tests and for finding out why.
macro_rules! lack {
    ($sink:expr) => {
        $sink.lack(concat!(file!(), ":", line!()))
    };
}

mod doc;
mod odt;
mod rtf;

use crate::docx::{self, Block, Cell, Docx, ListRef, Opened, Para, Row, Run};

/// Which reader a file needs, from its first bytes; the name only decides that it opens read-only.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Kind {
    Doc,
    Rtf,
    Odt,
    /// A Word 2007+ file under an older name.
    Docx,
}

pub fn sniff(bytes: &[u8]) -> Option<Kind> {
    if bytes.starts_with(b"{\\rtf") {
        return Some(Kind::Rtf);
    }
    if bytes.starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) {
        return Some(Kind::Doc);
    }
    if bytes.starts_with(b"PK\x03\x04") {
        let names = docx::part_names_of(bytes)?;
        if names.iter().any(|n| n == "content.xml") {
            return Some(Kind::Odt);
        }
        if names.iter().any(|n| n == "word/document.xml") {
            return Some(Kind::Docx);
        }
    }
    None
}

/// A file of a kind Text doesn't read (a Word file from Word 95 or older, or an encrypted one), rather than a damaged one.
pub fn is_unsupported_kind(bytes: &[u8]) -> bool {
    sniff(bytes) == Some(Kind::Doc) && doc::is_unsupported_kind(bytes)
}

/// The file extensions that open here and are never written back.
pub fn is_read_only_format(ext: &str) -> bool {
    ["doc", "rtf", "odt"].iter().any(|e| e.eq_ignore_ascii_case(ext))
}

/// What a reader found.
#[derive(Debug, Default)]
pub struct Imported {
    pub blocks: Vec<Block>,
    /// Something in the file couldn't be shown and won't be in a saved copy.
    pub missing: bool,
    /// Where in the readers each missing thing was noticed.
    pub why: Vec<&'static str>,
}

pub fn read(bytes: &[u8]) -> Option<(Kind, Imported)> {
    let kind = sniff(bytes)?;
    let found = match kind {
        Kind::Rtf => rtf::read(bytes)?,
        Kind::Doc => doc::read(bytes)?,
        Kind::Odt => odt::read(bytes)?,
        Kind::Docx => return Some((kind, Imported::default())),
    };
    Some((kind, found))
}

/// The file as a Word document in memory, read-only. None if no reader can take it.
pub fn open(bytes: &[u8], source: &str) -> Option<(Docx, Opened)> {
    let (kind, found) = read(bytes)?;
    let (mut word, mut opened) = if kind == Kind::Docx {
        // the package itself is what a saved copy holds, byte for byte, so nothing in it is lost
        let (word, mut opened) = docx::open(bytes.to_vec()).ok()?;
        opened.has_locked = false;
        (word, opened)
    } else {
        let (blank, _) = docx::blank().ok()?;
        let made = blank.prepare(&found.blocks, None).ok()?;
        let (word, mut opened) = docx::open(made.next.bytes).ok()?;
        opened.has_locked = found.missing;
        (word, opened)
    };
    word.read_only = Some("format".into());
    opened.read_only = Some("format".into());
    opened.source = Some(source.to_lowercase());
    Some((word, opened))
}

// ---------- building blocks, shared by the readers ----------

/// How a run looks, without its words.
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct Look {
    pub b: bool,
    pub i: bool,
    pub u: bool,
    pub sz: Option<u32>,
    pub color: Option<String>,
}

/// Paragraph properties a reader collects; spacing and indents are in twips and travel as Word properties the toolbar
/// doesn't show.
#[derive(Clone, Debug, Default)]
pub(crate) struct ParaLook {
    pub heading: Option<u32>,
    pub align: Option<&'static str>,
    pub line: Option<u32>,
    pub line_twips: Option<i16>,
    pub before: Option<i32>,
    pub after: Option<i32>,
    pub left: Option<i32>,
    pub right: Option<i32>,
    pub first: Option<i32>,
    pub page_break: bool,
    pub list: Option<(&'static str, u32, u32)>,
}

impl ParaLook {
    fn apply(&self, p: &mut Para) {
        p.style = self.heading.filter(|l| (1..=3).contains(l)).map(|l| format!("h{l}"));
        p.align = self.align.map(str::to_string);
        p.line = self.line.filter(|l| *l > 0 && *l <= 2400);
        p.page_break = self.page_break;
        let mut ppr = String::new();
        if self.before.is_some() || self.after.is_some() || self.line_twips.is_some() {
            let b = self.before.unwrap_or(0).clamp(0, 31680);
            let a = self.after.unwrap_or(0).clamp(0, 31680);
            let l = match self.line_twips {
                Some(t) if t < 0 => format!(" w:line=\"{}\" w:lineRule=\"exact\"", (-t).clamp(1, 31680)),
                Some(t) if t > 0 => format!(" w:line=\"{}\" w:lineRule=\"atLeast\"", t.clamp(1, 31680)),
                _ => String::new(),
            };
            ppr.push_str(&format!("<w:spacing w:before=\"{b}\" w:after=\"{a}\"{l}/>"));
        }
        let ind = [("w:left", self.left), ("w:right", self.right)]
            .iter()
            .filter_map(|(k, v)| v.filter(|v| *v != 0).map(|v| format!(" {k}=\"{}\"", v.clamp(-31680, 31680))))
            .collect::<String>();
        let first = match self.first {
            Some(f) if f > 0 => format!(" w:firstLine=\"{}\"", f.min(31680)),
            Some(f) if f < 0 => format!(" w:hanging=\"{}\"", (-f).min(31680)),
            _ => String::new(),
        };
        // a list brings its own indents
        if (!ind.is_empty() || !first.is_empty()) && self.list.is_none() {
            ppr.push_str(&format!("<w:ind{ind}{first}/>"));
        }
        if self.page_break {
            ppr.push_str("<w:pageBreakBefore/>");
        }
        p.ppr = ppr;
        // a new list in the Word file has one kind at every level, so bullets and numbers inside one list go apart;
        // the numbers still count on across a bulleted level between them
        p.list = self.list.map(|(kind, level, key)| ListRef {
            kind: kind.into(),
            level: level.min(8),
            num: None,
            new: Some(key.saturating_mul(2) + u32::from(kind == "bullet")),
        });
    }
}

/// Narrower than this is not a column a person made (a tenth of a millimetre); wider than this is not a page (2 m).
const COLUMN_TWIPS: std::ops::RangeInclusive<u32> = 6..=113_000;

/// Cell edges this close together in different rows are one column edge: writers round, and a person dragging a
/// border lands a little off (a third of a millimetre).
const SAME_EDGE: i64 = 20;

/// Whether a cell starts a merge, continues the one before it, or neither, along one direction.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(crate) enum Part {
    #[default]
    Alone,
    First,
    Next,
}

/// How a cell from another format takes part in merged cells.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(crate) enum Shape {
    #[default]
    Own,
    /// Word's own formats (.doc, RTF) mark each cell: whether it starts a merge or continues the one before it, across
    /// the row and down the column.
    Flags { across: Part, down: Part },
    /// OpenDocument gives the cell that starts a merge the columns and rows it covers...
    Spans { cols: u32, rows: u32 },
    /// ...and puts a covered cell in every other place it covers.
    Covered,
}

/// Where a cell ends up in the table's grid: its first column, how many columns and rows it covers, and whether it is
/// covered by another cell and so isn't a cell of its own.
#[derive(Clone, Copy, Debug)]
struct Spot {
    col: usize,
    cols: usize,
    rows: usize,
    gone: bool,
}

/// Every cell's place in the grid, and the grid's column widths when the file gives them.
///
/// When every row gives its cell edges, the columns are all the edges of all the rows: a cell as wide as two cells in
/// another row covers two columns, as Word lays it out. Otherwise each cell is one column, and the widths come from the
/// table (OpenDocument's columns) when there is one for each.
fn place(rows: &[Row], edges: &[Option<Vec<i64>>], table: Option<&[u32]>) -> (Vec<Vec<Spot>>, Option<Vec<u32>>) {
    let spot = |col, cols| Spot { col, cols, rows: 1, gone: false };
    let by_edges = || -> Option<(Vec<Vec<Spot>>, Vec<u32>)> {
        if edges.len() != rows.len() {
            return None;
        }
        let mut all: Vec<i64> = Vec::new();
        for (row, e) in rows.iter().zip(edges) {
            let e = e.as_ref()?;
            if e.len() != row.cells.len() + 1 || e.windows(2).any(|w| w[1] <= w[0]) {
                return None;
            }
            all.extend(e);
        }
        all.sort_unstable();
        let mut lines: Vec<i64> = Vec::new();
        for e in all {
            if lines.last().is_none_or(|l| e - l > SAME_EDGE) {
                lines.push(e);
            }
        }
        // the line an edge belongs to: the last one at or before it, which is never further away than SAME_EDGE
        let line = |e: i64| lines.partition_point(|l| *l <= e) - 1;
        let mut spots = Vec::new();
        for (row, e) in rows.iter().zip(edges) {
            let e = e.as_ref()?;
            let mut out = Vec::with_capacity(row.cells.len());
            for w in e.windows(2) {
                let (a, b) = (line(w[0]), line(w[1]));
                if b <= a {
                    return None;
                }
                out.push(spot(a, b - a));
            }
            spots.push(out);
        }
        let widths: Vec<u32> = lines.windows(2).map(|w| u32::try_from(w[1] - w[0]).unwrap_or(0)).collect();
        widths.iter().all(|w| COLUMN_TWIPS.contains(w)).then_some((spots, widths))
    };
    if let Some((spots, widths)) = by_edges() {
        return (spots, Some(widths));
    }
    let spots: Vec<Vec<Spot>> = rows.iter().map(|r| (0..r.cells.len()).map(|i| spot(i, 1)).collect()).collect();
    let columns = rows.iter().map(|r| r.cells.len()).max().unwrap_or(0);
    let widths =
        table.filter(|t| t.len() == columns && t.iter().all(|w| COLUMN_TWIPS.contains(w))).map(<[u32]>::to_vec);
    (spots, widths)
}

/// The merges the cells' shapes ask for, where they fit together: a cell that continues one before it or above it
/// becomes part of that cell. One that has nothing to continue stays a cell of its own, and that the layout differs is
/// said; so are words in a cell that another covers, which Word doesn't show either.
fn merge(sink: &mut Sink, rows: &[Row], spots: &mut [Vec<Spot>], shapes: &[Vec<Shape>]) {
    let shape = |r: usize, i: usize| shapes.get(r).and_then(|s| s.get(i)).copied().unwrap_or_default();
    let has_words = |cell: &Cell| cell.paras.iter().any(|p| p.runs.iter().any(|r| !r.t.trim().is_empty()));
    // OpenDocument: each spanning cell's rectangle, as (top row, first column, columns, rows)
    let mut boxes: Vec<(usize, usize, usize, usize)> = Vec::new();
    // Word's formats: by first column, the cell going down from there, as (row, index)
    let mut down: std::collections::HashMap<usize, (usize, usize)> = std::collections::HashMap::new();
    for r in 0..spots.len() {
        // across the row first, then down: Word merges the cells across, and the wider cell then continues the one above
        let mut last: Option<usize> = None;
        for i in 0..spots[r].len() {
            match shape(r, i) {
                Shape::Flags { across: Part::Next, .. } => match last {
                    Some(l) if spots[r][l].col + spots[r][l].cols == spots[r][i].col => {
                        spots[r][l].cols += spots[r][i].cols;
                        spots[r][i].gone = true;
                        if has_words(&rows[r].cells[i]) {
                            lack!(sink);
                        }
                        continue;
                    }
                    _ => lack!(sink),
                },
                Shape::Spans { cols, .. } if cols > 1 => {
                    // the covered cells after it in the row are taken in below
                    let want = spots[r][i].col + cols as usize;
                    let mut end = spots[r][i].col + spots[r][i].cols;
                    let mut j = i + 1;
                    while end < want && j < spots[r].len() && shape(r, j) == Shape::Covered {
                        end = spots[r][j].col + spots[r][j].cols;
                        j += 1;
                    }
                    if end != want {
                        lack!(sink);
                    }
                    spots[r][i].cols = end - spots[r][i].col;
                }
                _ => {}
            }
            last = Some(i);
        }
        for i in 0..spots[r].len() {
            if spots[r][i].gone {
                continue;
            }
            let Spot { col, cols, .. } = spots[r][i];
            match shape(r, i) {
                Shape::Covered => {
                    let owner = boxes.iter().any(|&(top, c, w, h)| {
                        (top..top + h).contains(&r) && c <= col && col + cols <= c + w && (top, c) != (r, col)
                    });
                    if owner {
                        spots[r][i].gone = true;
                        if has_words(&rows[r].cells[i]) {
                            lack!(sink);
                        }
                    } else {
                        lack!(sink);
                    }
                }
                Shape::Spans { rows: h, .. } => {
                    let h = (h.max(1) as usize).min(spots.len() - r);
                    if h > 1 {
                        spots[r][i].rows = h;
                    }
                    boxes.push((r, col, cols, h));
                }
                Shape::Flags { down: Part::Next, .. } => match down.get(&col).copied() {
                    Some((ar, ai)) if spots[ar][ai].cols == cols && ar + spots[ar][ai].rows == r => {
                        spots[ar][ai].rows += 1;
                        spots[r][i].gone = true;
                        if has_words(&rows[r].cells[i]) {
                            lack!(sink);
                        }
                        continue;
                    }
                    _ => lack!(sink),
                },
                _ => {}
            }
            // a cell of its own here ends whatever went down through these columns
            down.retain(|c, _| *c < col || *c >= col + cols);
            if matches!(shape(r, i), Shape::Flags { down: Part::First, .. }) {
                down.insert(col, (r, i));
            }
        }
    }
}

/// Whether no two cells cover the same place.
fn apart(spots: &[Vec<Spot>]) -> bool {
    let mut taken = std::collections::HashSet::new();
    spots.iter().enumerate().all(|(r, row)| {
        row.iter()
            .filter(|s| !s.gone)
            .all(|s| (r..r + s.rows).all(|rr| (s.col..s.col + s.cols).all(|c| taken.insert((rr, c)))))
    })
}

/// The table's rows with each cell where `spots` puts it: covered cells left out, the others as wide and as tall as
/// they are, each with its width when the grid's widths are known. A row that doesn't reach across the table is filled
/// out with an empty cell where it falls short, and that the layout differs is said.
fn laid_out(sink: &mut Sink, rows: Vec<Row>, spots: &[Vec<Spot>], widths: Option<&[u32]>) -> (Vec<Row>, String) {
    let columns = spots.iter().flatten().filter(|s| !s.gone).map(|s| s.col + s.cols).max().unwrap_or(0);
    let columns = widths.map_or(columns, |w| w.len().max(columns));
    let width = |col: usize, cols: usize| -> String {
        match widths {
            Some(w) if col + cols <= w.len() => {
                format!("<w:tcW w:w=\"{}\" w:type=\"dxa\"/>", w[col..col + cols].iter().sum::<u32>())
            }
            _ => String::new(),
        }
    };
    // by column: how many more rows a cell above still covers
    let mut reach = vec![0usize; columns];
    let mut out = Vec::with_capacity(rows.len());
    for (r, row) in rows.into_iter().enumerate() {
        let mut taken: Vec<bool> = reach.iter().map(|n| *n > 0).collect();
        let mut placed: Vec<(usize, Cell)> = Vec::new();
        for (i, mut cell) in row.cells.into_iter().enumerate() {
            let s = spots[r][i];
            if s.gone {
                continue;
            }
            for c in s.col..s.col + s.cols {
                taken[c] = true;
                reach[c] = reach[c].max(s.rows);
            }
            cell.colspan = s.cols as u32;
            cell.rowspan = s.rows as u32;
            let w_tag = width(s.col, s.cols);
            cell.tcpr = if cell.tcpr.is_empty() { w_tag } else { format!("{w_tag}{}", cell.tcpr) };
            if cell.paras.is_empty() {
                cell.paras.push(Para::default());
            }
            placed.push((s.col, cell));
        }
        let mut c = 0;
        while c < columns {
            if taken[c] {
                c += 1;
                continue;
            }
            let start = c;
            while c < columns && !taken[c] {
                c += 1;
            }
            lack!(sink);
            let cell = Cell {
                paras: vec![Para::default()],
                tcpr: width(start, c - start),
                colspan: (c - start) as u32,
                ..Cell::default()
            };
            placed.push((start, cell));
        }
        placed.sort_by_key(|p| p.0);
        for n in reach.iter_mut() {
            *n = n.saturating_sub(1);
        }
        out.push(Row { cells: placed.into_iter().map(|p| p.1).collect(), trpr: row.trpr, prex: row.prex });
    }
    let grid = match widths {
        Some(w) if w.len() == columns => {
            let mut g = String::from("<w:tblGrid>");
            for w in w {
                g.push_str(&format!("<w:gridCol w:w=\"{w}\"/>"));
            }
            g.push_str("</w:tblGrid>");
            g
        }
        _ => {
            // without a width for every column, no cell gets one either: Word shares the page between them
            for cell in out.iter_mut().flat_map(|r| r.cells.iter_mut()) {
                if let Some(rest) = cell.tcpr.strip_prefix("<w:tcW ") {
                    if let Some(end) = rest.find("/>") {
                        cell.tcpr = rest[end + 2..].to_string();
                        continue;
                    }
                }
            }
            String::new()
        }
    };
    (out, grid)
}

/// Collects paragraphs, tables and pictures in reading order.
#[derive(Default)]
pub(crate) struct Sink {
    pub blocks: Vec<Block>,
    pub missing: bool,
    pub why: Vec<&'static str>,
    runs: Vec<Run>,
    /// A picture already stood for this paragraph, so an empty end to it adds nothing.
    had_picture: bool,
    rows: Vec<Row>,
    cells: Vec<Cell>,
    cell_paras: Vec<Para>,
    /// Each row's cell edges from left to right in twips, as its file gives them, beside `rows`.
    row_edges: Vec<Option<Vec<i64>>>,
    /// The edges given for the row being filled.
    pending_edges: Option<Vec<i64>>,
    /// How each row's cells take part in merged cells, beside `rows`.
    row_shapes: Vec<Vec<Shape>>,
    /// The shapes given for the row being filled.
    pending_shapes: Vec<Shape>,
    /// Column widths given once for the whole table being filled.
    table_widths: Option<Vec<u32>>,
    /// Table borders XML (`<w:tblBorders>...</w:tblBorders>`) collected from the file.
    pending_tblpr: String,
    /// Table horizontal alignment (`"center"` or `"right"`).
    pending_tbl_jc: Option<&'static str>,
    /// True if any cell in the current table carries explicit `tcPr` overrides.
    has_cell_tcpr: bool,
    /// Per-cell extra `tcPr` XML for the row being filled (e.g. `<w:tcBorders>`).
    pending_cell_tcpr: Vec<String>,
}

impl Sink {
    pub fn lack(&mut self, at: &'static str) {
        self.missing = true;
        if self.why.len() < 32 {
            self.why.push(at);
        }
    }

    pub fn text(&mut self, words: &str, look: &Look) {
        if words.is_empty() {
            return;
        }
        let same =
            |r: &Run| r.b == look.b && r.i == look.i && r.u == look.u && r.sz == look.sz && r.color == look.color;
        match self.runs.last_mut() {
            Some(last) if same(last) => last.t.push_str(words),
            _ => self.runs.push(Run {
                t: words.to_string(),
                b: look.b,
                i: look.i,
                u: look.u,
                sz: look.sz,
                color: look.color.clone(),
                extra: None,
            }),
        }
    }

    pub fn has_words(&self) -> bool {
        self.runs.iter().any(|r| !r.t.is_empty())
    }

    fn take_para(&mut self, look: &ParaLook) -> Para {
        let mut p = Para { runs: std::mem::take(&mut self.runs), ..Default::default() };
        look.apply(&mut p);
        p
    }

    /// The end of a paragraph; inside a table it belongs to the cell being filled.
    pub fn end_para(&mut self, look: &ParaLook, in_table: bool) {
        if in_table {
            let mut p = self.take_para(look);
            p.list = None;
            p.style = None;
            self.cell_paras.push(p);
            return;
        }
        self.close_table();
        if self.had_picture && self.runs.is_empty() {
            self.had_picture = false;
            return;
        }
        self.had_picture = false;
        let p = self.take_para(look);
        self.blocks.push(Block::Para(p));
    }

    pub fn end_cell(&mut self, look: &ParaLook) {
        if self.has_words() || self.cell_paras.is_empty() {
            self.end_para(look, true);
        } else {
            self.runs.clear();
        }
        let paras = std::mem::take(&mut self.cell_paras);
        self.cells.push(Cell { paras, ..Cell::default() });
    }

    /// The edges of the row being filled, in twips from the same left margin as every other row's: where its first
    /// cell starts, then where each cell ends.
    pub fn row_edges(&mut self, edges: Vec<i64>) {
        self.pending_edges = Some(edges);
    }

    /// How the cells of the row being filled take part in merged cells, in their order.
    pub fn row_shapes(&mut self, shapes: Vec<Shape>) {
        self.pending_shapes = shapes;
    }

    /// The column widths of the whole table about to be filled, in twips.
    pub fn table_widths(&mut self, widths: Vec<u32>) {
        self.table_widths = Some(widths);
    }

    pub fn table_borders(&mut self, borders_xml: String) {
        if self.pending_tblpr.is_empty() && !borders_xml.is_empty() {
            self.pending_tblpr = borders_xml;
        }
    }

    pub fn table_jc(&mut self, jc: &'static str) {
        if self.pending_tbl_jc.is_none() {
            self.pending_tbl_jc = Some(jc);
        }
    }

    pub fn row_cell_tcpr(&mut self, list: Vec<String>) {
        self.pending_cell_tcpr = list;
    }

    pub fn end_row(&mut self) {
        if !self.cell_paras.is_empty() || self.has_words() {
            self.end_cell(&ParaLook::default());
        }
        let cells = std::mem::take(&mut self.cells);
        let cell_tcpr = std::mem::take(&mut self.pending_cell_tcpr);
        let mut cells = cells;
        for (c, extra) in cells.iter_mut().zip(cell_tcpr) {
            if !extra.is_empty() {
                c.tcpr.push_str(&extra);
                self.has_cell_tcpr = true;
            }
        }
        let edges = self.pending_edges.take();
        let shapes = std::mem::take(&mut self.pending_shapes);
        if !cells.is_empty() {
            self.rows.push(Row { cells, ..Row::default() });
            self.row_edges.push(edges);
            self.row_shapes.push(shapes);
        }
    }

    pub fn in_table(&self) -> bool {
        !self.rows.is_empty() || !self.cells.is_empty() || !self.cell_paras.is_empty()
    }

    /// The table being filled, with its merged cells and column widths where the file gives them.
    pub fn close_table(&mut self) {
        if !self.cells.is_empty() || !self.cell_paras.is_empty() {
            self.end_row();
        }
        let edges = std::mem::take(&mut self.row_edges);
        let shapes = std::mem::take(&mut self.row_shapes);
        let table_widths = self.table_widths.take();
        let tbl_borders = std::mem::take(&mut self.pending_tblpr);
        let tbl_jc = self.pending_tbl_jc.take();
        let has_cell_tcpr = std::mem::take(&mut self.has_cell_tcpr);
        if self.rows.is_empty() {
            return;
        }
        let rows = std::mem::take(&mut self.rows);
        let (placed, widths) = place(&rows, &edges, table_widths.as_deref());
        let mut spots = placed.clone();
        merge(self, &rows, &mut spots, &shapes);
        if !apart(&spots) {
            // merges that cover the same place twice: none of them, as Word's own reading of such a file can't be known
            lack!(self);
            spots = placed;
        }
        let (rows, grid) = laid_out(self, rows, &spots, widths.as_deref());
        let tblpr = if tbl_borders.is_empty() && tbl_jc.is_none() && !has_cell_tcpr {
            String::new()
        } else {
            let total_w = widths
                .as_ref()
                .map(|w| w.iter().sum::<u32>())
                .filter(|t| *t > 0)
                .map(|t| format!("<w:tblW w:w=\"{t}\" w:type=\"dxa\"/>"))
                .unwrap_or_else(|| "<w:tblW w:w=\"5000\" w:type=\"pct\"/>".into());
            let jc_xml = tbl_jc.map(|j| format!("<w:jc w:val=\"{j}\"/>")).unwrap_or_default();
            let layout_xml = if widths.is_some() { "<w:tblLayout w:type=\"fixed\"/>" } else { "" };
            format!("{total_w}{jc_xml}{tbl_borders}{layout_xml}")
        };
        self.blocks.push(Block::Table { id: None, rows, tblpr, grid });
    }

    /// A picture is a block of its own: words before it end their paragraph there. Inside a table it can't be shown.
    pub fn picture(&mut self, bytes: &[u8], width: Option<u32>, height: Option<u32>, look: &ParaLook, in_table: bool) {
        let Some(mime) = picture_type(bytes) else {
            lack!(self);
            return;
        };
        if in_table {
            lack!(self);
            return;
        }
        self.close_table();
        if self.has_words() {
            let p = self.take_para(look);
            self.blocks.push(Block::Para(p));
        }
        self.runs.clear();
        let src = format!("data:{mime};base64,{}", base64(bytes));
        let size = |v: Option<u32>| v.filter(|v| *v > 0 && *v < 20000);
        let ppr = match look.align {
            Some("center") => "<w:jc w:val=\"center\"/>".into(),
            Some("right") => "<w:jc w:val=\"right\"/>".into(),
            _ => String::new(),
        };
        self.blocks.push(Block::Image {
            id: None,
            rel: None,
            src: Some(src),
            alt: String::new(),
            width: size(width),
            height: size(height),
            ppr,
        });
        self.had_picture = true;
    }

    pub fn finish(mut self, look: &ParaLook) -> Imported {
        if self.in_table() {
            self.close_table();
        }
        if self.has_words() {
            self.end_para(look, false);
        }
        // a document that ends with an empty paragraph after its last words: Word's own last mark, not content
        while matches!(
            self.blocks.last(),
            Some(Block::Para(p)) if p.runs.is_empty() && p.list.is_none() && p.style.is_none() && !p.page_break
        ) && self.blocks.len() > 1
        {
            self.blocks.pop();
        }
        Imported { blocks: self.blocks, missing: self.missing, why: self.why }
    }
}

/// Only what the editor and Word both show; anything else is reported missing by the caller.
fn picture_type(bytes: &[u8]) -> Option<&'static str> {
    if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some("image/png")
    } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some("image/jpeg")
    } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        Some("image/gif")
    } else {
        None
    }
}

fn base64(bytes: &[u8]) -> String {
    const ABC: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(bytes.len().div_ceil(3) * 4);
    for chunk in bytes.chunks(3) {
        let n =
            (chunk[0] as u32) << 16 | (*chunk.get(1).unwrap_or(&0) as u32) << 8 | *chunk.get(2).unwrap_or(&0) as u32;
        out.push(ABC[(n >> 18) as usize & 63] as char);
        out.push(ABC[(n >> 12) as usize & 63] as char);
        out.push(if chunk.len() > 1 { ABC[(n >> 6) as usize & 63] as char } else { '=' });
        out.push(if chunk.len() > 2 { ABC[n as usize & 63] as char } else { '=' });
    }
    out
}

/// A Windows code page as an encoding; None for ones with no decoder here, which then count as missing.
pub(crate) fn code_page(cp: u32) -> Option<&'static encoding_rs::Encoding> {
    let label: &[u8] = match cp {
        0 | 1252 => b"windows-1252",
        1250 => b"windows-1250",
        1251 => b"windows-1251",
        1253 => b"windows-1253",
        1254 => b"windows-1254",
        1255 => b"windows-1255",
        1256 => b"windows-1256",
        1257 => b"windows-1257",
        1258 => b"windows-1258",
        874 => b"windows-874",
        932 => b"shift_jis",
        936 => b"gbk",
        949 => b"euc-kr",
        950 => b"big5",
        866 => b"ibm866",
        10000 => b"macintosh",
        65001 => b"utf-8",
        _ => return None,
    };
    encoding_rs::Encoding::for_label(label)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn base64_matches_the_standard() {
        assert_eq!(base64(b""), "");
        assert_eq!(base64(b"f"), "Zg==");
        assert_eq!(base64(b"fo"), "Zm8=");
        assert_eq!(base64(b"foobar"), "Zm9vYmFy");
    }

    fn filled(sink: &mut Sink, rows: &[(&[&str], &[i64], &[Shape])]) {
        for (words, edges, shapes) in rows {
            for w in *words {
                sink.text(w, &Look::default());
                sink.end_cell(&ParaLook::default());
            }
            sink.row_edges(edges.to_vec());
            sink.row_shapes(shapes.to_vec());
            sink.end_row();
        }
        sink.close_table();
    }

    fn spans(sink: &Sink) -> Vec<Vec<(String, u32, u32)>> {
        let Some(Block::Table { rows, .. }) = sink.blocks.last() else { panic!("a table") };
        rows.iter()
            .map(|r| {
                r.cells
                    .iter()
                    .map(|c| {
                        (
                            c.paras.iter().flat_map(|p| p.runs.iter().map(|r| r.t.clone())).collect(),
                            c.colspan,
                            c.rowspan,
                        )
                    })
                    .collect()
            })
            .collect()
    }

    #[test]
    fn word_merge_flags_make_one_cell_of_several() {
        let flag = |across, down| Shape::Flags { across, down };
        let (a, f, n) = (Part::Alone, Part::First, Part::Next);
        let mut sink = Sink::default();
        // a cell merged across two rows, and below it a cell as wide as two, which continues down once more
        filled(
            &mut sink,
            &[
                (&["a", "", "b"], &[0, 1000, 2000, 3000], &[flag(f, f), flag(n, f), flag(a, a)]),
                (&["", "", "c"], &[0, 1000, 2000, 3000], &[flag(f, n), flag(n, n), flag(a, a)]),
                (&["d", "e"], &[0, 2000, 3000], &[flag(a, f), flag(a, a)]),
                (&["", "f"], &[0, 2000, 3000], &[flag(a, n), flag(a, a)]),
            ],
        );
        assert!(!sink.missing, "{:?}", sink.why);
        let s = |w: &str, c, r| (w.to_string(), c, r);
        assert_eq!(
            spans(&sink),
            [
                vec![s("a", 2, 2), s("b", 1, 1)],
                vec![s("c", 1, 1)],
                vec![s("d", 2, 2), s("e", 1, 1)],
                vec![s("f", 1, 1)],
            ]
        );
    }

    #[test]
    fn merges_that_would_cover_a_cell_twice_are_left_out() {
        // OpenDocument's spans reaching over a cell of its own: no merge at all, and that it differs is said
        let mut sink = Sink::default();
        filled(
            &mut sink,
            &[
                (&["a", "b"], &[], &[Shape::Spans { cols: 1, rows: 2 }, Shape::Own]),
                (&["c", "d"], &[], &[Shape::Own, Shape::Own]),
            ],
        );
        assert!(sink.missing);
        let s = |w: &str| (w.to_string(), 1, 1);
        assert_eq!(spans(&sink), [vec![s("a"), s("b")], vec![s("c"), s("d")]]);
    }
}
