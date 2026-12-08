//! Layout metadata extracted from a `.docx` package (`document.xml`, `styles.xml`, `theme/theme1.xml`) for accurate
//! on-screen rendering without altering the edit/save roundtrip model.

use super::xml::{self, El, Node};
use super::{Block, Para, Row, package};
use serde::Serialize;
use std::collections::HashMap;

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct Layout {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page: Option<PageLayout>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub defaults: Option<ParaStyle>,
    #[serde(default, skip_serializing_if = "HashMap::is_empty")]
    pub para_styles: HashMap<String, ParaStyle>,
    #[serde(default, skip_serializing_if = "HashMap::is_empty")]
    pub run_styles: HashMap<String, RunStyle>,
    #[serde(default, skip_serializing_if = "HashMap::is_empty")]
    pub table_styles: HashMap<String, TableStyle>,
    #[serde(default, skip_serializing_if = "HashMap::is_empty")]
    pub theme_colors: HashMap<String, String>,
    #[serde(default, skip_serializing_if = "HashMap::is_empty")]
    pub theme_fonts: HashMap<String, String>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct PageLayout {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub w: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub h: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<i32>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct RunStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub b: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub i: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub u: Option<bool>,
    /// Half-points.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sz: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_ascii: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_east_asia: Option<String>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct ParaStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    /// Auto line spacing * 240.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line: Option<u32>,
    /// Fixed/atLeast line spacing in twips when lineRule != "auto".
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_twips: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_rule: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub before: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub after: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hanging: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_break_before: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rpr: Option<RunStyle>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct Borders {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inside_h: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inside_v: Option<String>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct TableStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<Borders>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell_mar: Option<PageLayout>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub jc: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ppr: Option<ParaStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rpr: Option<RunStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_row: Option<TableConditional>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
pub struct TableConditional {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rpr: Option<RunStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<Borders>,
}

#[derive(Clone, Default)]
struct RawParaStyle {
    based_on: Option<String>,
    style: ParaStyle,
}

#[derive(Clone, Default)]
struct RawRunStyle {
    based_on: Option<String>,
    style: RunStyle,
}

#[derive(Clone, Default)]
struct RawTableStyle {
    based_on: Option<String>,
    style: TableStyle,
}

fn text_part(bytes: &[u8], name: &str) -> Option<String> {
    package::read_part(bytes, name)
        .and_then(|b| String::from_utf8(b).ok())
        .map(|s| s.trim_start_matches('\u{feff}').to_string())
}

fn theme_part(bytes: &[u8]) -> Option<String> {
    if let Some(rels) = text_part(bytes, "word/_rels/document.xml.rels") {
        if let Some(root) = xml::parse(&rels) {
            for r in root.els().filter(|e| e.name == "Relationship") {
                if r.attr("Type").is_some_and(|t| t.ends_with("/theme")) {
                    if let Some(target) = r.attr("Target") {
                        let part = if let Some(abs) = target.strip_prefix('/') {
                            abs.to_string()
                        } else {
                            format!("word/{target}")
                        };
                        if let Some(s) = text_part(bytes, &part) {
                            return Some(s);
                        }
                    }
                }
            }
        }
    }
    text_part(bytes, "word/theme/theme1.xml")
}

pub(crate) fn extract(bytes: &[u8], root: &El, blocks: &[Block]) -> Option<Layout> {
    let mut layout = Layout::default();
    if let Some(theme) = theme_part(bytes) {
        read_theme(&theme, &mut layout);
    }
    layout.page = read_page_layout(root);

    let styles_xml = text_part(bytes, "word/styles.xml");
    let mut default_para_id: Option<String> = None;
    let mut default_table_id: Option<String> = None;
    let mut raw_para: HashMap<String, RawParaStyle> = HashMap::new();
    let mut raw_run: HashMap<String, RawRunStyle> = HashMap::new();
    let mut raw_table: HashMap<String, RawTableStyle> = HashMap::new();
    let mut doc_def_para = ParaStyle::default();
    let mut doc_def_run = RunStyle::default();

    if let Some(styles_src) = styles_xml.as_deref() {
        if let Some(sroot) = xml::parse(styles_src) {
            if let Some(defs) = sroot.child("w:docDefaults") {
                if let Some(rpr) = defs.child("w:rPrDefault").and_then(|d| d.child("w:rPr")) {
                    doc_def_run = parse_rpr(rpr, &layout.theme_colors, &layout.theme_fonts);
                }
                if let Some(ppr) = defs.child("w:pPrDefault").and_then(|d| d.child("w:pPr")) {
                    doc_def_para = parse_ppr(ppr, &layout.theme_colors, &layout.theme_fonts);
                }
            }
            for st in sroot.els().filter(|e| e.name == "w:style") {
                let Some(id) = st.attr("w:styleId") else { continue };
                let based_on = st.child("w:basedOn").and_then(|b| b.attr("w:val"));
                let is_default = matches!(st.attr("w:default").as_deref(), Some("1") | Some("true") | Some("on"));
                match st.attr("w:type").as_deref() {
                    Some("paragraph") => {
                        if is_default && default_para_id.is_none() {
                            default_para_id = Some(id.clone());
                        }
                        let mut p = st
                            .child("w:pPr")
                            .map(|e| parse_ppr(e, &layout.theme_colors, &layout.theme_fonts))
                            .unwrap_or_default();
                        if let Some(rpr) = st.child("w:rPr") {
                            let r = parse_rpr(rpr, &layout.theme_colors, &layout.theme_fonts);
                            p.rpr = merge_opt_run(p.rpr, Some(r));
                        }
                        raw_para.insert(id, RawParaStyle { based_on, style: p });
                    }
                    Some("character") => {
                        let r = st
                            .child("w:rPr")
                            .map(|e| parse_rpr(e, &layout.theme_colors, &layout.theme_fonts))
                            .unwrap_or_default();
                        raw_run.insert(id, RawRunStyle { based_on, style: r });
                    }
                    Some("table") => {
                        if is_default && default_table_id.is_none() {
                            default_table_id = Some(id.clone());
                        }
                        let ts = parse_table_style(st, &layout.theme_colors, &layout.theme_fonts);
                        raw_table.insert(id, RawTableStyle { based_on, style: ts });
                    }
                    _ => {}
                }
            }
        }
    }

    // Resolve defaults: docDefaults + default paragraph style (Normal).
    let mut resolved_default = doc_def_para.clone();
    resolved_default.rpr = merge_opt_run(Some(doc_def_run.clone()), resolved_default.rpr);
    if let Some(def_id) = default_para_id.as_deref() {
        let def_p = resolve_para_style(def_id, &raw_para, &ParaStyle::default());
        resolved_default = merge_para(&resolved_default, &def_p);
    }
    if resolved_default != ParaStyle::default() {
        layout.defaults = Some(resolved_default.clone());
    }

    // Collect referenced styleIds from blocks so payload only carries styles actually used (plus Normal/TableNormal).
    let mut used_para_styles: Vec<String> = Vec::new();
    let mut used_table_styles: Vec<String> = Vec::new();
    if let Some(id) = default_para_id {
        used_para_styles.push(id);
    }
    if let Some(id) = default_table_id {
        used_table_styles.push(id);
    }
    for b in blocks {
        match b {
            Block::Para(p) => collect_para_style_refs(p, &mut used_para_styles),
            Block::Image { ppr, .. } | Block::Locked { ppr, .. } => {
                if let Some(id) = extract_attr_val(ppr, "w:pStyle", "w:val") {
                    used_para_styles.push(id);
                }
            }
            Block::Table { rows, tblpr, .. } => {
                if let Some(id) = extract_attr_val(tblpr, "w:tblStyle", "w:val") {
                    used_table_styles.push(id);
                }
                collect_table_style_refs(rows, &mut used_para_styles);
            }
        }
    }
    for id in used_para_styles {
        if !layout.para_styles.contains_key(&id) && raw_para.contains_key(&id) {
            let resolved = resolve_para_style(&id, &raw_para, &ParaStyle::default());
            if resolved != ParaStyle::default() {
                layout.para_styles.insert(id, resolved);
            }
        }
    }
    for id in raw_run.keys() {
        let resolved = resolve_run_style(id, &raw_run);
        if resolved != RunStyle::default() {
            layout.run_styles.insert(id.clone(), resolved);
        }
    }
    for id in used_table_styles {
        if !layout.table_styles.contains_key(&id) && raw_table.contains_key(&id) {
            let resolved = resolve_table_style(&id, &raw_table);
            if resolved != TableStyle::default() {
                layout.table_styles.insert(id, resolved);
            }
        }
    }

    if layout == Layout::default() { None } else { Some(layout) }
}

fn collect_para_style_refs(p: &Para, out: &mut Vec<String>) {
    if let Some(id) = extract_attr_val(&p.ppr, "w:pStyle", "w:val") {
        out.push(id);
    }
}

fn collect_table_style_refs(rows: &[Row], out: &mut Vec<String>) {
    for r in rows {
        for c in &r.cells {
            for p in &c.paras {
                collect_para_style_refs(p, out);
            }
            for t in &c.tables {
                collect_table_style_refs(&t.rows, out);
            }
        }
    }
}

fn extract_attr_val(raw_inner: &str, tag: &str, attr: &str) -> Option<String> {
    if !raw_inner.contains(tag) {
        return None;
    }
    let wrapped = format!("<x>{raw_inner}</x>");
    let root = xml::parse(&wrapped)?;
    root.child(tag)?.attr(attr)
}

fn read_page_layout(root: &El) -> Option<PageLayout> {
    let body = root.child("w:body")?;
    let sect = body.els().filter(|e| e.name == "w:sectPr").last()?;
    let mut out = PageLayout::default();
    if let Some(sz) = sect.child("w:pgSz") {
        out.w = sz.attr("w:w").and_then(|v| v.parse().ok());
        out.h = sz.attr("w:h").and_then(|v| v.parse().ok());
    }
    if let Some(mar) = sect.child("w:pgMar") {
        out.top = mar.attr("w:top").and_then(|v| v.parse().ok());
        out.right = mar.attr("w:right").and_then(|v| v.parse().ok());
        out.bottom = mar.attr("w:bottom").and_then(|v| v.parse().ok());
        out.left = mar.attr("w:left").and_then(|v| v.parse().ok());
    }
    if out == PageLayout::default() { None } else { Some(out) }
}

fn read_theme(src: &str, layout: &mut Layout) {
    let Some(root) = xml::parse(src) else { return };
    let Some(elements) = root.child("a:themeElements") else { return };
    if let Some(scheme) = elements.child("a:clrScheme") {
        for c in scheme.els() {
            let key = c.name.rsplit(':').next().unwrap_or(&c.name).to_string();
            let val = c
                .child("a:srgbClr")
                .and_then(|e| e.attr("val"))
                .or_else(|| c.child("a:sysClr").and_then(|e| e.attr("lastClr").or_else(|| e.attr("val"))));
            if let Some(hex) = val.filter(|h| h.len() == 6 && h.chars().all(|ch| ch.is_ascii_hexdigit())) {
                let hex = hex.to_uppercase();
                layout.theme_colors.insert(key.clone(), hex.clone());
                match key.as_str() {
                    "dk1" => {
                        layout.theme_colors.entry("text1".into()).or_insert(hex);
                    }
                    "lt1" => {
                        layout.theme_colors.entry("background1".into()).or_insert(hex);
                    }
                    "dk2" => {
                        layout.theme_colors.entry("text2".into()).or_insert(hex);
                    }
                    "lt2" => {
                        layout.theme_colors.entry("background2".into()).or_insert(hex);
                    }
                    _ => {}
                }
            }
        }
    }
    if let Some(scheme) = elements.child("a:fontScheme") {
        let mut pick_font = |group_name: &str, prefix: &str| {
            let Some(group) = scheme.child(group_name) else { return };
            if let Some(f) = group.child("a:latin").and_then(|e| e.attr("typeface")).filter(|s| !s.is_empty()) {
                layout.theme_fonts.insert(format!("{prefix}Ascii"), f.clone());
                layout.theme_fonts.insert(format!("{prefix}HAnsi"), f);
            }
            if let Some(f) = group.child("a:ea").and_then(|e| e.attr("typeface")).filter(|s| !s.is_empty()) {
                layout.theme_fonts.insert(format!("{prefix}EastAsia"), f);
            } else {
                for f in group.els() {
                    if f.name == "a:font" && f.attr("script").as_deref() == Some("Hans") {
                        if let Some(tf) = f.attr("typeface").filter(|s| !s.is_empty()) {
                            layout.theme_fonts.insert(format!("{prefix}EastAsia"), tf);
                            break;
                        }
                    }
                }
            }
            if let Some(f) = group.child("a:cs").and_then(|e| e.attr("typeface")).filter(|s| !s.is_empty()) {
                layout.theme_fonts.insert(format!("{prefix}Bidi"), f);
            }
        };
        pick_font("a:majorFont", "major");
        pick_font("a:minorFont", "minor");
    }
}

fn on_off(e: &El) -> bool {
    !matches!(e.attr("w:val").as_deref(), Some("0") | Some("false") | Some("off"))
}

fn resolve_color(e: &El, theme_colors: &HashMap<String, String>) -> Option<String> {
    if let Some(theme) = e.attr("w:themeColor") {
        if let Some(base) = theme_colors.get(&theme) {
            return Some(apply_tint_shade(base, e.attr("w:themeTint").as_deref(), e.attr("w:themeShade").as_deref()));
        }
    }
    e.attr("w:color")
        .or_else(|| e.attr("w:val"))
        .filter(|v| v != "auto" && v.len() == 6 && v.chars().all(|c| c.is_ascii_hexdigit()))
}

fn apply_tint_shade(hex: &str, tint: Option<&str>, shade: Option<&str>) -> String {
    let Ok(v) = u32::from_str_radix(hex, 16) else { return hex.to_string() };
    let (mut r, mut g, mut b) = (((v >> 16) & 0xFF) as f64, ((v >> 8) & 0xFF) as f64, (v & 0xFF) as f64);
    if let Some(t) = tint.and_then(|s| u8::from_str_radix(s, 16).ok()) {
        let f = t as f64 / 255.0;
        r = 255.0 - (255.0 - r) * f;
        g = 255.0 - (255.0 - g) * f;
        b = 255.0 - (255.0 - b) * f;
    }
    if let Some(sh) = shade.and_then(|s| u8::from_str_radix(s, 16).ok()) {
        let f = sh as f64 / 255.0;
        r *= f;
        g *= f;
        b *= f;
    }
    format!("{:02X}{:02X}{:02X}", (r.round() as u8), (g.round() as u8), (b.round() as u8))
}

fn parse_rpr(rpr: &El, theme_colors: &HashMap<String, String>, theme_fonts: &HashMap<String, String>) -> RunStyle {
    let mut out = RunStyle::default();
    for k in &rpr.kids {
        let Node::El(e) = k else { continue };
        match e.name.as_str() {
            "w:b" => out.b = Some(on_off(e)),
            "w:i" => out.i = Some(on_off(e)),
            "w:u" => {
                let val = e.attr("w:val");
                out.u = Some(val.as_deref().is_some_and(|v| v != "none"));
            }
            "w:sz" => {
                if let Some(sz) = e.attr("w:val").and_then(|v| v.parse::<u32>().ok()) {
                    out.sz = Some(sz);
                }
            }
            "w:color" => {
                if let Some(c) = resolve_color(e, theme_colors) {
                    out.color = Some(c);
                }
            }
            "w:rFonts" => {
                let ascii = e
                    .attr("w:ascii")
                    .or_else(|| e.attr("w:hAnsi"))
                    .or_else(|| e.attr("w:asciiTheme").and_then(|k| theme_fonts.get(&k).cloned()))
                    .or_else(|| e.attr("w:hAnsiTheme").and_then(|k| theme_fonts.get(&k).cloned()));
                let ea = e
                    .attr("w:eastAsia")
                    .or_else(|| e.attr("w:eastAsiaTheme").and_then(|k| theme_fonts.get(&k).cloned()));
                if ascii.is_some() {
                    out.font_ascii = ascii;
                }
                if ea.is_some() {
                    out.font_east_asia = ea;
                }
            }
            _ => {}
        }
    }
    out
}

fn parse_ppr(ppr: &El, theme_colors: &HashMap<String, String>, theme_fonts: &HashMap<String, String>) -> ParaStyle {
    let mut out = ParaStyle::default();
    for k in &ppr.kids {
        let Node::El(e) = k else { continue };
        match e.name.as_str() {
            "w:jc" => match e.attr("w:val").as_deref() {
                Some("left") | Some("start") => out.align = Some("left".into()),
                Some("center") => out.align = Some("center".into()),
                Some("right") | Some("end") => out.align = Some("right".into()),
                Some("both") | Some("distribute") => out.align = Some("justify".into()),
                _ => {}
            },
            "w:spacing" => {
                if let Some(v) = e.attr("w:before").and_then(|v| v.parse::<i32>().ok()) {
                    out.before = Some(v);
                }
                if let Some(v) = e.attr("w:after").and_then(|v| v.parse::<i32>().ok()) {
                    out.after = Some(v);
                }
                if let Some(line) = e.attr("w:line").and_then(|v| v.parse::<u32>().ok()) {
                    let rule = e.attr("w:lineRule").unwrap_or_else(|| "auto".into());
                    if rule == "auto" {
                        out.line = Some(line);
                        out.line_rule = Some(rule);
                    } else {
                        out.line_twips = Some(line);
                        out.line_rule = Some(rule);
                    }
                }
            }
            "w:ind" => {
                if let Some(v) = e.attr("w:left").or_else(|| e.attr("w:start")).and_then(|v| v.parse::<i32>().ok()) {
                    out.left = Some(v);
                }
                if let Some(v) = e.attr("w:right").or_else(|| e.attr("w:end")).and_then(|v| v.parse::<i32>().ok()) {
                    out.right = Some(v);
                }
                if let Some(v) = e.attr("w:firstLine").and_then(|v| v.parse::<i32>().ok()) {
                    out.first = Some(v);
                }
                if let Some(v) = e.attr("w:hanging").and_then(|v| v.parse::<i32>().ok()) {
                    out.hanging = Some(v);
                }
            }
            "w:pageBreakBefore" => out.page_break_before = Some(on_off(e)),
            "w:rPr" => out.rpr = Some(parse_rpr(e, theme_colors, theme_fonts)),
            _ => {}
        }
    }
    out
}

fn parse_borders(b: &El, theme_colors: &HashMap<String, String>) -> Option<Borders> {
    let side = |name: &str| -> Option<String> {
        let el = b.child(name)?;
        let val = el.attr("w:val").unwrap_or_else(|| "single".into());
        if val == "none" || val == "nil" {
            return Some("none".into());
        }
        let sz = el.attr("w:sz").and_then(|v| v.parse::<u32>().ok()).unwrap_or(4);
        let color = resolve_color(el, theme_colors).unwrap_or_else(|| "auto".into());
        Some(format!("{val}:{sz}:{color}"))
    };
    let out = Borders {
        top: side("w:top"),
        left: side("w:left").or_else(|| side("w:start")),
        bottom: side("w:bottom"),
        right: side("w:right").or_else(|| side("w:end")),
        inside_h: side("w:insideH"),
        inside_v: side("w:insideV"),
    };
    if out == Borders::default() { None } else { Some(out) }
}

fn parse_cell_mar(m: &El) -> Option<PageLayout> {
    let val = |name: &str| m.child(name)?.attr("w:w")?.parse::<i32>().ok();
    let out = PageLayout {
        w: None,
        h: None,
        top: val("w:top"),
        right: val("w:right").or_else(|| val("w:end")),
        bottom: val("w:bottom"),
        left: val("w:left").or_else(|| val("w:start")),
    };
    if out == PageLayout::default() { None } else { Some(out) }
}

fn parse_table_style(
    st: &El,
    theme_colors: &HashMap<String, String>,
    theme_fonts: &HashMap<String, String>,
) -> TableStyle {
    let mut out = TableStyle::default();
    if let Some(tblpr) = st.child("w:tblPr") {
        out.borders = tblpr.child("w:tblBorders").and_then(|b| parse_borders(b, theme_colors));
        out.cell_mar = tblpr.child("w:tblCellMar").and_then(parse_cell_mar);
        out.jc = tblpr.child("w:jc").and_then(|e| e.attr("w:val"));
    }
    if let Some(ppr) = st.child("w:pPr") {
        let p = parse_ppr(ppr, theme_colors, theme_fonts);
        if p != ParaStyle::default() {
            out.ppr = Some(p);
        }
    }
    if let Some(rpr) = st.child("w:rPr") {
        let r = parse_rpr(rpr, theme_colors, theme_fonts);
        if r != RunStyle::default() {
            out.rpr = Some(r);
        }
    }
    for cond in st.els().filter(|e| e.name == "w:tblStylePr" && e.attr("w:type").as_deref() == Some("firstRow")) {
        let rpr =
            cond.child("w:rPr").map(|e| parse_rpr(e, theme_colors, theme_fonts)).filter(|r| *r != RunStyle::default());
        let fill = cond.child("w:tcPr").and_then(|t| t.child("w:shd")).and_then(|s| resolve_shd(s, theme_colors));
        let borders =
            cond.child("w:tcPr").and_then(|t| t.child("w:tcBorders")).and_then(|b| parse_borders(b, theme_colors));
        if rpr.is_some() || fill.is_some() || borders.is_some() {
            out.first_row = Some(TableConditional { rpr, fill, borders });
        }
    }
    out
}

fn resolve_shd(shd: &El, theme_colors: &HashMap<String, String>) -> Option<String> {
    if let Some(theme) = shd.attr("w:themeFill") {
        if let Some(base) = theme_colors.get(&theme) {
            return Some(apply_tint_shade(
                base,
                shd.attr("w:themeFillTint").as_deref(),
                shd.attr("w:themeFillShade").as_deref(),
            ));
        }
    }
    shd.attr("w:fill").filter(|v| v != "auto" && v.len() == 6 && v.chars().all(|c| c.is_ascii_hexdigit()))
}

fn merge_run(base: &RunStyle, over: &RunStyle) -> RunStyle {
    RunStyle {
        b: over.b.or(base.b),
        i: over.i.or(base.i),
        u: over.u.or(base.u),
        sz: over.sz.or(base.sz),
        color: over.color.clone().or_else(|| base.color.clone()),
        font_ascii: over.font_ascii.clone().or_else(|| base.font_ascii.clone()),
        font_east_asia: over.font_east_asia.clone().or_else(|| base.font_east_asia.clone()),
    }
}

fn merge_opt_run(base: Option<RunStyle>, over: Option<RunStyle>) -> Option<RunStyle> {
    match (base, over) {
        (None, None) => None,
        (Some(b), None) => Some(b),
        (None, Some(o)) => Some(o),
        (Some(b), Some(o)) => Some(merge_run(&b, &o)),
    }
}

fn merge_para(base: &ParaStyle, over: &ParaStyle) -> ParaStyle {
    ParaStyle {
        align: over.align.clone().or_else(|| base.align.clone()),
        line: over.line.or(base.line),
        line_twips: over.line_twips.or(base.line_twips),
        line_rule: over.line_rule.clone().or_else(|| base.line_rule.clone()),
        before: over.before.or(base.before),
        after: over.after.or(base.after),
        left: over.left.or(base.left),
        right: over.right.or(base.right),
        first: over.first.or(base.first),
        hanging: over.hanging.or(base.hanging),
        page_break_before: over.page_break_before.or(base.page_break_before),
        rpr: merge_opt_run(base.rpr.clone(), over.rpr.clone()),
    }
}

fn resolve_para_style(id: &str, map: &HashMap<String, RawParaStyle>, base: &ParaStyle) -> ParaStyle {
    let mut chain = Vec::new();
    let mut at = Some(id.to_string());
    while let Some(cur) = at {
        if chain.len() > 32 {
            break;
        }
        let Some(raw) = map.get(&cur) else { break };
        chain.push(&raw.style);
        at = raw.based_on.clone();
    }
    let mut out = base.clone();
    for s in chain.into_iter().rev() {
        out = merge_para(&out, s);
    }
    out
}

fn resolve_run_style(id: &str, map: &HashMap<String, RawRunStyle>) -> RunStyle {
    let mut chain = Vec::new();
    let mut at = Some(id.to_string());
    while let Some(cur) = at {
        if chain.len() > 32 {
            break;
        }
        let Some(raw) = map.get(&cur) else { break };
        chain.push(&raw.style);
        at = raw.based_on.clone();
    }
    let mut out = RunStyle::default();
    for s in chain.into_iter().rev() {
        out = merge_run(&out, s);
    }
    out
}

fn merge_borders(base: &Option<Borders>, over: &Option<Borders>) -> Option<Borders> {
    match (base, over) {
        (None, None) => None,
        (Some(b), None) => Some(b.clone()),
        (None, Some(o)) => Some(o.clone()),
        (Some(b), Some(o)) => Some(Borders {
            top: o.top.clone().or_else(|| b.top.clone()),
            left: o.left.clone().or_else(|| b.left.clone()),
            bottom: o.bottom.clone().or_else(|| b.bottom.clone()),
            right: o.right.clone().or_else(|| b.right.clone()),
            inside_h: o.inside_h.clone().or_else(|| b.inside_h.clone()),
            inside_v: o.inside_v.clone().or_else(|| b.inside_v.clone()),
        }),
    }
}

fn resolve_table_style(id: &str, map: &HashMap<String, RawTableStyle>) -> TableStyle {
    let mut chain = Vec::new();
    let mut at = Some(id.to_string());
    while let Some(cur) = at {
        if chain.len() > 32 {
            break;
        }
        let Some(raw) = map.get(&cur) else { break };
        chain.push(&raw.style);
        at = raw.based_on.clone();
    }
    let mut out = TableStyle::default();
    for s in chain.into_iter().rev() {
        out.borders = merge_borders(&out.borders, &s.borders);
        if s.cell_mar.is_some() {
            out.cell_mar = s.cell_mar.clone();
        }
        if s.jc.is_some() {
            out.jc = s.jc.clone();
        }
        if let Some(p) = &s.ppr {
            out.ppr = Some(out.ppr.as_ref().map_or_else(|| p.clone(), |b| merge_para(b, p)));
        }
        out.rpr = merge_opt_run(out.rpr, s.rpr.clone());
        if s.first_row.is_some() {
            out.first_row = s.first_row.clone();
        }
    }
    out
}
