// Resolves Word layout, paragraph/run/table properties, and borders from `Opened.layout`, `extras`, and raw OOXML
// fragments (`ppr`, `tblpr`, `trpr`, `tcpr`) without mutating the roundtrip model. Pure module so Node tests can run it.

const TWIP_TO_PX = 96 / 1440; // 1 twip = 1/20 pt = 1/1440 in; 1 in = 96 px (exact ratio 1/15)

export const twipToPx = (twips) => Math.round(twips * TWIP_TO_PX * 100) / 100;
export const halfPtToPx = (hp) => Math.round(((hp * 2) / 3) * 100) / 100;

export const emptyLayout = () => ({
  page: null,
  defaults: null,
  para_styles: {},
  run_styles: {},
  table_styles: {},
  theme_colors: {},
  theme_fonts: {},
});

let currentLayout = emptyLayout();
let currentExtras = [];

export function setWordContext(layout, extras) {
  currentLayout = layout || emptyLayout();
  currentExtras = Array.isArray(extras) ? extras : [];
}

export function getWordContext() {
  return { layout: currentLayout, extras: currentExtras };
}

// ---------- lightweight OOXML fragment helpers ----------

export function xmlAttr(tag, name) {
  if (!tag) return null;
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = tag.match(new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`));
  return m ? (m[1] ?? m[2] ?? '') : null;
}

export function xmlTag(xml, name) {
  if (!xml) return null;
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = xml.match(new RegExp(`<${escaped}(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</${escaped}>)`));
  return m ? m[0] : null;
}

function xmlOpenTag(xml, name) {
  if (!xml) return null;
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = xml.match(new RegExp(`<${escaped}(?:\\s[^>]*)?/?>`));
  return m ? m[0] : null;
}

function isOn(tag) {
  if (!tag) return false;
  const v = xmlAttr(tag, 'w:val');
  return v !== '0' && v !== 'false' && v !== 'off';
}

function applyTintShade(hex, tint, shade) {
  if (!hex || !/^[0-9a-fA-F]{6}$/.test(hex)) return hex;
  let r = parseInt(hex.slice(0, 2), 16);
  let g = parseInt(hex.slice(2, 4), 16);
  let b = parseInt(hex.slice(4, 6), 16);
  if (tint) {
    const f = parseInt(tint, 16) / 255;
    r = Math.round(255 - (255 - r) * f);
    g = Math.round(255 - (255 - g) * f);
    b = Math.round(255 - (255 - b) * f);
  }
  if (shade) {
    const f = parseInt(shade, 16) / 255;
    r = Math.round(r * f);
    g = Math.round(g * f);
    b = Math.round(b * f);
  }
  return [r, g, b]
    .map((c) => Math.max(0, Math.min(255, c)).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

export function resolveXmlColor(tag, themeColors = currentLayout.theme_colors) {
  if (!tag) return null;
  const theme = xmlAttr(tag, 'w:themeColor');
  if (theme && themeColors && themeColors[theme]) {
    return applyTintShade(themeColors[theme], xmlAttr(tag, 'w:themeTint'), xmlAttr(tag, 'w:themeShade'));
  }
  const val = xmlAttr(tag, 'w:color') ?? xmlAttr(tag, 'w:val');
  if (val && val !== 'auto' && /^[0-9a-fA-F]{6}$/.test(val)) return val.toUpperCase();
  return null;
}

function resolveShdColor(tag, themeColors = currentLayout.theme_colors) {
  if (!tag) return null;
  const theme = xmlAttr(tag, 'w:themeFill');
  if (theme && themeColors && themeColors[theme]) {
    return applyTintShade(themeColors[theme], xmlAttr(tag, 'w:themeFillTint'), xmlAttr(tag, 'w:themeFillShade'));
  }
  const fill = xmlAttr(tag, 'w:fill');
  if (fill && fill !== 'auto' && /^[0-9a-fA-F]{6}$/.test(fill)) return fill.toUpperCase();
  return null;
}

// ---------- font family resolution ----------

const FONT_FALLBACKS = {
  宋体: '"SimSun", "Songti SC", "NSimSun", "Noto Serif CJK SC"',
  新宋体: '"NSimSun", "SimSun", "Songti SC"',
  仿宋: '"FangSong", "FangSong_GB2312", "STFangsong"',
  仿宋_gb2312: '"FangSong_GB2312", "FangSong", "STFangsong"',
  楷体: '"KaiTi", "KaiTi_GB2312", "STKaiti"',
  楷体_gb2312: '"KaiTi_GB2312", "KaiTi", "STKaiti"',
  黑体: '"SimHei", "Heiti SC", "Microsoft YaHei"',
  微软雅黑: '"Microsoft YaHei", "Microsoft YaHei UI", "PingFang SC"',
  等线: '"DengXian", "Microsoft YaHei", "PingFang SC"',
  等线light: '"DengXian Light", "DengXian"',
  华文中宋: '"STZhongsong", "SimSun"',
  华文仿宋: '"STFangsong", "FangSong"',
  华文楷体: '"STKaiti", "KaiTi"',
  华文宋体: '"STSong", "SimSun"',
  timesnewroman: '"Times New Roman", "Liberation Serif", Times',
  'times new roman': '"Times New Roman", "Liberation Serif", Times',
  calibri: '"Calibri", "Carlito"',
  arial: '"Arial", "Liberation Sans"',
  cambria: '"Cambria", "Caladea", Georgia',
  consolas: '"Consolas", "JetBrains Mono"',
  couriernew: '"Courier New", "JetBrains Mono"',
  'courier new': '"Courier New", "JetBrains Mono"',
};

function quoteFont(name) {
  if (!name) return '';
  const key = name.trim().toLowerCase();
  if (FONT_FALLBACKS[key]) return FONT_FALLBACKS[key];
  const clean = name.replace(/"/g, '');
  return `"${clean}"`;
}

export function buildFontFamily(ascii, eastAsia) {
  const parts = [];
  if (ascii) parts.push(quoteFont(ascii));
  if (eastAsia && eastAsia !== ascii) parts.push(quoteFont(eastAsia));
  if (!parts.length) return '';
  parts.push('var(--font-text)');
  return parts.join(', ');
}

// ---------- paragraph style resolution ----------

const JC_MAP = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',
  distribute: 'justify',
};

export function parseParaProps(ppr, layout = currentLayout) {
  const out = {};
  if (!ppr) return out;
  const styleTag = xmlOpenTag(ppr, 'w:pStyle');
  if (styleTag) out.styleId = xmlAttr(styleTag, 'w:val');
  const jcTag = xmlOpenTag(ppr, 'w:jc');
  if (jcTag) {
    const jc = xmlAttr(jcTag, 'w:val');
    if (jc && JC_MAP[jc]) out.align = JC_MAP[jc];
  }
  const spTag = xmlOpenTag(ppr, 'w:spacing');
  if (spTag) {
    const before = xmlAttr(spTag, 'w:before');
    const after = xmlAttr(spTag, 'w:after');
    const line = xmlAttr(spTag, 'w:line');
    const rule = xmlAttr(spTag, 'w:lineRule') || 'auto';
    if (before != null && !Number.isNaN(+before)) out.before = +before;
    if (after != null && !Number.isNaN(+after)) out.after = +after;
    if (line != null && !Number.isNaN(+line)) {
      if (rule === 'auto') out.line = +line;
      else {
        out.line_twips = +line;
        out.line_rule = rule;
      }
    }
  }
  const indTag = xmlOpenTag(ppr, 'w:ind');
  if (indTag) {
    const left = xmlAttr(indTag, 'w:left') ?? xmlAttr(indTag, 'w:start');
    const right = xmlAttr(indTag, 'w:right') ?? xmlAttr(indTag, 'w:end');
    const first = xmlAttr(indTag, 'w:firstLine');
    const hanging = xmlAttr(indTag, 'w:hanging');
    if (left != null && !Number.isNaN(+left)) out.left = +left;
    if (right != null && !Number.isNaN(+right)) out.right = +right;
    if (first != null && !Number.isNaN(+first)) out.first = +first;
    if (hanging != null && !Number.isNaN(+hanging)) out.hanging = +hanging;
  }
  const pbTag = xmlOpenTag(ppr, 'w:pageBreakBefore');
  if (pbTag && isOn(pbTag)) out.page_break_before = true;
  const pBdr = xmlTag(ppr, 'w:pBdr');
  if (pBdr) {
    const bot = xmlOpenTag(pBdr, 'w:bottom');
    if (bot) {
      const val = xmlAttr(bot, 'w:val');
      if (val && val !== 'none' && val !== 'nil') {
        const sz = +(xmlAttr(bot, 'w:sz') || 6);
        const col = resolveXmlColor(bot, layout.theme_colors);
        out.borderBottom = `${Math.max(1, Math.round(sz / 8))}px solid ${col ? '#' + col : 'var(--tool)'}`;
      }
    }
  }
  const shdTag = xmlOpenTag(ppr, 'w:shd');
  if (shdTag) {
    const fill = resolveShdColor(shdTag, layout.theme_colors);
    if (fill) out.fill = fill;
  }
  const rprBlock = xmlTag(ppr, 'w:rPr');
  if (rprBlock) out.rpr = parseRunProps(rprBlock, layout);
  return out;
}

export function resolveParaStyle(attrs, layout = currentLayout) {
  const direct = parseParaProps(attrs.ppr, layout);
  const styleId = direct.styleId;
  const def = layout.defaults || {};
  const named = (styleId && layout.para_styles && layout.para_styles[styleId]) || {};

  const merged = {
    align: attrs.align || direct.align || named.align || def.align || null,
    before: direct.before ?? named.before ?? def.before ?? null,
    after: direct.after ?? named.after ?? def.after ?? null,
    line: attrs.lh != null ? Math.round(attrs.lh * 240) : (direct.line ?? named.line ?? def.line ?? null),
    line_twips: direct.line_twips ?? named.line_twips ?? def.line_twips ?? null,
    line_rule: direct.line_rule ?? named.line_rule ?? def.line_rule ?? null,
    left: direct.left ?? named.left ?? def.left ?? null,
    right: direct.right ?? named.right ?? def.right ?? null,
    first: direct.first ?? named.first ?? def.first ?? null,
    hanging: direct.hanging ?? named.hanging ?? def.hanging ?? null,
    borderBottom: direct.borderBottom || null,
    fill: direct.fill || null,
    pageBreak: !!(attrs.pageBreak || direct.page_break_before || named.page_break_before),
    rpr: mergeRunStyles(def.rpr, named.rpr, direct.rpr),
    headingRpr: mergeRunStyles(named.rpr, direct.rpr),
  };
  return merged;
}

export function paraInlineStyle(attrs, isHeading, layout = currentLayout) {
  const s = resolveParaStyle(attrs, layout);
  const parts = [];
  if (s.align) parts.push(`text-align:${s.align}`);
  if (attrs.lh != null) {
    parts.push(`line-height:${attrs.lh}`);
  } else if (s.line_twips != null && s.line_rule === 'exact') {
    parts.push(`line-height:${twipToPx(s.line_twips)}px`);
  } else if (s.line_twips != null && s.line_rule === 'atLeast') {
    parts.push(`line-height:max(1.2em, ${twipToPx(s.line_twips)}px)`);
  } else if (s.line != null) {
    // Word's single line spacing (~1.15-1.2x visual height) vs CSS unitless line-height.
    const ratio = Math.max(1.15, Math.round((s.line / 240) * 1.15 * 100) / 100);
    parts.push(`line-height:${ratio}`);
  }
  if (s.before != null) parts.push(`margin-top:${twipToPx(s.before)}px`);
  if (s.after != null) parts.push(`margin-bottom:${twipToPx(s.after)}px`);
  if (s.left != null) parts.push(`margin-left:${twipToPx(s.left)}px`);
  if (s.right != null) parts.push(`margin-right:${twipToPx(s.right)}px`);
  if (s.first != null && s.first !== 0) parts.push(`text-indent:${twipToPx(s.first)}px`);
  else if (s.hanging != null && s.hanging !== 0) {
    // Hanging indent shifts first line left and body right when no margin-left already accounted for it.
    parts.push(`text-indent:-${twipToPx(s.hanging)}px`);
    if (s.left == null) parts.push(`padding-left:${twipToPx(s.hanging)}px`);
  }
  if (s.borderBottom) parts.push(`border-bottom:${s.borderBottom};padding-bottom:4px`);
  if (s.fill) parts.push(`background-color:#${s.fill}`);
  // Inherited run defaults on the paragraph/heading element (only when not overridden on runs)
  const rpr = s.rpr;
  if (rpr) {
    if (isHeading) {
      if (s.headingRpr && s.headingRpr.sz != null) parts.push(`font-size:${halfPtToPx(s.headingRpr.sz)}px`);
      if (s.headingRpr && s.headingRpr.b != null) parts.push(`font-weight:${s.headingRpr.b ? 600 : 400}`);
    } else {
      if (rpr.sz != null) parts.push(`font-size:${halfPtToPx(rpr.sz)}px`);
      if (rpr.b) parts.push('font-weight:600');
    }
    if (rpr.i) parts.push('font-style:italic');
    const ff = buildFontFamily(rpr.font_ascii, rpr.font_east_asia);
    if (ff) parts.push(`font-family:${ff}`);
    if (rpr.color) {
      const col = readableColor('#' + rpr.color);
      if (col !== 'var(--text)') parts.push(`color:${col}`);
    }
  }
  return parts.join(';');
}

// ---------- run style resolution ----------

export function parseRunProps(raw, layout = currentLayout) {
  const out = {};
  if (!raw) return out;
  const tf = layout.theme_fonts || {};
  const rStyleTag = xmlOpenTag(raw, 'w:rStyle');
  if (rStyleTag) out.styleId = xmlAttr(rStyleTag, 'w:val');
  const bTag = xmlOpenTag(raw, 'w:b');
  if (bTag) out.b = isOn(bTag);
  const iTag = xmlOpenTag(raw, 'w:i');
  if (iTag) out.i = isOn(iTag);
  const uTag = xmlOpenTag(raw, 'w:u');
  if (uTag) {
    const uv = xmlAttr(uTag, 'w:val');
    out.u = !!uv && uv !== 'none';
    const uc = resolveXmlColor(uTag, layout.theme_colors);
    if (uc) out.uColor = uc;
  }
  const strikeTag = xmlOpenTag(raw, 'w:strike') || xmlOpenTag(raw, 'w:dstrike');
  if (strikeTag && isOn(strikeTag)) out.strike = true;
  const szTag = xmlOpenTag(raw, 'w:sz');
  if (szTag) {
    const v = xmlAttr(szTag, 'w:val');
    if (v != null && !Number.isNaN(+v)) out.sz = +v;
  }
  const cTag = xmlOpenTag(raw, 'w:color');
  if (cTag) {
    const c = resolveXmlColor(cTag, layout.theme_colors);
    if (c) out.color = c;
  }
  const fTag = xmlOpenTag(raw, 'w:rFonts');
  if (fTag) {
    const ascii =
      xmlAttr(fTag, 'w:ascii')
      || xmlAttr(fTag, 'w:hAnsi')
      || tf[xmlAttr(fTag, 'w:asciiTheme')]
      || tf[xmlAttr(fTag, 'w:hAnsiTheme')];
    const ea = xmlAttr(fTag, 'w:eastAsia') || tf[xmlAttr(fTag, 'w:eastAsiaTheme')];
    if (ascii) out.font_ascii = ascii;
    if (ea) out.font_east_asia = ea;
  }
  const shdTag = xmlOpenTag(raw, 'w:shd');
  if (shdTag) {
    const fill = resolveShdColor(shdTag, layout.theme_colors);
    if (fill) out.fill = fill;
  }
  const hiTag = xmlOpenTag(raw, 'w:highlight');
  if (hiTag) {
    const hv = xmlAttr(hiTag, 'w:val');
    if (hv && hv !== 'none') out.highlight = hv;
  }
  const vaTag = xmlOpenTag(raw, 'w:vertAlign');
  if (vaTag) out.vertAlign = xmlAttr(vaTag, 'w:val');
  return out;
}

function mergeRunStyles(...list) {
  const out = {};
  for (const s of list) {
    if (!s) continue;
    for (const k of [
      'b',
      'i',
      'u',
      'uColor',
      'strike',
      'sz',
      'color',
      'font_ascii',
      'font_east_asia',
      'fill',
      'highlight',
      'vertAlign',
    ]) {
      if (s[k] !== undefined && s[k] !== null) out[k] = s[k];
    }
  }
  return out;
}

export function readableColor(hex) {
  if (!hex || !hex.startsWith('#')) return hex;
  const v = parseInt(hex.slice(1), 16);
  return ((v >> 16) & 255) < 48 && ((v >> 8) & 255) < 48 && (v & 255) < 48 ? 'var(--text)' : hex;
}

export function rxInlineStyle(extraId, layout = currentLayout, extras = currentExtras) {
  const raw = extras[extraId];
  if (!raw) return '';
  const parsed = parseRunProps(raw, layout);
  const charStyle = parsed.styleId && layout.run_styles ? layout.run_styles[parsed.styleId] : null;
  const s = mergeRunStyles(charStyle, parsed);
  const parts = [];
  if (s.b) parts.push('font-weight:600');
  if (s.i) parts.push('font-style:italic');
  const decors = [];
  if (s.u) decors.push('underline');
  if (s.strike) decors.push('line-through');
  if (decors.length) parts.push(`text-decoration:${decors.join(' ')}`);
  if (s.sz != null) parts.push(`font-size:${halfPtToPx(s.sz)}px`);
  if (s.color) {
    const col = readableColor('#' + s.color);
    if (col !== 'var(--text)') parts.push(`color:${col}`);
  }
  const defRpr = layout.defaults && layout.defaults.rpr;
  const ascii = s.font_ascii || (s.font_east_asia && defRpr ? defRpr.font_ascii : null);
  const ea = s.font_east_asia || (s.font_ascii && defRpr ? defRpr.font_east_asia : null);
  const ff = buildFontFamily(ascii, ea);
  if (ff) parts.push(`font-family:${ff}`);
  if (s.fill) parts.push(`background-color:#${s.fill}`);
  else if (s.highlight) parts.push(`background-color:${s.highlight}`);
  if (s.vertAlign === 'superscript') parts.push('vertical-align:super;font-size:0.75em');
  else if (s.vertAlign === 'subscript') parts.push('vertical-align:sub;font-size:0.75em');
  return parts.join(';');
}

// ---------- table and cell styling ----------

function borderCss(spec, fallback = '1px solid var(--tool)') {
  if (!spec) return null;
  if (spec === 'none' || spec === 'nil') return 'none';
  if (typeof spec === 'string' && spec.includes(':')) {
    const [val, szStr, col] = spec.split(':');
    if (val === 'none' || val === 'nil') return 'none';
    const px = Math.max(1, Math.round(((+szStr || 4) / 8) * 10) / 10);
    const style = val === 'double' ? 'double' : val === 'dotted' ? 'dotted' : val === 'dashed' ? 'dashed' : 'solid';
    const color = col && col !== 'auto' ? readableColor('#' + col) : 'var(--muted)';
    return `${px}px ${style} ${color}`;
  }
  return fallback;
}

function parseXmlBorderSide(bdrXml, sideName, themeColors) {
  const tag = xmlOpenTag(bdrXml, sideName);
  if (!tag) return null;
  const val = xmlAttr(tag, 'w:val') || 'single';
  if (val === 'none' || val === 'nil') return 'none';
  const sz = +(xmlAttr(tag, 'w:sz') || 4);
  const col = resolveXmlColor(tag, themeColors) || 'auto';
  return `${val}:${sz}:${col}`;
}

function parseBordersBlock(bdrXml, themeColors) {
  if (!bdrXml) return null;
  return {
    top: parseXmlBorderSide(bdrXml, 'w:top', themeColors),
    left: parseXmlBorderSide(bdrXml, 'w:left', themeColors) || parseXmlBorderSide(bdrXml, 'w:start', themeColors),
    bottom: parseXmlBorderSide(bdrXml, 'w:bottom', themeColors),
    right: parseXmlBorderSide(bdrXml, 'w:right', themeColors) || parseXmlBorderSide(bdrXml, 'w:end', themeColors),
    inside_h: parseXmlBorderSide(bdrXml, 'w:insideH', themeColors),
    inside_v: parseXmlBorderSide(bdrXml, 'w:insideV', themeColors),
  };
}

export function resolveTableStyle(tblpr, layout = currentLayout) {
  const styleTag = xmlOpenTag(tblpr, 'w:tblStyle');
  const styleId = styleTag ? xmlAttr(styleTag, 'w:val') : null;
  const named = (styleId && layout.table_styles && layout.table_styles[styleId]) || {};
  const directBorders = parseBordersBlock(xmlTag(tblpr, 'w:tblBorders'), layout.theme_colors);
  const borders = {
    ...(named.borders || {}),
    ...(directBorders || {}),
  };
  const hasExplicitBorders = !!(directBorders || (named.borders && Object.keys(named.borders).length));
  const isWordTable = !!(tblpr && tblpr.trim().length > 0);
  const hasWordBorders = hasExplicitBorders || isWordTable;

  let widthCss = '100%';
  const tblW = xmlOpenTag(tblpr, 'w:tblW');
  if (tblW) {
    const w = +(xmlAttr(tblW, 'w:w') || 0);
    const type = xmlAttr(tblW, 'w:type') || 'dxa';
    if (type === 'pct' && w > 0) widthCss = `${Math.min(100, (w / 5000) * 100)}%`;
    else if (type === 'dxa' && w > 0) widthCss = `min(100%, ${twipToPx(w)}px)`;
  }

  const jcTag = xmlOpenTag(tblpr, 'w:jc');
  const jc = (jcTag && xmlAttr(jcTag, 'w:val')) || named.jc || null;
  let marginCss = '';
  if (jc === 'center') marginCss = 'margin-left:auto;margin-right:auto;';
  else if (jc === 'right' || jc === 'end') marginCss = 'margin-left:auto;margin-right:0;';

  // Explicit `w:tblBorders` (including `none`) overrides dotany's default 1px grid.
  let tableInline = `width:${widthCss};${marginCss}`;
  if (hasWordBorders) {
    for (const [k, cssProp] of [
      ['top', 'border-top'],
      ['left', 'border-left'],
      ['bottom', 'border-bottom'],
      ['right', 'border-right'],
    ]) {
      const b = borderCss(borders[k]);
      if (b) tableInline += `${cssProp}:${b};`;
    }
  }
  return { borders, hasExplicitBorders, isWordTable, hasWordBorders, tableStyle: tableInline, named };
}

export function resolveCellStyle(tcpr, tableInfo, pos, layout = currentLayout) {
  const { borders: tblBorders, hasExplicitBorders, named } = tableInfo;
  const directBdr = parseBordersBlock(xmlTag(tcpr, 'w:tcBorders'), layout.theme_colors);
  const shdTag = xmlOpenTag(tcpr, 'w:shd');
  const fill = shdTag ? resolveShdColor(shdTag, layout.theme_colors) : null;
  const vAlignTag = xmlOpenTag(tcpr, 'w:vAlign');
  const vAlign = vAlignTag ? xmlAttr(vAlignTag, 'w:val') : null;

  const parts = [];
  if (fill) {
    parts.push(`background-color:#${fill}`);
    const fv = parseInt(fill, 16);
    const lum = (0.299 * ((fv >> 16) & 255) + 0.587 * ((fv >> 8) & 255) + 0.114 * (fv & 255)) / 255;
    if (lum > 0.65) parts.push('color:#1a1a1a');
    else if (lum < 0.35) parts.push('color:#f5f5f5');
  }
  if (vAlign === 'center') parts.push('vertical-align:middle');
  else if (vAlign === 'bottom') parts.push('vertical-align:bottom');

  const pad = named.cell_mar;
  if (pad) {
    const pTop = pad.top != null ? twipToPx(pad.top) + 'px' : '6px';
    const pRight = pad.right != null ? twipToPx(pad.right) + 'px' : '10px';
    const pBot = pad.bottom != null ? twipToPx(pad.bottom) + 'px' : '6px';
    const pLeft = pad.left != null ? twipToPx(pad.left) + 'px' : '10px';
    parts.push(`padding:${pTop} ${pRight} ${pBot} ${pLeft}`);
  }

  // Resolve cell borders: direct cell border -> table outer/inside border -> fallback if table has no borders spec.
  const sides = [
    ['top', 'border-top', pos.isFirstRow ? tblBorders.top : tblBorders.inside_h || tblBorders.top],
    ['bottom', 'border-bottom', pos.isLastRow ? tblBorders.bottom : tblBorders.inside_h || tblBorders.bottom],
    ['left', 'border-left', pos.isFirstCol ? tblBorders.left : tblBorders.inside_v || tblBorders.left],
    ['right', 'border-right', pos.isLastCol ? tblBorders.right : tblBorders.inside_v || tblBorders.right],
  ];
  for (const [side, cssProp, tblFallback] of sides) {
    const spec = (directBdr && directBdr[side]) || tblFallback;
    if (spec) {
      const css = borderCss(spec);
      if (css) parts.push(`${cssProp}:${css}`);
    } else if (hasExplicitBorders || directBdr || tableInfo.isWordTable) {
      // A borderless Word table has explicit <w:tblBorders>/<w:tcBorders> or omits them in Word tblPr; don't paint gridlines.
      parts.push(`${cssProp}:none`);
    }
  }
  return parts.join(';');
}

// ---------- page geometry ----------

export function pageDimensions(layout = currentLayout) {
  const pg = layout.page || {};
  // Default A4 in twips: 11906 x 16838, margins 1440 (1 in) / 1155.
  const w = pg.w ? Math.round(twipToPx(pg.w)) : 794;
  const h = pg.h ? Math.round(twipToPx(pg.h)) : 1123;
  const top = pg.top != null ? Math.round(twipToPx(pg.top)) : 96;
  const right = pg.right != null ? Math.round(twipToPx(pg.right)) : 77;
  const bottom = pg.bottom != null ? Math.round(twipToPx(pg.bottom)) : 96;
  const left = pg.left != null ? Math.round(twipToPx(pg.left)) : 77;
  return {
    width: Math.max(480, Math.min(1600, w)),
    height: Math.max(600, Math.min(2200, h)),
    top: Math.max(24, Math.min(240, top)),
    right: Math.max(24, Math.min(240, right)),
    bottom: Math.max(24, Math.min(240, bottom)),
    left: Math.max(24, Math.min(240, left)),
  };
}
