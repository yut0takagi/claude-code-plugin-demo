/**
 * CA Brand Primitives — pptx layout functions for corporate "さらっと知る会"-style internal decks.
 *
 * Visual idiom:
 *   - 白ベース + 上部ライトグレーchromeバンド（セクション名左寄せ / 自社ロゴ右寄せ）
 *   - 下部右にページ番号
 *   - ティール(#22AEC1) を唯一のアクセントカラーとして使う
 *   - 赤(#E53935)は強調キーワードのみ
 *   - 太字 + 余白広め + センタリングが基本
 *   - フォントは游ゴシック(JP) / Lato(EN) / Menlo(mono)
 *
 * Each primitive is `(slide, opts) => void` for 13.333 × 7.5 in (16:9).
 *
 * Usage:
 *   import {
 *     caCover, caChrome, caCenterTitle,
 *     caTable, caTealCard, caCardRow, caTwoColumnTable,
 *     caImage, caDualImage, caBullets, caClosing,
 *     CA_PALETTE, CA_FONT, CA_LOGO, CANVAS,
 *   } from './ca_primitives.mjs';
 */

// ============ Canvas ============
export const CANVAS = { w: 13.333, h: 7.5 };
export const HDR_H = 0.55;
export const PAD = { x: 0.5, top: 0.0, bottom: 0.05 };

// ============ Palette: CA brand (clean white + teal + red emphasis) ============
export const CA_PALETTE = {
  bg:        'FFFFFF',
  hdrBg:     'F2F2F2',
  ink:       '1A1A1A',
  inkDim:    '666666',
  pageNum:   '999999',
  teal:      '22AEC1',
  tealDark:  '1CA0B2',
  tealTint:  'B8E4E6',
  red:       'E53935',
  redLight:  'FFE5E5',
  rule:      'D0D0D0',
  cardAlt:   'FAFAFA',
};

// ============ Fonts ============
export const CA_FONT = {
  jp:    '游ゴシック',
  jpB:   '游ゴシック',
  en:    'Lato',
  serif: 'Georgia',
  mono:  'Menlo',
};

// ============ Logo ============
// Default: bundled placeholder next to this file (assets/placeholder_logo.png).
// Override at runtime via setCALogo(absolutePath) — e.g. point to your company logo.
import { fileURLToPath } from 'node:url';
import path from 'node:path';
const _here = path.dirname(fileURLToPath(import.meta.url));
export const CA_LOGO = path.join(_here, 'assets', 'placeholder_logo.png');
let _logoPath = CA_LOGO;
export function setCALogo(p) { _logoPath = p; }
function _getLogo() { return _logoPath; }

// Override hooks (so callers can theme without editing this file)
export function setCAPalette(p) { Object.assign(CA_PALETTE, p); }
export function setCAFont(f) { Object.assign(CA_FONT, f); }

// ============ Shared Chrome ============
/**
 * Draw the consistent CA chrome on every content slide.
 * @param {object} slide  - PptxGenJS slide
 * @param {object} opts
 *   section:  string - left-aligned in the gray band (e.g. "はじめに | プロジェクトの概念")
 *   pageNum:  number | null
 *   showLogo: boolean (default true)
 */
export function caChrome(slide, opts = {}) {
  const { section, pageNum = null, showLogo = true } = opts;
  slide.background = { color: CA_PALETTE.bg };

  // Top gray band
  slide.addShape('rect', {
    x: 0, y: 0, w: CANVAS.w, h: HDR_H,
    fill: { color: CA_PALETTE.hdrBg }, line: { color: CA_PALETTE.hdrBg },
  });

  // Section text (top-left in band)
  if (section) {
    slide.addText(section, {
      x: 0.5, y: 0, w: CANVAS.w - 2.5, h: HDR_H,
      fontFace: CA_FONT.jpB, fontSize: 13, bold: true, color: CA_PALETTE.ink,
      valign: 'middle',
    });
  }

  // CA logo (top-right)
  if (showLogo) {
    try {
      slide.addImage({ path: _getLogo(), x: CANVAS.w - 1.55, y: 0.10, w: 1.30, h: 0.35 });
    } catch (_) { /* logo missing — silent fallback */ }
  }

  // Page number (bottom-right)
  if (pageNum != null) {
    slide.addText(String(pageNum), {
      x: CANVAS.w - 0.55, y: CANVAS.h - 0.4, w: 0.35, h: 0.25,
      fontFace: CA_FONT.mono, fontSize: 10, color: CA_PALETTE.pageNum,
      align: 'right', valign: 'middle',
    });
  }
}

// ============ Helper: center title block (used by most content slides) ============
/**
 * Draw a centered black title + optional red emphasis sub-title.
 * @param {object} slide
 * @param {object} opts: { title, sub, y, titleSize, subSize }
 */
export function caCenterTitle(slide, opts = {}) {
  const {
    title, sub,
    y = 0.95,
    titleSize = 22,
    subSize = 16,
  } = opts;
  if (title) {
    slide.addText(title, {
      x: 0.5, y, w: CANVAS.w - 1.0, h: 0.55,
      fontFace: CA_FONT.jpB, fontSize: titleSize, bold: true,
      color: CA_PALETTE.ink, align: 'center', valign: 'middle',
    });
  }
  if (sub) {
    slide.addText(sub, {
      x: 0.5, y: y + 0.55, w: CANVAS.w - 1.0, h: 0.45,
      fontFace: CA_FONT.jpB, fontSize: subSize, bold: true,
      color: CA_PALETTE.red, align: 'center', valign: 'middle',
    });
  }
}

// ============ 1. caCover — opening title slide (no chrome band) ============
/**
 * Cover slide. White bg, CA logo top-right, centered title block, CA logo bottom-center, date.
 * @param {object} slide
 * @param {object} opts
 *   kicker: optional small line above title (e.g. "【夜活】AIさらっと勉強会")
 *   title:  huge bold title
 *   attribution: dept / name (multi-line OK; "\n" separated)
 *   date:   optional small date at bottom
 *   notes:  speaker notes
 */
export function caCover(slide, opts = {}) {
  const { kicker, title, attribution, date, notes } = opts;
  slide.background = { color: CA_PALETTE.bg };

  // Top gray band (sample slide 1 also has the band)
  slide.addShape('rect', {
    x: 0, y: 0, w: CANVAS.w, h: HDR_H,
    fill: { color: CA_PALETTE.hdrBg }, line: { color: CA_PALETTE.hdrBg },
  });
  try {
    slide.addImage({ path: _getLogo(), x: CANVAS.w - 1.55, y: 0.10, w: 1.30, h: 0.35 });
  } catch (_) {}

  if (kicker) {
    slide.addText(kicker, {
      x: 0.5, y: 2.4, w: CANVAS.w - 1.0, h: 0.5,
      fontFace: CA_FONT.jpB, fontSize: 22, bold: true, color: CA_PALETTE.ink, align: 'center',
    });
  }
  if (title) {
    slide.addText(title, {
      x: 0.5, y: 2.95, w: CANVAS.w - 1.0, h: 1.3,
      fontFace: CA_FONT.jpB, fontSize: 56, bold: true, color: CA_PALETTE.ink,
      align: 'center', valign: 'middle',
    });
  }
  if (attribution) {
    slide.addText(attribution, {
      x: 0.5, y: 4.5, w: CANVAS.w - 1.0, h: 1.0,
      fontFace: CA_FONT.jpB, fontSize: 14, bold: true, color: CA_PALETTE.ink,
      align: 'center', valign: 'top', lineSpacingMultiple: 1.5,
    });
  }
  // Bottom-center CA logo
  try {
    slide.addImage({ path: _getLogo(), x: (CANVAS.w - 2.4) / 2, y: 5.95, w: 2.4, h: 0.65 });
  } catch (_) {}
  if (date) {
    slide.addText(date, {
      x: 0.5, y: 6.75, w: CANVAS.w - 1.0, h: 0.3,
      fontFace: CA_FONT.mono, fontSize: 10, color: CA_PALETTE.pageNum, align: 'center',
    });
  }
  if (notes) slide.addNotes(notes);
}

// ============ 2. caTable — title + table with teal header row ============
/**
 * @param {object} slide
 * @param {object} opts
 *   section, pageNum
 *   title, sub
 *   columns:    array of column widths in inch (must sum ≤ CANVAS.w - 1.2)
 *   header:     array of header strings (length = columns.length)
 *   rows:       array of row arrays
 *   highlightRow: row index (0-based, excluding header) to wrap in red emphasis
 *   notes
 */
export function caTable(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    columns, header, rows,
    highlightRow = null,
    rowHeight = 0.62,
    tableY = 2.55,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  const totalW = columns.reduce((a, b) => a + b, 0);
  const x0 = (CANVAS.w - totalW) / 2;

  // Header
  let cx = x0;
  header.forEach((cell, j) => {
    const cw = columns[j];
    slide.addShape('rect', {
      x: cx, y: tableY, w: cw, h: rowHeight,
      fill: { color: CA_PALETTE.teal }, line: { color: CA_PALETTE.teal },
    });
    slide.addText(cell, {
      x: cx + 0.15, y: tableY, w: cw - 0.3, h: rowHeight,
      fontFace: CA_FONT.jpB, fontSize: 13, bold: true, color: 'FFFFFF',
      valign: 'middle', align: 'center',
    });
    cx += cw;
  });

  // Body
  rows.forEach((r, i) => {
    const y = tableY + (i + 1) * rowHeight;
    const isHighlight = highlightRow === i;
    const fill = isHighlight ? CA_PALETTE.redLight : (i % 2 === 0 ? 'FFFFFF' : CA_PALETTE.cardAlt);
    const lineCol = isHighlight ? CA_PALETTE.red : CA_PALETTE.rule;
    const lineW = isHighlight ? 1.5 : 0.5;
    cx = x0;
    r.forEach((cell, j) => {
      const cw = columns[j];
      slide.addShape('rect', {
        x: cx, y, w: cw, h: rowHeight,
        fill: { color: fill }, line: { color: lineCol, width: lineW },
      });
      slide.addText(cell, {
        x: cx + 0.15, y, w: cw - 0.3, h: rowHeight,
        fontFace: CA_FONT.jp, fontSize: 12, color: CA_PALETTE.ink,
        valign: 'middle', align: j === 0 ? 'center' : 'left',
      });
      cx += cw;
    });
  });

  if (notes) slide.addNotes(notes);
}

// ============ 3. caTealCard — single teal card (helper) ============
/**
 * Single teal (or alt-color) card with eyebrow / title / english / body.
 * Standalone helper used by caCardRow and freeform layouts.
 */
export function caTealCard(slide, x, y, w, h, opts = {}) {
  const {
    eyebrow, title, en, body,
    fill = CA_PALETTE.teal, txt = 'FFFFFF', radius = 0.12,
  } = opts;
  slide.addShape('roundRect', {
    x, y, w, h,
    fill: { color: fill }, line: { color: fill }, rectRadius: radius,
  });
  let cursor = y + 0.28;
  if (eyebrow) {
    slide.addText(eyebrow, {
      x: x + 0.05, y: cursor, w: w - 0.1, h: 0.3,
      fontFace: CA_FONT.mono, fontSize: 10, color: txt, transparency: 20, align: 'center',
    });
    cursor += 0.32;
  }
  if (title) {
    slide.addText(title, {
      x: x + 0.25, y: cursor, w: w - 0.5, h: 0.55,
      fontFace: CA_FONT.jpB, fontSize: 20, bold: true, color: txt, align: 'center', valign: 'middle',
    });
    cursor += 0.62;
  }
  if (en) {
    slide.addText(en, {
      x: x + 0.25, y: cursor, w: w - 0.5, h: 0.3,
      fontFace: CA_FONT.serif, fontSize: 11, italic: true, color: txt, transparency: 25, align: 'center',
    });
    cursor += 0.36;
  }
  if (body) {
    slide.addText(body, {
      x: x + 0.25, y: cursor, w: w - 0.5, h: (y + h) - cursor - 0.2,
      fontFace: CA_FONT.jp, fontSize: 11, color: txt, align: 'center', valign: 'top', lineSpacingMultiple: 1.4,
    });
  }
}

// ============ 4. caCardRow — N teal cards arranged in a row ============
/**
 * @param {object} opts
 *   section, pageNum, title, sub, notes
 *   cards: array of { eyebrow, title, en, body, fill?, txt? }
 *   withArrows: bool — draw right arrow between consecutive cards (for "step → step")
 *   cardY: top y (default 2.55)
 *   cardH: height (default 4.0)
 *   gap:   horizontal gap between cards (default 0.4)
 */
export function caCardRow(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    cards,
    withArrows = false,
    cardY = 2.55, cardH = 4.0, gap = 0.4,
    footnote,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  const n = cards.length;
  const cardW = (CANVAS.w - 1.0 - gap * (n - 1)) / n;
  cards.forEach((c, i) => {
    const x = 0.5 + i * (cardW + gap);
    caTealCard(slide, x, cardY, cardW, cardH, c);
    if (withArrows && i < n - 1) {
      const arrowW = Math.min(gap - 0.05, 0.35);
      const arrowX = x + cardW + (gap - arrowW) / 2;
      slide.addShape('rightArrow', {
        x: arrowX, y: cardY + cardH / 2 - 0.15, w: arrowW, h: 0.3,
        fill: { color: CA_PALETTE.tealDark }, line: { color: CA_PALETTE.tealDark },
      });
    }
  });
  if (footnote) {
    slide.addText(footnote, {
      x: 0.5, y: CANVAS.h - 1.0, w: CANVAS.w - 1.0, h: 0.4,
      fontFace: CA_FONT.jp, fontSize: 12, color: CA_PALETTE.inkDim,
      align: 'center', italic: true,
    });
  }
  if (notes) slide.addNotes(notes);
}

// ============ 5. caTwoColumnTable — left teal label / right body description ============
/**
 * @param {object} opts
 *   section, pageNum, title, sub, notes
 *   items: array of { label, body }
 *   labelW: width of label column (default 1.6)
 *   rowH: height per row (default 0.85)
 */
export function caTwoColumnTable(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    items,
    labelW = 1.6,
    rowH = 0.85,
    tableY = 2.5,
    footnote,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  const bodyX = 0.8 + labelW;
  const bodyW = CANVAS.w - bodyX - 0.8;
  items.forEach((it, i) => {
    const y = tableY + i * rowH;
    // teal label cell
    slide.addShape('rect', {
      x: 0.8, y, w: labelW, h: rowH - 0.1,
      fill: { color: CA_PALETTE.teal }, line: { color: CA_PALETTE.teal },
    });
    slide.addText(it.label, {
      x: 0.8, y, w: labelW, h: rowH - 0.1,
      fontFace: CA_FONT.jpB, fontSize: 14, bold: true, color: 'FFFFFF',
      align: 'center', valign: 'middle',
    });
    // body cell
    slide.addShape('rect', {
      x: bodyX, y, w: bodyW, h: rowH - 0.1,
      fill: { color: CA_PALETTE.cardAlt }, line: { color: CA_PALETTE.rule, width: 0.5 },
    });
    slide.addText(it.body, {
      x: bodyX + 0.2, y, w: bodyW - 0.4, h: rowH - 0.1,
      fontFace: CA_FONT.jp, fontSize: 13, color: CA_PALETTE.ink, valign: 'middle',
    });
  });
  if (footnote) {
    slide.addText(footnote, {
      x: 0.5, y: CANVAS.h - 1.0, w: CANVAS.w - 1.0, h: 0.4,
      fontFace: CA_FONT.jp, fontSize: 12, color: CA_PALETTE.inkDim,
      align: 'center', italic: true,
    });
  }
  if (notes) slide.addNotes(notes);
}

// ============ 6. caImage — title + single image + optional red highlight + footnote ============
/**
 * @param {object} opts
 *   section, pageNum, title, sub
 *   imagePath, imageBox: { x, y, w, h }
 *   highlights: [{ x, y, w, h }] in inch — red outline rectangles over the image
 *   footnote: small text below image
 *   notes
 */
export function caImage(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    imagePath,
    imageBox = { x: 2.4, y: 2.3, w: 8.5, h: 4.4 },
    highlights = [],
    footnote,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  if (imagePath) {
    try {
      slide.addImage({ path: imagePath, ...imageBox });
    } catch (_) {}
  }
  highlights.forEach(h => {
    slide.addShape('rect', {
      x: h.x, y: h.y, w: h.w, h: h.h,
      fill: { type: 'none' },
      line: { color: CA_PALETTE.red, width: 2.5 },
    });
  });
  if (footnote) {
    slide.addText(footnote, {
      x: 0.5, y: CANVAS.h - 0.95, w: CANVAS.w - 1.0, h: 0.4,
      fontFace: CA_FONT.jp, fontSize: 11, color: CA_PALETTE.inkDim,
      align: 'center', italic: true,
    });
  }
  if (notes) slide.addNotes(notes);
}

// ============ 7. caDualImage — title + 2 side-by-side images ============
/**
 * @param {object} opts
 *   section, pageNum, title, sub
 *   left:  { imagePath, caption }
 *   right: { imagePath, caption }
 *   notes
 */
export function caDualImage(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    left, right,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  const top = 2.3, h = 4.4, gap = 0.4;
  const w = (CANVAS.w - 1.0 - gap) / 2;

  [{ side: left, x: 0.5 }, { side: right, x: 0.5 + w + gap }].forEach(({ side, x }) => {
    if (!side) return;
    if (side.imagePath) {
      try {
        slide.addImage({ path: side.imagePath, x, y: top, w, h: side.caption ? h - 0.5 : h });
      } catch (_) {}
    }
    if (side.caption) {
      slide.addText(side.caption, {
        x, y: top + h - 0.45, w, h: 0.4,
        fontFace: CA_FONT.jpB, fontSize: 12, bold: true, color: CA_PALETTE.ink,
        align: 'center', valign: 'middle',
      });
    }
  });
  if (notes) slide.addNotes(notes);
}

// ============ 8. caBullets — title + bullet list (1 or 2 columns) ============
/**
 * @param {object} opts
 *   section, pageNum, title, sub
 *   items: array of strings
 *   columns: 1 or 2 (default 1)
 *   fontSize: bullet font size (default 14)
 *   notes
 */
export function caBullets(slide, opts = {}) {
  const {
    section, pageNum,
    title, sub,
    items,
    columns = 1,
    fontSize = 14,
    notes,
  } = opts;
  caChrome(slide, { section, pageNum });
  caCenterTitle(slide, { title, sub });

  const bodyY = 2.5;
  const bodyH = CANVAS.h - bodyY - 0.8;

  if (columns === 1) {
    slide.addText(items.map(t => ({ text: t, options: { bullet: { code: '25A0' } } })), {
      x: 1.2, y: bodyY, w: CANVAS.w - 2.4, h: bodyH,
      fontFace: CA_FONT.jp, fontSize, color: CA_PALETTE.ink,
      valign: 'top', paraSpaceAfter: 6,
    });
  } else {
    const colW = (CANVAS.w - 2.4 - 0.4) / 2;
    const half = Math.ceil(items.length / 2);
    for (let c = 0; c < 2; c++) {
      const sub = items.slice(c * half, (c + 1) * half);
      slide.addText(sub.map(t => ({ text: t, options: { bullet: { code: '25A0' } } })), {
        x: 1.2 + c * (colW + 0.4), y: bodyY, w: colW, h: bodyH,
        fontFace: CA_FONT.jp, fontSize, color: CA_PALETTE.ink,
        valign: 'top', paraSpaceAfter: 6,
      });
    }
  }
  if (notes) slide.addNotes(notes);
}

// ============ 9. caClosing — minimal closing / thanks ============
/**
 * @param {object} opts
 *   section, pageNum
 *   message: large centered message (e.g. "ご清聴ありがとうございました")
 *   sub:     small centered sub-line
 *   notes
 */
export function caClosing(slide, opts = {}) {
  const { section, pageNum, message, sub, notes } = opts;
  caChrome(slide, { section, pageNum });

  if (message) slide.addText(message, {
    x: 0.5, y: 3.0, w: CANVAS.w - 1.0, h: 1.0,
    fontFace: CA_FONT.jpB, fontSize: 40, bold: true, color: CA_PALETTE.ink,
    align: 'center', valign: 'middle',
  });
  if (sub) slide.addText(sub, {
    x: 0.5, y: 4.1, w: CANVAS.w - 1.0, h: 0.5,
    fontFace: CA_FONT.jp, fontSize: 16, color: CA_PALETTE.inkDim,
    align: 'center', valign: 'middle',
  });
  try {
    slide.addImage({ path: _getLogo(), x: (CANVAS.w - 2.0) / 2, y: 5.5, w: 2.0, h: 0.55 });
  } catch (_) {}
  if (notes) slide.addNotes(notes);
}
