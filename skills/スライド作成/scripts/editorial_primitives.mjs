/**
 * Editorial Primitives — pptx layout functions for Open Design-style decks.
 *
 * Each primitive is a function `(slide, opts) => void` that draws a complete
 * slide using PptxGenJS native shapes + text frames. Layouts are tuned for
 * 13.333 × 7.5 in (16:9) canvas with Yu Mincho / Meiryo / Georgia / Menlo
 * font stack. All primitives respect the same chrome (top) and foot (bottom)
 * margin contract so multi-primitive decks read coherently.
 *
 * Palette / fonts / canvas constants are exported so the wrapper script
 * can adjust them per project (e.g. swap palette to ink-paper variant).
 *
 * Usage:
 *   import { setPalette, heroOpen, actDivider, bigQuote, ... } from './editorial_primitives.mjs';
 *
 *   const slide = pptx.addSlide();
 *   heroOpen(slide, { dark: true, chromeLeft: '...', title: 'パターン移植。', ... });
 */

// ============ Canvas ============
export const CANVAS = { w: 13.333, h: 7.5 };
export const PAD = { x: 0.7, top: 0.42, bottom: 0.5 };

// ============ Palette: 靛蓝瓷 (Indigo Porcelain) — default ============
export const PALETTE = {
  ink:       '0A1F3D',  // dark navy
  inkTint:   '152A4A',  // slightly lighter dark (cards on dark bg)
  paper:     'F1F3F5',  // off-white
  paperTint: 'E4E8EC',  // slightly darker light (cards on light bg)
  paperDim:  'C9CFD4',  // muted text on dark bg
  inkDim:    '4A5670',  // muted text on light bg
  badAccent: '7C3AED',  // demo "AI-slop" purple (used in beforeAfter)
  goodAccent:'D4A017',  // demo "good" gold (used sparingly)
};

// ============ Fonts ============
export const FONT = {
  displayJP: 'Yu Mincho',         // big JP serif headlines
  bodyJP:    'Meiryo',            // JP body
  serifEN:   'Georgia',           // English italic emphasis
  mono:      'Menlo',             // kicker / foot / code
};

export function setPalette(p) { Object.assign(PALETTE, p); }
export function setFont(f) { Object.assign(FONT, f); }

// ============ Internal helpers ============
function fg(dark) { return dark ? PALETTE.paper : PALETTE.ink; }
function dim(dark) { return dark ? PALETTE.paperDim : PALETTE.inkDim; }
function bg(dark) { return dark ? PALETTE.ink : PALETTE.paper; }

function drawChrome(slide, dark, left, right) {
  const color = dim(dark);
  if (left) slide.addText(left, {
    x: PAD.x, y: PAD.top, w: 8, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color, charSpacing: 4,
  });
  if (right) slide.addText(right, {
    x: CANVAS.w - PAD.x - 4, y: PAD.top, w: 4, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color, charSpacing: 4, align: 'right',
  });
}
function drawFoot(slide, dark, left, right) {
  const color = dim(dark);
  if (left) slide.addText(left, {
    x: PAD.x, y: CANVAS.h - PAD.bottom - 0.05, w: 8, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color, charSpacing: 3,
  });
  if (right) slide.addText(right, {
    x: CANVAS.w - PAD.x - 4, y: CANVAS.h - PAD.bottom - 0.05, w: 4, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color, charSpacing: 3, align: 'right',
  });
}
function drawRule(slide, y, dark, transparency = 70) {
  slide.addShape('line', {
    x: PAD.x, y, w: CANVAS.w - PAD.x * 2, h: 0,
    line: { color: fg(dark), width: 0.5, transparency },
  });
}
function setBg(slide, dark) {
  slide.background = { color: bg(dark) };
}

// ============ 1. heroOpen — opening title ============
export function heroOpen(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, kicker, title, sub, lead, meta, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.45, w: 11, h: 0.3,
    fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 6,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.85, w: CANVAS.w - PAD.x * 2, h: 1.6,
    fontFace: FONT.displayJP, fontSize: 88, bold: true, color: fg(dark), charSpacing: -2, valign: 'top',
  });
  if (sub) slide.addText(sub, {
    x: PAD.x, y: 3.55, w: 11.5, h: 0.7,
    fontFace: FONT.displayJP, fontSize: 22, color: fg(dark), transparency: 25, valign: 'top',
  });
  if (lead) slide.addText(lead, {
    x: PAD.x, y: 4.5, w: 10.5, h: 1.2,
    fontFace: FONT.bodyJP, fontSize: 13, color: fg(dark), transparency: 30, valign: 'top', lineSpacingMultiple: 1.4,
  });
  if (meta) slide.addText(meta, {
    x: PAD.x, y: 5.95, w: 10, h: 0.3,
    fontFace: FONT.mono, fontSize: 10, color: dim(dark), charSpacing: 4,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 2. actDivider — Part 1/2/3 dividers ============
export function actDivider(slide, opts) {
  const { dark = false, chromeLeft, chromeRight, kicker, titleJP, titleEN, sub, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 2.4, w: 11, h: 0.35,
    fontFace: FONT.mono, fontSize: 12, color: dim(dark), charSpacing: 6,
  });
  if (titleJP) slide.addText(titleJP, {
    x: PAD.x, y: 2.85, w: CANVAS.w - PAD.x * 2, h: 1.7,
    fontFace: FONT.displayJP, fontSize: 96, bold: true, color: fg(dark), charSpacing: -2, valign: 'top',
  });
  if (titleEN) slide.addText(titleEN, {
    x: PAD.x, y: 2.85, w: CANVAS.w - PAD.x * 2, h: 1.7,
    fontFace: FONT.serifEN, fontSize: 80, italic: true, color: fg(dark), valign: 'top',
  });
  if (sub) slide.addText(sub, {
    x: PAD.x, y: 4.7, w: 10, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 20, color: fg(dark), transparency: 22, valign: 'top',
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 3. bigQuote — large blockquote slide ============
export function bigQuote(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, kicker, quote, lead, attribution, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.65, w: 11, h: 0.3,
    fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 6,
  });
  if (quote) slide.addText(quote, {
    x: PAD.x, y: 2.1, w: CANVAS.w - PAD.x * 2, h: 3.4,
    fontFace: FONT.displayJP, fontSize: 56, bold: true, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.18,
  });
  if (lead) slide.addText(lead, {
    x: PAD.x, y: 5.6, w: 10, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 17, color: fg(dark), transparency: 38, valign: 'top', lineSpacingMultiple: 1.4,
  });
  if (attribution) slide.addText(attribution, {
    x: PAD.x, y: 6.5, w: 10, h: 0.3,
    fontFace: FONT.mono, fontSize: 10, color: dim(dark), charSpacing: 4,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 4. beforeAfter — 2-card comparison ============
export function beforeAfter(slide, opts) {
  const {
    chromeLeft, chromeRight, kicker, title,
    bad,    // { eyebrow, title, stat, statLabel, features:[{icon,title,desc}] }
    good,   // { eyebrow, title, lead, stats:[{n,label}] }
    badArrowLabel, badArrowMeta,
    goodArrowLabel, goodArrowMeta,
    footLeft, footRight, notes,
  } = opts;
  const dark = false;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3,
    fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 1.0,
    fontFace: FONT.displayJP, fontSize: 48, bold: true, color: fg(dark), charSpacing: -1, valign: 'top',
  });

  const cardY = 2.7, cardH = 3.0;
  const cardW = (CANVAS.w - PAD.x * 2 - 0.4) / 2;
  const cardLX = PAD.x;
  const cardRX = PAD.x + cardW + 0.4;

  // BAD card (purple)
  if (bad) {
    slide.addShape('roundRect', {
      x: cardLX, y: cardY, w: cardW, h: cardH,
      fill: { color: PALETTE.badAccent }, line: { color: PALETTE.badAccent }, rectRadius: 0.12,
    });
    if (bad.eyebrow) slide.addText(bad.eyebrow, { x: cardLX + 0.22, y: cardY + 0.18, w: cardW - 0.4, h: 0.3, fontFace: FONT.bodyJP, fontSize: 11, color: 'FFFFFF', transparency: 25 });
    if (bad.title) slide.addText(bad.title, { x: cardLX + 0.22, y: cardY + 0.55, w: cardW - 0.4, h: 0.7, fontFace: FONT.bodyJP, fontSize: 22, bold: true, color: 'FFFFFF' });
    if (bad.stat) slide.addText(bad.stat, { x: cardLX + 0.22, y: cardY + 1.35, w: 1.5, h: 0.7, fontFace: FONT.displayJP, fontSize: 38, bold: true, color: 'FFD400' });
    if (bad.statLabel) slide.addText(bad.statLabel, { x: cardLX + 0.22, y: cardY + 1.95, w: 1.5, h: 0.25, fontFace: FONT.mono, fontSize: 9, color: 'FFD400', charSpacing: 4 });
    const feats = bad.features || [];
    feats.forEach((ft, i) => {
      const fx = cardLX + 1.85 + i * 1.35;
      slide.addText([
        { text: `${ft.icon || ''}  ${ft.title || ''}\n`, options: { fontFace: FONT.bodyJP, fontSize: 10, color: 'FFFFFF' } },
        { text: ft.desc || '', options: { fontFace: FONT.bodyJP, fontSize: 9, color: 'FFFFFF', transparency: 30 } },
      ], { x: fx, y: cardY + 2.1, w: 1.3, h: 0.7, valign: 'top' });
    });
  }
  if (badArrowLabel) slide.addText(badArrowLabel, {
    x: cardLX, y: cardY + cardH + 0.15, w: cardW - 1.4, h: 0.3,
    fontFace: FONT.bodyJP, fontSize: 11, color: dim(dark),
  });
  if (badArrowMeta) slide.addText(badArrowMeta, {
    x: cardLX + cardW - 1.4, y: cardY + cardH + 0.15, w: 1.4, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color: dim(dark), align: 'right', charSpacing: 4,
  });

  // GOOD card (paper-tint)
  if (good) {
    slide.addShape('rect', {
      x: cardRX, y: cardY, w: cardW, h: cardH,
      fill: { color: PALETTE.paperTint }, line: { color: PALETTE.inkDim, width: 0.5 },
    });
    if (good.eyebrow) slide.addText(good.eyebrow, { x: cardRX + 0.22, y: cardY + 0.18, w: cardW - 0.4, h: 0.3, fontFace: FONT.mono, fontSize: 9, color: dim(dark), charSpacing: 5 });
    if (good.title) slide.addText(good.title, { x: cardRX + 0.22, y: cardY + 0.5, w: cardW - 0.4, h: 0.7, fontFace: FONT.displayJP, fontSize: 26, bold: true, color: fg(dark) });
    if (good.lead) slide.addText(good.lead, { x: cardRX + 0.22, y: cardY + 1.25, w: cardW - 0.4, h: 0.5, fontFace: FONT.displayJP, fontSize: 12, color: fg(dark), transparency: 25 });
    const stats = good.stats || [];
    const sw = (cardW - 0.4) / Math.max(1, stats.length);
    stats.forEach((st, i) => {
      const sx = cardRX + 0.22 + i * sw;
      slide.addText(st.n || '', { x: sx, y: cardY + 1.95, w: sw - 0.1, h: 0.6, fontFace: FONT.displayJP, fontSize: 28, bold: true, color: fg(dark) });
      slide.addText(st.label || '', { x: sx, y: cardY + 2.55, w: sw - 0.1, h: 0.28, fontFace: FONT.mono, fontSize: 9, color: dim(dark), charSpacing: 4 });
    });
  }
  if (goodArrowLabel) slide.addText(goodArrowLabel, {
    x: cardRX, y: cardY + cardH + 0.15, w: cardW - 1.4, h: 0.3,
    fontFace: FONT.bodyJP, fontSize: 11, color: dim(dark),
  });
  if (goodArrowMeta) slide.addText(goodArrowMeta, {
    x: cardRX + cardW - 1.4, y: cardY + cardH + 0.15, w: 1.4, h: 0.3,
    fontFace: FONT.mono, fontSize: 9, color: dim(dark), align: 'right', charSpacing: 4,
  });

  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 5. patternDetail — Pattern detail with optional code-block ============
export function patternDetail(slide, opts) {
  const {
    dark = true, chromeLeft, chromeRight,
    kicker, title, sub, pullQuote, attribution,
    codeBefore, codeAfter,                 // both optional; rendered as right-side card if present
    footLeft, footRight, notes,
  } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  const hasCode = codeBefore || codeAfter;
  const titleW = hasCode ? 7.4 : (CANVAS.w - PAD.x * 2);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3,
    fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: titleW, h: 2.7,
    fontFace: FONT.displayJP, fontSize: 64, bold: true, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.05,
  });
  if (sub) slide.addText(sub, {
    x: PAD.x, y: 4.25, w: titleW, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 14, color: fg(dark), transparency: 25, valign: 'top', lineSpacingMultiple: 1.4,
  });

  // Pull quote box (left-bottom)
  if (pullQuote) {
    const boxY = 5.3;
    slide.addShape('rect', {
      x: PAD.x, y: boxY, w: titleW, h: 1.3,
      fill: { color: dark ? PALETTE.inkTint : PALETTE.paperTint },
      line: { color: dim(dark), width: 0.5 },
    });
    slide.addText(pullQuote, {
      x: PAD.x + 0.18, y: boxY + 0.12, w: titleW - 0.36, h: 0.7,
      fontFace: FONT.displayJP, fontSize: 13, italic: true, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.3,
    });
    if (attribution) slide.addText(attribution, {
      x: PAD.x + 0.18, y: boxY + 0.95, w: titleW - 0.36, h: 0.3,
      fontFace: FONT.mono, fontSize: 9, color: dim(dark), charSpacing: 4,
    });
  }

  // Code-block on the right
  if (hasCode) {
    const cx = PAD.x + titleW + 0.3;
    const cw = CANVAS.w - PAD.x - cx;
    const cy = 1.4, ch = 5.2;
    slide.addShape('rect', {
      x: cx, y: cy, w: cw, h: ch,
      fill: { color: dark ? PALETTE.inkTint : PALETTE.paperTint },
      line: { color: dim(dark), width: 0.5 },
    });
    let cursor = cy + 0.18;
    if (codeBefore) {
      slide.addText('// before', { x: cx + 0.18, y: cursor, w: cw - 0.36, h: 0.3, fontFace: FONT.mono, fontSize: 10, color: dim(dark) });
      cursor += 0.32;
      slide.addText(codeBefore, { x: cx + 0.18, y: cursor, w: cw - 0.36, h: 0.6, fontFace: FONT.mono, fontSize: 10, color: fg(dark), transparency: 25, italic: true, valign: 'top' });
      cursor += 0.7;
    }
    if (codeAfter) {
      slide.addText('// after', { x: cx + 0.18, y: cursor, w: cw - 0.36, h: 0.3, fontFace: FONT.mono, fontSize: 10, color: dim(dark) });
      cursor += 0.32;
      slide.addText(codeAfter, { x: cx + 0.18, y: cursor, w: cw - 0.36, h: ch - (cursor - cy) - 0.18, fontFace: FONT.mono, fontSize: 10, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.3 });
    }
  }
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 6. statsTrio — 3 big numbers + label + desc ============
export function statsTrio(slide, opts) {
  const { dark = false, chromeLeft, chromeRight, kicker, title, stats = [], footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 40, bold: true, color: fg(dark), valign: 'top',
  });
  drawRule(slide, 2.55, dark);
  const colW = (CANVAS.w - PAD.x * 2) / Math.max(1, stats.length);
  stats.forEach((t, i) => {
    const x = PAD.x + i * colW;
    if (t.n) slide.addText(t.n, { x, y: 2.95, w: colW - 0.2, h: 1.7, fontFace: FONT.displayJP, fontSize: 100, bold: true, color: fg(dark), valign: 'top' });
    if (t.label) slide.addText(t.label, { x, y: 4.75, w: colW - 0.2, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5 });
    if (t.desc) slide.addText(t.desc, { x, y: 5.1, w: colW - 0.2, h: 1.0, fontFace: FONT.bodyJP, fontSize: 11, color: fg(dark), transparency: 25, valign: 'top', lineSpacingMultiple: 1.4 });
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 7. numberedList2Col — 2-column numbered checklist (max 14) ============
export function numberedList2Col(slide, opts) {
  const { dark = false, chromeLeft, chromeRight, kicker, title, items = [], footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 40, bold: true, color: fg(dark), valign: 'top',
  });
  drawRule(slide, 2.55, dark);

  const half = Math.ceil(items.length / 2);
  const rowH = 0.55;
  for (let i = 0; i < items.length; i++) {
    const col = i < half ? 0 : 1;
    const row = i % half;
    const numX = PAD.x + col * 6.0;
    const txtX = numX + 0.7;
    slide.addText(String(i + 1).padStart(2, '0'), {
      x: numX, y: 2.85 + row * rowH, w: 0.6, h: 0.4,
      fontFace: FONT.mono, fontSize: 10, color: dim(dark), charSpacing: 2, valign: 'middle',
    });
    slide.addText(items[i], {
      x: txtX, y: 2.85 + row * rowH, w: 5.2, h: 0.4,
      fontFace: FONT.bodyJP, fontSize: 13, color: fg(dark), valign: 'middle',
    });
  }
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 8. axisGrid — N-axis explanation (e.g. 5-dim critique) ============
export function axisGrid(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, kicker, title, axes = [], note, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 40, bold: true, color: fg(dark), valign: 'top',
  });
  drawRule(slide, 2.55, dark);

  const n = axes.length;
  const colW = (CANVAS.w - PAD.x * 2) / Math.max(1, n);
  axes.forEach((a, i) => {
    const x = PAD.x + i * colW;
    if (a.n) slide.addText(a.n, { x, y: 2.85, w: colW - 0.2, h: 0.35, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 3 });
    if (a.name) slide.addText(a.name, { x, y: 3.2, w: colW - 0.2, h: 0.55, fontFace: FONT.serifEN, fontSize: 22, italic: true, color: fg(dark) });
    if (a.ja) slide.addText(a.ja, { x, y: 3.78, w: colW - 0.2, h: 0.45, fontFace: FONT.displayJP, fontSize: 16, bold: true, color: fg(dark) });
    if (a.desc) slide.addText(a.desc, { x, y: 4.32, w: colW - 0.2, h: 1.9, fontFace: FONT.bodyJP, fontSize: 10, color: fg(dark), transparency: 22, valign: 'top', lineSpacingMultiple: 1.4 });
  });
  if (note) slide.addText(note, {
    x: PAD.x, y: 6.35, w: 11, h: 0.4,
    fontFace: FONT.displayJP, fontSize: 13, italic: true, color: fg(dark), transparency: 30,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 9. stepCards — N-step process ============
export function stepCards(slide, opts) {
  const { dark = false, chromeLeft, chromeRight, kicker, title, steps = [], note, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 40, bold: true, color: fg(dark), valign: 'top',
  });
  drawRule(slide, 2.55, dark);

  const n = steps.length;
  const colW = (CANVAS.w - PAD.x * 2) / Math.max(1, n);
  steps.forEach((st, i) => {
    const x = PAD.x + i * colW;
    if (st.n) slide.addText(st.n, { x, y: 2.95, w: colW - 0.2, h: 0.4, fontFace: FONT.mono, fontSize: 13, color: dim(dark), charSpacing: 4 });
    if (st.name) slide.addText(st.name, { x, y: 3.4, w: colW - 0.2, h: 0.7, fontFace: FONT.displayJP, fontSize: 32, bold: true, color: fg(dark) });
    if (st.en) slide.addText(st.en, { x, y: 4.15, w: colW - 0.2, h: 0.4, fontFace: FONT.serifEN, fontSize: 13, italic: true, color: dim(dark) });
    if (st.desc) slide.addText(st.desc, { x, y: 4.65, w: colW - 0.2, h: 1.7, fontFace: FONT.bodyJP, fontSize: 11, color: fg(dark), transparency: 22, valign: 'top', lineSpacingMultiple: 1.4 });
  });
  if (note) slide.addText(note, {
    x: PAD.x, y: 6.4, w: 11, h: 0.4,
    fontFace: FONT.displayJP, fontSize: 14, italic: true, color: fg(dark), transparency: 25,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 10. closingQuestion — closing big question ============
export function closingQuestion(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, kicker, question, body, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.55, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (question) slide.addText(question, {
    x: PAD.x, y: 1.95, w: CANVAS.w - PAD.x * 2, h: 3.6,
    fontFace: FONT.displayJP, fontSize: 72, bold: true, color: fg(dark), charSpacing: -1, valign: 'top', lineSpacingMultiple: 1.05,
  });
  if (body) slide.addText(body, {
    x: PAD.x, y: 5.7, w: 11, h: 1.0,
    fontFace: FONT.displayJP, fontSize: 15, color: fg(dark), transparency: 30, valign: 'top', lineSpacingMultiple: 1.5,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 11. statementSlide — minimal big statement (used for meta) ============
export function statementSlide(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, statement, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (statement) slide.addText(statement, {
    x: PAD.x, y: 2.7, w: CANVAS.w - PAD.x * 2, h: 2.5,
    fontFace: FONT.displayJP, fontSize: 56, bold: true, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.18,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}

// ============ 12. honestQuoteFrame — large centered quote in a frame (Honest placeholder ④) ============
export function honestQuoteFrame(slide, opts) {
  const { dark = true, chromeLeft, chromeRight, kicker, title, quote, footnoteMono, footnoteBody, footLeft, footRight, notes } = opts;
  setBg(slide, dark);
  drawChrome(slide, dark, chromeLeft, chromeRight);

  if (kicker) slide.addText(kicker, {
    x: PAD.x, y: 1.0, w: 11, h: 0.3, fontFace: FONT.mono, fontSize: 11, color: dim(dark), charSpacing: 5,
  });
  if (title) slide.addText(title, {
    x: PAD.x, y: 1.4, w: CANVAS.w - PAD.x * 2, h: 0.9,
    fontFace: FONT.displayJP, fontSize: 40, bold: true, color: fg(dark), valign: 'top',
  });
  drawRule(slide, 2.55, dark);

  if (quote) slide.addText(quote, {
    x: PAD.x, y: 2.85, w: CANVAS.w - PAD.x * 2, h: 2.7,
    fontFace: FONT.displayJP, fontSize: 38, bold: true, color: fg(dark), valign: 'top', lineSpacingMultiple: 1.18,
  });
  if (footnoteMono) slide.addText(footnoteMono, {
    x: PAD.x, y: 5.75, w: CANVAS.w - PAD.x * 2, h: 0.4,
    fontFace: FONT.mono, fontSize: 12, color: dim(dark), charSpacing: 2,
  });
  if (footnoteBody) slide.addText(footnoteBody, {
    x: PAD.x, y: 6.2, w: CANVAS.w - PAD.x * 2, h: 0.4,
    fontFace: FONT.bodyJP, fontSize: 13, color: fg(dark), transparency: 30,
  });
  drawFoot(slide, dark, footLeft, footRight);
  if (notes) slide.addNotes(notes);
}
