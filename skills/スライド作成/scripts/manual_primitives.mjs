/**
 * Manual Primitives — pptx layout functions for instructional/handson decks.
 *
 * Inspired by ClaudeCode導入マニュアル.pptx (CA社内勉強会形式):
 *   - 白ベース + ライトグレーchromeバンド
 *   - プラットフォーム識別ピル(赤=Apple/青=Windows)
 *   - 章番号|章名|現ステップの左上 chrome
 *   - 下部スクリーン凡例(Cursor/Chrome/Terminal/設定の4タブ、現在画面はハイライト)
 *   - ティールの大判数字ブロック
 *   - 赤い枠線でスクショ内の注目箇所を示す
 *
 * Each primitive is `(slide, opts) => void` for 13.333 × 7.5 in (16:9).
 *
 * Usage:
 *   import { manualCover, stepRoster, screenshotInstruction,
 *            dualScreenshot, singleScreenshotZoom, closingBlank,
 *            MANUAL_PALETTE } from './manual_primitives.mjs';
 */

// ============ Canvas ============
export const CANVAS = { w: 13.333, h: 7.5 };
export const PAD = { x: 0.5, top: 0.0, bottom: 0.05 };

// ============ Palette: Handson Manual ============
export const MANUAL_PALETTE = {
  paper:        'FFFFFF',  // white background
  chromeBand:   'F0F0F0',  // top/bottom gray strip
  ink:          '111111',  // body text
  inkDim:       '999999',  // muted text (dimmed legend tabs)
  platformApple:'E63946',  // red pill for Apple users
  platformWin:  '1E88E5',  // blue pill for Windows users
  step:         '26A0A6',  // teal step number block
  stepBorder:   '26A0A6',  // teal border for cards
  cardBg:       'F4F4F4',  // light gray card body
  cardBorder:   '26A0A6',  // teal outline
  highlight:    'E63946',  // red emphasis (subtitle warnings, screenshot annotation boxes)
  caGreen:      '76C043',  // CA brand green (for logo placeholder)
  legendActive: 'FFE0B2',  // active screen tab background (peach)
  legendActiveText: '111111',
  legendInactiveBg: 'F4F4F4',
  legendInactiveText: 'BBBBBB',
};

// ============ Fonts ============
export const MANUAL_FONT = {
  display:  'Yu Gothic',     // bold headlines
  body:     'Yu Gothic',     // body
  mono:     'Menlo',         // legend / page numbers
};

// Override hooks
export function setManualPalette(p) { Object.assign(MANUAL_PALETTE, p); }
export function setManualFont(f) { Object.assign(MANUAL_FONT, f); }

// ============ Shared Chrome ============
/**
 * Draw the consistent chrome on every slide.
 * @param {object} slide - PptxGenJS slide
 * @param {object} opts
 *   chapter: e.g. "1. 環境構築"
 *   chapterTitle: e.g. "Cursorをインストール"
 *   platform: "apple" | "windows" | null
 *   activeScreen: "cursor" | "chrome" | "terminal" | "settings" | null
 *   pageNum: number
 *   showLogo: boolean (default true) — draws CA-style placeholder pill top-right
 */
export function manualChrome(slide, opts = {}) {
  const {
    chapter, chapterTitle,
    platform = null,
    activeScreen = null,
    pageNum = null,
    showLogo = true,
  } = opts;

  // White background
  slide.background = { color: MANUAL_PALETTE.paper };

  // Top gray band
  slide.addShape('rect', {
    x: 0, y: 0, w: CANVAS.w, h: 0.55,
    fill: { color: MANUAL_PALETTE.chromeBand },
    line: { type: 'none' },
  });

  // Chapter | ChapterTitle (top-left, in band)
  if (chapter || chapterTitle) {
    const text = [
      chapter && { text: chapter, options: { bold: true } },
      chapter && chapterTitle && { text: '  |  ', options: { color: MANUAL_PALETTE.inkDim } },
      chapterTitle && { text: chapterTitle, options: { bold: true } },
    ].filter(Boolean);
    slide.addText(text, {
      x: 0.25, y: 0.08, w: 8, h: 0.4,
      fontFace: MANUAL_FONT.body, fontSize: 13, color: MANUAL_PALETTE.ink,
      valign: 'middle',
    });
  }

  // Brand logo placeholder (top-right) — replace text via brandText opt or use setManualBrand to inject your own
  if (showLogo) {
    slide.addText([
      { text: 'YOUR', options: { color: MANUAL_PALETTE.caGreen, bold: true } },
      { text: ' BRAND.', options: { color: MANUAL_PALETTE.ink, bold: true } },
    ], {
      x: CANVAS.w - 2.2, y: 0.08, w: 2.0, h: 0.4,
      fontFace: MANUAL_FONT.body, fontSize: 14, align: 'right', valign: 'middle',
    });
  }

  // Platform pill (just below chrome, left)
  if (platform) {
    const isApple = platform === 'apple';
    const label = isApple ? 'Apple系の人' : 'Windows系の人';
    const color = isApple ? MANUAL_PALETTE.platformApple : MANUAL_PALETTE.platformWin;
    slide.addShape('roundRect', {
      x: 0.3, y: 0.75, w: 1.6, h: 0.45,
      fill: { color },
      line: { type: 'none' },
      rectRadius: 0.08,
    });
    slide.addText(label, {
      x: 0.3, y: 0.75, w: 1.6, h: 0.45,
      fontFace: MANUAL_FONT.body, fontSize: 12, bold: true,
      color: 'FFFFFF', align: 'center', valign: 'middle',
    });
  }

  // Bottom screen legend (4 tabs)
  if (activeScreen !== null) {
    const tabs = [
      { key: 'cursor',   label: '画面: Cursor' },
      { key: 'chrome',   label: '画面: Chrome' },
      { key: 'terminal', label: '画面:Terminal' },
      { key: 'settings', label: '画面:設定' },
    ];
    const tabW = 1.25, tabH = 0.4, tabY = CANVAS.h - tabH - 0.1;
    tabs.forEach((t, i) => {
      const isActive = activeScreen === t.key;
      const x = 0.3 + i * (tabW + 0.08);
      slide.addShape('rect', {
        x, y: tabY, w: tabW, h: tabH,
        fill: { color: isActive ? MANUAL_PALETTE.legendActive : MANUAL_PALETTE.legendInactiveBg },
        line: { type: 'none' },
      });
      slide.addText(t.label, {
        x, y: tabY, w: tabW, h: tabH,
        fontFace: MANUAL_FONT.body, fontSize: 10, bold: isActive,
        color: isActive ? MANUAL_PALETTE.legendActiveText : MANUAL_PALETTE.legendInactiveText,
        align: 'center', valign: 'middle',
      });
    });
  }

  // Page number (bottom-right)
  if (pageNum != null) {
    slide.addText(String(pageNum), {
      x: CANVAS.w - 0.6, y: CANVAS.h - 0.4, w: 0.4, h: 0.3,
      fontFace: MANUAL_FONT.body, fontSize: 11, color: MANUAL_PALETTE.ink,
      align: 'right', valign: 'middle',
    });
  }
}

// ============ 1. manualCover — opening title slide ============
/**
 * opts: { titleEn, titleJp, attribution, brandText, pageNum, notes }
 * Layout: centered "EN sub" + huge JP title + small dept lines + brand pill.
 */
export function manualCover(slide, opts = {}) {
  const { titleEn, titleJp, attribution, brandText = 'YOUR BRAND.', pageNum = 1, notes } = opts;

  manualChrome(slide, { activeScreen: '', pageNum });

  if (titleEn) slide.addText(titleEn, {
    x: 0.5, y: 2.4, w: CANVAS.w - 1, h: 0.6,
    fontFace: MANUAL_FONT.body, fontSize: 28, color: MANUAL_PALETTE.ink,
    align: 'center', valign: 'middle',
  });
  if (titleJp) slide.addText(titleJp, {
    x: 0.5, y: 2.95, w: CANVAS.w - 1, h: 1.2,
    fontFace: MANUAL_FONT.display, fontSize: 56, color: MANUAL_PALETTE.ink,
    charSpacing: 4, align: 'center', valign: 'middle',
  });
  if (attribution) slide.addText(attribution, {
    x: 0.5, y: 4.3, w: CANVAS.w - 1, h: 0.7,
    fontFace: MANUAL_FONT.body, fontSize: 14, bold: true, color: MANUAL_PALETTE.ink,
    align: 'center', valign: 'middle', lineSpacingMultiple: 1.4,
  });
  if (brandText) slide.addText(brandText, {
    x: 0.5, y: 5.5, w: CANVAS.w - 1, h: 0.6,
    fontFace: MANUAL_FONT.body, fontSize: 22, bold: true, color: MANUAL_PALETTE.ink,
    align: 'center', valign: 'middle',
  });

  if (notes) slide.addNotes(notes);
}

// ============ 2. stepRoster — numbered step list ============
/**
 * opts: {
 *   chapter, chapterTitle, platform, activeScreen, pageNum, notes,
 *   sectionTitle: e.g. "Apple系の人の手順",
 *   steps: [ { n: 1, label: "Cursorのインストールとセットアップ" }, ... ]   // up to 5
 * }
 * Layout: title centered top, then horizontal bands of [teal number block | gray card with label].
 */
export function stepRoster(slide, opts = {}) {
  const { steps = [], sectionTitle, ...chrome } = opts;
  manualChrome(slide, chrome);

  if (sectionTitle) slide.addText(sectionTitle, {
    x: 0.5, y: 1.35, w: CANVAS.w - 1, h: 0.55,
    fontFace: MANUAL_FONT.display, fontSize: 20, bold: true, color: MANUAL_PALETTE.ink,
    align: 'center', valign: 'middle',
  });

  const startY = 2.15;
  const rowH = 0.95;
  const rowGap = 0.18;
  const numW = 1.1;
  const cardX = 1.6 + 0.2;
  const cardW = CANVAS.w - cardX - 1.0;

  steps.slice(0, 5).forEach((s, i) => {
    const y = startY + i * (rowH + rowGap);

    // Teal number block
    slide.addShape('rect', {
      x: 1.5, y, w: numW, h: rowH,
      fill: { color: MANUAL_PALETTE.step },
      line: { type: 'none' },
    });
    slide.addText(String(s.n), {
      x: 1.5, y, w: numW, h: rowH,
      fontFace: MANUAL_FONT.display, fontSize: 28, bold: true,
      color: 'FFFFFF', align: 'center', valign: 'middle',
    });

    // Card with teal border
    slide.addShape('rect', {
      x: cardX, y, w: cardW, h: rowH,
      fill: { color: MANUAL_PALETTE.cardBg },
      line: { color: MANUAL_PALETTE.cardBorder, width: 1.5 },
    });
    slide.addText(s.label, {
      x: cardX, y, w: cardW, h: rowH,
      fontFace: MANUAL_FONT.display, fontSize: 18, bold: true,
      color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
    });
  });

  if (chrome.notes) slide.addNotes(chrome.notes);
}

// ============ 3. screenshotInstruction — caption + 1 screenshot ============
/**
 * opts: {
 *   chapter, chapterTitle, platform, activeScreen, pageNum, notes,
 *   captionMain: bold black main caption (action statement),
 *   captionSub:  red bold sub caption (warning / supplement),
 *   imagePath:   absolute path to screenshot,
 *   imageBox:    { x, y, w, h } (default centered, 8.5 × 4.5 around y=1.85)
 *   highlights:  [ { x, y, w, h } ]  // red rectangles overlaid on image
 * }
 */
export function screenshotInstruction(slide, opts = {}) {
  const {
    captionMain, captionSub,
    imagePath, imageBox,
    highlights = [],
    ...chrome
  } = opts;
  manualChrome(slide, chrome);

  if (captionMain) slide.addText(captionMain, {
    x: 0.5, y: 1.35, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 18, bold: true,
    color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
  });
  if (captionSub) slide.addText(captionSub, {
    x: 0.5, y: 1.75, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 16, bold: true,
    color: MANUAL_PALETTE.highlight, align: 'center', valign: 'middle',
  });

  const box = imageBox || { x: 2.4, y: 2.3, w: 8.5, h: 4.4 };
  if (imagePath) {
    slide.addImage({ path: imagePath, ...box });
  } else {
    // placeholder rectangle
    slide.addShape('rect', {
      ...box,
      fill: { color: MANUAL_PALETTE.cardBg },
      line: { color: MANUAL_PALETTE.inkDim, width: 1, dashType: 'dash' },
    });
    slide.addText('[ screenshot placeholder ]', {
      ...box,
      fontFace: MANUAL_FONT.mono, fontSize: 12, color: MANUAL_PALETTE.inkDim,
      align: 'center', valign: 'middle',
    });
  }

  // Red highlight boxes overlaid
  highlights.forEach(h => {
    slide.addShape('rect', {
      x: h.x, y: h.y, w: h.w, h: h.h,
      fill: { type: 'none' },
      line: { color: MANUAL_PALETTE.highlight, width: 2.5 },
    });
  });

  if (chrome.notes) slide.addNotes(chrome.notes);
}

// ============ 4. dualScreenshot — 2-column screenshot comparison ============
/**
 * opts: {
 *   chapter, chapterTitle, platform, activeScreen, pageNum, notes,
 *   captionMain, captionSub,
 *   left:  { caption, imagePath, highlights:[] },
 *   right: { caption, imagePath, highlights:[] },
 * }
 */
export function dualScreenshot(slide, opts = {}) {
  const { captionMain, captionSub, left = {}, right = {}, ...chrome } = opts;
  manualChrome(slide, chrome);

  if (captionMain) slide.addText(captionMain, {
    x: 0.5, y: 1.35, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 18, bold: true,
    color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
  });
  if (captionSub) slide.addText(captionSub, {
    x: 0.5, y: 1.75, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 14, bold: true,
    color: MANUAL_PALETTE.highlight, align: 'center', valign: 'middle',
  });

  const colW = 5.7;
  const colY = 2.35, capH = 0.4;
  const imgY = colY + capH + 0.15;
  const imgH = 4.1;
  const cols = [
    { ...left,  x: 0.55 },
    { ...right, x: CANVAS.w - 0.55 - colW },
  ];

  cols.forEach(c => {
    if (c.caption) slide.addText(c.caption, {
      x: c.x, y: colY, w: colW, h: capH,
      fontFace: MANUAL_FONT.display, fontSize: 16, bold: true,
      color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
    });
    if (c.imagePath) {
      slide.addImage({ path: c.imagePath, x: c.x, y: imgY, w: colW, h: imgH });
    } else {
      slide.addShape('rect', {
        x: c.x, y: imgY, w: colW, h: imgH,
        fill: { color: MANUAL_PALETTE.cardBg },
        line: { color: MANUAL_PALETTE.inkDim, width: 1, dashType: 'dash' },
      });
      slide.addText('[ screenshot placeholder ]', {
        x: c.x, y: imgY, w: colW, h: imgH,
        fontFace: MANUAL_FONT.mono, fontSize: 11, color: MANUAL_PALETTE.inkDim,
        align: 'center', valign: 'middle',
      });
    }
    (c.highlights || []).forEach(h => {
      slide.addShape('rect', {
        x: h.x, y: h.y, w: h.w, h: h.h,
        fill: { type: 'none' },
        line: { color: MANUAL_PALETTE.highlight, width: 2.5 },
      });
    });
  });

  if (chrome.notes) slide.addNotes(chrome.notes);
}

// ============ 5. singleScreenshotZoom — centered large screenshot ============
/**
 * opts: {
 *   chapter, chapterTitle, platform, activeScreen, pageNum, notes,
 *   captionMain, captionSub,
 *   imagePath,
 *   highlights: []
 *   footnote: optional small grey text bottom-right, e.g. "※コマンドパレットと言います"
 * }
 */
export function singleScreenshotZoom(slide, opts = {}) {
  const { captionMain, captionSub, imagePath, highlights = [], footnote, ...chrome } = opts;
  manualChrome(slide, chrome);

  if (captionMain) slide.addText(captionMain, {
    x: 0.5, y: 1.35, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 18, bold: true,
    color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
  });
  if (captionSub) slide.addText(captionSub, {
    x: 0.5, y: 1.75, w: CANVAS.w - 1, h: 0.4,
    fontFace: MANUAL_FONT.display, fontSize: 16, bold: true,
    color: MANUAL_PALETTE.highlight, align: 'center', valign: 'middle',
  });

  const box = { x: 2.65, y: 2.3, w: 8.0, h: 4.4 };
  if (imagePath) {
    slide.addImage({ path: imagePath, ...box });
  } else {
    slide.addShape('rect', {
      ...box,
      fill: { color: MANUAL_PALETTE.cardBg },
      line: { color: MANUAL_PALETTE.inkDim, width: 1, dashType: 'dash' },
    });
    slide.addText('[ screenshot placeholder ]', {
      ...box,
      fontFace: MANUAL_FONT.mono, fontSize: 12, color: MANUAL_PALETTE.inkDim,
      align: 'center', valign: 'middle',
    });
  }

  highlights.forEach(h => {
    slide.addShape('rect', {
      x: h.x, y: h.y, w: h.w, h: h.h,
      fill: { type: 'none' },
      line: { color: MANUAL_PALETTE.highlight, width: 2.5 },
    });
  });

  if (footnote) slide.addText(footnote, {
    x: CANVAS.w - 4.5, y: CANVAS.h - 0.85, w: 3.8, h: 0.3,
    fontFace: MANUAL_FONT.body, fontSize: 11, bold: true,
    color: MANUAL_PALETTE.ink, align: 'right', valign: 'middle',
  });

  if (chrome.notes) slide.addNotes(chrome.notes);
}

// ============ 6. closingBlank — chrome-only "完" page ============
/**
 * opts: { chapter, chapterTitle, pageNum, notes,
 *         message: optional center text e.g. "おつかれさまでした" }
 */
export function closingBlank(slide, opts = {}) {
  const { message, ...chrome } = opts;
  // Show full chrome (including legend tabs all dim)
  manualChrome(slide, { ...chrome, activeScreen: '', platform: null });

  if (message) slide.addText(message, {
    x: 0.5, y: 3.0, w: CANVAS.w - 1, h: 1.5,
    fontFace: MANUAL_FONT.display, fontSize: 36, bold: true,
    color: MANUAL_PALETTE.ink, align: 'center', valign: 'middle',
  });

  if (chrome.notes) slide.addNotes(chrome.notes);
}
