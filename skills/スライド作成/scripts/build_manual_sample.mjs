/**
 * Manual primitives sample builder — generates a 6-slide proof-of-concept
 * deck using all manual primitives, demonstrating the hands-on/manual-style layout.
 *
 * Usage:
 *   node build_manual_sample.mjs [out_pptx_path]
 */

import PptxGenJS from 'pptxgenjs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  CANVAS,
  manualCover,
  stepRoster,
  screenshotInstruction,
  dualScreenshot,
  singleScreenshotZoom,
  closingBlank,
} from './manual_primitives.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outPath = process.argv[2] || './manual_sample.pptx';

const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE';
pptx.defineLayout({ name: 'LAYOUT_WIDE', width: CANVAS.w, height: CANVAS.h });
pptx.layout = 'LAYOUT_WIDE';

const chapter = '1. 環境構築';

// 1. Cover
manualCover(pptx.addSlide(), {
  titleEn: 'Cursor, ClaudeCode',
  titleJp: '環境構築マニュアル',
  attribution: 'YOUR_DEPARTMENT',
  brandText: 'YOUR BRAND.',
  pageNum: 1,
  notes: '冒頭のあいさつ。これからCursor + ClaudeCodeをゼロからセットアップする手順を一緒に進める。',
});

// 2. Step roster (Apple)
stepRoster(pptx.addSlide(), {
  chapter,
  chapterTitle: 'Cursorをインストール',
  platform: 'apple',
  activeScreen: '',
  pageNum: 2,
  sectionTitle: 'Apple系の人の手順',
  steps: [
    { n: 1, label: 'Cursorのインストールとセットアップ' },
    { n: 2, label: 'ClaudeCodeのインストール' },
    { n: 3, label: 'Cursorの拡張機能版ClaudeCodeをインストール' },
  ],
  notes: 'Apple系の人はこの3ステップ。順番が大事。',
});

// 3. Screenshot instruction (single)
screenshotInstruction(pptx.addSlide(), {
  chapter,
  chapterTitle: 'Cursorをインストール',
  platform: 'apple',
  activeScreen: 'chrome',
  pageNum: 3,
  captionMain: 'Cursor公式ページで',
  captionSub: 'macOS向けをダウンロードしてセットアップ',
  // imagePath: '/path/to/cursor-download.png',  // optional
  imageBox: { x: 2.4, y: 2.3, w: 8.5, h: 4.4 },
  highlights: [{ x: 3.0, y: 3.5, w: 3.5, h: 0.5 }],
  notes: 'macOS向けボタンを赤枠で示す。',
});

// 4. Dual screenshot
dualScreenshot(pptx.addSlide(), {
  chapter,
  chapterTitle: 'ClaudeCodeをインストール',
  platform: 'apple',
  activeScreen: 'terminal',
  pageNum: 4,
  captionMain: 'Terminalでコピーしたコマンドを実行',
  left:  { caption: 'Terminalを開く' /*, imagePath: '...' */ },
  right: { caption: 'ペーストしてコマンドを実行' /*, imagePath: '...' */ },
  notes: '左でTerminalを開き、右でclaude install用コマンドをペースト。',
});

// 5. Single zoom screenshot
singleScreenshotZoom(pptx.addSlide(), {
  chapter,
  chapterTitle: 'ClaudeCode拡張機能をインストール',
  platform: 'apple',
  activeScreen: 'cursor',
  pageNum: 5,
  captionMain: '「 Command + Shift + P 」→「ClaudeCode: Open New Tab」',
  captionSub: 'コマンドパレットを開いて、ClaudeCodeチャット画面を開く',
  // imagePath: '/path/to/command-palette.png',
  highlights: [{ x: 2.85, y: 2.65, w: 7.6, h: 0.4 }],
  footnote: '※コマンドパレットと言います',
  notes: 'コマンドパレットの開き方とClaudeCodeのタブ起動。',
});

// 6. Closing blank
closingBlank(pptx.addSlide(), {
  chapter,
  chapterTitle: 'Cursorをインストール',
  pageNum: 6,
  message: '',
  notes: '完。質問あればここで受ける。',
});

await pptx.writeFile({ fileName: outPath });
console.log(`Wrote ${outPath}`);
