#!/usr/bin/env node
/**
 * Sample deck demonstrating the CA Brand Primitive set.
 * Mirrors the patterns seen in inbox/temp/ClaudeCodeの技術周り_サラッと知る会用.pptx so
 * future "さらっと知る会"/社内勉強会-style decks can start by copying this file.
 *
 * Usage:
 *   node build_ca_sample.mjs <out_pptx>
 */
import { createRequire } from 'node:module';
import path from 'node:path';

const require = createRequire(import.meta.url);
const PptxGenJS = require('pptxgenjs');

import {
  caCover, caChrome, caCenterTitle,
  caTable, caTealCard, caCardRow, caTwoColumnTable,
  caImage, caDualImage, caBullets, caClosing,
  CA_PALETTE, CA_FONT, CANVAS,
} from './ca_primitives.mjs';

const [, , outArg] = process.argv;
if (!outArg) {
  console.error('Usage: node build_ca_sample.mjs <out_pptx>');
  process.exit(1);
}
const OUT = path.resolve(outArg);

const pptx = new PptxGenJS();
pptx.defineLayout({ name: 'CA16x9', width: CANVAS.w, height: CANVAS.h });
pptx.layout = 'CA16x9';
pptx.title = 'CAブランドテンプレ・サンプル';
pptx.author = 'YOUR_NAME';

// ============ 1. Cover ============
caCover(pptx.addSlide(), {
  kicker: '【サンプル】社内勉強会',
  title: 'コーポレートテンプレ',
  attribution: 'YOUR_DEPARTMENT\nYOUR_NAME',
  date: 'YYYY.MM.DD',
  notes: 'コーポレートブランドテンプレのサンプルデッキです。社内さらっと知る会・勉強会スタイルで使うことを想定したテンプレ集です。',
});

// ============ 2. Section divider — title + sub ============
{
  const s = pptx.addSlide();
  caChrome(s, { section: 'はじめに', pageNum: 2 });
  caCenterTitle(s, {
    title: '本資料の目的',
    sub: 'CAブランドテンプレの使い方を1スライドずつ実例で確認',
  });
  s.addText('プリミティブを呼び出すだけで、CAコーポレートスタイルのスライドが生成できます。', {
    x: 0.5, y: 3.0, w: CANVAS.w - 1.0, h: 0.5,
    fontFace: CA_FONT.jp, fontSize: 16, color: CA_PALETTE.ink, align: 'center',
  });
  s.addNotes('caChrome + caCenterTitle の最小構成サンプル。');
}

// ============ 3. caTable — full table with teal header + highlight row ============
caTable(pptx.addSlide(), {
  section: 'はじめに',
  pageNum: 3,
  title: '本資料で扱う機能・事例 (2026/05/14時点)',
  columns: [0.7, 3.0, CANVAS.w - 4.9],   // total ≈ 12.13 in
  header: ['#', '機能名', '説明・書く内容'],
  rows: [
    ['1', 'CLAUDE.md',     'そのフォルダ内での絶対的なルールをマークダウンで書いたもの'],
    ['2', 'Skills',        '手順書をマークダウンで書いたもの'],
    ['3', 'Sub Agents',    '専門家の考えや価値観・視点などをマークダウンで書いたもの'],
    ['4', 'Plugin',        '他の人が作ったSKILLSやSub Agentsをダウンロードする仕組み'],
    ['5', 'Hooks',         'なにかを起点にClaudeCodeを動かす仕組み'],
    ['6', 'Schedule',      'ClaudeCodeを定期実行させる仕組み(official)'],
    ['7', '※Managed Agent', 'ClaudeCodeをサンドボックス上でホスティングしてくれるサービス'],
  ],
  highlightRow: 0,   // CLAUDE.md row (in red emphasis box)
  rowHeight: 0.55,
  notes: 'caTableプリミティブの例。teal header + alternating gray rows + red highlight row.',
});

// ============ 4. caCardRow — 3 teal cards in a row ============
caCardRow(pptx.addSlide(), {
  section: 'はじめに | 3つの理由',
  pageNum: 4,
  title: 'CAテンプレを使うべき3つの理由',
  cards: [
    { eyebrow: 'No.01', title: '統一感', en: 'Consistency',
      body: '社内資料は全部CAブランドで揃えると、見る側の認知負荷が下がる。' },
    { eyebrow: 'No.02', title: '高速生成', en: 'Speed',
      body: 'プリミティブを呼び出すだけ。レイアウト調整に時間を取られない。' },
    { eyebrow: 'No.03', title: '編集可能', en: 'Editable',
      body: 'pptxとして開けば、ネイティブのテキストフレームとして編集できる。' },
  ],
  notes: '3枚のティールカードを横並びで配置。caCardRow の標準的な使い方。',
});

// ============ 5. caCardRow with arrows — 4 step cards ============
caCardRow(pptx.addSlide(), {
  section: 'プロセス',
  pageNum: 5,
  title: '4ステップで完成',
  sub: 'プリミティブ呼び出し → ビルド → 確認 → 配布',
  cards: [
    { eyebrow: 'STEP 1', title: '宣言',   en: 'Persona',   body: 'ペルソナを宣言。' },
    { eyebrow: 'STEP 2', title: '記述',   en: 'Author',    body: 'プリミティブで書く。' },
    { eyebrow: 'STEP 3', title: 'ビルド', en: 'Build',     body: 'node でビルド。' },
    { eyebrow: 'STEP 4', title: '確認',   en: 'Verify',    body: 'PDFで視覚確認。' },
  ],
  withArrows: true,
  cardH: 3.3,
  gap: 0.55,
  notes: '矢印付き4ステップ。',
});

// ============ 6. caTwoColumnTable — left teal labels / right body ============
caTwoColumnTable(pptx.addSlide(), {
  section: 'はじめに | プロジェクトの概念',
  pageNum: 6,
  title: 'ClaudeCodeをガッツリ使い倒すためのフォルダを一つ作りましょう。',
  sub: '動かすための設定、データ、アウトプットを貯める場所、改善する仕組みを一つにまとめる',
  items: [
    { label: '対象', body: 'AI講義（27卒内定者向け教育プログラムの「概念・リスク中心」トラック）の現時点の構成案' },
    { label: '目的', body: '5/22に予定している連携MTGの前に、構成と論点をすり合わせる' },
    { label: '依頼', body: '7つの観点で精査いただき、5/21（水）までにフィードバックをお願いします' },
  ],
  footnote: '回答方法はSlackリプライ / 本資料コメント / 5/22 MTGでの口頭、いずれも可。',
  notes: 'caTwoColumnTable の例。左ラベル(teal)＋右ボディ(灰枠)のレイアウト。',
});

// ============ 7. caBullets (2 columns) ============
caBullets(pptx.addSlide(), {
  section: 'ディレクトリ構成',
  pageNum: 7,
  title: 'CAテンプレ — 提供プリミティブ一覧',
  items: [
    'caCover         — 表紙（kicker + 大判タイトル + 部署 + 日付）',
    'caChrome        — 各スライド共通の上部バンド + ページ番号',
    'caCenterTitle   — 中央タイトル + 赤強調サブタイトル',
    'caTable         — テーブル（teal header + alt rows + 赤強調行）',
    'caCardRow       — N枚のティールカード横並び（任意で矢印）',
    'caTwoColumnTable— 左teal label / 右ボディ',
    'caImage         — 1画像 + 赤枠highlights + footnote',
    'caDualImage     — 2画像横並び',
    'caBullets       — 箇条書き（1 or 2 columns）',
    'caClosing       — 締めの大判メッセージ + CAロゴ',
  ],
  columns: 2,
  fontSize: 12,
  notes: 'caBulletsの2カラム例。',
});

// ============ 8. caClosing ============
caClosing(pptx.addSlide(), {
  section: 'おわりに',
  pageNum: 8,
  message: 'ご清聴ありがとうございました',
  sub: 'CAブランドテンプレ・サンプル / 2026.05.14',
  notes: '最終ページ。',
});

// ============ Save ============
pptx.writeFile({ fileName: OUT }).then(() => {
  console.log('Saved:', OUT);
});
