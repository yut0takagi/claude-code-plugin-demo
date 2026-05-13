#!/usr/bin/env node
/**
 * Biz Demo — CAブランドプリミティブを使った最小デモ（5枚）
 *
 * Usage:
 *   node build_biz_demo.mjs <out_pptx>
 *
 * 出力例: 「Biz職がAIエージェントに任せられるタスク」をテーマにした
 *         5枚のサンプルデッキ。新規デッキを作るときの最小雛形として使う。
 */
import { createRequire } from 'node:module';
import path from 'node:path';

const require = createRequire(import.meta.url);
const PptxGenJS = require('pptxgenjs');

import {
  caCover, caTable, caCardRow, caTwoColumnTable, caClosing,
  CANVAS,
} from './ca_primitives.mjs';

const [, , outArg] = process.argv;
const OUT = path.resolve(outArg || './biz_demo.pptx');

const pptx = new PptxGenJS();
pptx.defineLayout({ name: 'CA16x9', width: CANVAS.w, height: CANVAS.h });
pptx.layout = 'CA16x9';
pptx.title = 'Biz職向けデモデッキ';
pptx.author = 'YOUR_NAME';

// ============ 1. Cover ============
caCover(pptx.addSlide(), {
  kicker: '【サンプル】',
  title: 'Biz職が任せられる仕事\n任せられない仕事',
  attribution: 'YOUR_DEPARTMENT\nYOUR_NAME',
  date: 'YYYY.MM.DD',
  notes: 'Biz職向けに「AIエージェントに任せられるタスク」と「人が握る領域」を整理するサンプル。',
});

// ============ 2. 俯瞰テーブル ============
caTable(pptx.addSlide(), {
  section: '俯瞰',
  pageNum: 2,
  title: '任せられる定型タスク 5つ',
  sub: 'スキル1つで明日から効くもの',
  columns: [0.6, 4.0, 3.5, CANVAS.w - 1.0 - 0.6 - 4.0 - 3.5],
  header: ['#', 'タスク', '削減（1件あたり）', '対象'],
  rows: [
    ['1', '議事録 → 配布 → 保存',          '30分 → 1分',     'PM・営業'],
    ['2', '日報・週報・月次レビュー',      '20分 → 3分',     '全Biz職'],
    ['3', '1on1・会議準備',                '40分 → 5分',     'MGR・PM'],
    ['4', '提案資料のレビュー反映',        '2時間 → 30分',   '営業・コンサル'],
    ['5', '数値集計 → 共有',               '1時間 → 10分',   'マーケ・PdM'],
  ],
  rowHeight: 0.55,
  highlightRow: 0,
  notes: '俯瞰テーブルのサンプル。highlightRow で特定行を赤強調できる。',
});

// ============ 3. 3カテゴリ ============
caCardRow(pptx.addSlide(), {
  section: 'カテゴリ',
  pageNum: 3,
  title: 'Biz職タスクは3種類',
  sub: '集める / 書く / 届ける',
  cards: [
    { eyebrow: 'CATEGORY A', title: '集める', en: 'Gather',
      body: '会議録音・チャット履歴・\n顧客情報・数値データ' },
    { eyebrow: 'CATEGORY B', title: '書く', en: 'Author',
      body: '議事録・日報・\nレビュー回答・提案資料' },
    { eyebrow: 'CATEGORY C', title: '届ける', en: 'Deliver',
      body: 'チャット投稿・ファイル保存・\nタスク登録・メール送信' },
  ],
  cardH: 4.0,
  notes: '3カテゴリをティールカードで横並び表示するサンプル。',
});

// ============ 4. タスク詳細サンプル ============
caTwoColumnTable(pptx.addSlide(), {
  section: 'タスク詳細', pageNum: 4,
  title: '議事録を会議終了10秒後に共有する',
  sub: '週 5〜10件 / 30分 → 1分',
  items: [
    { label: 'タスク',     body: '録音 or 文字起こしを受け取り、議事録を作り、チャットに投稿し、ファイルサーバに保存し、ToDoをタスク化する。' },
    { label: 'AIエージェント', body: '音声/文字起こし読込 → 議事録生成 → 指定フォルダに保存 → 該当チャンネルに投稿 → 関連メンバーにメンション → アクション登録。' },
    { label: '従来手作業', body: '人が録音を聞いて要約 → ファイル保存 → 投稿 → タスク登録。各ステップで取りこぼしリスク。' },
    { label: '得をする人',  body: 'PM・コンサル・営業（顧客MTGが多い人）。週 5h+ 浮く。' },
  ],
  labelW: 1.5, rowH: 0.95, tableY: 2.55,
  notes: 'caTwoColumnTable の詳細スライドサンプル。左ティールラベル + 右本文の2列構成。',
});

// ============ 5. Closing ============
caClosing(pptx.addSlide(), {
  section: 'おわりに',
  pageNum: 5,
  message: 'まずは1タスクから手放してみる',
  sub: 'YOUR_NAME / YYYY.MM.DD',
  notes: '締めスライド。caClosing は中央配置の大判メッセージ + ロゴ + サブテキスト。',
});

// ============ Save ============
pptx.writeFile({ fileName: OUT }).then(() => {
  console.log('Saved:', OUT);
});
