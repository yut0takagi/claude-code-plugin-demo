---
name: スライド作成
description: "編集可能なpptxを「プリミティブ呼び出し」だけで生成。社内勉強会(CA Brand)・LT(Editorial)・操作マニュアル(Manual)の3つのパレットを同梱。Use when: 「スライド」「プレゼン」「PowerPoint」「pptx」「LT資料」「発表資料」「社内勉強会」"
argument-hint: "[テーマ・要件]"
allowed-tools: "Read, Write, Edit, Bash, Glob, Grep"
---

`scripts/` 配下のプリミティブライブラリを呼び出して、編集可能な pptx を生成するスキル。

3つの用途別パレットを同梱：

- **`ca_primitives.mjs`** — 社内勉強会・コーポレートブランド向け（白＋ライトグレー帯＋ティール、ロゴ右上）
- **`editorial_primitives.mjs`** — LT・提案・エディトリアル向け（Yu Mincho、靛蓝瓷、大判セリフ）
- **`manual_primitives.mjs`** — ハンズオン・操作マニュアル向け（章/プラットフォーム/画面の3軸固定chrome）

---

## クイックスタート（5分で1枚出る）

### 1. 依存インストール

```bash
cd scripts/
pnpm install      # または npm install
```

`pptxgenjs` だけ入れば動きます。

### 2. サンプルを動かす

```bash
node build_ca_sample.mjs sample.pptx
# → sample.pptx が生成される（CAブランド風 8枚のサンプルデッキ）
```

サンプル3種：
- `build_ca_sample.mjs` — CAブランドテンプレ全機能デモ
- `build_manual_sample.mjs` — 操作マニュアル風テンプレ
- `build_od_lt_deck.mjs` — エディトリアル風LTデッキ（要HTMLパス引数）

### 3. 自分のスライドを書く

```javascript
import {
  caCover, caTable, caTwoColumnTable, caCardRow, caBullets, caClosing,
  CA_FONT, CA_PALETTE, CANVAS,
} from './ca_primitives.mjs';
import PptxGenJS from 'pptxgenjs';

const pptx = new PptxGenJS();
pptx.defineLayout({ name: 'CA16x9', width: CANVAS.w, height: CANVAS.h });
pptx.layout = 'CA16x9';

caCover(pptx.addSlide(), {
  kicker: '【勉強会】',
  title: 'タイトル',
  attribution: '部署 / 名前',
  date: '2026.05.14',
});

caTable(pptx.addSlide(), {
  section: '俯瞰', pageNum: 2,
  title: '本日の議題',
  columns: [0.7, 3.0, CANVAS.w - 4.7],
  header: ['#', 'トピック', '内容'],
  rows: [
    ['1', '導入', '今日話すこと'],
    ['2', '本論', 'こんなこと'],
  ],
  highlightRow: 0,
});

await pptx.writeFile({ fileName: 'my_deck.pptx' });
```

これだけで CAブランドスタイルの編集可能 pptx が出る。

---

## ペルソナを宣言してから書く（重要）

CSSやレイアウトに手を付ける前に、**この資料における自分のペルソナを1行で宣言**してください。

| 用途 | ペルソナ | 視覚スタンス | プリミティブセット |
|---|---|---|---|
| 社内勉強会・コーポレート | **ブランドデザイナー** | 白＋ライトグレー帯＋ティール、ロゴ右上、太字センター揃え、赤強調1箇所 | `ca_primitives.mjs` |
| LT・勉強会（エディトリアル系）| **エディトリアルデザイナー** | 一発の主張、セリフ見出し、余白、引用がカッコいい | `editorial_primitives.mjs` |
| クライアント提案 | **ブランドデザイナー** | 1ヒーロー、3-6セクション、リアルコピー、決定的フローリッシュ1つ | `editorial_primitives.mjs` |
| 社内発表（数値・進捗） | **システムズデザイナー** | 情報密度=機能、tabular numerics、装飾なし | `editorial_primitives.mjs` |
| ハンズオン・操作手順 | **インストラクショナルデザイナー** | 操作を絶対迷わせない、章/プラットフォーム/画面の3軸chrome固定 | `manual_primitives.mjs` |

宣言例: `[ペルソナ] 今日はブランドデザイナーとして振る舞う — 白＋ティール、太字センター、赤強調1箇所、装飾は決定的フローリッシュ1つまで`

---

## CAブランド系 (`ca_primitives.mjs`)

社内勉強会・さらっと知る会・コーポレート系で使う基本セット。

### 提供プリミティブ

| 関数 | 用途 | 主な引数 |
|---|---|---|
| `caCover` | 表紙（kicker + 大判タイトル + 部署 + 中央ロゴ + 日付） | kicker, title, attribution, date |
| `caChrome` | 全スライド共通の上部グレー帯（セクション左 + ロゴ右）+ 右下ページ番号 | section, pageNum, showLogo |
| `caCenterTitle` | 黒太字センター大見出し + 赤強調サブタイトル | title, sub |
| `caTable` | 縞模様テーブル（ティールヘッダー + 任意の赤強調行） | section, pageNum, title, columns, header, rows, highlightRow |
| `caTealCard` | ティールカード単体（eyebrow + title + EN + body） | x, y, w, h, eyebrow, title, en, body |
| `caCardRow` | ティールカードN枚横並び（任意で矢印） | cards[], withArrows, cardY, cardH, gap |
| `caTwoColumnTable` | 左ティールラベル + 右ボディ説明 | items[{label, body}], labelW, rowH |
| `caImage` | 1画像 + 赤枠highlights + footnote | imagePath, imageBox, highlights[] |
| `caDualImage` | 2画像横並び（各キャプション付き） | left{imagePath,caption}, right{...} |
| `caBullets` | 箇条書き（1 or 2 columns） | items[], columns, fontSize |
| `caClosing` | 締めの大判メッセージ + ロゴ | message, sub |

`caCover` 以外は内部で `caChrome` を呼ぶので、**`section` と `pageNum` をプリミティブに直接渡すだけ**でOK。`caChrome` を外側で先に呼ぶと2回目の caChrome がセクション帯を上書きするので注意。

### 設定の上書き

```javascript
import { setCAPalette, setCAFont, setCALogo } from './ca_primitives.mjs';

// 自社ロゴに差し替え（重要）
setCALogo('/abs/path/to/your_company_logo.png');

// カラーやフォントもブランドに合わせて変更可
setCAPalette({ teal: '#0066CC', red: '#FF3333' });
setCAFont({ jp: 'ヒラギノ角ゴシック', jpB: 'ヒラギノ角ゴシック W6' });
```

`scripts/assets/placeholder_logo.png` がデフォルトロゴ。**自社ロゴに差し替えて使ってください**。

### 完成サンプル（実体）

`build_ca_sample.mjs` が全プリミティブの実演 + 雛形になっています。新規デッキを作るときはこれを `cp build_ca_sample.mjs build_my_deck.mjs` してから書き換えるのが最速。

---

## エディトリアル系 (`editorial_primitives.mjs`)

LT・社外発表・提案資料で「主張ドリブン」の見せ方をしたい時に使う。

| 関数 | 用途 |
|---|---|
| `heroOpen` | 表紙（大判タイトル+リード+メタ） |
| `actDivider` | Part 1/2/3 セクション扉 |
| `bigQuote` | 大判blockquote |
| `beforeAfter` | 2カード比較 |
| `patternDetail` | パターン解説（左大判+右コードブロック） |
| `statsTrio` | 3つの大数字 |
| `numberedList2Col` | 2列番号付きリスト |
| `axisGrid` | N軸の解説 |
| `stepCards` | N段プロセス |
| `closingQuestion` | 締めの大判問いかけ |
| `statementSlide` | ミニマル大判statement |
| `honestQuoteFrame` | ルール付き大判引用 |

各プリミティブは `chromeLeft/Right`（上部メタ行）, `footLeft/Right`（下部メタ行）, `notes`, `dark`（true=ダーク背景）を共通で受け取ります。

### 完成サンプル

`build_od_lt_deck.mjs` がエディトリアル系の生きた使用例です（HTMLパス引数を取り、HTMLからコンテンツを抽出して再構成する）。

---

## マニュアル系 (`manual_primitives.mjs`)

ハンズオン・操作手順マニュアルで「迷わせない」設計をしたい時。

| 関数 | 用途 |
|---|---|
| `manualCover` | 表紙（英タイトル+大判和タイトル+部署+ブランド） |
| `stepRoster` | プラットフォーム別の手順一覧（ティール大数字+カード） |
| `screenshotInstruction` | キャプション+1スクショ+赤枠注釈 |
| `dualScreenshot` | 2列スクショ比較 |
| `singleScreenshotZoom` | 中央拡大スクショ+補足footnote |
| `closingBlank` | chrome のみの締めページ |

manual系は **章 / プラットフォーム / 画面** の3軸 chrome を「全スライドで同一値を保つ」のが定石。

```javascript
const chapter = '1. 環境構築';
manualCover(slide, { titleEn: '...', titleJp: '...', attribution: '...', brandText: '...', pageNum: 1 });
stepRoster(slide, { chapter, chapterTitle: '...', platform: 'apple', activeScreen: '', pageNum: 2,
  steps: [{ n: 1, label: '...' }, ...] });
screenshotInstruction(slide, { chapter, chapterTitle: '...', platform: 'apple', activeScreen: 'chrome', pageNum: 3,
  captionMain: '...', captionSub: '...', imagePath: '/abs/path.png',
  imageBox: { x: 2.4, y: 2.3, w: 8.5, h: 4.4 },
  highlights: [{ x: 3.0, y: 3.5, w: 3.5, h: 0.5 }] });
```

赤枠 `highlights` は `[{x,y,w,h}]` の inch 配列。スクショ内で注目させたい場所に矩形を重ねる。

### 完成サンプル

`build_manual_sample.mjs` を参照。

---

## ビルド〜検証フロー

```bash
# 1. ビルド
node build_my_deck.mjs out.pptx

# 2. PDF変換（視覚確認用 / LibreOffice必須）
#    macOSなら: brew install --cask libreoffice
soffice --headless --convert-to pdf --outdir . out.pptx

# 3. PDF→PNG（さらに細かく見たい時）
pdftoppm -png -r 90 out.pdf slide
# → slide-01.png, slide-02.png, ... が生成される
```

PNGをClaude Codeに読ませて視覚チェックすると、テキストはみ出し・要素重なり・余白の不均一・フォント崩れを確認できます。

---

## Anti-AI-slop チェック（出力前必須）

以下に1つでも該当したら修正してから出力すること：

- ❌ 紫グラデーション背景（beforeAfter以外）
- ❌ 汎用絵文字 ✨🚀🎯💡
- ❌ Inter/Robotoを見出しに（→ Yu Mincho/Yu Gothic/Georgia必須）
- ❌ 出典なしの捏造数値
- ❌ Feature One/Lorem ipsum等のfiller copy
- ❌ アクセント色を3箇所以上
- ❌ 角丸過剰（>16px）
- ❌ ドロップシャドウ濫用
- ❌ 同テーマ3+連続（act dividerでリズム作る）

## 5次元自己批評（出力前最終チェック）

各軸1〜5点で採点。3点未満があれば修正してから出力。

| 軸 | 評価視点 |
|---|---|
| **Philosophy** | 宣言したペルソナと視覚スタンスが一致しているか |
| **Hierarchy** | 1スライドで視線が確実に1点に着地するか |
| **Execution** | タイポ・余白・整列・コントラストが「正しい」か |
| **Specificity** | 各文字・数値が固有か、stat-slopではないか |
| **Restraint** | アクセント色2箇所以内、決定的フローリッシュ1つだけ |

3点未満があれば最弱の軸を集中修正→再採点。**2パスが標準**。

---

## Honest placeholder 原則（捏造禁止）

実数値が手元にない場合：

- `—`（emダッシュ）— 数値未取得
- `[要計測]` `[ヒアリング中]` — 取得予定
- グレーの空ブロック — チャート位置だけ確保
- ラベル付きスタブ（例: `CTR: ●●%（計測中）`）

捏造数値（「10倍速い」「99.9%稼働」「30%改善」）は**厳禁**。CTR/ROAS等は出典・計測期間とセットでない限り出さない。

---

## OD（Open Design）連携 — 任意・上級者向け

このスキルはOD（Open Design、別プロジェクトのローカル設計エンジン）と組み合わせると、**初期HTMLデッキ生成**を任せられます。OD不在でも primitives 直接呼びで完結できるので、最初は無視してOK。

### ODが手元にある場合

```bash
# 起動確認
curl -s http://127.0.0.1:59028/ -o /dev/null && echo "OD running" || echo "OD not running"
```

ODのUIにプロンプト投入 → HTMLデッキ生成 → そのHTMLを `build_od_lt_deck.mjs` に渡してプリミティブで pptx化、という2層フロー。

詳細は本スキルの想定範囲外（ODは別プロジェクト）。本スキルだけで完結したい場合は **primitive直接呼び（クイックスタート参照）** が推奨フロー。

---

## プリミティブ追加・修正のガイドライン

新しいスライドパターンが必要になったら、対応する `*_primitives.mjs` に新プリミティブを追加：

1. 既存プリミティブと同じ命名（CAブランドなら `caXxx`、エディトリアルなら `xxxSlide` 形式）
2. 第1引数は `slide`、第2引数は opts オブジェクト
3. opts必須: `notes`、`section` `pageNum`（CA系）、`chromeLeft, chromeRight, footLeft, footRight`（エディトリアル系）
4. レイアウトは `PAD.x = 0.5`、`y = 1.0〜6.6` の範囲を守る
5. フォントは `CA_FONT` または `FONT` のみ使用、独自フォント禁止
6. 色は `CA_PALETTE` または `PALETTE` のみ使用
7. テスト: 1スライドだけ生成してPDFで視覚確認

---

## 改善モード（既存pptxを精査・改善）

7人のレビュー専門エージェントが並列で評価し、全スコアが満点（5/5）になるまで改善ループを回す詳細手順は、別ファイル [reference.md](reference.md) を参照。
