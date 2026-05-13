# スライド作成 詳細リファレンス

## アーキテクチャ

```
[Open Design (localhost:5xxxx)]   設計層 — エディトリアル品質のHTMLデッキ生成
        │
        ▼ HTML
[editorial_primitives.mjs]        プリミティブライブラリ — pptxレイアウト関数群
        │
        ▼ 各プリミティブ呼び出し
[build_{deck}.mjs]                デッキ固有スクリプト — Claudeが書く
        │
        ▼ node 実行
[編集可能 .pptx]                  納品物 — PowerPointで編集可
```

`scripts/editorial_primitives.mjs` は12種のプリミティブを提供。`scripts/build_od_lt_deck.mjs` がそれらの使用例。

---

## プリミティブAPI仕様

### 共通仕様

すべてのプリミティブは `(slide, opts) => void` のシグネチャ。共通opts:

| キー | 型 | デフォルト | 説明 |
|---|---|---|---|
| `dark` | bool | true/false（プリミティブ依存） | true=ink背景・false=paper背景 |
| `chromeLeft` | string | — | 上部メタ行 左 |
| `chromeRight` | string | — | 上部メタ行 右 |
| `footLeft` | string | — | 下部メタ行 左 |
| `footRight` | string | — | 下部メタ行 右 |
| `notes` | string | — | speaker notes |

### 1. heroOpen — 表紙

```javascript
heroOpen(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'A TALK · CA ENGINEERING · 2026.05',  // 上部のmono uppercase
  title: 'パターン移植。',                        // 大判display 88pt
  sub: 'Open Design × Vault Skill — ...',         // 22pt display
  lead: '本文リード（2-3行）...',                  // 13pt body
  meta: 'AUTHOR · ROLE · 13 SLIDES · ~10 MIN',    // mono下段
  footLeft, footRight, notes,
});
```

### 2. actDivider — Part開始扉

```javascript
actDivider(slide, {
  dark: false,
  chromeLeft, chromeRight,
  kicker: 'PART I · THE PROBLEM',
  titleJP: 'AI臭。',           // 96pt JP serif（titleJP/titleENどちらか）
  titleEN: 'Tier A 4 Patterns.', // 80pt EN italic
  sub: '副題リード...',
  footLeft, footRight, notes,
});
```

### 3. bigQuote — 大判blockquote

```javascript
bigQuote(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'OBSERVATION · 2026.05',
  quote: '"Claude Codeで、\nスライドは作れる。\nでも、AI臭が、残る。"',  // 56pt
  lead: 'プロンプトを盛れば数歩マシになる。\nでも、構造的には、何も変わらない。',
  attribution: '— ある日のSlackから    ·    2026.05',
  footLeft, footRight, notes,
});
```

### 4. beforeAfter — 2カード比較

```javascript
beforeAfter(slide, {
  chromeLeft, chromeRight,
  kicker: 'THE SAME TOOL, TWO OUTPUTS',
  title: '同じClaude Code。違う結果。',
  bad: {
    eyebrow: '✨ AI-Powered Solutions',
    title: 'Revolutionary AI Platform 🚀',
    stat: '10×',
    statLabel: 'FASTER',
    features: [
      { icon: '🎯', title: 'Feature One', desc: 'Lorem ipsum dolor' },
      // ... up to 3
    ],
  },
  good: {
    eyebrow: 'A TALK · 2026.05',
    title: 'パターン移植。',
    lead: 'OSSの集合知を、丸ごとではなく、断片で取り込む方法論。',
    stats: [{ n: '31', label: 'SKILLS' }, ...],
  },
  badArrowLabel: '← AIに任せると、こうなる',
  badArrowMeta: 'TYPICAL OUTPUT',
  goodArrowLabel: '↓ 今、あなたが見ているもの',
  goodArrowMeta: 'THIS DECK',
  footLeft, footRight, notes,
});
```

注: `bad` カードは紫アクセント（PALETTE.badAccent）固定。AI-slop対比専用なので他用途には使わない。

### 5. patternDetail — パターン解説（左タイトル+右コードブロック）

```javascript
patternDetail(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'PATTERN ① · THE PERSONA',
  title: 'CSSより、\nペルソナが先。',           // 64pt display
  sub: '副題リード...',
  pullQuote: '"あなたは編集者のつもりで書いてください — そしたら編集者の出力が出てくる。"',
  attribution: '— OPEN DESIGN / SKILL PREAMBLE',
  codeBefore: '「スライドを作ってください。」',  // optional — 右上 // before
  codeAfter: '"あなたは Monocle 出身の..."',     // optional — 右下 // after
  footLeft, footRight, notes,
});
```

`codeBefore/codeAfter` 両方ない場合は左カラムだけ広く使う。

### 6. statsTrio — 3つの大数字

```javascript
statsTrio(slide, {
  dark: false,
  chromeLeft, chromeRight,
  kicker: 'OPEN DESIGN README · 2026.05',
  title: 'OSSの集合知の、規模感。',
  stats: [
    { n: '31',  label: 'SKILLS',         desc: '簡潔説明（1-2行）' },
    { n: '129', label: 'DESIGN SYSTEMS', desc: '...' },
    { n: '14',  label: 'ANTI-SLOP',      desc: '...' },
  ],
  footLeft, footRight, notes,
});
```

n は最大3桁推奨（4桁以上は100pt fontで溢れる可能性）。

### 7. numberedList2Col — 2列番号付きリスト

```javascript
numberedList2Col(slide, {
  dark: false,
  chromeLeft, chromeRight,
  kicker: 'PATTERN ② · MECHANICAL FILTER',
  title: '14のNGを、機械的に弾く。',
  items: [ '紫グラデ背景', '汎用絵文字', /* ... */ ],  // 最大14項目
  footLeft, footRight, notes,
});
```

itemsは前半→左列、後半→右列で自動分配。1項目あたり40文字以内推奨。

### 8. axisGrid — N軸の解説（5次元批評等）

```javascript
axisGrid(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'PATTERN ③ · 5-DIM SELF CRITIQUE',
  title: '5軸で、自分を採点する。',
  axes: [
    { n: '01', name: 'Philosophy', ja: '哲学', desc: '評価視点（2行可）' },
    // ... up to 5
  ],
  note: '3点未満があれば最弱の軸を再修正、2パスが標準。',  // optional 下部italic
  footLeft, footRight, notes,
});
```

5軸が標準。3〜6軸まで対応可。descは2行以内が綺麗。

### 9. stepCards — N段プロセス

```javascript
stepCards(slide, {
  dark: false,
  chromeLeft, chromeRight,
  kicker: 'THE TRANSPLANT PROCESS',
  title: '価値観を、移植する。',
  steps: [
    { n: '01', name: 'CLONE',     en: 'Clone the source',     desc: '説明...' },
    { n: '02', name: 'EXTRACT',   en: 'Extract the patterns', desc: '...' },
    { n: '03', name: 'INTEGRATE', en: 'Into your skill',      desc: '...' },
  ],
  note: 'コードコピーじゃない。価値観の移植。',
  footLeft, footRight, notes,
});
```

3〜4ステップが標準。

### 10. closingQuestion — 締めの大判問いかけ

```javascript
closingQuestion(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'CLOSING · 2026.05',
  question: 'あなたが次に\n移植するのは、\nどのパターン?',
  body: '丸ごとは、使わない。  断片だけ、持って帰る。  それだけで、AI臭の残量は、変わる。',
  footLeft, footRight, notes,
});
```

`question` は`\n`で改行明示。3行までが安全。

### 11. statementSlide — ミニマルstatement

```javascript
statementSlide(slide, {
  dark: true,
  chromeLeft, chromeRight,
  statement: 'このLT自体が、\n今日追加した新ルールで生成されている。',
  footLeft, footRight, notes,
});
```

メタ的な発言・ターニングポイント・引用無し独白に。

### 12. honestQuoteFrame — 大判引用フレーム

```javascript
honestQuoteFrame(slide, {
  dark: true,
  chromeLeft, chromeRight,
  kicker: 'PATTERN ④ · NO FAKE NUMBERS',
  title: '「—」が、捏造より、上位。',
  quote: '"誠実なプレースホルダは、\n捏造された統計よりも、\n常に上位の選択肢。"',
  footnoteMono: '使うのは:  —  /  [要計測]  /  ...',
  footnoteBody: '捏造（10×、99.9%、30%改善）は、厳禁。',
  footLeft, footRight, notes,
});
```

---

## パレット・フォント設定

`editorial_primitives.mjs` の `PALETTE` と `FONT` を直接編集 or `setPalette()` / `setFont()` で実行時上書き：

```javascript
import { setPalette, setFont } from './editorial_primitives.mjs';

// 別パレット例: 墨水経典 (黒インク + クリーム)
setPalette({
  ink: '1A1A1A', inkTint: '2A2A2A',
  paper: 'F5F0E1', paperTint: 'EAE3D2',
  paperDim: 'B5AC9C', inkDim: '5A5350',
  badAccent: '7C3AED', goodAccent: 'D4A017',
});
```

OD discovery formで選ばれたテーマカラーに合わせて適切なパレットを選ぶこと。

---

## 改善モード — 7軸レビュー

### 評価基準

| # | 軸 | レビュアー | 評価基準 |
|---|---|---|---|
| 1 | ストーリー一貫性 | 構成レビュアー | 前提→課題→施策の論理フロー |
| 2 | メッセージ明確性 | コピーレビュアー | アクションタイトル・1スライド1メッセージ |
| 3 | データ裏付け | データレビュアー | 主張に対する数値根拠の有無・正確性 |
| 4 | ターゲット整合性 | 戦略レビュアー | WHO/WHATの一貫性・具体性 |
| 5 | 実行可能性 | オペレビュアー | スケジュール・体制・KPIの現実性 |
| 6 | 読みやすさ | UXレビュアー | フォントサイズ・余白・情報密度 |
| 7 | ビジュアル品質 | デザインレビュアー | Anti-AI-slop 14 + 5次元批評 |

### ループ制御

- 最大3ラウンド
- 全軸5/5で早期終了
- 軸7のレビュアーは作成モードのAnti-AI-slop 14項目と5次元批評を必ず適用

---

## カテゴリ別保存先

| カテゴリ | フォルダ | 判定基準 |
|---|---|---|
| 提案・企画 | `制作/スライド/提案/` | クライアント提案、企画書 |
| LT・発表 | `制作/スライド/LT・発表/` | LT会、朝会発表 |
| 勉強会 | `制作/スライド/勉強会/` | ハンズオン、ワークショップ |
| ガイド | `制作/スライド/ガイド/` | セットアップガイド、手順書 |
| 日報 | `制作/スライド/日報/` | 日報スライド |

各PJTディレクトリの構造:

```
制作/スライド/{カテゴリ}/{PJT名}/
  ├── data/                     ← 入力データ（ユーザー配置）
  ├── {PJT名}.html              ← Open Design生成・主納品物
  ├── {PJT名}.pptx              ← 編集可能版・PowerPoint
  ├── {PJT名}.pdf               ← 配布用（任意）
  └── build_{deck}.mjs          ← 再生成用スクリプト
```

---

## トラブルシューティング

### Open Designが起動していない

```bash
curl -s http://127.0.0.1:59028/ -o /dev/null && echo "OD running" || echo "OD not running"
```

起動コマンド: `cd <OD_PROJECT_PATH> && corepack pnpm tools-dev run web`

ポート番号は毎起動ごとに変わる。表示されたURLを使う。

### pptx生成エラー

- `npm install pptxgenjs` が `scripts/` ディレクトリで完了しているか確認
- Playwright Chromiumが `~/Library/Caches/ms-playwright/chromium-*` にあるか確認

### LibreOfficeでPDF変換失敗

```bash
soffice --version    # macOSのLibreOfficeはCaskインストールでこのコマンドが通る
```

LibreOfficeがインストールされていない場合: `brew install --cask libreoffice`

### スライドが崩れる

1. 1スライドだけ生成して個別検証
2. プリミティブの数値制約（タイトル30文字以内、bullets 14項目以内等）を確認
3. text overflow: フォントサイズを下げる or テキストを短く
4. `editorial_primitives.mjs` のレイアウト数値を直接調整

---

## 参考実装

- `scripts/build_od_lt_deck.mjs` — 13枚LT、全12種プリミティブの使用例
- `scripts/build_manual_sample.mjs` — 6枚 Manual系プリミティブの使用例（<INTERNAL_PROJECT>社内ハンズオン形式）
- 過去事例: `制作/スライド/LT・発表/Open Design統合事例/` / `制作/スライド/勉強会/ClaudeCode勉強会/`

---

## Manual 系プリセット（ハンズオン・操作手順マニュアル）

### 用途と起源

<INTERNAL_PROJECT> 社内勉強会の `ClaudeCode導入マニュアル.pptx`（53枚）で確立した形式を再現可能にしたプリセット。**操作を絶対迷わせない教育資料** が目的。

### デザイントークン（`MANUAL_PALETTE` / `MANUAL_FONT`）

| トークン | 色/値 | 用途 |
|---|---|---|
| paper | #FFFFFF | ベース白 |
| chromeBand | #F0F0F0 | 上部・下部のグレー帯 |
| ink | #111111 | 本文 |
| inkDim | #999999 | 凡例の非アクティブ |
| platformApple | #E63946 | Apple系の人ピル（赤） |
| platformWin | #1E88E5 | Windows系の人ピル（青） |
| step | #26A0A6 | ティール（ステップ番号ブロック） |
| cardBorder | #26A0A6 | カードのティール枠 |
| cardBg | #F4F4F4 | カード本体の薄いグレー |
| highlight | #E63946 | 赤強調（補足キャプション・スクショ赤枠） |
| caGreen | #76C043 | CAブランドグリーン（ロゴプレースホルダ） |
| legendActive | #FFE0B2 | アクティブ画面タブ（ピーチ） |
| display/body | Yu Gothic | ゴシック日本語 |
| mono | Menlo | 凡例・ページ番号 |

### 共通 chrome 仕様（`manualChrome`）

- **上端グレー帯（h=0.55）**: 左に `章番号. 章名 | 現ステップ`、右に `YOUR BRAND.` ロゴ
- **左サイド プラットフォームピル（y=0.75, w=1.6）**: `apple` → 赤 / `windows` → 青 / `null` → 非表示
- **下端 画面凡例（y=h-0.5, 4タブ×w=1.25）**: `cursor / chrome / terminal / settings` のいずれかをアクティブハイライト
- **右下 ページ番号**: `pageNum` 必須

### Open Design 投入プロンプト テンプレート

Open Design は manual 系の出力に特化していない（editorial 寄り）ため、以下のように **明示的にハンズオン形式を要求する** プロンプトを投入する：

```
[テーマ]の操作手順マニュアル（[N]枚程度）を作成。

【背景】
- 発表者: <INTERNAL_PROJECT> 第5本部コンサル局（社内勉強会・参加者は非エンジニア混在）
- 主題: [resolution、例: ClaudeCode をゼロからセットアップして使い始められるようになる]
- ペルソナ: インストラクショナルデザイナー — 「操作を絶対迷わせない」が最優先

【構成】
- 表紙: タイトル + 部署 + ブランド
- 章ごとに以下を繰り返す:
  - 章開始: プラットフォーム別の「○○系の人の手順」一覧（番号付き3-5項目）
  - 各手順: 操作スクリーンショット 1枚 + 太字メインキャプション + 赤太字補足
  - 並列操作は 2列スクショ
  - キーパンチ操作は 中央拡大スクショ + footnote
- 締め: chrome のみの完了ページ

【chrome 固定要素】
- 全スライド共通の左上に「章番号. 章名 | 現在ステップ」
- プラットフォーム識別ピル（赤=Apple / 青=Windows）
- 下部に画面凡例（Cursor / Chrome / Terminal / 設定の4タブ、現在画面をハイライト）
- 右下にページ番号

【視覚規範】
- ベース白 + 上下グレー帯（#F0F0F0）
- 強調色は赤（#E63946）一色のみ。スクショ内の操作位置は赤い四角枠
- ステップ番号はティール（#26A0A6）の正方形ブロック
- フォントは Yu Gothic ボールド
- 絵文字禁止・Emoji icon 禁止・装飾線禁止
- 1スライド1操作（スクショは多くて2枚まで）

【コピー規範】
- メインキャプション: 動詞で終わる操作文（例: 「Cursor公式ページでmacOS向けをダウンロード」）
- サブキャプション（赤）: 補足・注意点・前提（例: 「アカウントがまだない人は先ほどの画面で作成」）
- 中点「・」で並列、丸括弧で補足、※印で footnote
- 出典なし数値は禁止。実値か placeholder「—」のみ

【出力】
- HTML 1ファイル（プレビュー用）
- 各スライドの speaker notes は data-notes 属性
- スクショは src 属性に絶対パス（後で manual_primitives で取り込む）
```

### 既存 PPTX からの再現（参考: ClaudeCode導入マニュアル.pptx）

| 元スライド | プリミティブ | キー要素 |
|---|---|---|
| 1 (表紙) | `manualCover` | titleJp=`環境構築マニュアル`, attribution=`<YOUR_DEPARTMENT>\n第5本部コンサル局` |
| 3, 15 (手順一覧) | `stepRoster` | sectionTitle=`Apple系の人の手順`, steps 3-4個 |
| 5, 25 (1スクショ操作) | `screenshotInstruction` | activeScreen=`chrome`, highlights で操作位置 |
| 8, 20, 40 (2列スクショ) | `dualScreenshot` | left/right.caption + imagePath |
| 12, 30, 50 (拡大スクショ) | `singleScreenshotZoom` | footnote で用語解説 |
| 53 (完了) | `closingBlank` | message 任意 |

### Manual 系の Anti-AI-slop ルール

editorial 系の 14項目に加え、manual 系で特に守るべき：

- ❌ スクショに枠線も赤枠もない（=操作位置が分からない）
- ❌ プラットフォームピルがないのにApple/Windows両方の手順を混在
- ❌ 章タイトルだけ chrome に出して画面凡例を省く（=どの画面の話か迷う）
- ❌ ステップロスターで「Step 1」を英語表記（=日本語UI流儀から外れる）
- ❌ サブキャプションで赤を使わず黒にする（=注意喚起が弱まる）
- ❌ 1スライドに3枚以上のスクショ（=情報過多）
- ❌ 「お疲れ様でした！🎉」等の絵文字や exclamation

