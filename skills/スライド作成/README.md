# スライド作成スキル

編集可能な PowerPoint(.pptx) を **JavaScript の関数呼び出しだけで** 生成する Claude Code スキル。

社内勉強会・LT・操作マニュアルの3用途に対応した3つのプリミティブセットを同梱。

## 何ができる

- **社内勉強会** (CAブランド風) — 表紙 / 俯瞰テーブル / カードレイアウト / 二段組詳細 / 締め
- **LT・提案** (エディトリアル風) — Hero / Section divider / Big quote / Before-After / 統計トリオ / 番号リスト
- **操作マニュアル** (ハンズオン風) — 章固定chrome / Step roster / Screenshot+赤枠 / Dual screenshot

すべて **編集可能 pptx** として出力。受け取った人が PowerPoint で直接修正できる。

## インストール

### 方法A: Plugin として（推奨）

```
/plugin marketplace add https://github.com/yut0takagi/claude-code-plugin-demo
/plugin install yacchaba-skills
```

→ `/スライド作成` がスラッシュコマンドで使えるようになる。

### 方法B: 直接コピー

```bash
git clone https://github.com/yut0takagi/claude-code-plugin-demo
cp -r claude-code-plugin-demo/skills/スライド作成 ~/.claude/skills/
cd ~/.claude/skills/スライド作成/scripts && pnpm install   # or npm install
```

## 5分クイックスタート

```bash
cd <インストール先>/scripts
pnpm install                        # pptxgenjs だけ入る
node build_biz_demo.mjs out.pptx    # サンプル5枚を生成
open out.pptx                       # PowerPointで開く
```

`build_biz_demo.mjs` が「Biz職向け5枚デモ」のサンプル。これをコピーして書き換えるのが新規デッキの最短ルート。

サンプル3つ:
- `build_biz_demo.mjs` — Biz職向け5枚（最小構成、汎用デモ）
- `build_ca_sample.mjs` — CAブランド全機能デモ（8枚）
- `build_manual_sample.mjs` — 操作マニュアル風デモ（6枚）

## 自社ロゴに差し替える

デフォルトは「YOUR LOGO」のplaceholderが入っています。自社ロゴに差し替えるには：

```javascript
import { setCALogo } from './ca_primitives.mjs';
setCALogo('/abs/path/to/your_company_logo.png');   // ← ここで上書き
```

または **`scripts/assets/placeholder_logo.png` を直接自社ロゴで上書き** すればOK（推奨サイズ 520×140 程度）。

## 環境前提

| 必要 | 用途 |
|---|---|
| Node.js 18+ | スクリプト実行 |
| pnpm or npm | `pptxgenjs` インストール |
| LibreOffice (任意) | `.pptx → .pdf` 変換で視覚確認 |
| Yu Mincho / Yu Gothic フォント | 日本語表示（macOSは標準で入っている） |
| Lato (任意) | 英字の見栄え向上、入っていなければシステムフォント代替 |

LibreOfficeのインストール (macOS):
```bash
brew install --cask libreoffice
```

## トラブルシューティング

| 症状 | 原因 / 対処 |
|---|---|
| `Cannot find module 'pptxgenjs'` | `cd scripts && pnpm install` |
| ロゴが「YOUR LOGO」のまま | `setCALogo()` で自社ロゴパスを指定 / `assets/placeholder_logo.png` を上書き |
| 日本語が化ける | Yu Mincho / Yu Gothic フォントが入っていない。macOS標準なので Mac で確認推奨 |
| フォントが意図と違う | `setCAFont({ jp: '...', jpB: '...' })` で上書き |
| テキストがはみ出す | `caTwoColumnTable` の `rowH` を増やす or `fontSize` を下げる |
| LibreOfficeが見つからない | macOSなら `brew install --cask libreoffice`、または PowerPointで直接開く |

## ライブラリ構成

```
scripts/
├── ca_primitives.mjs        — CAブランド系プリミティブ（社内勉強会向け）
├── editorial_primitives.mjs — エディトリアル系（LT・提案向け）
├── manual_primitives.mjs    — マニュアル系（ハンズオン向け）
├── build_biz_demo.mjs       — Biz職向けデモ（最小構成、5枚）
├── build_ca_sample.mjs      — CAブランド全機能デモ（8枚）
├── build_manual_sample.mjs  — マニュアル系デモ（6枚）
├── assets/
│   └── placeholder_logo.png — デフォルトロゴ（自社ロゴに差し替え推奨）
└── package.json
```

## 詳しい使い方

各プリミティブの引数仕様・ペルソナ宣言の流儀・Anti-AI-slopチェック・5次元批評・改善モード（7人レビューエージェント並列）など、設計思想と実装ガイドは [SKILL.md](SKILL.md) を参照。

`SKILL.md` は Claude Code のスキルとして読み込まれるとそのまま動作するので、`/スライド作成` で対話的に呼び出せます。

## ライセンス

MIT (詳細は親repo `claude-code-plugin-demo` の LICENSE を参照)
