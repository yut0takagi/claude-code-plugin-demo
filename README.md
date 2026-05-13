# yacchaba-skills

日本語Claude Code向けの汎用Skill集。

## 収録Skills

| Skill | 何する |
|---|---|
| `/人間味` | AIくさい文章を人間らしく書き直す |
| `/深掘り` | アイデアに容赦ない質問で共通理解まで持っていく |
| `/リサーチ` | トピックをWebから網羅調査→Markdownで保存 |
| `/Web取り込み` | URL指定で本文抽出→ナレッジ化 |
| `/議事録作成` | 音声/文字起こし→議事録MD |
| `/1on1準備` | 相手との過去記録を収集→論点整理 |
| `/週次レビュー` | 日報集約→達成度・学び・来週目標 |
| `/スライド作成` | 編集可能pptxを生成（社内勉強会・LT・操作マニュアルの3パレット同梱） |

**スライド作成スキル単独の使い方** は [`skills/スライド作成/README.md`](skills/スライド作成/README.md) を参照。

## インストール

Claude Code内で:

```
/plugin marketplace add https://github.com/yut0takagi/claude-code-plugin-demo
/plugin install yacchaba-skills
```

インストール後、各Skillがスラッシュコマンドで呼び出せるようになります。

## 使い方

各Skillは対話的に動作します。例:

```
/人間味
→ どの文章を人間らしく書き直しますか？
```

詳細は各Skillの `SKILL.md` を参照してください。

## ライセンス

MIT
