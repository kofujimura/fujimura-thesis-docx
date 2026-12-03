# fujimura-thesis-docx

藤村ゼミの卒業論文をMarkdownで書き、ゼミの卒業論文Wordテンプレートと同じ書式の .docx に変換するスキル。Claude Code と Codex で使える。AIを使わずに、変換のスクリプトだけを動かすこともできる。

## 入っているもの

| ファイル | 内容 |
|---|---|
| `SKILL.md` | AI（Claude Code、Codex）向けの手順 |
| `scripts/md2thesis.py` | 変換のスクリプト（Python 3.8以上。追加のインストールは不要） |
| `assets/template.docx` | 卒業論文のWordテンプレート（表紙・目次・本文の見本）。Wordで開いて直接書いてもよい |
| `references/markdown-format.md` | Markdownでの原稿の書き方 |

## インストール

**Claude Code**

```sh
git clone https://github.com/kofujimura/fujimura-thesis-docx.git ~/.claude/skills/fujimura-thesis-docx
```

**Codex**

```sh
git clone https://github.com/kofujimura/fujimura-thesis-docx.git ~/.codex/skills/fujimura-thesis-docx
```

**両方で使う場合**

1. Claude Code の場所にだけ clone する。
2. Codex 側にはリンクを張る。

```sh
ln -s ~/.claude/skills/fujimura-thesis-docx ~/.codex/skills/fujimura-thesis-docx
```

**新しい版にする**

clone したフォルダで `git pull` を実行する。

## 使い方

**AIに頼む**

「thesis.md を卒論の形式のWordにして」のように頼む。

- Codex では `$fujimura-thesis-docx` と書くと、このスキルを指定できる。
- Markdown 以外の原稿（.txt、.docx）は、AI がいったん Markdown に直してから変換する。

**スクリプトだけを使う**

```sh
python3 ~/.claude/skills/fujimura-thesis-docx/scripts/md2thesis.py thesis.md -o thesis.docx
```

- 原稿が第2章から始まるときは、`--start-chapter 2` を付ける。
- 句読点を変えたくないときは、`--keep-punct` を付ける。
- オプションの一覧は `--help` で見られる。

**原稿の書き方**

[references/markdown-format.md](references/markdown-format.md) を参照する。

- 冒頭に年度・タイトル・指導教員・著者を書くと、表紙に入る。
- 図は `![題名](画像.png)` と書く。
- 表の題名は表の直前に `表: 題名`、コードの題名はコードの直前に `リスト: 題名` と書く。

## 変換した .docx を Word で開いたら

1. 「フィールドを更新しますか」と聞かれたら「はい」を選ぶ。目次のページ番号が入る。
2. 図の位置を確かめる。図は原則としてページの上端か下端に置く。
3. 表の位置を確かめる。表は本文の途中に置いてもよいが、上下の文章が数行しかないときは上端か下端に移す。
4. 表紙に「○○」が残っていれば、記入する。

## 変換で決まりに合わせるところ

**見出し**
- 章・節・項に「第2章」「2.1」「2.1.1」の番号を自動で付ける。

**本文**
- 段落の先頭に全角スペースを入れる。
- 句読点「，．」を「、。」にする。参考文献とコードは変えない。

**図・表・コード**
- 図の題名は図の下、表とコードの題名は上に付ける。
- 番号は章ごとに付ける（図3.1、表3.1、リスト3.1）。
- `@fig:名前` と書くと「図3.1」に置き換わる。番号が変わっても追従する。

**参考文献**
- [1]、[2]…の番号を自動で付ける。
- 書式は「卒論の書き方ガイド」（IEICE形式）に従って自分で書く。変換では直さない。
