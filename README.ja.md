# TemplateGate

![TemplateGate logo](plugins/templategate/assets/logo.svg)

[English](README.md) | **日本語**

[![CI](https://github.com/kousunh/TemplateGate/actions/workflows/ci.yml/badge.svg)](https://github.com/kousunh/TemplateGate/actions/workflows/ci.yml)

**AIが編集した Excel・Word 文書のための、Policy-as-code 受入ゲート。**

Claude Code・Codex・ChatGPT などのAIエージェントは Excel / Word の編集が得意ですが、
ときどき数式・結合セル・印刷レイアウトを壊します。TemplateGate は
`.xlsx` / `.xlsm` / `.xls` / `.docx` のための**読み取り専用の回帰テスト**です。
編集前(Baseline)と編集後(Candidate)を比較し、
**ポリシーで許可した変更だけが行われたこと**を検証します。

## 何を検出するか

- **決定的な構造検査** — セル値・数式・書式・結合セル・条件付き書式・
  データ検証・シート構造・画像(数/内容ハッシュ/位置/サイズ)・
  ヘッダーフッター・印刷設定・VBA・Wordの段落/表/セクション。
- **編集ツールが黙って捨てたもの** — グラフ・ピボットテーブル・
  コメント・埋め込みオブジェクト・カスタムXML、Excel の図形・
  テキストボックス、そして**それ以外のあらゆるパート**を、文書内部の
  パッケージから直接読み取ります。そのため、**編集に使ったツールが
  それらを扱えなかった場合でも**破損を検出できます。「ファイルは正常に
  開くし見た目も問題ない、ただしグラフが消えている」という壊れ方こそ、
  この検査が捉えるものです。未知のパートも例外ではありません
  (「知らない」は「許可」ではない)。
- **目に見えないもの** — 静かに非表示にされた行、解除された
  シート保護、手動計算に切り替えられたブック(全数式が古い値のまま表示
  される)、表示文字はそのままで飛び先だけ変えられたハイパーリンク、
  4pt 白文字にされた本文。変更履歴(トラックチェンジ)として行われた
  編集も見えます — 挿入はページ上のテキストなので、テキスト変更として
  報告されます。

## なぜ TemplateGate か

- **Default Deny / Fail Closed** — 明示的に許可されていない変更はすべて違反。
- **意味解析は任意** — `off`(既定。文書内容は一切外部送信されない)/
  `review`(警告のみ)/ `gate`(合否判定に含める)。モデル・ベンダーは利用者が選択。
- **編集ツールではない** — TemplateGate は文書を一切変更せず、自動修復もしません。
  FAILした候補は破棄し、最終判断は人間が行います。

## 信頼境界

**文書を編集したエージェント自身に、許可範囲を決めさせてはいけません。**
エージェントはポリシー案を「提案」できますが、実際の検査は人間(またはCI)が
レビューして固定した **Trusted Policy** に対して実行されます。

これは仮定の話ではありません。Microsoft Research の測定では、最先端の LLM は
長い編集ワークフローの終わりまでに**文書内容の平均25%を破損**させ
(「まばらだが深刻な、静かに文書を壊すエラー」)、エージェントにツールを
持たせても改善しませんでした
([Laban, Schnabel & Neville, 2026](https://arxiv.org/abs/2604.15597))。
検証は、エージェントの外側に置く必要があります。

人間のポリシーがない場合でも、エージェントを何かに縛ることはできます。編集の
**前に**エージェント自身が書く**宣言**です([ポリシーなしで使う](#ポリシーなしで使う-宣言してから検証する))。
これはポリシーより弱い保証で、TemplateGate は結果のたびにそれを明示します。
エージェント自身の宣言だけで判定した結果は「セルフチェック」です。ホストが
編集前に宣言のダイジェストを記録していた場合にだけ「ピン留め済み」になります。
人間のポリシーがあれば、それも必ず検査され、常に優先されます。

## インストール

TemplateGate はコマンドラインツールです。プロジェクトの依存関係から隔離した
形でインストールするのが基本です:

```bash
uv tool install templategate
```

ツールを増やしたくない場合は、pip でも同じことができます:

```bash
pip install templategate
```

自分のプロジェクトから Python API として使う場合は、依存パッケージとして
追加します。この場合 CLI は PATH ではなくそのプロジェクトの環境に入るため、
`uv run` を付けて実行します:

```bash
uv add templategate
uv run templategate --version
```

リリース前の最新版を試す場合は、いずれのコマンドでも `templategate` を
`git+https://github.com/kousunh/TemplateGate.git` に置き換えてください。

Python 3.10+。検査の実行に Office のインストールもネットワーク接続も
不要です。依存パッケージ: openpyxl / python-docx(lxml を伴う)/
Pillow / PyYAML。旧形式の `.xls` には追加オプション `xls` が必要です
([旧形式の .xls ブック](#旧形式の-xls-ブック)を参照)。

## クイックスタート

```bash
# 1. ポリシーの雛形を生成して編集
#    (見本の編集が既にあるなら `templategate suggest` が下書きを作れる)
templategate init --target excel

# 2. AIには文書の「コピー」を編集させる

# 3. 結果を検査
templategate check \
  --baseline 計画書2026.xlsx \
  --candidate 計画書2026_編集後.xlsx \
  --policy templategate.policy.yaml \
  --report text
```

終了コード: `0`=PASS / `1`=FAIL / `2`=実行エラー

パッケージとしては開けるが参照しているパートを失っている候補は、
**「読めない」のではなく「破損している」**と扱われます。これはツールの
エラーではなく、欠落したパート名を挙げた上での FAIL(exit 1)です。

exit 2 は「**曖昧さなく読めなかった**」ことを意味します。そもそも
ファイルが開けない場合に加えて、パッケージが曖昧な場合も含みます —
同じパートのコピーを2つ持つ zip は、推測で読まずに拒否されます。
リーダーによって別の文書が開かれてしまうからです。設定ミスも exit 2 です。
`review_only` モードも `structural: ignore` も、**読めない文書を
通すことはできません**。

この2つの中間の状態もあります。通常のリーダーが期待するパート(たとえば
ドキュメントプロパティ)を書き出さないツールが作ったファイルの場合、
検査は**パッケージパートの比較だけに縮退**します。その旨はレポートに
明記され、黙って取り繕うことはしません。これは正直な比較ではありますが、
**大幅に弱い比較**です。パート単位のハッシュでは「シートが変わった」ことは
分かっても「どのセルか」は分かりません。この表示が出たら、完全な
パッケージを書き出すツールに替えることを勧めます。

ポリシーの例:

```yaml
version: 1
target: excel
allow:
  - selector: "計画表!B4:B6"      # この範囲の値の変更だけ許可
    attributes: [value]
protect:
  - selector: "*"                 # 数式・印刷設定・VBAは常に保護
    attributes: [formula, print_settings, vba]
structural:
  sheets: strict                  # シートの追加/削除/非表示化はFAIL
  images: strict
  charts: strict                  # グラフ・ピボットテーブル・コメント・
  pivot_tables: strict            # 埋め込みオブジェクト・カスタムXML・
  comments: strict                # Excelの図形/テキストボックスの消失もFAIL
  parts: strict                   # その他すべてのパートの消失も
  links: strict                   # ハイパーリンクの飛び先変更も
semantic:
  mode: "off"                     # off | review | gate
```

`allow` の各ルールには `attributes` を書いてください。省略すると、値だけで
なく、セル結合の解除・書式の変更・数式の置き換えも含めて、選んだ範囲の
**すべての種類の変更**を許可します。省略したルールによって `value` / `text`
以外の変更が許可された場合、判定は PASS のままですが、どのルールかを示す警告が
レポートに出ます。すべて許可する意図なら `attributes: ["*"]` と書きます。

structural の各カテゴリは、書かなくても既定で `strict` です(行を消しても
無効にはなりません)。除外したい場合は `ignore` を指定します。

実例が [`examples/`](examples/) に2つあります。エージェントに数量セルの
更新だけを許す Excel 用
([excel-quantity-update.policy.yaml](examples/excel-quantity-update.policy.yaml))と、
本文の書き換えだけを許してそれ以外を固定する Word 用
([word-body-rewrite.policy.yaml](examples/word-body-rewrite.policy.yaml))。
全体にコメントが付いており、実際のポリシーを掴む最短経路です。

### ポリシーの書き方: まず diff から

ポリシーの中身を当てずっぽうで書く必要はありません。許可したい編集を
実際に一度やってみて(手作業でも、エージェントに一度やらせてもよい)、
何が変わったかを見ます:

```bash
templategate diff --baseline plan.xlsx --candidate plan.edited.xlsx
```

すべての変更が、ポリシーのルールにそのまま書けるロケーションと属性名
付きで一覧されます。**編集の目的だったもの**だけを allow に書き、
残りは default deny に任せてください。なお、**正当な編集**に対して
`diff` を実行することは、使っている編集ツールが途中で何を壊すかを
知る方法でもあります。

### ポリシーの下書きを作らせる

diff を読んで「どの行がポリシーに入るべきか」を判断する部分こそ、経験が
必要なところです。`suggest` はその仕分けを代わりに行います。Baseline と、
**すでに自分の目で確認して問題ないと判断した**編集後のファイルを渡すと、
コメント付きのポリシーを書き出します:

```bash
templategate suggest \
  --baseline quote.xlsx \
  --candidate quote.edited.xlsx \
  --output quote.policy.yaml
```

すべての差分を3種類に仕分けます。**この区別こそが本質**です:

- **編集がしたこと** — 内容が変わったセルや段落。狭いセレクタで許可し、
  何を観測したかをコメントに残します。隣接するセルは1つの範囲にまとめ
  られるので、誰も読まない3行ではなく `見積書!D10:D12` になります。
- **保存がしたこと** — 数式のキャッシュ結果、グラフのキャッシュ、読み
  戻された列幅、既定フォント。これらも許可しますが、なぜ無害なのかを
  1つずつコメントで説明します。前述の巻き添えを、代わりに見分けて
  くれるということです。
- **どちらでも説明がつかないもの** — 数式が数値に置き換わった、画像が
  消えた、シートが削除された、パッケージパートが失われた。**これらは
  決して自動では許可されません。** サンプルの編集がそうしていたとしても
  です。下書きの冒頭に列挙され、1件ずつ利用者が判断します。

最後の原則には、はっきり書いておくべき帰結があります。**下書きの元にした
編集に本物の破壊が含まれていた場合、その下書きは元の編集を通しません。**
数式が上書きされた編集に対して実行すれば、冒頭にこう出ます —
`見積書!D16: formula replaced by a hardcoded value (=D14+D15 -> 1430000)`。
そしてポリシーはそれを許可しません。黙って許可する下書きなら、
**下書きが無いほうがましだからです。**

出力は出発点であって、完成品ではありません。読んで、許可するつもりの
なかったものを削り、自分の責任で固定してください。既存のポリシーを
育てたい場合は `--policy` で渡すと、追加候補が**コメントアウトされた
状態**で提案され、1つずつ採否を決められます。

### 実際の Excel で編集する場合

編集を Excel 本体で行う場合(人が操作する場合も、エージェントが COM 経由で
操作する場合も)、**正しく許可された編集であっても、触ったセル以外が
変わります**。Excel は保存のたびに依存する数式を再計算し、グラフの
キャッシュを更新するためです。つまり誰も編集していない箇所が正当に
変化します。対象セルだけを allow したポリシーは、まったく正しい編集を
FAIL させてしまいます。

実際のブックで数量セルを**1つだけ**編集したところ、変更は5件になりました。
その値自体、それに依存する数式2つの計算結果、配列数式の結果、そして
グラフが保持している系列データのキャッシュです。

対処のレシピ:

```yaml
allow:
  - selector: "Sales!B3:B5"        # 実際に編集するセル
    attributes: [value]
  - selector: "Sales!D3:D7"        # それに依存する数式の計算結果
    attributes: [value]
  - selector: "Sales!G3:G5"        # 配列数式の結果(見落としやすい)
    attributes: [value]
  - selector: "package#charts:*"   # 保存時に更新されるグラフのキャッシュ
    attributes: [charts]
protect:
  - selector: "*"
    attributes: [formula, format, merge, conditional_formatting,
                 data_validation, print_settings, header_footer, vba]
```

計算結果の範囲に `value` を広めに許可しても安全なのは、**`formula` を
protect したままにしている**からです。結果は動いてよいが、それを生む
数式そのものは動かしてはいけない、という指定になります。数式がリテラルで
上書きされれば `formula` 属性として従来どおり検出されます。

`package#charts:*` を許可すると、グラフ定義そのものへの意図的な変更は
通ってしまいます。ただしグラフの**存在**は守られます。グラフを削除すると
シートに紐づける drawing パートも消えるため、`drawings` が検出します。

この連鎖は、実のところ Excel 固有の話ではありません。**Baseline と
Candidate が別のツールで書かれている**ことから生じるものであり、
**どちら向きでも起こります**。

逆向き、つまり Excel が作ったブックをライブラリが編集する場合
(エージェントが実務の文書を触るときの典型はこちらです)、鏡像の現象が
起きます。openpyxl は再計算しないため、キャッシュされた計算結果を
更新するのではなく**破棄します**。依存セルは、次に Excel で開かれるまで
空として読み取られます。実測した例では、数量セル3つの編集で16件の変更が
出ました。編集そのもの、消えた数式結果7件、値と表示形式の両方が
書き換わった日付セル、幅の読み取りが変わった非表示列2つ、そして
削除されたブックの拡張ブロックです。

対処は同じレシピです。計算結果の範囲に `value` を許可し、`formula` は
protect したまま。安全な理由も同じで、**キャッシュされた答えは動いても
(消えても)よいが、それを生む数式は動かしてはいけない**からです。
なお、値だけでなくもう少し許可が必要になります。ライブラリが再現できない
日付セルの `format` や、非表示列の `layout` などです。

定常状態は静かです。Baseline と Candidate が同じツール由来であれば連鎖は
起きず、狭いポリシーがそのまま正解になります。

### 実際の Word で編集する場合

Word は定常状態では行儀よく振る舞います。Word で作られた文書を開いて
編集せずに保存しても、報告される変更はゼロです。問題になるのは、
ライブラリが生成したファイルを Word が引き取る**最初の保存**だけです。

この最初の保存は破損ではなく、文書の土台部分の**一度きりの作り直し**です。
Word は、あらゆる文書にあるべきものとして脚注・文末脚注のパートを新規作成し、
現在は書き出さない旧形式のパートを削除し、スタイル・箇条書き番号・設定・
Web設定の各パートを書き直して組み込みスタイルを自前のIDに張り替え、
本文中の画像マークアップに独自の識別子を打ち直し、ヘッダー・フッターを
改名後のスタイルに張り替えます。

これらは実在するパートに対する実際の変更です。だからこそ黙殺せずに報告
します — スタイルの全面的な書き換えを許容してよいかを判断できるのは
人間だけだからです。実測した例では、最初の保存で上記カテゴリにまたがる
10件の変更が出ました。ただし**これを固定のリストとして扱わないでください**。
Word が書き出す組み込みスタイル名はローカライズされるため、
バージョンとロケールによって実際の顔ぶれは変わります。

**再ベースライン化してください。** 文書を Word で一度保存し、**その
ファイル自体**を Baseline として採用します。以降は Baseline と Candidate
の作成者が揃うため、定常状態の差分はちょうどゼロになります。

これが機能するかどうかは1点にかかっています。**Word が実際に書き出した
ファイルを採用すること。** 元のファイルをもう一度変換し直して Baseline を
作り直してはいけません。変換のたびに新しい識別子が打たれるため、同じ
元ファイルからの独立した2回の初回保存は、どちらも未編集であるにも
かかわらず互いに差分を持ちます。

再ベースライン化できない場合(Baseline が他者の管理する固定テンプレート
である場合など)は、既知のパートを明示的に許可します。以下は機械的に
決まるもので、そのまま許可して差し支えない部分です:

```yaml
allow:
  - selector: "package#parts:word/footnotes.xml"
    attributes: [parts]
  - selector: "package#parts:word/endnotes.xml"
    attributes: [parts]
  - selector: "package#parts:word/numbering.xml"
    attributes: [parts]
  - selector: "package#parts:word/settings.xml"
    attributes: [parts]
  - selector: "package#parts:word/webSettings.xml"
    attributes: [parts]
```

これは残差の全部ではありません。上で実測した例では、10件のうち5件が
これで解消します。残るのはスタイル関連のパート・ヘッダー/フッター・
画像マークアップで、**それぞれ利用者の判断が必要**です。いずれも
本物の破壊が紛れ込みうる場所だからです。またこのリストは環境依存です。
丸写しせず、**自分の `templategate diff` の出力から**作ってください。

リストを完成させる際の代償も知っておいてください。`word/styles.xml` を
加えると、**スタイル定義の改ざんを検出できなくなります**。スタイル経由で
全段落を4pt白文字にする手口は、そのパート**以外**を一切変更しないため、
許可ルールを書いた時点で黙って素通りします。再ベースライン化なら失うものは
ありません。だからそちらが推奨で、これは代替手段です。

### 旧形式の .xls ブック

Excel 97-2003 形式のブック(`.xls`)も、同じポリシー・セレクタ・レポートで
検査できます。バイナリ形式専用の読込部([xlrd](https://pypi.org/project/xlrd/))
が必要なため、追加オプションを付けてインストールします:

```bash
uv tool install 'templategate[xls]'    # または: pip install 'templategate[xls]'
templategate check --baseline estimate.xls --candidate estimate.edited.xls \
  --policy templategate.policy.yaml
```

追加オプションなしで `.xls` を渡すと、インストール方法を示して終了コード `2`
で止まります。中途半端に検査することはありません。

`.xlsx` と同じく正確に比較するもの: セル値、数式(ブック内のレコードから
復元。フィルダウンした共有数式と配列数式を含む)、セル書式、結合セル、
行の高さと列幅、非表示の行・列、シートの順序・表示状態・保護、ヘッダー
フッター、ページ設定、名前定義(印刷範囲を含む)、データの入力規則、
条件付き書式、メモ、ハイパーリンク、外部ブックへのリンク、VBA プロジェクト。

どちらの形式でも、前後とも「次のページ数に合わせて印刷」のシートでは拡大縮小率を
比べません。印刷に使われず、Excel が自動で書き換える値のためです。
プリンタードライバー固有の設定(給紙トレイ・両面印刷など)も比べません。

個別にではなく指紋(ハッシュ)で比較するもの: 画像・図形・テキストボックス、
埋め込みグラフ、ピボットテーブル、読込部が知らないすべてのレコード。どれかが
消えたり変わったりすれば FAIL になりますが、レポートは画像単位ではなく
シート単位(`package#drawings:Workbook#Sheet1/drawings`)で示します。画像ごとの
詳細が必要な場合は `.xlsx` を使ってください。

注意点:

- 対応するのは BIFF8(Excel 97 以降)のファイルです。Excel 95 以前の形式は
  受け付けません。`.xlsx` の拡張子を `.xls` に変えただけのファイルは、その旨を
  伝えて止まります。
- メモを編集すると、そのシートの描画レイヤーの変更も報告されます。Excel が
  メモのテキストボックスを描画レイヤーに保存するためです。
- 配列定数を含む数式とデータテーブルは指紋(ハッシュ)で比較します。変更は報告されますが、
  数式の文字列としては表示されません。
- グラフを含むブックを Excel で保存し直すと、何も編集していなくても、グラフと図形の指紋が
  変わることがあります。
- `.xls` とその `.xlsx` 版を比較すると `workbook#format`(`xls -> xlsx`)が
  報告されます。値と数式は両者で一致しますが、書式の表し方(パレット色と
  テーマ色など)が読込部ごとに異なることがあるため、Baseline と Candidate は
  同じ形式にそろえてください。

### モードの選択

```yaml
mode: normal_input    # review_only | normal_input | page_extension
```

- `normal_input`(既定)は位置で比較します。12番目の段落は12番目のまま
  であるべき、という前提です。違反はすべてエラーになります。
- `page_extension` は「増えることが前提」の Word 文書向けです。段落を
  内容で対応付けるため、1つ挿入しても以降の段落すべてが変更扱いには
  なりません。本当に移動したブロックは `moved` として報告されます。
  同じ「段落1つ削除」でも、`normal_input` が10件の違反を出すのに対し
  `page_extension` は1件です。
- `review_only` は違反を警告として報告し、終了コードは 0 になります。
  強制する前に「このポリシーなら何を捕まえるか」を確認する用途に向きます。
  ただし**開けない文書を通すことはできません**。

### ポリシーで指定できるもの

`templategate init` は、指定したターゲット用の雛形を属性・structural キー
込みで書き出します。現時点の一覧を見る最短の方法です。特に知っておく
価値があるもの:

- **パッケージパート** — `charts` / `comments` / `embedded` /
  `custom_xml` / `parts` / `links` は両形式共通。`pivot_tables` と
  `drawings`(図形・テキストボックス・グラフ枠)は **Excel 側**のもので、
  Word では相当するものが本文パート内にあり、後述の Word 属性が
  カバーします。`parts` はそれ以外すべてを受け止める包括カテゴリで、
  TemplateGate が名前を知らないパートも含みます(消失は既定で破損扱い)。
  `links` はリレーションシップの外部参照先を比較するので、
  **表示文字はそのままで飛び先URLだけ差し替えられたハイパーリンク**を
  捕まえられます。
- **Excel** — `layout`(行・列の非表示とサイズ)、`protection`
  (シート/ブックの保護)、`sheet_settings`(手動計算への切り替えや、
  Excel のエラーチェック警告(緑の三角)の抑制を含む)。`defined_names` は
  名前定義(ブックスコープ・シートスコープの両方)を対象とし、
  **参照先だけ別の範囲に付け替えられた名前**を捕まえます。
  その名前を使う数式は見た目が変わらないため、これがないと通ります。
- **Word** — `paragraph_format` / `field` / `bookmark` /
  `content_control` / `revision`(変更履歴)、および内容は残ったまま
  位置だけ変わったブロックを示す `moved`。さらに `markup` は、
  **他のどの属性でも説明がつかないブロック内のマークアップ**を受け止める
  最後の砦です。モデル化されていない文字スタイル、削除された脚注参照、
  外されたコメントアンカー、無効化されたフォームフィールドなどは
  これで捕まります。`tables` は Word の表に対する structural キーで、
  表の追加・削除、スタイルの変更、行列構成の変化、セル内容の書き換えを
  対象とします。

VBAプロジェクトは `package#` 配下ではなく、従来どおり `vba` セレクタ・
`vba` 属性で指定します。

指定できるロケーション:

```yaml
protect:
  - selector: "package#*"                              # すべてのパッケージパート
  - selector: "package#charts:*"                       # カテゴリ単位
  - selector: "package#charts:xl/charts/chart1.xml"    # 特定のパートのみ
  - selector: "package#links:https://example.com/x"    # 特定の外部参照先
  - selector: "Sheet1!1:10"                            # 行(layout用)
  - selector: "'Q1!Q4'!A1"                             # 下記参照
```

Word のコンテンツコントロールとテキストボックスは `sdt1` / `textbox1`。
セル内の入れ子表は親のロケーションを引き継ぐため、`r1c1` セルに入れ子に
なった表の最初のセルは `table1!r1c1!table1!r1c1` となります。

シート名に `'` `!` `#` が含まれる場合は、Excel と同じ流儀でクォートします。
`'Q1!Q4'!A1` は「Q1!Q4」というシートのセル A1 を指し、クォートなしの
`Q1!Q4` は「Q1」というシートのセル Q4 を意味します。クォートが必要なのは
これらの文字を含む名前のときだけです。

### 意味解析(semantic)は任意

ここまでの検査はすべて決定的で、オフラインで完結します。`semantic`
ブロックは「日付や期間に矛盾がないこと」のような、構造だけでは判断
できない項目を追加するためのものです。編集前後のテキストを、利用者が
指定したコマンドに渡します:

```yaml
semantic:
  mode: "off"           # off(既定)| review | gate
  provider: command
  command: "claude -p"  # 標準入力でプロンプトを受け、JSONを出力するCLI
  model: ""             # そのコマンドに $TEMPLATEGATE_MODEL として渡される
  checks:
    - "日付や期間に矛盾がないこと"
```

既定の `mode: off` では通信は一切発生しません。`review` は所見を警告
として報告し、PASS/FAIL を変えません。`gate` では fail 判定の所見が
実行全体を FAIL にします。コマンドは標準入力でプロンプトを受け取り、
`{check, verdict, message}`(verdict は `pass` / `fail` / `warning`)の
JSON 配列を出力します。したがってモデルもベンダーも自由に選べ、
TemplateGate は何も固定しません。`off` 以外のモードでコマンドが未設定の
場合は、黙って検査を飛ばすのではなく設定エラーとして報告されます。

### レポートの読み方

レポートは「何が変わったか」を名指しします。書式の違反は「書式が変わった」
ではなく `font.bold True -> False` のように表示されます。1箇所の編集で
以降がすべてずれた場合、テキスト/Markdown レポートは連鎖分を1行に
まとめます(例: `p4..p11: content shifted because 1 paragraph removed at p3`)。
JSON レポートは常に個々の変更をすべて保持し、`group` フィールドで
関連付けます。

`check` や `diff` に `--lang ja` を付けると(あるいはジョブ全体で一度だけ
`TEMPLATEGATE_LANG=ja` を設定すると)、テキスト/Markdown レポートを日本語で
読めます。書ける相手は文書を出荷してよいか決める人で、README.ja.md と同じ
事務文書 です・ます調です。`--lang` は環境変数より優先されるので、ジョブ全体が
依存する環境変数を外さなくても、その回だけ他の人にも読める形にできます。
JSON レポートは動きません。`--lang` に何を指定しても、エージェントや CI が
読む契約として常に英語のままです。

### 変更箇所を文書の上で見る

レポートは「何が」変わったかを示し、確認用の写しは「どこが」変わったかを
示します。`review` は変更後の文書を同じ形式のまま書き出し、変更箇所に印を
付けて一覧を添えます。承認する人は Excel や Word でそのまま開けます。

```bash
templategate review --baseline plan.xlsx --candidate plan.edited.xlsx --lang ja
# -> plan.edited_修正点.xlsx
templategate review --baseline contract.docx --candidate contract.edited.docx
# -> contract.edited_changes.docx
```

- **Excel:** 変更されたセルに印を付け、変更前と変更後の値をメモに書きます。
  先頭に `修正点一覧` シート(英語では `TemplateGate changes`)を追加し、
  すべての変更をセルへのリンク付きで一覧にします。数式は同じで計算結果だけが
  変わった値は、修正とは分けて一覧の後半に載せ、別の色で印を付けます。
  一覧の上には、セルの数を明細の件数と分けて 1 行で示し(値と数式の両方が
  変わったセルは、セル 1 個・明細 2 件)、次の 4 つの事実を数えて並べます。
  数式がなくなったセル、数式が変わったセル、エラー値になったセル、削除された
  シートです。該当する行は一覧で薄い黄色にします。いずれもファイルにある
  事実の件数で、修正の良し悪しの判定ではありません。見出し行が 1 行だけで、
  上の見出しと左の項目名がそれぞれ 1 つに決まり、どちらも重複せず、修正されて
  もいない場合に限り、場所の欄にそのセルの呼び名も書きます(`見積!B2` /
  `管路A / 数量`)。決まらないときは、別の行を指してしまわないよう番地だけに
  します。
- **Word:** 段落を変更前と対応付け、違う語だけに印を付けます。追加された語は
  変更後の文書の文字そのものに、削除された語は元の位置に取り消し線付きで
  戻します。書式やページ設定も含めた全変更の一覧を先頭のページに付けます。
  一覧で「本文に印がある変更」と書くのは、本文の段落や表のセルに実際に印を
  付けたことを確かめられた文字の変更だけです。それ以外はすべて「本文の印を
  確認できていない変更」として一覧の先頭に載せ、件数も分けて数えます。
  蛍光ペンだけを追っても、すべてを見たことにはならないためです。この中には、
  印を付けない変更(書式、ヘッダー・フッター、ページ設定、画像、テキスト
  ボックス、数式)のほか、印は付いていても一覧の行と対応を確かめられない変更
  (移動した段落、追加された表のセル、複数の段落を含むセル)も入ります。
  見出しは後者に印がないとは言っていません。変更された
  文章の中で数字が違っているときは、補足欄にその数字を書きます
  (`数字の違い: 30 → 45`)。漢数字や言葉で書かれた数は対象外です。

印の付け方は `--mark` で選べます。もともと赤文字の多いテンプレートでは、
赤文字の印が紛れてしまうためです。

| `--mark` | Excel | Word |
|---|---|---|
| `fill`(既定) | セルを塗る | 語に蛍光ペン |
| `font` | セルの文字色を変える | 語に色と下線 |
| `border` | セルを枠で囲む | 語を枠で囲む |
| `tracked` | なし | Word の変更履歴(承諾・元に戻すが可能) |
| `none` | 印なし、一覧シートのみ | 印なし、一覧のみ |

`fill`・`font`・`border` の色は、短い候補の中から文書でまだ使われていない
ものを自動で選びます。変更前・変更後のファイルは読むだけで、写しは別の
新しいファイルです。どちらかの入力や既存のファイルを上書きすることは
ありません(既存ファイルは `--force` で上書き)。Excel の写しは openpyxl で
書き直すため、グラフや図形など openpyxl が書き戻せない部分は抜けることが
あります。写しは確認用で、納品用ではありません。何が抜けたかは推測ではなく、
保存した写しを実際に調べて確かめます。抜けがあれば、一覧シートの末尾に
シートと種類ごとに 1 行ずつ書き、先頭の `G2` セルからそこへリンクを張り、
コマンドも同じ行を表示します。これは写しだけの話で、変更後のファイルには
一切書き込みません。抜けたものを写しに戻すこともしません。抜けがなければ
何も表示しません。数えるのはシートと種類ごとの個数なので、残ってはいる
ものの openpyxl の描き方で見た目が変わったグラフは報告されません。
プリンター設定、サムネイル、ユーザー設定のプロパティは数えません。読み取れ
ない描画パーツは、中の図形を数えずに 1 個として数えます。

ほかのブックへのリンクは、そのまま写しに引き継ぎます。相対パスで保存された
リンクは写しのある場所が基準になるので、`--output` で別のフォルダに出すと、
リンク先もそちらに変わります。OLE リンクを参照するセルは、写しでは `#REF!`
と表示されることがあります。

その他のコマンド:

```bash
templategate diff --baseline a.xlsx --candidate b.xlsx   # ポリシーなしで全変更を一覧
templategate review --baseline a.xlsx --candidate b.xlsx # 変更箇所に印を付けた b の写しを出力
templategate snapshot file.docx                           # 構造スナップショットをJSON出力
```

## ポリシーなしで使う: 宣言してから検証する

先にポリシーを書くのが最も強い構成ですが、一回きりの依頼にはたいてい
ポリシーがありません。その場合は、エージェントが編集の**前に**意図を書き出し、
`verify` がその内容どおりかを判定します。

```bash
# 1. 編集前: 宣言を検査し、ダイジェストを出力
templategate declare --baseline plan.xlsx --declaration task.declaration.yaml

# 2. エージェントが「コピー」を編集

# 3. 結果を検証
templategate verify --baseline plan.xlsx --candidate plan.edited.xlsx \
    --declaration task.declaration.yaml [--policy human.policy.yaml] [--pin sha256:…]
```

宣言の例([examples/excel-quantity-update.declaration.yaml](examples/excel-quantity-update.declaration.yaml)):

```yaml
version: 1
task: |
  計画表の数量を更新してください。管路Aの数量を120、管路Bを300に。
target: excel

allow:                    # 最小限の許可。ここにない変更はすべて拒否
  - selector: "計画表!B4:B5"
    attributes: [value]
    kind: edit            # 使われなければ「作業漏れ」として FAIL
    reason: "依頼にある2つの数量"

require:                  # 編集後の文書が満たすべき事実
  - id: qty-a
    at: "計画表!B4"
    equals: 120
    evidence: {source: task, quote: "管路Aの数量を120"}
  - id: qty-b
    at: "計画表!B5"
    equals: 300
    evidence: {source: task, quote: "管路Bを300"}
  - id: total-formula
    at: "計画表!D8"
    attribute: formula
    from: {source: baseline, at: "計画表!D8"}

review: []                # 機械的に確かめられない義務。1件でもあれば人の確認が必要
```

`verify` は次の4点を、すべて決定的に判定します。

| 問い | 方法 |
| --- | --- |
| ほかの場所が変わっていないか | 宣言を厳格なポリシーに変換し、`check` と同じデフォルト拒否の評価にかけます。宣言では `review_only`、構造カテゴリの `ignore`、`*`、`attributes` の省略は書けません |
| 作業は行われたか | `require` がすべて成り立ち、`kind: edit` の許可がすべて使われていること。手を付けていないコピーは FAIL です |
| 値の出どころはどこか | `from` は資料の文書から値を読みます。`equals` / `contains` には、依頼文か資料にそのまま現れ、かつその値を含む引用が必要です |
| 人間の決めたことに反していないか | `--policy` を付けると、従来の `check` もそのまま実行され、両方の合格が必要です。宣言はポリシーを狭めることしかできません |

| 終了コード | status | 意味 |
| --- | --- | --- |
| 0 | `pass` | 上のすべてが成り立つ。その重みは `assurance`(`self` か `pinned`)が示します |
| 1 | `fail` | 違反、満たされない要件、使われなかった edit 許可、ポリシー検査の不合格、破損した文書、一致しないピン |
| 3 | `review` | 不合格はないが確かめられないものがある: 根拠のない値、読めない資料(PDF)、`review` の項目、`require` が空、どの `require` にも挙がっていないセルや段落の変更、宣言だけが許可している内容以外の変更(書式・画像・グラフ・シート) |
| 2 | — | 実行できなかった: 宣言の誤り、パスの誤り |

エージェントが自分で書いた許可が示すのは「その変更を意図した」ことであり、
「正しい」ことではありません。そのため、値・数式・テキストの変更にはその
場所を指す `require` が1つずつ必要です。事実として書けない変更(書式、画像、
グラフ、構造)が合格になるのは、`--policy` で渡した人間のポリシーがそれを
許可している場合だけです。

`review` は合格ではなく、合格に変えるフラグもありません。ピンでも変わりません。
ピンが示すのは「宣言が先にあり、変わっていない」ことで、確かめていない事実が
正しいことではないからです。

**セルフチェックとピン。** `declare` は、宣言・ベースライン・すべての資料
ファイルから計算した `sha256:…` を出力します。ホストがこのダイジェストを
エージェントの書き込めない場所に保存し、`--pin` で渡すと `assurance: pinned`
になります。規則が編集より前に確定していた、という意味です。ピンがなければ
`assurance: self` で、テキストレポートの見出しは `SELF-CHECK PASS` になります。
それでも巻き添えの破損、作業漏れ、根拠のない値は検出できます。検出できないのは、
エージェントが依頼を読み違えて、誤った内容を宣言した場合です。

**複数ファイル。** 共通の宣言を1つと、全ファイルを列挙したマニフェストを用意します。

```yaml
version: 1
declaration: shared.declaration.yaml
cover: {dir: in, pattern: "*.xlsx"}   # 一致するファイルはすべて items に必要
items:
  - {baseline: in/a.xlsx, candidate: out/a.xlsx}
  - {baseline: in/b.xlsx, candidate: out/b.xlsx,
     declaration: b.declaration.yaml, reason: "7行目が1行多い"}
  - {baseline: in/c.xlsx, candidate: out/c.xlsx,
     unchanged: true, reason: "すでに最新"}
```

```bash
templategate declare --batch manifest.yaml
templategate verify  --batch manifest.yaml
```

スキップはありません。例外は「専用の宣言」か `unchanged`(差分ゼロであることを
検証)のどちらかで、`reason` が必須です。例外は合否にかかわらずレポートに
列挙されます。候補ファイルがなければその項目は FAIL、`cover` に一致するのに
列挙されていないファイルがあればバッチ全体が FAIL です。バッチの結果は、最も
悪い項目の結果になります。

この設計の理由は [docs/agent-verification.md](docs/agent-verification.md)
(英語)にまとめています。

## どの編集ツールが使えるか

**検出という意味では、すべて使えます。** ゲートが判定するのはファイルで
あってエディタではないため、非対応のツールというものはありません。違うのは
**各ツールがどれだけ巻き添えを残すか**、つまり正しい編集を通すために
ポリシーをどれだけ広げる必要があるか、です。

2026-07-31 実測。Excel で作成した1つのブック(キャッシュ付き数式・非表示列・
社印画像・和暦形式の日付・テーマ色)と、Word で作成した1つの文書を開いて、
**一切編集せずに**保存し直した結果:

| ツール | バージョン | 変更数 | 何が起きたか |
|---|---|---|---|
| Excel / Word(COM経由。xlwings 含む) | Office 16 | 0 | Word→Word は完全に無音。Excel は再計算できるキャッシュを更新 |
| python-docx | 1.2.0 | 0 | Word 作成の文書に対して無音 |
| openpyxl | 3.1.5 | 13 | 数式のキャッシュ結果11件を破棄。非表示列の幅。ブックの拡張ブロック |
| ExcelJS | 4.4.0 | 17 | 12セルの縦位置揃えとテーマ文字色。和暦の日付書式が素のシリアル値に |
| SheetJS (`xlsx`) | 0.18.5 | 49 | 38セルの罫線・塗り・フォント・配置。画像。テーマとメタデータのパート |
| pandas + XlsxWriter | 3.0.5 / 3.2.9 | 113 | 編集ではなく**新規作成**(下記) |

表について2点。**openpyxl には Pillow が必要です** — 入れていないと画像を
保持せずに削除します。必ず一緒に入れてください。また **python-docx の 0 は
この文書での結果**です。過去の調査ではコメントと VBA を落とすことが
分かっており、この文書はそれらを含んでいませんでした。

**pandas と XlsxWriter は編集ツールではなく作成ツールです。** XlsxWriter は
既存ブックを開くことすらできず、ファイルに「書く」とは置き換えることです。
上の113件は不具合ではなく、「DataFrame からファイルを書き直す」の意味その
ものです。数式・画像・結合・書式が消えるのは、そもそも読んでいないから
です。この場合、**そのツール自身の最初の出力を Baseline にし直すのが
本来の手順**であり、回避策ではありません。

### 巻き込まれないために

この種の破壊は決定的です。同じライブラリで同じファイルを扱えば、毎回同じ
ものが欠けます。**リトライしても意味がありません。** 有効なのは次の3つ:

- **より豊かなエディタを使う。** グラフ・図形・本格的な書式を持つ文書には、
  それらを理解できるツールが必要です。実機の Excel / Word を COM 経由で
  動かす方法(xlwings など)は、元の文書をより多く保持できる傾向があります。
  ただし Office のインストールが前提になります。
- **パッケージを直接編集する。** 値だけの変更なら、`.xlsx` の zip 内の
  該当 XML パートだけを書き換えれば、構造上それ以外には触れません。
- **直せる範囲は実機 Office に直させる。** ライブラリが壊したブックを
  Excel で開いて保存すると、再計算できるキャッシュ結果は復元されます。
  上の実測では openpyxl の13件が2件まで減りました。ただし残った2件は
  **非表示列の幅と失われた拡張ブロック**で、どちらも再計算では戻せません。
  **再保存は再計算であって、復活ではありません。** 実際に消された
  ものは消えたままです。

## FAILしたとき

TemplateGate は文書に一切書き込みません。自動修復モードは存在せず、
今後も追加しません — **検査対象を編集できるツールは、二重に信用しなければ
ならない**からです。復旧はあえてツールの外側に置かれており、必要なものは
すでに手元にあります。

**Baseline がバックアップそのものです。** Baseline は手つかずの原本であり、
FAIL した候補は使い捨てのファイルにすぎません。手順:

1. 違反を読む。何がどこで壊れたかが書かれています。
2. 候補は捨てる。修正しようとしない、そして何より**保存し直さない** —
   1回目の保存でパートを落としたものは、2回目でもっと落とします。
3. Baseline をもう一度コピーしてやり直す。その際、違反レポートを
   そのままエージェントへフィードバックとして渡します
   (JSONレポートはそのまま入力できるように作られています)。
4. 同じ違反が2回続くなら、そのツールではそのパートを保持できません。
   **ポリシーではなく手段を変えてください。**

CI では Baseline が Git 履歴に残るため、コミットごとに世代バックアップが
積み上がり、最後に PASS したバージョンといつでも比較できます。

**FAIL を通すためにポリシーを緩めてはいけません。** それは検出できた
エラーを、黙って通るエラーに変える行為であり、このツールが防ごうとして
いるものそのものです。

## Python API

```python
import templategate

result = templategate.check("baseline.xlsx", "candidate.xlsx", "policy.yaml")
if not result.passed:
    for v in result.violations:
        print(v.change.location, v.change.attribute, v.message)

# 変更箇所に印を付けた写しを出力(上の review を参照)
copy = templategate.review_copy("baseline.xlsx", "candidate.xlsx",
                                lang="ja", mark="fill")
print(copy.path, len(copy.changes))

# ポリシーなし: 編集前に宣言し、編集後に検証
sealed = templategate.declare("baseline.xlsx", "task.declaration.yaml")
print(sealed.digest)                       # エージェントの手の届かない場所に保存
outcome = templategate.verify("baseline.xlsx", "candidate.xlsx",
                              "task.declaration.yaml",
                              policy=None, pin=sealed.digest)
print(outcome.status, outcome.assurance)   # pass | fail | review, self | pinned
```

## AIエージェント向け

`plugins/templategate/skills/` に Agent Skill が2つ入っています。

- `office-document-regression` — 「原本をコピー → 依頼と資料から宣言を書く →
  `templategate declare` → コピーを編集 → `templategate verify` → 結果を
  ありのまま報告(セルフチェック / ピン留め済みの合格 / 要確認 / 不合格)」
  という安全な作業手順をエージェントに教えます。人間のポリシーがあれば必ず
  `--policy` で渡します。**FAILを通すためにポリシーを書き換えることも、編集後に
  宣言を書き直すことも絶対にしません。** Office 文書の編集を頼むと**自動で
  発火**します。`verify` のない古い CLI では、人間のポリシーに対する
  `templategate check` に切り替えます。
- `show-office-changes` — 変更箇所に印を付け、修正点の一覧を付けた
  確認用の写しを作ります。「修正点を出して」のように**頼んだときだけ**動き
  (Claude Code では `/templategate:show-office-changes` でも呼べます)、
  編集のたびに勝手に作ることはありません。

形式はオープンな [Agent Skills](https://agentskills.io/specification) 規格
(`SKILL.md` と、チェックが FAIL したときだけ読む詳細の `references/`)で、
Claude Code・Codex・ChatGPT / ChatGPT Work のほか、対応エージェントが
増え続けています(Gemini CLI、Cursor、GitHub Copilot など)。frontmatter の
`description` が引き金になるので、プロンプトや `AGENTS.md` への記述は不要です。
スキルは `templategate` CLI を実行するので、パッケージも入れておいてください
(`pip install templategate==0.4.3`、Python 3.10 以上。旧形式の `.xls` には
`templategate[xls]==0.4.3`。バージョンは `pyproject.toml` の version です)。
この版以上であれば動作します。スキルが自分でパッケージを入れることはありません。
CLI が見つからない、または古ければ作業を止め、プラグインのリリース版に合わせた
`pip install templategate==<バージョン>` を実行するよう案内します。

**プラグインが実行するもの・送るもの。** 2つのスキルは、指定されたファイルに
対してローカルの `templategate` CLI を実行し、結果をその横に書き出すだけです。
既定の `semantic: off` ではどこにもデータを送らず、外部サービスも呼びません
(ユーザー自身が設定した `semantic` モードは、そのコマンドを実行します。
[プライバシー](#プライバシー)参照)。ネットワークを使うのは、
ユーザーが自分で実行する `pip install` が PyPI(`pypi.org`、
`files.pythonhosted.org`)からパッケージを取得するときだけです。
[プライバシー](#プライバシー)を参照してください。

プロンプトの例:

1. 「この Excel の見積書の数量を `order.xlsx` に合わせて更新して、ほかが変わっていないか確認して」
2. 「この Word の契約書テンプレートに日付を記入して、`contract.policy.yaml` で検証して」
3. 「この2つの Word 文書で何が変わったか見せて」

`plugins/templategate/` は Claude Code(`.claude-plugin/plugin.json`)と
Codex(`.codex-plugin/plugin.json`)両方のプラグインです。
どちらのマニフェストも同じ `skills/` を指すので、スキルの実体は
1つだけです。プラグインとして入れるか、スキルフォルダをコピーするかの
**どちらか一方**にしてください。両方だと同じスキルが2つ見えます。

- **Claude Code** — このリポジトリはプラグインのマーケットプレイスも
  兼ねています。追加してプラグインを入れます:

  ```text
  /plugin marketplace add kousunh/TemplateGate
  /plugin install templategate@templategate
  ```

  更新するときは次の2つを実行し、Claude Code を再起動します:

  ```bash
  claude plugin marketplace update templategate
  claude plugin update templategate@templategate
  ```

  プラグインを使わずに同梱したい場合は、このリポジトリを取得して
  プロジェクトの `.claude/skills/`(全プロジェクトで使うなら
  `~/.claude/skills/`)へコピーします:

  ```bash
  git clone https://github.com/kousunh/TemplateGate.git
  mkdir -p <プロジェクト>/.claude/skills
  cp -r TemplateGate/plugins/templategate/skills/* <プロジェクト>/.claude/skills/
  ```

- **Codex** — このリポジトリには、このプラグインを載せた Codex 用
  マーケットプレイス(`.agents/plugins/marketplace.json`)があります。
  プラグインを使わない場合は、プロジェクトの `.agents/skills/`(作業
  ディレクトリからリポジトリルートまで自動走査されます。全プロジェクトで
  使うなら `~/.agents/skills/`)へコピーします:

  ```bash
  mkdir -p <プロジェクト>/.agents/skills
  cp -r TemplateGate/plugins/templategate/skills/* <プロジェクト>/.agents/skills/
  ```

- **ChatGPT / ChatGPT Work** — Skills 機能からスキルフォルダを追加します。
  ワークスペース管理者はチーム全体に共有できます。

- **その他のスキル対応エージェント** — [`skills`](https://github.com/vercel-labs/skills)
  CLI がこのリポジトリのスキルを見つけ、各エージェントの
  スキル用ディレクトリへコピーします(全プロジェクト用は `-g`、
  エージェントの指定は `-a <agent>`):

  ```bash
  npx skills add kousunh/TemplateGate
  ```

  または、各ツールのスキルのドキュメントが示す場所へディレクトリを
  コピーしてください。

いちばん強い配り方は、**文書リポジトリ自体に**ベースライン・ポリシーと
並べてスキルをコミットしておくことです:

```bash
mkdir -p <文書リポジトリ>/.agents/skills
cp -r TemplateGate/plugins/templategate/skills/* <文書リポジトリ>/.agents/skills/
```

`.agents/skills/` はベンダー中立の置き場所です。そのリポジトリを
スキル対応エージェントで開いた人は、最初のプロンプトから安全な編集
ワークフローで作業することになります — マシンごとの導入は不要で、
ルールが守るべき文書と一緒に移動します。

プラグインディレクトリ(Claude・OpenAI)への掲載準備は
[docs/plugin-submission.md](docs/plugin-submission.md) にまとめています。

## GitHub Action

`action.yml` は `action/` サブディレクトリにあるため、`uses:` のパスにも
`/action` を含めます。TemplateGate 本体はランナーが自動で取得するので、
利用者側は**自分のリポジトリ**をチェックアウトするだけで構いません
(検査対象の文書とポリシーをディスク上に置くため)。

```yaml
- uses: actions/checkout@v4
- uses: actions/setup-python@v5
  with:
    python-version: "3.12"
- uses: kousunh/TemplateGate/action@v1
  with:
    baseline: docs/plan_baseline.xlsx
    candidate: docs/plan.xlsx
    policy: .templategate/plan.policy.yaml
```

検査がFAILするとジョブも失敗します。レポートは成否にかかわらず
ジョブサマリーに出力されます。出力は `passed`(`true` / `false`)と
`report-path` の2つ。ジョブを失敗させずに出力だけ読みたい場合は、
ステップに `continue-on-error: true` を付けてください。

`@v1` は最新の**公開済み**リリースに追従する可変タグです。PyPI への
アップロードが成功した後、publish ワークフローがリリース対象のコミットへ
このタグを強制的に移動させます。したがって `main` の先端ではなく、PyPI が
配布しているものを指します。リリースとリリースの間は `main` より後ろに
なることがあり、タグを動かした変更がまだリリースされていない時期は、
逆に最新のバージョンタグより少し先に出ることもあります。監査対象のCIでは、
他のサードパーティActionと同様に、完全なコミットSHAへの固定
(`kousunh/TemplateGate/action@<sha>`)を推奨します。

## TemplateGate がやらないこと

- 編集・変換・自動修復([FAILしたとき](#failしたとき)を参照)
- 個別にモデル化されていないパート内部の変更は、「そのパートが変わった」
  としか報告されません(`word/header1.xml` が変更されたことは分かりますが、
  どのランが白文字になったかまでは分かりません)
- 別のOfficeアプリで保存し直した際の差分の正規化(Round-trip)
- PDF・見た目のリグレッション検査
- クラウドへのアップロード(semantic `off` なら通信ゼロ)

## プライバシー

TemplateGate はすべてお使いのマシン上で動きます。データを収集せず、
テレメトリもなく、アカウントも不要で、外部サービスを呼びません。渡された
文書を読み、頼まれたファイル(編集したコピー・レポート・確認用の写し)だけを
書き出します。`semantic.mode: off`(既定)では通信を一切行いません。
ほかの semantic モードは、ユーザー自身が設定したコマンドを実行するだけです
([意味解析(semantic)は任意](#意味解析semanticは任意)と
[SECURITY.md](SECURITY.md) を参照)。Claude Code・Codex 用プラグインも
これに何も加えません。スキルは同じローカル CLI を実行するだけで、何も
送りません。ネットワークを使うのは、ユーザーが自分で PyPI から
パッケージを入れるときだけです。

## ライセンス

MIT。[LICENSE](LICENSE) を参照。

TemplateGate は独立したオープンソースプロジェクトであり、Microsoft とは
無関係です。「Microsoft」「Office」「Excel」「Word」は Microsoft Corporation の
商標であり、本プロジェクトではファイル形式の識別のためにのみ言及しています。
