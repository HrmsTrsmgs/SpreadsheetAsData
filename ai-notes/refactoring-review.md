# 全体精査と改善候補

現在の対応状況は各項目の「状態」を参照する。再現・原因・提案は原則として精査時点の記録であり、解決後の実装仕様ではない。

## 2026-12-02のリファクタリング実施計画

基準は [コミット `10dd13c`](https://github.com/HrmsTrsmgs/SpreadsheetAsData/commit/10dd13c2479c9928a7f5e3f7d16e0673912c4ca9)。同じ154ファイル・22,219行の2回の精査で確認した115件を、コミット候補70件と仕様判断7件にまとめた。作業の内容、元の指摘番号、完了条件、進捗は [GitHub Project](https://github.com/users/HrmsTrsmgs/projects/1) の各項目を参照する。表の番号は作業単位を表す。Rubyの全体計画は [Issue #13](https://github.com/HrmsTrsmgs/SpreadsheetAsData/issues/13) を参照する。

| 段階 | 件数 | 完了に向けた進め方 |
| --- | ---: | --- |
| 1　回帰テストと挙動修正 | 18 | 再計算属性・生成型・範囲・欠落条件の検出漏れを解消する。1904方式の日付、引用された外部シート、MSBuildのリンク先・生成物の取り違えは固有の回帰テストで検証する。 |
| 2　テストの共通準備と検証 | 15 | 元の入力・操作順・期待値を照合し、準備を共用する。各ケースの条件は本文に残す。 |
| 3　C#の責務分離と開発・配布 | 26 | 先行する回帰修正の結果を踏まえて重複と責務を整理する。パッケージは成果物と利用側のビルドを検証する。 |
| 4　Rubyの既存計画と合わせて実施 | 11 | 既存のRuby版計画に沿って順序を調整する。コピーの所有と後始末を整え、保存・再読込は隔離コピーで検証する。 |
| 5　仕様判断。関連修正に先立ち並行して進める | 7 | 合意した規則、理由、期待する具体例を記録し、実装の要否を決める。 |

**段階1の作業項目**　[01](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922191)、[03](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922217)、[04](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922231)、[05](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922238)、[06](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922252)、[07](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922265)、[08](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922277)、[21](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922449)、[22](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922458)、[23](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922467)、[24](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922477)、[57](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922919)、[61](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922950)、[62](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922961)、[63](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922968)、[64](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922977)、[65](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922991)、[66](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923014)

**段階2の作業項目**　[02](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922206)、[09](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922306)、[10](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922314)、[11](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922327)、[12](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922336)、[13](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922341)、[14](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922345)、[15](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922349)、[16](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922358)、[17](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922388)、[18](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922407)、[19](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922423)、[20](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922436)、[25](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922500)、[49](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922804)

**段階3の作業項目**　[30](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922557)、[31](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922569)、[32](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922583)、[33](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922602)、[34](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922615)、[35](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922630)、[36](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922642)、[37](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922655)、[38](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922668)、[39](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922678)、[40](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922689)、[41](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922706)、[42](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922711)、[43](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922723)、[44](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922727)、[50](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922819)、[51](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922834)、[52](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922845)、[53](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922856)、[54](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922868)、[55](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922877)、[56](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922887)、[59](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922925)、[60](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922939)、[68](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923027)、[69](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923039)

**段階4の作業項目**　[26](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922519)、[27](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922530)、[28](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922539)、[29](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922550)、[45](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922735)、[46](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922748)、[47](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922769)、[48](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325922783)、[58](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325910807)、[67](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325909702)、[70](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325910000)

**段階5の作業項目**　[71](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923048)、[72](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923061)、[73](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923071)、[74](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923085)、[75](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923092)、[76](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325923109)、[77](https://github.com/users/HrmsTrsmgs/projects/1?pane=issue&itemId=325909574)

表内の順序を基本とし、次の作業は先行する検証・修正の後に扱う。番号は `先行 → 後続` の順。

- テストと生成コードの検証：03 → 19・39・42、07 → 36、12 → 14・33、13 → 32、15 → 35、16・17 → 18、21 → 64、22 → 23・24・65・66。
- 製品・開発手順：06 → 30、57 → 34、61 → 31、62 → 33、63 → 40、65・66 → 37、68 → 52。
- Ruby：26 → 27・28・29、29 → 45・46、28・67 → 48。
- 仕様判断：71は43、72は35、73は39、75・76は30、77はRubyの保存変更に先立ち必要な契約を確認する。仕様が変わる場合は独立した回帰テストを置く。

着手時に同じ指摘が最新の対象ブランチで残っているか確認する。55は [PR #31](https://github.com/HrmsTrsmgs/SpreadsheetAsData/pull/31) の取り込み範囲と照合する。挙動や診断を変更する作業では固有の回帰テストでRed・Greenを確認する。挙動を維持する作業では該当テストと代表の接続経路を確認する。取り込みを確認した作業からProjectで完了にする。

### 複数の作業をまとめるときの検討候補

- 16・17・19は、生成・コンパイル、Excel編集、構文検査の補助をそれぞれ扱う。既存補助の呼び出しを照合し、同じ補助の変更を共有する範囲を同じ作業として進められるか検討する。
- 49・50・54・55は、既存規約に沿う設定・文書・書式の変更を扱う。代表の差分で適用範囲を確認し、動作を変える修正と検証結果を独立して追える単位にする。
- 57・61・65・66のように失敗条件や影響する経路が異なる修正は、同じ期間に進める場合も、どの回帰テストでどの修正を確認したかをコミットごとに追えるようにする。
- 同じ理由・共通の検証で一緒に扱える場合は、変更をまとめる単位と順序を着手前に決める。複数の作業を一つのPRで取り込む場合は、該当する全Project項目にそのPRを関連付ける。

## 2026-11-25の全体リファクタリング

C#本体・コード生成・テスト・MSBuildと開発スクリプト・旧Ruby版を対象とした。差分の基準はF8修正 `15eb057`。検証結果は `55fb88f` の当時の開発再開メモ、取り込みは [PR #12](https://github.com/HrmsTrsmgs/SpreadsheetAsData/pull/12) を参照する。

| 対象 | 共通化した判断・残した境界 |
| --- | --- |
| ブック・シート・型付きテーブル | 定義名の解決結果を記憶する手順は共有し、キャッシュの所有者は分けた。`Read` と `Replace` は同じ対応先を解決し、セル値の読み書きは別々に行う。テーブルの各行は検証に使った列対応を再利用する。 |
| コード生成 | 診断対象の列挙と識別子の文字判定を分離した。定義名を生成する順序、複数の無効名の診断を返す順序をそれぞれテストした。識別子の許可範囲自体は変えていない。 |
| ビルド・テスト | MSBuildの生成先と生成済み項目、PowerShellの `dotnet` 終了コード確認を共有した。テストでは重複する準備と行データ型をまとめ、入力条件と期待値は各ケースに残した。 |
| Ruby | 関連パートの探索とセル取得を単一化し、範囲の行は全行番号を展開せず実在行から昇順・重複なしで選ぶ。テストで開いたすべてのブックを後始末する。 |

**別件として残した挙動:** 修正すると外部動作が変わるため、次の例は実装を変更せずに残した。

* Rubyの `RangeName.new('Z1:AA2').to_s` は `AA1:Z2` を返す。列名を文字列順で比較しているためで、通常の列順に沿う期待を [pendingの例](../ruby/spec/range_name_spec.rb) にした。
* 生成名診断は冒頭の `U+203F`（連結用句読点）と `U+200C`（書式文字）を受理する。Roslynでは両方とも先頭に使えず、途中には使える。先頭と後続を区別する2例を [F8の既存Theory](../CSharp/SpreadsheetAsData.CodeGenerationのテスト/コード生成診断のテスト.cs) にSkipで追加した。

## 2026-10-23の精査

調査の基準は `3db7f51`。以下は改善候補の記録であり、仕様変更や修正方針の承認ではない。

### 確認範囲と限界

* C#ランタイム、コード生成、MSBuild連携、Rubyライブラリ、開発・公開スクリプトの製品ソースを確認した。関連テスト、設定、README、設計・型付き読み書き・ロードマップ・テストデータ文書も参照した。
* 観点は、読み書きの正しさ、例外時の状態、保存とリソース寿命、生成コードの利用条件、入力検証、破壊的操作、重複・責務・可読性、性能、テストの検出力、文書と公開手順。
* 全テスト本文の全行、全Excelバイナリの内容、全OS・全Visual Studioの実操作まで検証したという意味ではない。Excel/Visual Studio画面の手動確認、性能測定、新たなNuGet公開は行っていない。
* 再現用コードと結果は、手元の `_ai-work-files/SpreadsheetAsData/review-20261023/` を参照。検証は既存ファイルのコピーかメモリ上の出力を使った。元データの変更や恒久的な回帰テストの追加は行っていない。
* 以下の「確認済み」は実行結果または明示したコード上の事実。「提案」は未採用。「要判断」は外部契約がまだ確定していない事項である。

### 優先する不具合・保証不足

P1はデータ・ファイルを損なう可能性があり先に扱いたいもの、P2は特定条件での誤動作・利用不能を表す。件数を増やすために同じ原因の入口違いを分割しない。

#### F1 / P1: 生成Sheetを複数回取得すると同じ空白セルが別々に生成される

* 根拠: `CSharp/SpreadsheetAsData.CodeGeneration/WorkbookWrapperComponents.cs:297`、`CSharp/SpreadsheetAsData/Worksheet.cs:13,92,100`、`CSharp/SpreadsheetAsData/Cell.cs:106`。
* 再現: 生成Bookの同じSheetプロパティを2回取得し、両方から未存在の `Z99` を取得する。片方へ101を書いても他方は `BlankValue` のまま。他方へ202を書いて保存すると、再読込時に同一座標が複数存在し `InvalidOperationException` になる。
* 原因: 生成プロパティは都度 `new(this)`、セルキャッシュはWorksheetインスタンスごと。未挿入セルを別々に作り、書込時にも同じ座標を再解決しない。
* 提案: 同一ワークシートのセル状態を共有する責務へ整理する。単なる参照一致の最適化ではなく、二重挿入の防止が必要。異なるラッパー経由の空白セル更新と保存後の読取を一つの回帰テストにする。

#### F2 / P1: Pages出力先のルート保護が末尾の区切り文字で回避される

* 根拠: `scripts/build-github-pages.ps1:11,18,46`。
* 確認済み: スクリプトと同じパス解決・比較式では、ルートそのものは拒否するが、末尾に `/` を付けると拒否しない。`CSharp` や `docs` も出力先として通る。その後は対象ディレクトリを再帰削除する実装である。
* 安全上、削除部分は実行していない。比較式のすり抜けと後続処理を確認したもので、実際にリポジトリを削除して再現したわけではない。
* 提案: 末尾区切りを正規化し、削除してよい生成先の範囲・所有を定義する。ルートとソース領域を失わないテストは一時ディレクトリで行う。既存の「ルートそのものを拒否する」テストだけでは足りない。

#### F3 / P2: 生成BookのOpenで構造検証自体が例外になるとファイルが解放されない

* 根拠: `CSharp/SpreadsheetAsData.CodeGeneration/WorkbookWrapperComponents.cs:124,161`。
* 再現: 生成元のコピーからExcelテーブルの `ref` を除き、生成Bookの `Open(path)` へ渡す。`InvalidDataException` の直後に排他オープンすると `IOException` になる。呼出側へBookは返らないためDisposeできない。
* 原因: 検証条件がfalseになった場合にはDisposeするが、条件評価中の例外を覆っていない。
* 提案: Open成功までの所有権と例外時の解放を一カ所にする。既存の「構造不一致を検出した場合の解放」と、検証中の例外を区別した回帰テストを置く。

#### F4 / P2: 不正なCell.Value代入を拒否する前に数式を消してしまう

* 根拠: `CSharp/SpreadsheetAsData/Cell.cs:73-99`。
* 再現: `TestData/数式セル.xlsx` の数式セルへ `new object()` を代入すると `InvalidCastException`。その後の保存結果には元の数式が残っていない。
* 原因: 型変換の成否が決まる前に、セルの挿入、数式の除去、DataType変更を行う。
* 提案: 単一セルの新しい値を準備できてからXMLへ反映する。拒否した一回の代入で元の値・数式を壊さないことを固定する。範囲・Replace全体のトランザクション仕様へ勝手に広げない。

#### F5 / P2: Table<T>が受け付けた構造体へ読込結果が反映されない

* 根拠: `CSharp/SpreadsheetAsData/Table.Generic.cs:75,88-97`。対照は `WorkbookDataMapper.cs:12-17`。
* 再現: 明示的な引数なしコンストラクターを持つstructを `ReadTable<T>` に使う。属性付きstringプロパティはExcel値ではなく、コンストラクターの初期値 `initial` のまま返る。
* 原因: `PropertyInfo.SetValue(mapped, value)` のたびに値型をボックス化し、元の `mapped` を更新していない。Workbook側は同じ問題を一度だけボックス化して解決している。
* 提案: 受け付ける型なら値を正しく返す。クラス限定にするなら契約を明示して拒否する。共通化候補はこのインスタンス生成・設定の機構であり、異なる変換規則すべてを統合することではない。

#### F6 / P2: 実際の生成ファイル名・nullable設定で警告が発生する

* 状態: 解決済み。`83a0cb4` と `1005d7a` でnullable有効化・生成Dataの初期化を対応。全C#781テスト成功。判断理由は[設計記録](../docs/design.md#生成コードのnullableコンテキスト)を参照。

* 根拠: `WorkbookWrapperComponents.cs:14,260,431`、`CSharp/SpreadsheetAsData.CodeGenerationのテスト/テスト補助/GeneratedSourceCompiler.cs:23-36`。
* 再現: 定義名用の生成ソースを `.g.cs` のファイル名とnullable有効でコンパイルすると、`object?` の箇所に `CS8669`。生成ソース内に明示的なnullableコンテキストがない。該当警告をエラー扱いする利用側でビルドできない。
* 補足: 同じソースを通常ファイルとしてnullable有効で扱うと、範囲・テーブル・dynamicのDataプロパティに `CS8618` も出る。`.g.cs` の場合と同じ警告が出ると混同しない。
* 提案: 実ファイル名、nullable、警告のエラー化を含む代表的な利用側コンパイルを確認する。コンテキスト宣言だけでなく初期値・未設定状態の契約を確認し、機械的に `!` を足して済ませない。現行コンパイル補助はファイル名もnullable設定も利用側と異なる。

#### F7 / P2・対応範囲確認: SDKで検証可能な文字列セルを読めない

* 状態: 解決済み。`ea0af8b`。読み取り3ケース、置換・保存再読込2ケースで確認。全C#786テスト成功、Ruby263例・失敗0・保留2。仕様と理由は[設計記録](../docs/design.md#文字列の格納形式と部分書式)を参照。

* 根拠: `CSharp/SpreadsheetAsData/Cell.cs:60-70,146-155`、`docs/design.md` のセル値の扱い。
* 再現: 通常の `inlineStr` と、複数runで構成された共有文字列をそれぞれコピー上に作成した。両方とも `Workbook.Open(path, validate: true)` は成功するが、`Value` は `InvalidOperationException` になる。
* 原因: inline stringの格納位置を読まず、共有文字列も直下の `Text` のみを要求する。既存の `str` テストはinline stringとは別の形式を確認している。
* 提案: 通常のExcel文字列として扱う範囲を確定する。対応するならrun分割は書式情報として吸収し、ふりがな `rPh` を本文へ混ぜない。inline stringは設計文書でも検討事項なので、既に合意済みの対応仕様とは扱わない。

#### F8 / P2: 不正なNameMappingsの生成名を事前診断しない

* 状態: 一部対応済み（2026-11-25、`842cb8b` で照合）。当初は列に `not-valid` を指定しても診断されなかった。`c128b54` で対応し、現在は元の列名と指定した生成名を含むエラーを返すことを[既存テスト](../CSharp/SpreadsheetAsData.CodeGenerationのテスト/コード生成診断のテスト.cs#L671)で確認している。
* 対応済み: シート、テーブル、ブックスコープ・シートローカルの定義名、列で[無効名の判定](../CSharp/SpreadsheetAsData.CodeGeneration/CSharpIdentifierNames.cs)を共通化した。空名と `@` のみの名前、空白（タブを含む）、列挙したASCII記号、数学記号、途中の `@`、サロゲート、先頭（`@` を除く）の数字・結合文字、エスケープされていない予約語を診断する。結合文字は途中にあるだけでは拒否しない。各生成先の代表例は[既存の診断テスト](../CSharp/SpreadsheetAsData.CodeGenerationのテスト/コード生成診断のテスト.cs)にある。
* 判定差の解消: 列だけが使っていたUnicodeカテゴリの許可リストを共通判定へ移した。移す前は `★`（U+2605、`OtherSymbol`）を含むシート・テーブル・定義名の生成名で診断が出ないことを3件のテストで確認した。
* 範囲: 先頭文字、エスケープ、予約語の規則は変更していない。CSharp識別子の全条件を検証する変更ではない。

#### F9 / P2: Excel上の名前をXMLコメントへエスケープせず挿入する

* 根拠: `WorkbookWrapperComponents.cs:294-295,331-332` など。
* 再現: シート名 `R&D` の生成ソースをXMLドキュメント診断付きでコンパイルすると `CS1570`。Excel上で有効な名前でも生成コメントが不正なXMLになる。
* 提案: C#文字列リテラル用の変換とは別に、XMLコメント本文用の変換を共通化する。代表的な記号のテストと実際の生成コメントへの適用を確認する。

#### F10 / P2: セルを書いた後のTable.Rowsが取得時点に取り残される

* 根拠: `CSharp/SpreadsheetAsData/Table.cs:66`、`Table.Generic.cs:16`。
* 再現: 既存の「空行マッピング」テーブル（範囲 `A1:B5`）を取得後、同じWorksheetの `A2` へ書く。取得済みTableのRowsは0行、新しく取得した型付きTableと保存後の再読込は1行になる。
* 原因: Tableは構築時の行一覧を保持する一方、型付きラッパーはその時点で再構築する。範囲外への行追加機能ではなく、既にあるテーブル範囲内のセル編集で発生する。
* 提案: ラッパーごとに違う構造のスナップショットを持つ設計を見直す。F1と同様に、元XML・キャッシュ・公開ビューの整合性を責務として整理する。意図的なスナップショットAPIにする場合は、その契約の明示が別途必要。

#### F11 / P2: 外部Excelのリンク先と生成Bookの既定参照先がずれる

* 根拠: `CSharp/SpreadsheetAsData.Build/GenerateSpreadsheetAsData.cs:66`、`buildTransitive/Marimo.SpreadsheetAsData.Build.targets:14`、`WorkbookWrapperComponents.cs:58`。
* 確認済み: `..\Shared\Book.xlsx` を `Link="Data\Book.xlsx"` で登録した場合、SDKのAssignTargetPathはコピー先を `Data\Book.xlsx` とする。一方、生成タスクは物理パスを相対化するだけで `..\Shared\Book.xlsx` を埋め込む。別ドライブの場合は絶対パスが残る。
* 影響: 既定コンストラクターがコピー先を見つけられない、または埋込パスによっては元Excelを開いてSaveしてしまう。公開文書の「出力先へコピーされたファイルを使用する」と整合しない。
* 確認方法: SDKのコピー先計算と生成側のパス計算を実行。実アプリから元ファイルを保存する実験やVS画面操作はしていない。
* 提案: コピー先に使うLink/TargetPathと実行時参照パスを同じ情報から決める。異なるドライブ・リンク配置をすべて総当たりするのでなく、代表的な外部リンクと明示的TargetPathの契約を確認する。

#### F12 / P2: 別構成が上書きした生成ソースを古いスタンプで最新扱いする

* 根拠: `GenerateSpreadsheetAsData.cs:76-80,254`。生成ソースはExcelの隣、スタンプはIntermediateOutputPathの下に置かれる。
* 再現: コピーした同じExcelを、異なるNamespace・中間出力先のA→B→Aでタスク実行した。全回成功を返すが、3回目もBの名前空間のまま。生成ソースのハッシュ・更新時刻も2回目から変わらない。元データ・コピーのExcelのハッシュは変わっていない。
* 原因: 3回目のAの入力はA用の古いスタンプと一致するが、共有ソースはBで上書き済み。現在の更新判定は出力の存在しか確認しない。
* 提案: スタンプが、現在使おうとしている出力内容に対応することを確認する。構成別/プロジェクト別の全組合せではなく、共有出力と別スタンプの代表ケースで固定する。

#### F13 / P2・静的確認: パッケージ収集先がビルド出力先の変更に追従しない

* 根拠: `CSharp/SpreadsheetAsData.Package/SpreadsheetAsData.Package.csproj:41`。
* 確認済み: 全部入りパッケージはBuildプロジェクトの `bin/$(Configuration)/net10.0` を固定収集する。MSBuildのBaseOutputPathを変更すると実際のビルド先だけ変わり、収集先は変わらない。
* リスク: 既定場所が空ならタスクDLLを欠く、古い成果物があればそれを梱包する可能性がある。プロパティ評価とコードを確認したもので、出力先変更でのpackは未実行。通常の公開手順で既に欠落しているという指摘ではない。
* 提案: 成果物の実際の出力先をプロジェクト参照から取得するか、公開スクリプトで出力先の契約を制限する。対応前に非標準出力先でのpackをテストとして確認する。

#### F14 / P2: 書式文字を含むテーブル名は生成Dataから対応付けできない

* 根拠: `WorkbookWrapperComponents.cs:221`、`CSharp/SpreadsheetAsData/WorkbookDataMapper.cs:108`。対照は定義名の属性生成 `WorkbookWrapperComponents.cs:273`。
* 再現: `BasicStructure.xlsx` のコピーでテーブル名・displayNameを `sales\u200C_detail`（U+200Cを含む文字列）へ変える。変更前後ともSDK検証0件、生成診断0件、コンパイル成功だが、生成Bookの `Read()` は変更後だけ `InvalidOperationException`。Excel本体での受理は未確認。
* 原因: コンパイル後の識別子では書式文字が消える。定義名ではその場合に属性で元名を残すが、テーブルの属性省略条件には同じ扱いがない。
* 提案: 「コンパイル後の名前から元名を復元できるか」という共通の意味で属性省略条件を整理する。既存の定義名テストと異なる対応付け処理を通るため、テーブル側にも代表ケースが必要。

### 仕様判断が必要な不整合

#### D1: BlankValueを読み戻して書くとAPIごとに結果が違う

* 確認済み: 範囲の `Values` を配列へ確定して同じ範囲へ代入すると、空白セルが `0 (Double)` になる。一方、型付きTableのobjectプロパティへ読んだ `BlankValue` をそのままReplaceすると `TableMappingException` になる。
* 根拠: `CellRange.cs:69`、`Cell.cs:99`、`TableValueConversion.cs:57`、BlankValueの数値変換。
* 要判断: 数値として使う際の空白→0と、値をそのまま書き戻す際の空白の保存は別の契約である。現在の数値変換テストがあることだけで、書き戻し時の0化も意図した仕様と決めない。
* 提案: object/dynamic・範囲の読込結果をそのまま戻す場合は空白を保つかを決める。採用する場合も、数値への明示的な変換を0とする仕様は独立して維持できる。

#### D2: WorkbookとTableで空白を数値プロパティへ読む規則が異なる

* 確認済み: 数値定義名から生成したdoubleプロパティについて、開いた後に対応セルを空白にして生成Bookの `Read()` を呼ぶと、BlankValueからDoubleへ変換できず `ArgumentException`。Table側の非nullable数値は空白を0として読む。
* 根拠: `WorkbookDataMapper.cs:35,42` と `TableValueConversion`。前回の精査でも変換契約が異なること自体は記録済み。
* 要判断: 意図的な契約差として説明と診断を整えるのか、共通する利用者規則へ揃えるのか。内部実装が似ているだけで共通化せず、利用者に見える規則から決める。

#### D3: 入力Streamをいつまで開いておくかを説明する

* 確認済み: `CopyOnWriteStream.cs:17` はシーク可能な入力を作業コピー生成まで借用し、シーク不可の入力は先にコピーする。`Workbook.cs:52` などはライブラリが入力を閉じないことを説明している。
* 要判断: 所有権が呼出側にあることと、Workbookより先に入力を閉じてもよいことは別である。必要な寿命をXMLコメント・利用例に明記する。
* 全入力をOpen時に即コピーする保証を加えるなら仕様変更になる。現在の実装をリソースリークや不具合とは判定していない。

### リファクタリング・テスト・保守の改善候補

| ID | 対象と確認事実 | 提案・確認方法 |
| --- | --- | --- |
| R1 | `Worksheet.cs:100` は初回の座標解決ごとに全セルを走査し、既存セルについて `IsEmpty()` と `Single()` で二度列挙する。 | F1の責務整理と合わせ、同一シートの座標検索を局所化する。多数セルの初回走査が二次的に増える可能性はコードからの推測で、性能は未測定。索引のメモリ負担も測定してから選ぶ。バルク読込/LINQプロバイダーの先取りはしない。 |
| R2 | `CellRange.cs:51,64` はCellNameを文字列にして再解析する。`Table.Generic.cs:216` などでは各行でプロパティ・属性・列の対応を繰り返し取得する。 | 既存のCellNameインデクサーを使い、型付きマッピングの不変メタデータを適切な寿命で保持する。評価順序・例外時点を維持し、Workbookを保持し続けるグローバルキャッシュは追加しない。 |
| R3 | `GenerateSpreadsheetAsData.cs:99,111` は診断と生成を別々に呼び、`WorkbookWrapperGenerator.cs:24,44` はそのたびに同じブックを開く。名前・型情報も複数箇所で列挙する。 | 一回の生成処理内で共有する入力情報を整理し、診断とテンプレートに渡す。公開APIの統合や大規模な汎用フレームワークではなく、重複した解釈・取得を減らす。 |
| R4 | `型付きTableのテスト.cs:431,445` の「Replaceで列不足/重複に失敗」は、前段のReadTableで既に拒否され、Replaceへ到達しない。型付きTableの構造検証テストも別にある。 | テスト名と実際の検証段階を合わせ、構造検証の同じ意味のテストを集約する。書込専用のgetter・値変換の検査とは混同しない。失敗箇所を分離して確認してから整理する。 |
| R5 | コンパイル補助は生成コードの警告を既定で成功扱いにする。F6/F9は全既存テスト成功でも残った。 | 全テストを厳格化して意図を変えるのでなく、利用側の設定を代表するコンパイル契約を追加する。文字列テスト、構造テスト、実利用テストの責務も分ける。 |
| R6 | 全体のformat検証に既存の提案62件がある。内訳はCA2263 29、CHARSET 12、CA1861/IDE1006/IMPORTS各4、CA1822 3、IDE0305 2、CA2208/IDE0037/IDE0230/IDE0290各1。 | 文字コード・usingなどの機械的整理と、意図のあるテスト名/インスタンスメンバーへの抑制を分ける。テスト用メンバーをstatic化して意味を変えない。62件を62個の不具合とは扱わない。 |

無駄な一時変数は、名前をなくすこと自体を目的にしない。複数回参照する値、評価を一回に固定する値、dynamic境界を明示する値は維持し、文字列化→再解析や繰り返す解釈の削減を優先する。

### Ruby旧実装の別枠候補

NuGetのC#製品と優先順位を混ぜない。共有データを壊さず、Rubyを使う前に確認する項目。

* L1 / コードで確認: `ruby/lib/package.rb:38-49,122` は展開先を `tmp_元ファイル名` に固定し、終了時にディレクトリ全体を削除する。既存ディレクトリや同じファイルの並行Openと区別できない。作業領域の一意性・所有と後始末を分離する必要がある。実ファイル消失の再現はしていない。
* L2 / コードで確認: 同ファイルの保存は元ファイルを削除してからZIPを生成する。保存途中の失敗で元データを失う可能性がある。C#の保存仕様を勝手に移植せず、Rubyの保存契約と失敗時の保証を決める。現行RSpecの保存後確認2件はpendingのまま。
* L3 / 再現済み: `ruby/lib/data_row.rb:29-30` は `cell_value(...) || super` のため、列値がfalseだとメソッド不存在へ進む。falseを返す最小のセル取得を使うと `NoMethodError`。列の存在確認と値の真偽を分離する。

### 検証結果

| 検証 | 今回の結果 |
| --- | --- |
| C#全体ビルド（解析器・コードスタイル検査有効） | 成功、警告0・エラー0 |
| C#全テスト | 774成功、失敗0・Skip0。ランタイム359、コード生成/MSBuild連携415 |
| 全体format検証（info含む、変更なし） | 失敗。上記62件の既存提案を検出。自動修正していない |
| NuGet推移依存を含む脆弱性照会 | 成功、照会時点で既知脆弱性の該当報告なし。未知の問題まで安全と保証するものではない |
| サンプル実行 | 公開済み0.4.0を使うTableReadingSampleが成功 |
| DocFX生成 | 成功、警告0・エラー0。ブラウザー上の表示確認は未実施 |
| Ruby全テスト | コピー上で263 examples、0 failures、2 pending。元の共有データは未変更 |
| 追加再現 | 上記の個別実行で結果を確認。例外を回収する調査プログラムの終了コード0は、回帰テスト成功を意味しない |

検証資料は `_ai-work-files/SpreadsheetAsData/review-20261023/` にある。`probe-results.txt`、`test-results/` のTRX、`format-report.json`、`ruby-suite/ruby-results.json` を参照する。

### 前回の指摘の状態

| 2026-09-27の項目 | 2026-10-23時点 |
| --- | --- |
| Pages出力先保護 | `29c1098` でルートそのものを拒否。今回F2の表記差による漏れは残る |
| 正規化ツールのBOM | `b728c4a`、`2feea8c`、`3ffa9c5` で対応。今回は別のファイルのCHARSET指摘と混同しない |
| PowerShell出力回収 | `cd241e8` で非同期回収へ対応 |
| RubyのZIP外への展開 | `69404cb` で対応。今回L1/L2の作業領域・保存方式とは別問題 |

---

## 2026-09-27の次版公開前精査（履歴）

以下は当時の記録。現在の未解決一覧は上記を参照する。

公開API、値の変換規則、保存仕様、生成ソースの期待値は変更していない。変更ファイルは `f93fe33` の差分を参照する。

### 当時の確認範囲

- C#ランタイムの全製品ソース: セル参照、定義名、コレクション、型付き読み書き、Stream、保存。
- コード生成の全製品ソース: テンプレート、型推論、名前変換、名前衝突の診断。
- MSBuildタスク、props/targets、テスト補助、開発・公開用PowerShellスクリプト、サンプル。
- Rubyのライブラリも確認したが、今回のC#公開準備へ旧実装の変更は混ぜていない。Rubyと共有テストデータは未変更。
- テスト本文は変更箇所を支える仕様を確認し、C#の全テストを実行する。全テスト本文の再レビューや、Visual Studio画面の手動確認とは区別する。

### 当時実施した整理

- `Table<T>` から `TableValueConversion` へセル値の変換を分離。列の対応付けと変換失敗の診断は `Table<T>` に残した。nullableは一度だけ実体型へ整理し、型ごとの重複条件を減らした。対応型や空白の規則は増やしていない。
- `WorkbookWrapperComponents` から `GeneratedTypeNames` へ型推論と型名表記を分離。テンプレートは `using static` で利用する。Book/Sheetのテーブルプロパティ宣言も共通化した。
- `DocumentSession` の一時ファイル出力・反映・後始末を共通化。元ファイルのロック解除・再取得は `Save` 側に残し、出力完了前に解除しない。削除失敗時にも再取得する順序を維持した。
- セル範囲の解析は `CellName.TryParse` を利用し、例外を投げて捕まえる処理を除去。例外を要求する呼び出し側は `CellRangeReference.Parse` に統一した。
- ワークシート名による検索、生成プロパティ宣言を取り出すテスト補助の重複を除去。不要な中継変数、存在確認だけのクエリ、テスト補助のループ内条件を整理した。

### 当時共通化しなかったもの

- `WorkbookDataMapper` と `Table<T>` は、自動名前対応、対象プロパティ、空白・型変換の契約が異なる。見た目の類似だけで汎用Mapperへ統合しない。
- 範囲の座標キャッシュと定義名キャッシュは、参照の同一性と名前の保持を担う。削除しない。
- MSBuildタスクは、入力設定、更新判定、診断、生成、出力という順序を維持する。生成前に出力ディレクトリを作るなどの副作用変更は行わない。
- 一時Excelファイルのテスト補助は、入力パスの基準とファイル共有の契約が異なる。共通化のためだけにテストプロジェクト間の依存を増やさない。

### 当時の追加調査

#### 1. 公開スクリプトの出力先保護

- 対象: `scripts/build-github-pages.ps1`。
- コードで確認した事実: `OutputPath` の既存ディレクトリを再帰削除する前に、リポジトリルートなどの保護対象や、生成物専用のディレクトリかを検証していない。破壊的な再現実行はしていない。
- テスト案: 保護対象を出力先に指定したら、既存ファイルを変更せず拒否する。正規の出力ディレクトリの再生成は可能なままにする。
- 優先度: 公開スクリプトへ任意の出力先を指定する前に対応する。

#### 2. 正規化ツールのBOM処理

- 対象: `scripts/Normalize-ChangedTextFiles.ps1`。
- コードと実行で確認した事実: `UTF8Encoding(true).GetBytes("x")` は `120` のみを返し、BOMを自動付加しない。現在のツールは `GetPreamble()` を使わず、読み込んだBOM文字も除いていない。そのためBOMなしC#への付加、BOM付き非C#からの除去を行えない。
- テスト案: BOMなしC#にはBOMを付加する。BOM付きMarkdownからはBOMを除く。正規化を繰り返してもバイト列は変わらない。

#### 3. テスト用PowerShell起動時の出力回収

- 対象: `MSBuild連携テストプロジェクト.cs` の `PowerShell実行結果.Run`。
- コードで確認した事実: 標準出力の `ReadToEnd()` が完了してから標準エラーを読む。
- 未再現のリスク: 子プロセスが大量の標準エラーで停止すると、標準出力の終了待ちと相互に待ち合う可能性がある。現在のMSBuildテストでの停止を確認したものではない。
- テスト案: 両出力へ大量に書き込む子プロセスでも完了し、終了コードと両方の内容を取得できる。

#### 4. 旧Ruby版のZIP展開先

- 対象: `ruby/lib/package.rb` の `unzip_file`。
- コードで確認した事実: ZIP内の名前を展開ディレクトリへ文字列連結しており、正規化後の書き込み先が展開先配下かを検証していない。細工したファイルによる再現はしていない。
- テスト案: 展開先の外を指すエントリを拒否し、外部のファイルを作成・変更しない。
- 範囲: 今回のNuGet製品には含まれない旧Ruby実装の別件。外部から受け取ったファイルの処理へ流用する前に確認する。

### 当時の検証時の区別

- C#全テスト768件成功、Skipなし。ランタイム359件、コード生成・MSBuild連携409件。テストの期待値の変更・削除はなし。
- 変更したC#ファイルの整形・スタイル検査、変更15ファイルのBOM・CRLF検査、`git diff --check` は成功。
- 最初の生成系テストは、実行制限によって子プロセスがユーザーの `NuGet.Config` を読めず、12件失敗した。必要なアクセス権でMSBuild連携25件の成功を確認した。
- 解析器付きビルドは警告・エラーなし。SARIFの既存提案には、型比較のジェネリック版、テスト用メンバーのstatic化、定数配列などがある。テストの意図を変えるstatic化や全ファイルの機械的修正はしていない。
- ソリューション全体の `dotnet format --verify-no-changes --severity info` は、未変更ファイルのBOM、using順序、コレクション式なども指摘する。変更箇所の検証と、既存の指摘がすべて解消されたことを混同しない。
