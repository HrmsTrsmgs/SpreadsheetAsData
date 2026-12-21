# 現行公開版の範囲

> この文書は作業ツリーの基準 `c3bb61f` 時点の記述です。現行版の保証として扱わず、[分類と参照版の差](roadmap.md#参照版の差)を確認してください。実装例や説明はそれ自体では個々の設計判断への合意を示しません。

## 目的

[NuGetの0.5.2](https://www.nuget.org/packages/Marimo.SpreadSheetAsData/0.5.2)で利用できる機能と制約を記録します。対象フレームワークは .NET 11、対応するソースはタグ `v0.5.2` です。

0.5.2では、欠落を許容して開いた生成Bookのテーブルを直接 `Replace(rows)` した場合も、存在しない列を飛ばします（Issue #41）。読み取りは欠落列を引き続きエラーにします。

Excelの全機能への対応ではなく、通常の業務データを格納した`.xlsx`ファイルを読み書きするための基本機能に範囲を限定します。

## 対象機能

### 基本的なセルの読み書きと保存

* ファイルパスまたは `Stream` から `.xlsx` を開く
* ワークシートを名前または位置で取得する
* セルをA1形式または行列番号で取得する
* 空白、文字列、数値、真偽値、対応する形式の日時を読み取る
* セルへ数値、文字列、真偽値、空白、書き込みに対応する形式の日時を書き込む
* 矩形範囲へ行ごとの値を書き込む
* ファイルパスから開いた場合、`Save()` の正常終了時点で元ファイルへの保存を完了する
* 変更内容を別ファイルへ保存する
* Open XML SDKの型を公開APIへ露出させない

1904日付システムのブックで日時を書き込む際の1462日ずれは0.5.1で修正しました（`27a2fda`、PR #35）。0.5.0には修正が含まれません。

0.5.0では、`Cell.Value` で読み取った `BlankValue` を直接代入すると数値の `0` になります。0.5.1では空白を保持します。型付き書き込みでの扱いは[テーブル行の値変換](typed-reading.md#テーブル行の値変換)を参照してください。

Streamから開いた場合の `Save()` は、元Streamの内容を変更する前に `NotSupportedException` を投げます。
`Close()` / `Dispose()` は保存を行わず、呼び出し側から渡されたStreamも閉じません。
Stream版でも `SaveAs(path)` は利用できます。0.4.0では `SaveAs(Stream)` を追加し、`MemoryStream`の現在位置によらず先頭から既存内容を置き換え、古い末尾を残さないことを確認しています。出力先には読み取りと書き込みが可能なStreamが必要です。保存後の`Position`は保証しません。入力と同じStreamインスタンスへの保存は、書き込み前に`NotSupportedException`で拒否します。出力途中の失敗は例外として通知し、元ファイル・元Streamは変更せず、出力Streamも閉じません。出力先には途中までの内容が残り得るため、巻き戻しは保証しません。

### 定義名

* ワークブックに定義された名前を列挙する
* 定義名を名前で取得する
* 定義名から単一セルを取得する
* 定義名から矩形範囲を取得する

単一セルに付けられた名前と複数セル範囲に付けられた名前は、同じ定義名機能として扱います。

名前付き単一セルや範囲に加え、`DefinedName.Value` で数値・文字列・真偽値の定数と、外部単一セル参照の保存済みキャッシュを読み取れます。数式を計算したり外部ブックを開き直したりはしません。詳しくは[定義名の読み取り](typed-reading.md)を参照してください。

### Excelテーブル

* ワークブック内のテーブルを列挙する
* テーブルを名前で取得する
* テーブル名、対象範囲、列定義を取得する
* ヘッダー名を取得する
* データ行を列挙する
* テーブル列を名前で取得する
* 型付き行から既存のデータ行を置き換える

現行版では、ヘッダー行とデータ行を持つ標準的なExcelテーブルを対象とします。

### 列名による行データの読み書き

テーブル行を、列番号ではなく列名で参照できるようにします。

```csharp
var table = book.Tables["Orders"];

foreach (var row in table.Rows)
{
    var productName = row["ProductName"].Value;
    var quantity = row["Quantity"].Value;
}
```

列順が変わっても、同じ名前の列を参照できます。
取得したセルの `Value` へ値を設定することで、列名を使って行データを書き換えられます。

### 利用者定義型へのマッピング

テーブルの各行を、利用者が定義した型へ変換して列挙できるようにします。

```csharp
public sealed class Order
{
    public string ProductName { get; set; } = "";
    public int Quantity { get; set; }
    public double UnitPrice { get; set; }
}
```

```csharp
IEnumerable<Order> orders = book.ReadTable<Order>("Orders");
```

既存のテーブル行は、同じ型の値から置き換えられます。

```csharp
var table = book.ReadTable<Order>("Orders");
var orders = table.ToArray();

orders[0].Quantity = 3;

table.Replace(orders);
book.Save();
```

現行版では、プロパティ名と列名の一致を基本規則とします。

列名とプロパティ名が異なる場合は、`SpreadsheetNameAttribute` で列名を指定します。

### 型付き読み書きコードの生成

`.xlsx`に含まれる定義名とExcelテーブルを解析し、ブック、シート、テーブル、行データの型付き読み書きAPIを生成します。

生成されたコードからは、定義名、テーブル名、列名を文字列で指定せずにデータを読み書きできます。

```csharp
using var book = new OrdersBook();

foreach (var order in book.Orders)
{
    Console.WriteLine(order.ProductName);
    Console.WriteLine(order.Quantity);
}

var orders = book.Orders.ToArray();
orders[0].Quantity = 3;

book.Orders.Replace(orders);
book.Save();
```

MSBuild連携で元の相対パスにコピーしたExcelファイルは、生成されたBook型の引数なしコンストラクターで開けます。`Save()` はそのコピーへ保存します。0.5.0でコピー先の相対パスを変えた場合は、[コピー先を指定して開いてください](typed-reading.md#生成bookの利用)。
通常の利用では、実行時API、コード生成API、Visual StudioとMSBuildの連携をまとめた `Marimo.SpreadsheetAsData` パッケージを使用します。

## 公開版の確認条件

公開時には、次の条件を確認します。

* 対象機能が公開APIとして利用できる
* 各公開機能に自動テストがある
* サンプル用の`.xlsx`と利用コードがある
* READMEから基本的な利用方法を確認できる
* APIドキュメントが生成できる
* 対応範囲と未対応範囲が明記されている
* Open XML SDKの型が通常の利用側コードへ露出していない
* NuGetパッケージとコード生成機能の提供単位が決まっている
* ビルド、テスト、コード整形確認が成功する

## 現行版の対象外

次の機能は現行版には含めません。

* 行の追加、挿入、削除
* テーブル範囲の拡張と縮小
* 数式の計算
* Excelと同等の数式エンジン
* 書式の詳細操作
* テーブルスタイルの操作
* フィルターや並べ替え状態の操作
* グラフ、画像、図形
* ピボットテーブル
* マクロ
* 外部ブック参照の更新や、キャッシュされていない値の取得
* Excelの全構造化参照への対応
* 大規模ファイル向けストリーミング更新
* Excelの全機能との互換性

対応の予定が決まった機能と、まだ検討中の候補の区別は[開発計画の管理先](roadmap.md#計画の管理先)を参照してください。
