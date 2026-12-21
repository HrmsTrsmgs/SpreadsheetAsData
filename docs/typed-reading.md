# 型付き読み書き

> この文書は作業ツリーの基準 `c3bb61f` 時点の記述です。現行版の保証として扱わず、[分類と参照版の差](roadmap.md#参照版の差)を確認してください。実装例や説明はそれ自体では個々の設計判断への合意を示しません。

## 目的

SpreadsheetAsDataでは、Excelテーブルを単なるセル範囲ではなく、列名と行を持つデータ集合として読み書きします。

型付き読み書きは、次の四段階で扱います。

1. Excelテーブルを列名で扱う
2. Excelテーブルを利用者定義型へ対応付けて読み書きする
3. ブック全体をデータオブジェクトへ対応付ける
4. `.xlsx` から型付き読み書きコードを生成する

この文書では、NuGet 0.5.2で利用できる型付きAPIを説明します。[現行公開版の範囲](public-release-scope.md)も参照してください。

## 1. Excelテーブルを列名で扱う

`Workbook.Tables` からExcelテーブルを取得し、`Table.Rows` でデータ行を列挙します。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");

var table = book.Tables["Orders"];

foreach (var row in table.Rows)
{
    var productName = row["ProductName"].Value;
    var quantity = row["Quantity"].Value;

    Console.WriteLine($"{productName}: {quantity}");
}
```

`TableRow` では、列名、0始まりの列位置、`TableColumn` からセルを取得できます。

```csharp
var firstRow = table.Rows.First();

var byName = firstRow["ProductName"];
var byOrdinal = firstRow[0];
var byColumn = firstRow[table.Columns["ProductName"]];
```

列や行の構造を確認したい場合は、`Table.Columns`、`Table.Range`、`Table.Worksheet` を使用します。
取得したセルの `Value` へ値を設定し、ファイルパスから開いた場合は `Workbook.Save()`、別ファイルへ出力する場合は `SaveAs(path)` で保存できます。
値を設定したセルに数式がある場合、その数式を削除して指定値へ置き換えます。型付きテーブルの `Replace` も同じ規則で、書き込み対象の数式セルを固定値へ置き換えます。
セル値を変更すると、Excelで開く際の再計算要求（`fullCalcOnLoad`）を設定します。ライブラリ自身は数式を計算しないため、参照元だけを変更しても、再計算されるまでは数式セルから保存済みの計算結果を読み取ります。
`Save()` は正常終了時点で元ファイルへの保存を完了します。Streamから開いた場合の `Save()` は `NotSupportedException` になります。
ファイル版は読み取り共有で元ファイルを保持し、Open中、Save後、Save失敗後の他からの書き込みを禁止します。Save時は同じディレクトリの一時ファイルへ書き出しを完了してから元ファイルを置換し、途中で書き出しに失敗しても元ファイルを部分更新しません。置換時には保持を一時解除して再取得するため、この区間の同時更新の競合検出は保証しません。
Close/Disposeは保存を行いません。`SaveAs(Stream)` の出力先には読み取りと書き込みが可能なStreamが必要です。例えば `MemoryStream` や `FileAccess.ReadWrite` で開いた `FileStream` に保存し、Workbookを閉じる前に出力を読み直せます。現在位置によらず先頭から既存内容を置き換え、古い末尾を残しません。保存後の`Position`は保証しません。入力と同じStreamインスタンスへの保存は、書き込み前に`NotSupportedException`で拒否します。出力途中の失敗は例外として通知し、元ファイル・元Streamは変更せず、出力Streamも閉じません。出力先には途中までの内容が残り得るため、巻き戻しは保証しません。

## 2. 利用者定義型へ対応付けて読み書きする

`Workbook.ReadTable<T>(string name)` または `Table.Enumerate<T>()` で、Excelテーブルの各データ行を利用者定義型へ対応付けて列挙できます。
取得した `Table<T>` の `Replace()` へ型付き行を渡すと、既存のExcelテーブル行をワークシート上の順序で置き換えます。
公開後の `main` では、取得済みテーブルの既存範囲内の空行に値を書き込むと、その行が次回の `Table.Rows` の取得や `Table<T>` の列挙に現れます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");

foreach (var order in book.ReadTable<Order>("Orders"))
{
    Console.WriteLine(order.ProductName);
}

public sealed class Order
{
    public string ProductName { get; set; } = "";

    public int Quantity { get; set; }

    public double UnitPrice { get; set; }
}

```

```csharp
var table = book.ReadTable<Order>("Orders");
var orders = table.ToArray();

orders[0].Quantity = 3;

table.Replace(orders);
book.Save();
```

プロパティ名とExcel列名が異なる場合は、`SpreadsheetNameAttribute` で列名を指定します。

```csharp
public sealed class Order
{
    [SpreadsheetName("商品名")]
    public string ProductName { get; set; } = "";
}
```

読み取り時の基本規則は次のとおりです。

* publicな引数なしコンストラクターが必要
* public setterを持つプロパティを列へ対応付ける
* `SpreadsheetNameAttribute` がある場合は、属性の列名を使用する
* 属性がない場合は、プロパティ名を列名として使用する
* 属性がない読み取り専用プロパティは無視する
* 属性がある読み取り専用プロパティはエラーにする
* 対応するプロパティがないExcel列は無視する
* 同じ列へ複数のプロパティを対応付けた場合はエラーにする
* 指定した列が存在しない場合はエラーにする

書き込み時は、public getterを持つプロパティを同じ列名規則で対応付けます。
読み取り・書き込みとも、staticプロパティは行データではないため対応付けません。
属性がない書き込み専用プロパティは無視し、属性があるのにpublic getterがない場合はエラーにします。
`Table<T>.Replace()` は既存行を置き換えるAPIであり、行の追加、挿入、削除は行いません。

### テーブル行の値変換

読み取りに対応するプロパティ型とセル値は次のとおりです。

| プロパティ型 | 読み込めるセル値 | 空白セルを読み込んだ値 |
| --- | --- | --- |
| `int` | 整数値の `double` | `0` |
| `double` | `double` | `0d` |
| `bool` | `bool` | `false` |
| `string` | `string` | `""` |
| `DateTime` | 日時として認識したセル | 変換エラー |
| `DateTime?` | 日時として認識したセル | `null` |
| `int?` | 整数値の `double` | `null` |
| `double?` | `double` | `null` |
| `bool?` | `bool` | `null` |
| `object`／`dynamic` | 元のセル値を変換せず取得 | `BlankValue` |

小数値を `int` または `int?` へ変換しようとした場合はエラーになります。
`string?` の注釈によって変換規則を切り替えることはなく、文字列プロパティへ空白を読み込むと空文字列になります。

`Table<T>.Replace()` では、`int` はExcelの数値へ、`double`、`bool`、文字列はそれぞれ対応するセル値へ書き込みます。`DateTime` はExcelの日時シリアル値として書き込みます。
0.5.0では、1904日付システムのブックに書き込んだ `DateTime` が1462日ずれます。セルへの直接代入でも同じ制約があるため、この形式のブックには日時を書き込まないでください。公開後の `main` では修正済みです（`27a2fda`）。
nullable値型に値がある場合も、対応する非nullable型と同じ規則です。
プロパティ値が `null` または空文字列 `""` の場合は空白セルにし、スペースを含む文字列 `" "` はそのまま書き込みます。0.5.0では `BlankValue` を型付きテーブルに書き戻す場合も、先に `null` へ置き換えてください。

空白を非nullable型へ読み込むと、元が空白だったという区別は失われます。
例えば空白を `int` の `0` として読み、そのまま書き戻すと数値の `0` になります。数値や真偽値で空白を保持したい場合は、nullable型を使用してください。

低水準の `Cell.Value` は空白を `BlankValue` として返します。空白にするには `null` を代入します。0.5.0で `BlankValue` を直接代入すると数値の `0` になります。公開後の `main` では、`BlankValue` をそのままセル・範囲・定義名や型付きテーブルへ書き戻しても空白を保持します（`3a91113`）。
`Cell.Value` へ直接 `""` を代入した場合は空文字列を持つ文字列セルとなり、型付き `Replace()` の空白への変換とは異なります。

マッピングに失敗した場合は `TableMappingException` を投げます。
例外には、可能な範囲でテーブル名、列名、プロパティ名、ワークシート上の行番号、元セル値が設定されます。

## 3. ブック全体をデータオブジェクトへ対応付ける

`Workbook.Read<T>()` は、ブック内の定義名とExcelテーブルをデータオブジェクトのプロパティへ読み込みます。
プロパティを変更して `Workbook.Replace<T>()` へ渡すと、同じ対応規則で書き戻せます。

`Workbook.Replace<T>()` は、書き込みを始める前に書き込むプロパティの対応先とテーブル列を確認します。
通常の `Workbook.Open(...)` で開いたブックでは、対応するテーブル、列、定義名が見つからない場合はその書き込み先を飛ばし、見つかった書き込み先を更新します。

この対応付けは、生成されたData型だけでなく、手書きのクラスでも利用できます。
属性がない場合は、元のExcel名を `ToCSharpIdentifier()` でC#識別子へ変換して、プロパティ名と照合します。
例えば、Excelテーブル `orders` と単一セル定義名 `report_title` は、次のプロパティへ属性なしで対応します。前節の `Order` は `Order.cs` に定義し、次の例は `Program.cs` に置きます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");
var data = book.Read<OrderBookData>();

data.ReportTitle = "Updated orders";

book.Replace(data);
book.Save();

public sealed class OrderBookData
{
    public IEnumerable<Order> Orders { get; set; } = [];

    public string ReportTitle { get; set; } = "";
}
```

別のプロパティ名を使いたい場合は、元のExcel名を属性で明示します。属性の指定は自動対応より優先されます。

```csharp
public sealed class OrderBookData
{
    [SpreadsheetName("orders")]
    public IEnumerable<Order> OrderLines { get; set; } = [];

    [SpreadsheetName("report_title")]
    public string Title { get; set; } = "";
}
```

定義名の自動対応では、ブックスコープとシートローカルの両方を検索します。
例えば、シートローカルの `cell_name` も、変換後の名前に一致する定義名がブック全体で一つなら `CellName` へ対応します。
同じ名前へ変換される定義名が複数ある場合は一意に決まらないため失敗します。シートローカル定義名を明示する場合は、`[SpreadsheetName("cell_name", WorksheetName = "Sheet2")]` のように指定します。

`SpreadsheetNameAttribute` は、Excelテーブル名、列名、定義名の明示的な対応付けに共通して使用します。
ここで説明した自動変換は、ブックのデータオブジェクトと定義名・テーブル名の対応規則です。行データ型 `Order` の列プロパティは、前節の列名規則に従います。
`CellRange.Values` と生成された複数セル定義名のプロパティは `IEnumerable<IEnumerable<dynamic?>>` です。
取り出した要素は `Cell.Value` と同様にキャストなしで使えます。0.5.0で読み取った範囲や定義名の空白を書き戻す場合は、`BlankValue` を `null` に置き換えてください。
手書きのデータ型では引き続き `IEnumerable<IEnumerable<object?>>` も使えます。

## 4. `.xlsx` から型付き読み書きコードを生成する

`Marimo.SpreadsheetAsData.CodeGeneration` では、Excelブックから型付きラッパーのC#ソースコードを生成します。

```csharp
using Marimo.SpreadsheetAsData.CodeGeneration;

var sources =
    WorkbookWrapperGenerator.GenerateSources(
        "orders.xlsx",
        options =>
        {
            options.Namespace = "MyApp.Spreadsheets";
            options.NameMappings =
                new()
                {
                    ["注文一覧"] = "Orders",
                    ["注文一覧.商品名"] = "ProductName"
                };
        });
```

`GenerateSources` はC#ソース文字列の配列を返します。
現在は1つのソースファイルを生成します。

生成コードには、主に次の型とメンバーが含まれます。

* ブック全体を表す `Workbook` 派生型
* ワークシートごとの `Worksheet` 派生型
* Excelテーブルごとの `Table<T>` 派生型
* Excelテーブル行を表すPOCO
* ブック、シート、テーブル、定義名へアクセスする型付きプロパティ

生成されたTable型は既存の `Table<T>` を継承します。
そのため、生成行型の値変換は手書きPOCOと同じ `Table<T>` のマッピング規則を使用します。
生成Bookの `Read()` と `Replace(Data)` でData内のテーブルを扱う場合も、同じ規則を使用します。

### 単一セル定義名の型推論

生成Dataの単一セル定義名プロパティは、現在値が文字列なら `string`、数値なら `double`、真偽値なら `bool` になります。空白なら `dynamic` です。
Book／Sheet上の直接読み書き用プロパティは、これとは別に `dynamic` のままです。

### テーブル列の型推論

行データ型のプロパティ型は、生成時のExcelテーブルの列値から判定します。
空白以外の値が一つ以上ある列について、対応する型は次のとおりです。

| 列の値 | 空白を含まない場合 | 空白を含む場合 |
| --- | --- | --- |
| 整数値だけの数値 | `int` | `int?` |
| 小数値を含む数値 | `double` | `double?` |
| 真偽値 | `bool` | `bool?` |
| 文字列 | `string` | `string` |
| 数値と文字列など、単一の型にまとめられない混在値 | `dynamic` | `dynamic` |

空白を含む文字列列も `string` として生成し、読み取り時は空白を空文字列へ変換します。
データ行があり、空白だけを持つ列は `string` のプロパティとして生成します。
データ行がないテーブルは、列定義があっても列プロパティを持たない空の行データクラスとして生成します。
列の値がすべて日時の場合は `DateTime` として推論します。0.5.1では、日時と空白が混在する列は `DateTime?` として推論します。0.5.0では `dynamic` です。`decimal` の型推論は未対応です。

`DateTime` の型推論は、通常形式とStrict Open XML形式の両方の `.xlsx` を対象とします。

* 数値セルでは、シリアル値の範囲と表示書式から日時を判定します。組み込みの日付・時刻書式はID 14～18と22に対応します。
* Strict形式で `t="d"` に保存されたISO形式の日時・日付は、セル値から直接読み取ります。

### 生成用ブックと配布用テンプレート

型の生成に使うブックには、列ごとに意図した型が分かる架空の見本データを入れます。例えば、数量には整数、単価を `double` にしたいなら小数を含む数値、日時にはExcelが日時として認識する値と書式を使います。単一セル定義名も、生成Data型の型を固定したい場合は見本値を入れます。見本値を入れたら、実際に生成された型を確認してください。

利用者に空の入力テンプレートを配る場合は、見本付きの**生成用ブック**と、そこから見本値を取り除いた**配布用テンプレート**の2ファイルに分けます。配布用でも、シート名・Excelテーブル・列の見出し・定義名など、生成型が必要とする構造は残します。ひな型の構造を変更するときは両方を揃え、見本が残っていないことと、生成型で配布用を開けることを確認します。

`SpreadsheetAsData` のビルド項目に登録するのは生成用ブックだけです。配布用や回収済みのブックは、生成型の `Open(path)` または `Open(stream)` に明示的に渡します。構造を保っていれば、テーブルのデータ行がないブックでも開けます。ただし、`Table<T>.Replace()` は既存行の置き換え用で、空のテーブルにデータ行を追加するAPIではありません。

### 生成Bookの利用

MSBuild連携では、対象Excelファイルを実行ディレクトリへコピーします。プロジェクト内のExcelでは、通常はプロジェクトからの相対パスを保ちます。`TargetPath` を指定した場合はそのパスが優先され、`Link` だけを指定した場合はそのパスが使われます。
0.5.0の生成Book型の引数なしコンストラクターは、`AppContext.BaseDirectory` から元の相対パスでExcelファイルを開きます。コピー先を変更した場合は、そのファイルのパスを `Open(path)` へ渡してください。例えば `TargetPath` が `relocated/sales_report.xlsx` の場合は、`SalesReportBook.Open(Path.Combine(AppContext.BaseDirectory, "relocated", "sales_report.xlsx"))` とします。
公開後の `main` では、引数なしコンストラクターがコピー先の相対パスを使います（`ae499ab`）。どちらの版でも、実行先のコピーを開いたBookの `Save()` はそのコピーへ保存し、コピー元のExcelファイルは変更しません。
生成Book型を別プロジェクトから使う場合は、利用側アプリの実行先に同じ相対パスでExcelファイルを配置するか、`Open(path)` で明示的に開いてください。

生成Bookの `Open(path)` と `Open(stream)` は、既定で生成元との構造を照合します。必要なExcelテーブルはブック全体から名前で探します。元のテーブルが同じ名前と必要な列を保って別のシートに移動しても、ほかの構造条件を満たしていれば開けます。同じ名前のテーブルが複数あると、名前だけでは対象を一意に特定できません。

* 必要なシート・テーブル・列・定義名が欠けていると、利用側がその項目を使わない場合でも開けません。同名の列が別テーブルにあっても不足の代わりにはなりません。
* 必要な構造が保たれていれば、テーブル・列・定義名の追加、列順の変更、データ行の減少や消失は許容します。
* 生成元で単一セルだった定義名が複数セルを参照すると開けません。反対に、複数セルから単一セルへの縮小や、ほかの条件を保ったままの参照位置変更は許容します。ブックスコープとシートローカルの両方が対象です。

確認に使うファイルと受け入れる構造の例は、[生成Bookの利用テスト](../CSharp/SpreadsheetAsData.CodeGenerationのテスト/コード生成アクセスのテスト.cs)を参照してください。

`Open(path, allowMissingTargets: true)` または `Open(stream, allowMissingTargets: true)` を指定すると、存在しないシート、テーブル、列、定義名を許容します。単一セルの定義名が複数セルを参照する場合は `InvalidDataException` が発生します。
この指定で開いた生成Bookの `Replace(data)` は、書き込み先テーブルまたは列が存在しない場合に、それらへの書き込みを飛ばします。定義名が不足する場合、置換時にその書き込みは許容されません。
存在する生成Tableを直接 `Replace(rows)` する場合も、書き込み先がない列を飛ばします。0.5.1では、生成Tableを直接取得する代わりに、生成Bookの `Replace(data)` を使用してください。
`Read()` や生成Tableの型付き行の列挙では欠落を許容せず、必要な要素がなければその操作で失敗します。

```csharp
using Generated;

using var book = new OrdersBook();

foreach (var order in book.Orders)
{
    Console.WriteLine(order.ProductName);
}

var data = book.Read();
data.Orders = data.Orders.ToArray();
data.Orders.First().Quantity = 3;

book.Replace(data);
book.Save();
```

## 名前変換

Excel上のブック名、シート名、テーブル名、列名、定義名は、C#識別子として使える名前へ変換します。

現在の変換では、ASCIIのcamelCaseや区切り記号をPascalCaseへ寄せ、日本語などの非ASCII文字は内部の単語境界を推測せずに扱います。
生成できない名前や、生成後に同じ名前へ衝突する名前は診断対象です。

自動変換だけでは意図した名前にならない場合は、`CodeGenerationOptions.NameMappings` で明示的に対応を指定します。

```csharp
options.NameMappings =
    new()
    {
        ["sales_detail"] = "SalesDetail",
        ["sales_detail.customer_id"] = "CustomerId",
        ["book.main_cell"] = "MainCell",
        ["sales_data.local_cell"] = "LocalCell"
    };
```

文脈付きキーは、単純キーより優先されます。
同じExcel名を、テーブル、ブック定義名、シートローカル定義名などの文脈ごとに異なるC#名へ変換できます。

## 診断

`WorkbookWrapperGenerator.GenerateDiagnostics` は、コード生成前に検出できる問題を返します。

現在は、主に次の問題を診断します。

* 有効なC#識別子を生成できないシート名
* 同じBook／Sheet型内で、定義名・シート・テーブルから生成するプロパティ名同士の衝突
* 生成プロパティ名と所属するBook／Sheet型名、生成・継承するAPIの予約名との衝突（Bookの `Read`、`Open`、`Save`、Sheetの `Name`、`Cells`、`ToString` など）
* Data型へ平坦化する定義名・テーブルのプロパティ名同士、およびData型名との衝突
* 同じ行データ型内で生成プロパティ名が衝突する列名

診断で扱っていない不一致は、生成コードの利用時に既存の `Workbook`、`Table`、`Table<T>` のAPIで検出されます。

## 現在の制約

現行のコード生成は、基本的な読み取りと書き戻しに使用するラッパーを生成します。

次はまだ対象外です。

* 複数ソースファイルへの分割生成
* `decimal` の型推論
* 数式、書式、構造化参照からの型生成
* 複数テーブル間の関連推測
* 任意のセル範囲からの型生成
* 行の追加、挿入、削除とテーブル範囲の拡張

現行版では、Excelテーブルを独立した型付きデータ集合として読み書きすることに集中します。
