# SpreadsheetAsData

Excelをインストールせずに、C#からExcelファイル（`.xlsx`）を読み書きするライブラリです。
売上や注文などの表をC#のオブジェクトとして読み込み、既存のExcelファイルにデータを書き戻せます。

## Windowsで開発を始める

**`開発環境セットアップ/開発環境をセットアップ.cmd` をダブルクリックしてください。** PowerShell 7、VS Code、Git、GitHub CLI（`gh`）、ripgrepを用意します。.NET 11 SDKを用意し、C#版のビルド・テストを確認します。Ruby版には別の入口があります。 [手動セットアップ](docs/development-environment.md)

## まずできること

| やりたいこと | 使う機能 |
| --- | --- |
| 同じ形式のExcelファイルを繰り返し扱う | [ExcelからC#コードを生成する](#最初のチュートリアル)と、シート・テーブル・列をC#のプロパティで指定できます。 |
| Excelテーブルの各行を自分のC#型で受け取る | [`ReadTable<T>()` を使う](#型付きテーブルとして読む)と、列の値が指定した型のプロパティに入ります。 |
| 名前で表やセルにアクセスする | [テーブルを直接読む](#excelテーブルを直接読む)ほか、[定義名やセル番地から範囲を取得する](#定義名とセル範囲を読む)方法もあります。 |
| データを更新して保存する | [セル・セル範囲・既存のテーブル行を書き換える](#書き込みと保存)ことができます。 |

通常は、実行時APIとコード生成をまとめた [NuGetパッケージ Marimo.SpreadsheetAsData](https://www.nuget.org/packages/Marimo.SpreadsheetAsData/0.5.2) を利用します。このREADMEの例は0.5.2向けです。0.4.0以前から更新する場合は[移行案内](#050への更新)を、対応している操作は[現行公開版の範囲](docs/public-release-scope.md)を参照してください。

## デモ動画

Visual StudioでプロジェクトとExcelファイルを追加し、生成した型を使ってテーブルを読み取る流れを紹介します。

[Visual StudioでExcelファイルから型付きコードを生成するデモ動画をダウンロードする](https://github.com/HrmsTrsmgs/SpreadsheetAsData/raw/refs/heads/main/docs/assets/visual-studio-code-generation-demo.mp4)

## 最初のチュートリアル

サンプルの [sales_report.xlsx](SampleData/sales_report.xlsx) からC#の型を生成し、`sales_summary` シートにある `sales_detail` テーブルの商品名、数量、単価を表示します。

NuGetのパッケージページで読んでいる場合は、[0.5.2のソースとサンプルを含むZIPをダウンロード](https://api.github.com/repositories/4454451/zipball/v0.5.2)し、展開したフォルダーの `SampleData/sales_report.xlsx` を使用してください。リポジトリ内の別ファイルへの相対リンクはNuGetでは開けません。詳しい文書を読むには、パッケージページの「Project website」からGitHubのREADMEを開いてください。

0.5.2は .NET 11を対象にしています。ビルド時のコード生成にはMSBuild 18.12以降が必要です（.NET 11 SDK、または .NET 11に対応したVisual Studio）。

### Visual Studioから使う

1. Visual Studioで、.NET 11を対象にした `SpreadsheetTutorial` というコンソールアプリを作成する。
2. ［NuGet パッケージの管理］から `Marimo.SpreadsheetAsData` 0.5.2を追加する。
3. プロジェクト内に `SampleData` フォルダーを作り、`sales_report.xlsx` を追加する。
4. 追加した `sales_report.xlsx` のプロパティで、［ビルド アクション］を `SpreadsheetAsData` に変更する。
5. `Program.cs` を次のコードに置き換え、アプリを実行する。

```csharp
using SpreadsheetTutorial;

using var book = new SalesReportBook();

foreach (var sale in book.SalesDetail)
{
    Console.WriteLine(
        $"{sale.ProductName}: {sale.Quantity} x {sale.UnitPrice}");
}
```

`SalesReportBook`、`SalesDetail`、`ProductName` は、それぞれExcelのファイル名、テーブル名、列名から生成されます。別のプロジェクト名を使った場合は、`using SpreadsheetTutorial;` をそのプロジェクトの名前空間に置き換えてください。

ビルドすると、Excelファイルの隣に生成された `.g.cs` が自動でコンパイル対象に加わります。元のExcelファイルは相対パスを保ったまま実行先にもコピーされます。この例の `new SalesReportBook()` は実行先の `SampleData/sales_report.xlsx` を開きます。`Save()` の保存先もそのコピーです。

### CLIから同じことを行う

このリポジトリのルートからPowerShellで次を実行し、サンプルのExcelファイルを新しいコンソールアプリへコピーします。

```powershell
$salesReport = (Resolve-Path .\SampleData\sales_report.xlsx).Path
dotnet new console -n SpreadsheetTutorial -f net11.0
cd .\SpreadsheetTutorial
dotnet add package Marimo.SpreadsheetAsData --version 0.5.2
mkdir SampleData
Copy-Item $salesReport .\SampleData\sales_report.xlsx
```

`SpreadsheetTutorial.csproj` に、対象Excelファイルを `SpreadsheetAsData` 項目として追加します。

```xml
<ItemGroup>
  <SpreadsheetAsData Include="SampleData\sales_report.xlsx" />
</ItemGroup>
```

`Program.cs` を[上のVisual Studioの手順と同じコード](#visual-studioから使う)に置き換えます。次のコマンドで、ビルド時にC#コードを生成してからアプリを実行します。

```powershell
dotnet run
```

## Codexで使う

[利用者向けSkill](.agents/skills/spreadsheet-as-data/)には、型の生成に必要な見本データ、空の入力テンプレートの配り方、公開版で動く最小例をまとめています。ライブラリ自体の開発用ではなく、SpreadsheetAsDataを使うC#プロジェクトに導入できます。

1. GitHubでこのリポジトリを開き、［Code］→［Download ZIP］で取得して展開します。すでにクローンしている場合はそのコピーを使えます。
2. 展開した `.agents/skills/spreadsheet-as-data/` をフォルダーごと、利用側リポジトリの同じ相対位置にコピーします。
3. 利用側リポジトリをCodexで開き、例えば「`$spreadsheet-as-data` を使って、見本付きのExcelから型を生成し、配布用テンプレートを開く処理を追加して」と依頼します。

## よく使う読み取り例

次の例では、生成された型、手書きの型、テーブルやセルへの直接アクセスを用途に応じて使い分けます。必要なファイル名・テーブル名・列名は、手元のファイルに合わせて置き換えてください。

### 生成された型付きコードで読む

NuGetパッケージを参照しているVisual Studioプロジェクトでは、Excelファイルのビルドアクションから型付きコードを生成できます。
たとえば `orders.xlsx` を `SpreadsheetAsData` ビルドアクションにすると、ブック、ワークシート、定義名、Excelテーブル、行データを表す型を利用できます。

```csharp
using MyApp;

using var book = new OrdersBook();

foreach (var order in book.Orders)
{
    Console.WriteLine(order.ProductName);
}
```

### 型付きテーブルとして読む

手書きのC#型を `ReadTable<T>()` に渡すと、Excelテーブルの行をその型のオブジェクトとして読めます。列名とプロパティ名が異なる場合は、`SpreadsheetName` 属性にExcelの列名を書きます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");

foreach (var order in book.ReadTable<OrderRow>("注文一覧"))
{
    Console.WriteLine(
        $"{order.ProductName}: {order.Quantity * order.UnitPrice}");
}

public sealed class OrderRow
{
    [SpreadsheetName("商品名")]
    public string ProductName { get; set; } = "";

    [SpreadsheetName("数量")]
    public int Quantity { get; set; }

    [SpreadsheetName("単価")]
    public double UnitPrice { get; set; }
}
```

列名とプロパティ名が同じ場合は、属性を書かずに読み取れます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("customers.xlsx");

var customers = book.ReadTable<CustomerRow>("Customers");

public sealed class CustomerRow
{
    public string Name { get; set; } = "";

    public int Age { get; set; }
}
```

型付きテーブルでは、`int`、`double`、`bool`、`string`、`DateTime` と、数値・真偽値のnullable型を扱います。`object` / `dynamic` は元のセル値を保持します。
対応する列がない場合、変換できない値がある場合、同じ列へ複数のプロパティを対応付けた場合は `TableMappingException` で失敗します。

### Excelテーブルを直接読む

列名やセルの位置を調べながら表を読みたいときは、`book.Tables` からテーブルを取得します。C#の行型を用意する必要はありません。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");

var table = book.Tables["注文一覧"];

Console.WriteLine(table.Name);
Console.WriteLine(table.Worksheet.Name);
Console.WriteLine(table.Range);

foreach (var column in table.Columns)
{
    Console.WriteLine($"{column.Ordinal}: {column.Name}");
}

foreach (var row in table.Rows)
{
    var productName = row["商品名"].Value;
    var quantity = row["数量"].Value;

    Console.WriteLine(
        $"{row.WorksheetRowIndex}: {productName} x {quantity}");
}
```

`TableRow` では、列名、列位置、`TableColumn` からセルを取得できます。

```csharp
var firstRow = table.Rows.First();

var byName = firstRow["商品名"];
var byOrdinal = firstRow[0];
var byColumn = firstRow[table.Columns["商品名"]];
```

### 定義名とセル範囲を読む

Excelで名前を付けたセルや範囲は、ブックまたはシートの `Range` から名前で取得できます。セル番地（`A1` など）でも範囲を指定できます。名前で取得した範囲では、`CellRange.Name` と `ToString()` がその名前を返します。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("report.xlsx");

var namedRange = book.Range["集計範囲"];

Console.WriteLine(namedRange.Name);
Console.WriteLine(namedRange.TopLeftCell.Value);
Console.WriteLine(namedRange.BottomRightCell.Value);

var sheet = book.Sheets["売上"];
var range = sheet.Range["A1", "C10"];

Console.WriteLine(range.TopLeftCell.Reference);
Console.WriteLine(range.BottomRightCell.Reference);
```

定義名が単一セルを表す場合は、`Cell` から直接取得できます。

```csharp
var total = book.Cell["総合計"].Value;
```

### ワークシートとセルを読む

シート名とセル番地、または行・列の番号を指定してセルを直接取得できます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("Book1.xlsx");

var sheet = book.Sheets["いろいろなデータ"];

var number = sheet.Cells["A1"].Value;
var text = sheet.Cells["A3"].Value;
var cell = sheet.Cells[1, 1];

Console.WriteLine(cell.Reference);
Console.WriteLine(cell.RowIndex);
Console.WriteLine(cell.ColumnIndex);
```

`Cell.Value` は現在、セルの内容に応じて次の値を返します。

* 空白セル: `BlankValue`
* 数値セル: `double`
* 真偽値セル: `bool`
* 共有文字列・直接文字列セル: `string`
* 日時として認識したセル: `DateTime`

型付きテーブルでは、空白を `string` には空文字列、`int`・`double` には0、`bool` にはfalseとして読み込みます。
`int?`・`double?`・`bool?` では空白をnullとして保持します。
型付き `Replace()` はnullと空文字列を空白セルとして書き込みます。低水準の `Cell.Value` の扱いとは区別しています。
0.5.0で読み取った空白を保持して書き戻す場合は、`BlankValue` をそのまま代入せず `null` を指定してください。0.5.1では `BlankValue` をそのまま書き戻せます。
列型の自動生成も含めた詳細は、[型付き読み書き](docs/typed-reading.md)を参照してください。

## 書き込みと保存

生成された型付きTableでは、読み取った行を変更して既存のExcelテーブル行へ書き戻せます。

```csharp
using MyApp;

using var book = OrdersBook.Open("orders.xlsx");
var orders = book.Orders.ToArray();

orders.First().Quantity = 3;

book.Orders.Replace(orders);
book.Save();
```

`Workbook.Read<T>()` でブック全体をデータオブジェクトへ読み込み、変更後に `Workbook.Replace<T>()` で定義名とExcelテーブルへ書き戻すこともできます。
手書きのデータクラスでも、Excelの定義名・テーブル名をC#識別子へ自動変換してプロパティ名と照合します。
例えば、定義名 `customer_name` は `CustomerName`、テーブル名 `sales_detail` は `SalesDetail` へ、属性なしで対応します。
別の名前のプロパティを使う場合は `SpreadsheetName` 属性で元のExcel名を指定でき、属性の指定が自動対応より優先されます。
詳しい例とシートローカル定義名の扱いは、[ブック全体のデータ対応](docs/typed-reading.md#3-ブック全体をデータオブジェクトへ対応付ける)を参照してください。

生成されたBook型では、型引数を指定せずに `Read()` と `Replace()` を呼び出せます。

セルとセル範囲は、非型付きAPIから直接書き換えられます。

```csharp
using Marimo.SpreadsheetAsData;

using var book = Workbook.Open("orders.xlsx");

book.Sheets["Input"].Cells["B2"].Value = "Confirmed";
book.Range["InputRange"].Values =
[
    ["A", 1],
    ["B", 2]
];

book.SaveAs("updated-orders.xlsx");
```

| 保存先 | 使うメソッド |
| --- | --- |
| ファイルパスで開いた元のファイル | `Save()` |
| 別ファイル | `SaveAs(path)` |
| 別の `MemoryStream` | `SaveAs(Stream)`（0.4.0以降） |

`Save()` は一時ファイルへの書き出しを済ませてから元のファイルを置換し、正常終了時に保存が完了します。置換時に元ファイルの保持を一時解除するため、その間に別のプロセスが書き込んだり変更したりするのを検出・防止できるとは限りません。

`Stream` から開いたブックには `SaveAs` を使います。この場合に `Save()` を呼ぶと、入力Streamを変更する前に `NotSupportedException` が発生します。`Close()` と `Dispose()` はリソースを解放します。入力 `Stream` は呼び出し側が管理します。ブックを使い終えるまで入力を開いておき、先にブックを破棄してから入力 `Stream` を破棄してください。保存は明示的に行います。

別の `MemoryStream` に保存して読み直す例です。ダウンロードやHTTPレスポンスへの転送は呼び出し側で行います。

```csharp
using var output = new MemoryStream();
book.SaveAs(output);
output.Position = 0;
using var saved = Workbook.Open(output);
```

出力先には読み取りと書き込みが可能なStreamを指定してください。`FileStream` を使う場合は `FileAccess.ReadWrite` で開きます。現在位置によらず先頭から保存し、既存内容を置き換えて古い末尾を残しません。保存後の`Position`は保証しないため、読み直す側で先頭へ戻してください。入力と同じStreamインスタンスへの保存は、書き込み前に`NotSupportedException`で拒否します。出力途中の失敗は例外として通知し、元ファイル・元Streamは変更せず、出力Streamも閉じません。出力先には途中までの内容が残り得るため、巻き戻しは保証しません。
別Streamへの保存は元ファイル・元Streamを変更せず、各出力は保存時点の内容を保持します。出力Streamは呼び出し側で破棄してください。書き込み不可の出力先は、内容を変更する前に`NotSupportedException`で拒否します。
Stream入力からファイルへ保存する例は、[サンプルの説明](samples/TableReadingSample/README.md#streamから開いて編集する場合)を参照してください。

`CellRange.Values` へ設定する値は、対象範囲と同じ行数・列数である必要があります。
`Table<T>.Replace()` は既存行をワークシート上の順序で置き換えます。行の追加、挿入、削除、テーブル範囲の拡張はまだ扱いません。

## コード生成の詳しい設定

NuGetパッケージを参照しているVisual Studioプロジェクトでは、Excelファイルのビルドアクションから型付きコードを生成できます。
通常の `None` や `Content` として追加したExcelファイルは、コード生成対象になりません。
対象にするファイルだけ、ビルドアクションを `SpreadsheetAsData` へ変更してください。

生成ファイルはExcelファイルの隣に、`*.SpreadsheetAsData.g.cs` という名前で出力されます。
Visual Studioでは元Excelファイルに紐づく生成コードとして確認できます。
生成ファイルは手で編集せず、通常はGit管理に含めません。
このリポジトリでは `*.SpreadsheetAsData.g.cs` を `.gitignore` に登録しています。

Visual Studio以外で明示的に設定する場合は、プロジェクトファイルへ次の項目を追加します。

```xml
<ItemGroup>
  <SpreadsheetAsData Include="Schemas\注文.xlsx" />
</ItemGroup>
```

生成先の名前空間は、既定ではプロジェクトの `RootNamespace` です。
同名のシートやテーブルを持つ複数のExcelファイルを併用するときは、各項目の `Namespace` で生成型を分離できます。
フォルダを分けるだけではC#の型名衝突は解消しません。

```xml
<ItemGroup>
  <SpreadsheetAsData Include="Orders\Master.xlsx" Namespace="MyApp.Orders" />
  <SpreadsheetAsData Include="Archive\Master.xlsx" Namespace="MyApp.Archive" />
</ItemGroup>
```

この場合は `MyApp.Orders.MasterBook` と `MyApp.Archive.MasterBook` を使用します。
`Namespace` の変更・解除でも生成し直します。空または未指定なら `RootNamespace` を使い、それも空なら `Generated` になります。
同じ名前空間内に生成型名の重複が残る場合は、C#のコンパイルエラーになります。必要に応じて名前空間を分けるか、以下の辞書で生成名を変更してください。

識別子名を調整したい場合は、Excelファイルごとに任意のJSON辞書を置けます。
辞書ファイル名は、Excelファイルの拡張子を除いた名前に `.spreadsheetasdata.json` を付けます。

```text
SampleProject/
├─ SampleProject.csproj
├─ 注文.spreadsheetasdata.json
└─ Schemas/
   └─ 注文.xlsx
```

Excelファイルごとに個別の辞書を使う場合は、Excelファイルと同じディレクトリへ置きます。

```text
SampleProject/
└─ Schemas/
   ├─ 注文.xlsx
   └─ 注文.spreadsheetasdata.json
```

同じ名前の辞書が両方にある場合は、Excelファイルと同じディレクトリの辞書を優先します。
辞書ファイルはプロジェクトへ追加しなくても、ビルド時にディスク上から検出します。
辞書には、既定変換から変更したい名称だけを書きます。
辞書にない名称は既定規則で変換されます。

```json
{
  "注文一覧": "Orders",
  "注文一覧.商品名": "ProductName"
}
```

文脈付きキーを使うと、同じ元名でもテーブルやシートごとに別の生成名を指定できます。
異なるディレクトリに同名Excelファイルがあり、別々の辞書が必要な場合は、それぞれのExcelファイルの隣へ辞書を置いてください。

コードから直接生成する場合は、`Marimo.SpreadsheetAsData.CodeGeneration` の `WorkbookWrapperGenerator.GenerateSources` を使用します。
このAPIはC#ソース文字列の配列を返します。
MSBuild連携も同じ生成処理と診断処理を使用します。

MSBuild連携では、生成Book型の引数なしコンストラクターは `AppContext.BaseDirectory` を基準に、出力先にコピーされたExcelファイルを開きます。
0.5.0で `TargetPath` などを使ってコピー先の相対パスを変えた場合は、引数なしコンストラクターではなく、コピー先を指定した `Open(path)` を使用してください。
生成Book型を別プロジェクトから使う場合は、利用側アプリの実行先に同じ相対パスでExcelファイルを配置するか、`Open(path)` で明示的に開いてください。
生成Bookの `Open(path)` / `Open(stream)` は既定で生成元との構造を照合します。必要なExcelテーブルはブック全体から名前で照合するため、同じ名前と必要な列を保って別のシートへ移動しても開けます。欠落した書き込み先を許容する場合は `allowMissingTargets: true` を指定してください。この指定で開いた生成Bookの `Replace(data)` は、存在しないテーブルや列への書き込みを飛ばします。
生成前に検出できる名前衝突や無効名は `WorkbookWrapperGenerator.GenerateDiagnostics` で確認できます。
詳しい規則は [型付き読み書き](docs/typed-reading.md) を参照してください。

## 設計方針

Excelのセルやテーブルを、C#から使いやすいAPIで扱うことを重視しています。内部で使うOpen XML SDKの型は、通常の利用コードでは意識する必要がありません。v0.xの間はAPIの見直しによって互換性が変わることがあります。設計の理由や経緯は[設計文書](docs/design.md)にまとめています。

## ドキュメント

* [プロジェクト概要](docs/project-overview.md)
* [設計方針](docs/design.md)
* [現行公開版の範囲](docs/public-release-scope.md)
* [開発計画の管理先と未決事項](docs/roadmap.md)
* [型付き読み書き](docs/typed-reading.md)

## ビルドとテスト

C#版は `CSharp/SpreadsheetAsData.slnx` に含まれています。
ライブラリ本体とテストプロジェクトは `net11.0` を対象にしています。
C#の言語バージョンは .NET 11 SDKの既定であるC# 15です。生成コードの構文は変更していません。

このリポジトリのPowerShellスクリプトは、PowerShell 7以降の `pwsh` で実行します。
Windows PowerShell 5.1の `powershell.exe` とPowerShell 7の `pwsh.exe` は同じマシンに共存できますが、このリポジトリでは `pwsh` を明示して使います。
開発環境の前提は次のコマンドで確認できます。

```powershell
pwsh -NoProfile -File .\scripts\Test-DevelopmentEnvironment.ps1
```

初回セットアップでは、次のスクリプトを実行します。

```powershell
pwsh -NoProfile -File .\scripts\Initialize-DevelopmentEnvironment.ps1
```

このスクリプトは、開発環境の前提を確認したうえで、.NETローカルツールとC#ソリューションのNuGetパッケージを復元します。
PowerShell 7、.NET 11 SDK、Gitなどの導入自体は行いません。

.NET 11 SDKが入っている環境では、次のコマンドでビルドとテストを実行できます。テストはMicrosoft.Testing.Platformで実行します。

```powershell
dotnet build .\CSharp\SpreadsheetAsData.slnx
dotnet test .\CSharp\SpreadsheetAsData.slnx
```

整形と基本的なスタイルチェックは `.editorconfig` に定義しています。

```powershell
dotnet format .\CSharp\SpreadsheetAsData.slnx --verify-no-changes --no-restore --severity warn
```

## NuGetパッケージ

### 0.5.0への更新

アプリの対象フレームワークを `net11.0` へ変更し、参照するパッケージを0.5.0へ揃えてからC#コードを再生成してください。.NET 10のアプリでは0.4.0を使用してください。

* 対応する日時書式のセルやStrict Open XML形式の日時セルを `DateTime` として読み取ります。日時だけを含むテーブル列からは `DateTime` のプロパティを生成します。以前は数値として扱っていた列が、再生成後は日時型になる場合があります。
* 既知の制約: 1904日付システムのブックでは `DateTime` を書き込まないでください。保存時に書き込んだ値の起点が補正されず、日付が1462日ずれます。
* 生成Bookは、既定では生成元に必要な項目が欠けているブックを拒否します。欠落を許容して開く必要がある場合は `Open(path, allowMissingTargets: true)` またはStream版を使ってください。詳しくは[生成Bookの利用](docs/typed-reading.md#生成bookの利用)を参照してください。
* 定義名の数値・文字列・真偽値の定数と、外部単一セル参照に保存された値を読み取れます。数式の計算や外部ファイルの更新は行いません。

### 0.4.0への更新

0.4.0は、0.3.0からの名前変更を含む更新です。参照している各パッケージを0.4.0へ揃え、次の変更を反映してください。

* 名前空間を`Marimo.SpreadSheetAsData`から`Marimo.SpreadsheetAsData`へ変更します。利用側の`using`や完全修飾名を更新してください。
* `SpreadSheetName`属性を`SpreadsheetName`へ変更します。
* アセンブリ名、プロジェクト名、NuGetパッケージIDの表記も`SpreadsheetAsData`へ統一します。
* 生成コードは再生成してください。ビルドアクション`SpreadsheetAsData`と生成ファイルの拡張子`.SpreadsheetAsData.g.cs`は変更しません。
* 旧名の互換APIは追加しません。公開済み0.3.0の内容は変更しません。

そのほか、次の変更があります。

* MSBuild連携はExcelファイルを実行先へコピーします。生成Bookの引数なしコンストラクターは、生成元ではなく実行先のコピーを開きます。別の場所のファイルを開く場合は`Open(path)`を使用してください。
* `SaveAs(Stream)`で別の出力Streamへ保存できます。入力と同じStreamへの保存と、Stream入力の`Save()`は禁止したままです。出力先は呼び出し側が管理し、ライブラリは閉じません。
* ファイルへの`Save()`と`SaveAs(path)`は、一時ファイルへの出力完了後に保存先へ反映します。排他制御の制約は[保存の説明](#書き込みと保存)を参照してください。
* セルに値を代入すると、そのセルの既存数式を削除し、ブックに再計算を要求します。ライブラリ自身は数式を計算しません。
* Open XML SDKを3.5.1へ更新し、欠落属性の検証と列名解析の桁あふれ対策を追加しました。

### 0.3.0への更新

0.3.0は、0.2.xからの互換性変更を含む更新です。4パッケージのバージョンを揃え、Excelからコードを再生成してください。

* セル・範囲・既存テーブル行の書き込みと、ブック全体の `Read<T>()` / `Replace<T>()` に対応しました。
* 生成Bookには、型引数なしの `Read()` / `Replace(Data)` を用意しています。
* 生成された名前付きセル・範囲のプロパティは、`Cell` / `CellRange` ではなく値を直接読み書きします。利用コードの `.Value` / `.Values` は取り除いてください。非生成APIは変更しません。
* Excel名を指定する属性は `SpreadSheetName` に統一しました。旧 `SpreadsheetColumn` 属性の利用箇所は置き換えてください（0.4.0では上記のとおり`SpreadsheetName`へ改名しています）。
* 生成Bookの `Open()` は、必要なシート・テーブル・列・定義名などの不足を検出します。
* Stream入力に対応しましたが、元Streamへの `Save()` は禁止です。編集結果は `SaveAs(path)` で別ファイルへ保存します。Close/Disposeでは保存しません。
* 複数ブックで生成型名が重なる場合は、Excel項目ごとの `Namespace` を指定できます。

### パッケージの選択

通常は `Marimo.SpreadsheetAsData` を参照してください。Excelの読み書き、C#コードの生成、Visual StudioとMSBuildからのコード生成に必要な機能がそろいます。

使う機能に合わせて個別のパッケージも選べます。

* `Marimo.SpreadsheetAsData.Core`: `Workbook`、`Worksheet`、`Table` などの実行時ライブラリ
* `Marimo.SpreadsheetAsData.CodeGeneration`: `.xlsx` から型付き読み書きコードを生成するAPI
* `Marimo.SpreadsheetAsData.Build`: Visual StudioとMSBuildからコード生成を起動するビルドタスク

#### ローカルでパッケージを生成する

このリポジトリのルートで次のコマンドを実行します。

```powershell
dotnet pack .\CSharp\SpreadsheetAsData.slnx -c Release -o .\artifacts\nupkg
```

生成されたパッケージは `artifacts\nupkg\` に出力されます。
NuGet.orgへ公開する前にローカルで別プロジェクトから確認する場合は、検証先プロジェクトに `PackageReference` を追加します。NuGet.orgが有効な通常のNuGet設定に、ローカルパッケージ出力先を追加して復元します。

```xml
<PackageReference Include="Marimo.SpreadsheetAsData" Version="0.5.2" />
```

```powershell
$localFeed = (Resolve-Path .\artifacts\nupkg).Path
dotnet restore .\YourProject.csproj "-p:RestoreAdditionalProjectSources=$localFeed"
```

NuGetから取得する場合は、利用するプロジェクトのフォルダーで次のコマンドを実行します。

```powershell
dotnet add package Marimo.SpreadsheetAsData --version 0.5.2
```

## サンプル

[注文表を読むサンプル](samples/TableReadingSample/README.md)では、NuGetパッケージを参照した小さなアプリを実行し、Excelテーブルを型に対応付ける方法と、列名で直接読む方法を確認できます。

## APIドキュメント

C#版のAPIドキュメントは、XMLドキュメントコメントからDocFXで生成します。
生成には、リポジトリに含めているローカル.NETツール設定を使用します。

ローカルでブラウザ表示まで行う場合は、次のスクリプトを使用します。

```powershell
pwsh -NoProfile -File .\scripts\serve-csharp-api-docs.ps1
```

スクリプトは必要な.NETローカルツールを復元し、DocFXでHTMLを生成してからローカルWebサーバーを起動します。
コンソールに表示されたURLをブラウザで開くと、生成されたAPIドキュメントを確認できます。
確認を終えるときは、コマンドを実行しているターミナルで `Ctrl+C` を押してサーバーを停止します。

HTML生成だけを確認する場合は、次のように実行します。

```powershell
pwsh -NoProfile -File .\scripts\serve-csharp-api-docs.ps1 -BuildOnly
```

生成されたHTMLは `docs/api/csharp/_site/` に出力されます。
DocFXが生成する `docs/api/csharp/metadata/` と `docs/api/csharp/_site/` は、再生成できる成果物としてGit管理に含めません。

C# APIドキュメントの公開先は [GitHub Pages](https://hrmstrsmgs.github.io/SpreadsheetAsData/api/csharp/) です。公開サイトは `main` から生成するため、NuGet 0.5.2に含まれない変更も表示されます。0.5.2の対応範囲は[現行公開版の範囲](docs/public-release-scope.md)を参照してください。

## 制約

NuGetパッケージ公開後も、リポジトリの最新コードには未公開の変更が含まれる場合があります。

現行C#版は、セル値、セル範囲、既存のExcelテーブル行の書き換えと保存に対応しています。
行の追加、挿入、削除、テーブル範囲の拡張、数式計算、書式操作はまだ扱いません。

C#版を優先して整備しています。[Ruby版の説明](ruby/README.md)も参照できます。
