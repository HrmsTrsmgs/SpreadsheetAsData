# 公開版を使うC#の最小例

.NET 11 SDKと `Marimo.SpreadsheetAsData` 0.5.2を使い、売上表から生成した型で商品名、数量、単価を表示します。この例の `sales_report.xlsx` は、[0.5.2のソースとサンプルを含むZIP](https://api.github.com/repositories/4454451/zipball/v0.5.2) の `SampleData/` にあります。

## プロジェクトを作る

```sh
dotnet new console -n SalesDemo -f net11.0
cd SalesDemo
dotnet add package Marimo.SpreadsheetAsData --version 0.5.2
```

プロジェクト内に `CodeGen` フォルダーを作り、そこへ `sales_report.xlsx` をコピーします。`SalesDemo.csproj` の `<Project>` 内に次を追加します。

```xml
<ItemGroup>
  <SpreadsheetAsData Include="CodeGen/sales_report.xlsx" />
</ItemGroup>
```

Visual Studioでは、.NET 11のコンソールアプリを作り、NuGetから同じパッケージを追加します。`CodeGen/sales_report.xlsx` をプロジェクトに追加し、ファイルのプロパティでビルドアクションを `SpreadsheetAsData` に設定すれば、上の項目を手で書く必要はありません。

## 生成した型で読む

`Program.cs` を次のコードに置き換えます。

```csharp
using SalesDemo;

using var book = SalesReportBook.Open(args[0]);

foreach (var sale in book.SalesDetail)
{
    Console.WriteLine($"{sale.ProductName}: {sale.Quantity} x {sale.UnitPrice}");
}
```

プロジェクトのフォルダーから実行します。

```sh
dotnet run -- ./CodeGen/sales_report.xlsx
```

ビルド時に `sales_report.xlsx` から `SalesReportBook` が生成され、`sales_detail` テーブルの4行が表示されます。別のプロジェクト名や `RootNamespace` を使う場合は、生成された `.g.cs` の名前空間に合わせて `using SalesDemo;` を変更します。

## 配布用テンプレートを使う

`CodeGen/sales_report.xlsx` を `Input/sales_report.xlsx` にコピーします。Excelでコピーを開き、`sales_summary` シートの `sales_detail` テーブルから見本のデータ行を取り除きます。シート、テーブル、列見出しなどの構造は残します。配布用のファイルは `SpreadsheetAsData` 項目に登録しません。

```sh
dotnet run -- ./Input/sales_report.xlsx
```

データ行がなければ、エラーにならず、何も表示しません。入力済みのファイルを受け取ったら、同じコマンドにそのパスを渡します。

## 別ファイルに保存する

既存行の数量を書き換えるには、上の `foreach` を次のコードに置き換えます。この例はデータ行があるブックを開き、入力とは別のファイルへ保存します。

```csharp
var sales = book.SalesDetail.ToArray();
sales.First().Quantity = 10;
book.SalesDetail.Replace(sales);
book.SaveAs(args[1]);
```

```sh
dotnet run -- ./CodeGen/sales_report.xlsx ./updated-sales-report.xlsx
```

同名の出力ファイルがあると置き換わるので、残したいファイルの名前は指定しないでください。確認するときは読み取り用のコードに戻し、`./updated-sales-report.xlsx` を開きます。
