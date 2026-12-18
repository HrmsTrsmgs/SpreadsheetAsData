# 生成Bookで帳票を読み書きする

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

## 一つの表だけを更新する

既存行の数量を書き換えるには、上の `foreach` を次のコードに置き換えます。この例はデータ行があるブックを開き、入力とは別のファイルへ保存します。

```csharp
var sales = book.SalesDetail.ToArray();
sales[0].Quantity = 10;
book.SalesDetail.Replace(sales);
book.SaveAs(args[1]);
```

```sh
dotnet run -- ./CodeGen/sales_report.xlsx ./updated-sales-report.xlsx
```

同名の出力ファイルがあると置き換わるので、残したいファイルの名前は指定しないでください。確認するときは読み取り用のコードに戻し、`./updated-sales-report.xlsx` を開きます。

## 帳票全体を標準版と列を省いた版に出力する

生成Bookの `Read()` は、表や定義名の値をまとめた生成Dataを返します。書き出すときは、出力先のブックに対して `Replace(data)` を呼びます。出力先の表や列を個別に探す必要はありません。

1. 見本の4行がある `CodeGen/sales_report.xlsx` を `Input/standard.xlsx` と `Input/compact.xlsx` にコピーします。先ほどの空の配布用テンプレートは使いません。
2. Excelで `compact.xlsx` の `sales_detail` から末尾の `region` **列自体**を削除します。値を消すだけでは列は残ります。どちらのコピーも型生成には使いません。
3. `Program.cs` を次の内容に置き換えます。標準版から読んだ先頭2行の数量を変更し、同じデータを両方に書き出します。

```csharp
using SalesDemo;

using var standard = SalesReportBook.Open("Input/standard.xlsx");
var data = standard.Read();
var rows = data.SalesDetail.ToArray();
rows[0].Quantity = 10;
rows[1].Quantity = 20;
data.SalesDetail = rows;

standard.Replace(data);
standard.SaveAs("standard-out.xlsx");

using var stream = File.OpenRead("Input/compact.xlsx");
using var compact = SalesReportBook.Open(stream, allowMissingTargets: true);
compact.Replace(data);
compact.SaveAs("compact-out.xlsx");
```

更新した行を `data.SalesDetail` に戻すのは、書き込み時にも同じ行インスタンスを使うためです。省略版を先に `Read()` する必要はありません。

### 保存結果を確かめる

続けて次のコードを追加し、`dotnet run` を実行します。標準版は生成行型で値を読みます。省略版は型付き行を列挙できないため、生成テーブルの `Columns` と `Rows` で構造と残った値を確認します。

```csharp
using var saved = SalesReportBook.Open("standard-out.xlsx");
Console.WriteLine(string.Join(", ", saved.SalesDetail.Select(row => row.Quantity)));

using var reduced = SalesReportBook.Open("compact-out.xlsx", allowMissingTargets: true);
var detail = reduced.SalesDetail;
Console.WriteLine(detail.Columns.Contains("region"));
Console.WriteLine(string.Join(", ", detail.Rows.Select(row => row["quantity"].Value)));
```

0.5.2では順に `10, 20, 2, 8`、`False`、`10, 20, 2, 8` です。省略列は復活せず、残した列には変更が反映されます。

### 表なし・列なし・空欄の違い

既定の `Open` は必要な表や列が欠けると失敗します。以下は **0.5.2で `allowMissingTargets: true` を指定した場合**です。ほかの必要な項目はそろっているものとします。

| 入力 | `Open` | 生成テーブルの取得 | `book.Read()` / 型付き行の列挙 | `book.Replace(data)` |
| --- | --- | --- | --- | --- |
| 表自体がない | 成功 | 取得できない | `Read()` は失敗。表がなく列挙もできない | その表を飛ばす |
| 表はあるが必要な列がない | 成功 | 成功 | どちらも失敗 | その列を飛ばす |
| 列はあり値だけ空白 | 成功 | 成功 | 列の型に従って読む | その列にも書く |

表があってデータ行がない場合は、列がそろっていれば0行として読めます。表自体がない場合も0件とみなすかはアプリ側の判断です。欠落した定義名への書き込みはスキップされません。

**0.5.1との違い：** 列を省いた表は、0.5.1では生成プロパティの取得時に失敗します。出力は上の `compact.Replace(data)` を使い、省略版の生成プロパティによる確認は行いません。0.5.2では表が存在すれば、特定の表だけを更新する `compact.SalesDetail.Replace(rows)` でも省略列を飛ばせます。

## 見本と配布物で確認すること

- **日時と空欄**：生成用の同じ列に、日時の実値と日時書式を持つセル、値のないセルを用意します。生成された列が `DateTime?`（0.5.1以降、0.5.0では `dynamic`）で、空欄を `null` として読めることを確認します。全行を空欄にすると `string` になるため、配布用から再生成したり、日時を文字列に変えたりしません。
- **未記入とFALSE**：Excelの真偽値と空欄を混ぜて `bool?` を生成します。例えば商品名を書いた行だけ確認欄を必須にするなら、`!string.IsNullOrWhiteSpace(row.ProductName) && row.Confirmed is null` を入力漏れとします。`false` は回答済みです。`bool` では空欄も `false` になり、区別できません。ここでの `Confirmed` は確認欄を追加した帳票の例です。
- **配布物**：生成用と配布用が同じファイル名でも、ビルド・公開先の相対パスと実際の配布ファイルを確認します。見本付きのコピーを配らず、配布用を明示的に開いて、見本値が残っていないことを確かめます。

## 出力する明細と既存行の数を比べる

0.5.2の `Replace` は、読み取れる既存行と入力を先頭から順に対応させます。見た目の余白やテーブル範囲だけで判断せず、標準版では `book.SalesDetail.Count()`、型付き列挙ができない省略版では `book.SalesDetail.Rows.Count()` で確認します。

| 4件を書き出す例 | 結果と判断 |
| --- | --- |
| 既存4行 | 4件すべてを書き換えます。 |
| 既存3行 | 4件目は書かれません。全件必要なら、書き込み前に行を用意するか、出力を中止します。 |
| 既存6行 | 末尾2行は空白でも値があってもそのまま残ります。余白を残すか、不要な値を消すかは帳票の要件に従います。 |

行の追加・削除などの構造変更と、生成型による値の書き込みは別の操作です。
