# Excelの注文表を読むサンプル

NuGetパッケージ `Marimo.SpreadsheetAsData` を使って、[orders.xlsx](TableReadingSample/SampleData/orders.xlsx) の注文一覧を読み取る .NET 11 のコンソールアプリです。

[Program.cs](TableReadingSample/Program.cs) は同じ表を次の2通りで読み、結果を表示します。

* `ReadTable<OrderRow>()` を使うと、1行分の値を `OrderRow` のプロパティとして取得できます。
* `book.Tables["注文一覧"]` を使うと、列名を指定して行の値やワークシート上の行番号を直接取得できます。

このサンプルはパッケージの0.5.0を参照します。0.4.0以前から更新する場合は[移行案内](../../README.md#050への更新)を参照してください。以下のコマンドはリポジトリのルートからPowerShellで実行します。

## NuGet公開後に実行する

0.5.0をNuGetから取得できる場合は、次のコマンドで復元と実行を行えます。

```powershell
dotnet run --project .\samples\TableReadingSample\TableReadingSample\TableReadingSample.csproj
```

## NuGet公開前に実行する

0.5.0をNuGetから取得できない場合や手元のコードから動作を確かめたい場合は、先にパッケージを生成します。依存パッケージの復元には通常のNuGetソースを使います。

```powershell
dotnet pack .\CSharp\SpreadsheetAsData.slnx -c Release -o .\artifacts\nupkg
$localFeed = (Resolve-Path .\artifacts\nupkg).Path
dotnet restore .\samples\TableReadingSample\TableReadingSample\TableReadingSample.csproj --packages .\artifacts\sample-packages "-p:RestoreAdditionalProjectSources=$localFeed"
dotnet run --no-restore --project .\samples\TableReadingSample\TableReadingSample\TableReadingSample.csproj
```

## Streamから開いて編集する場合

`Program.cs`の`using var book = Workbook.Open(workbookPath);`を次の処理に置き換えると、Stream入力から編集し、別ファイルへ保存できます。

```csharp
using var stream = File.OpenRead(workbookPath);
using var book = Workbook.Open(stream);

book.Tables["注文一覧"].Rows.First()["数量"].Value = 3;
book.SaveAs("updated-orders.xlsx");
```

この例ではスコープを抜けるとブックが先に破棄され、その後で入力Streamが破棄されます。ブックを使っている間は、入力Streamを開いたままにしてください。

Streamから開いた場合、`Save()`は元Streamの内容を変更する前に`NotSupportedException`を投げます。
`Close()` / `Dispose()`も保存せず、渡したStream自体は閉じません。
`SaveAs(Stream)`で空の`MemoryStream`へも出力できます。上の例は`SaveAs(path)`でファイルへ保存します。Stream出力の例と制約は[README](../../README.md)を参照してください。
ファイルパスから開いた場合の`Save()`は、正常終了時点で元ファイルへの保存を完了します。
