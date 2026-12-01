using Marimo.SpreadsheetAsData;

var workbookPath =
    Path.Combine(
        AppContext.BaseDirectory,
        "SampleData",
        "orders.xlsx");

using var book = Workbook.Open(workbookPath);

Console.WriteLine("Typed table");
Console.WriteLine("-----------");

foreach (var order in book.ReadTable<OrderRow>("注文一覧"))
{
    Console.WriteLine(
        $"{order.ProductName}: {order.Quantity} x {order.UnitPrice:#,0} = {order.TotalPrice:#,0}");
}

Console.WriteLine();
Console.WriteLine("Raw table");
Console.WriteLine("---------");

var table = book.Tables["注文一覧"];

Console.WriteLine($"{table.Name} ({table.Worksheet.Name}!{table.Range})");

foreach (var row in table.Rows)
{
    Console.WriteLine(
        $"{row.WorksheetRowIndex}: {row["商品名"].Value} / {row["数量"].Value}");
}

/// <summary>注文表の一行を受け取り、数量と単価から明細金額を計算するサンプルの行型です。</summary>
public sealed class OrderRow
{
    /// <summary>Excel上の「商品名」に対応付けるプロパティです。</summary>
    [SpreadsheetName("商品名")]
    public string ProductName { get; set; } = "";

    /// <summary>Excel上の「数量」に対応付けるプロパティです。</summary>
    [SpreadsheetName("数量")]
    public int Quantity { get; set; }

    /// <summary>Excel上の「単価」に対応付けるプロパティです。</summary>
    [SpreadsheetName("単価")]
    public double UnitPrice { get; set; }

    /// <summary>注文の数量に単価を掛けた明細金額です。</summary>
    public double TotalPrice => Quantity * UnitPrice;
}
