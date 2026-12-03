using AwesomeAssertions;
using DocumentFormat.OpenXml;
using Marimo.SpreadsheetAsData;
using Xunit;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>ワークシートと親ブックの関係、およびシートを起点として取得できるセルや範囲を検証します。</summary>
public class Worksheetのテスト : IDisposable
{

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    Workbook? defaultBook;
    /// <summary>既定のシートが必要なテストでのみ入力ブックを開きます。</summary>
    Workbook Book => defaultBook ??= Workbook.Open(@"TestData\Book1.xlsx");
    /// <summary>各テストが入力ブックから取得して検証する Worksheet です。</summary>
    Worksheet Tested => Book.Sheets["Sheet1"];
    /// <summary>複数の種類のセルを含む、読み取り対象のシートです。</summary>
    Worksheet Data => Book.Sheets["いろいろなデータ"];

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        defaultBook?.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>Nameはシート名を返します。</summary>
    [Fact]
    public void Nameはシート名を返します()
    {
        Tested.Name.Should().Be("Sheet1");
    }

    /// <summary>Nameは日本語で指定したシート名も適切に扱います。</summary>
    [Fact]
    public void Nameは日本語で指定したシート名も適切に扱います()
    {
        Data.Name.Should().Be("いろいろなデータ");
    }

    /// <summary>ToStringはシート名を返します。</summary>
    [Fact]
    public void ToStringはシート名を返します()
    {
        Tested.ToString().Should().Be("Sheet1");
        Data.ToString().Should().Be("いろいろなデータ");
    }

    /// <summary>Bookは所属しているWorkbookを取得します。</summary>
    [Fact]
    public void Bookは所属しているWorkbookを取得します()
    {
        Tested.Book.Should().BeSameAs(Book);
    }

    /// <summary>SDK上に存在する関係IDの属性が値を持たないとき、パートへのアクセスは失敗します。</summary>
    [Fact]
    public void WorksheetPartは値を持たない関係IDの属性を拒否します()
    {
        Book.WorkbookXml.Descendants<Spreadsheet.Sheet>().First().Id = new StringValue();

        FluentActions.Invoking(() => Tested.WorksheetPart).Should().Throw<InvalidOperationException>();
    }

    /// <summary>ローカルシート番号の決定には、現在の一覧で名前が一意に対応する必要があります。</summary>
    [Theory]
    [InlineData("Unknown")]
    [InlineData("Sheet1")]
    public void LocalSheetIdは名前に対応する位置が一意でない場合に失敗します(string name)
    {
        ((Worksheet[])Book.Sheets.Values)[1] = new Worksheet(Book, "Sheet1");

        FluentActions.Invoking(() => new Worksheet(Book, name).LocalSheetId)
            .Should().Throw<InvalidOperationException>();
    }

    /// <summary>別のシートで同じ座標を指定しても、セルキャッシュのインスタンスは共有しません。</summary>
    [Fact]
    public void 異なるシートの同じ座標は別々のセルを返します()
    {
        Tested.Cells["A1"].Should().NotBeSameAs(Data.Cells["A1"]);
    }

    /// <summary>CellsはA1形式の参照からセルを取得します。</summary>
    [Fact]
    public void CellsはA1形式の参照からセルを取得します()
    {
        Tested.Cells["C3"].Reference.Should().Be("C3");
    }

    /// <summary>Cellsはセルの参照文字列に存在しないセル名を指定した時にFormatExceptionを投げます。</summary>
    [Fact]
    public void Cellsはセルの参照文字列に存在しないセル名を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => Tested.Cells["a1"]
        ).Should().Throw<FormatException>();
    }

    /// <summary>Cellsは空のセルも取得します。</summary>
    [Fact]
    public void Cellsは空のセルも取得します()
    {
        Tested.Cells["B1"].Reference.Should().Be("B1");
    }

    /// <summary>Cellsは同じセル参照に同じオブジェクトを返します。</summary>
    [Fact]
    public void Cellsは同じセル参照に同じオブジェクトを返します()
    {
        Tested.Cells["A1"].Should().BeSameAs(Tested.Cells["A1"]);
    }

    /// <summary>Cellsはセルの座標を数値で指定してセル取得します。</summary>
    [Fact]
    public void Cellsはセルの座標を数値で指定してセル取得します()
    {
        Tested.Cells[3, 3].Reference.Should().Be("C3");
    }

    /// <summary>Cellsは指定方法が違っても同じセルの場合は同じオブジェクトを取得します。</summary>
    [Fact]
    public void Cellsは指定方法が違っても同じセルの場合は同じオブジェクトを取得します()
    {
        Tested.Cells[1, 1].Should().BeSameAs(Tested.Cells["A1"]);
    }

    /// <summary>CellsはCellNameを指定してセル取得します。</summary>
    [Fact]
    public void CellsはCellNameを指定してセル取得します()
    {
        Tested.Cells[CellName.Parse("C3")].Reference.Should().Be("C3");
    }

    /// <summary>CellsはCellNameと文字列で同じセルの場合は同じオブジェクトを取得します。</summary>
    [Fact]
    public void CellsはCellNameと文字列で同じセルの場合は同じオブジェクトを取得します()
    {
        Tested.Cells[CellName.Parse("A1")].Should().BeSameAs(Tested.Cells["A1"]);
    }

    /// <summary>Rangeは2引数を指定して範囲を取得します。</summary>
    [Fact]
    public void Rangeは2引数を指定して範囲を取得します()
    {
        Tested.Range["A1", "C3"].ToString().Should().Be("A1:C3");
        Tested.Range["B2", "B2"].ToString().Should().Be("B2:B2");
    }

    /// <summary>Rangeは単一セル参照を単一セル範囲として取得します。</summary>
    [Fact]
    public void Rangeは単一セル参照を単一セル範囲として取得します()
    {
        Tested.Range["A1"].ToString().Should().Be("A1:A1");
    }

    /// <summary>Rangeは両端の参照が同じ場合に同じ範囲を返します。</summary>
    [Fact]
    public void Rangeは両端の参照が同じ場合に同じ範囲を返します()
    {
        Tested.Range["A1", "C3"].Should().BeSameAs(Tested.Range["A1", "C3"]);
    }

    /// <summary>RangeはCellNameを指定して範囲を取得します。</summary>
    [Fact]
    public void RangeはCellNameを指定して範囲を取得します()
    {
        Tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .ToString().Should().Be("A1:C3");
    }

    /// <summary>RangeはCellNameと文字列で同じ範囲の場合に同じオブジェクトを取得します。</summary>
    [Fact]
    public void RangeはCellNameと文字列で同じ範囲の場合に同じオブジェクトを取得します()
    {
        Tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .Should().BeSameAs(Tested.Range["A1", "C3"]);
    }
    /// <summary>名前だけで作ったシートも、シート要素が実際に参照する関係IDからパートを取得します。</summary>
    [Fact]
    public void 名前だけで作ったシートは定形でない関係IDも解決します()
    {
        using var book = Workbook.Open(@"TestData\シートIDとリレーションID.xlsx");
        var part = book.WorkbookPart.GetPartById("firstSheetRelationship");

        new Worksheet(book, "Sheet1").WorksheetPart.Should().BeSameAs(part);
    }

    /// <summary>リレーションID属性を省略したシートは、パートへのアクセス時に失敗します。</summary>
    [Fact]
    public void WorksheetPartは関係ID属性が省略されている場合に失敗します()
    {
        using var book = Workbook.Open(@"TestData\シートの関係ID省略.xlsx");
        var tested = book.Sheets["Sheet1"];

        FluentActions.Invoking(() => tested.WorksheetPart).Should().Throw<InvalidOperationException>();
    }

    /// <summary>シート要素がワークシート以外のパートを参照している場合は取得に失敗します。</summary>
    [Fact]
    public void WorksheetPartは参照先がワークシートでない場合は失敗します()
    {
        using var book = Workbook.Open(@"TestData\シート参照先が共有文字列.xlsx");
        var tested = book.Sheets["Sheet1"];

        FluentActions.Invoking(() => tested.WorksheetPart).Should().Throw<InvalidOperationException>();
    }

    /// <summary>ローカルシート番号は、XML上のSheetIdと関係なく一覧内の0始まりの位置になります。</summary>
    [Fact]
    public void LocalSheetIdはXML上のSheetIdと関係なく一覧内の位置を返します()
    {
        using var book = Workbook.Open(@"TestData\シートIDとリレーションID.xlsx");

        new Worksheet(book, "Sheet2").LocalSheetId.Should().Be(1u);
    }

    /// <summary>名前だけで作ったシートのタグ解決は、シートの重複をパートへのアクセス時に拒否します。</summary>
    [Fact]
    public void 名前だけで作ったシートはパートへのアクセス時に重複したタグを拒否します()
    {
        using var book = Workbook.Open(@"TestData\シート定義要素重複.xlsx");
        var sheet = new Worksheet(book, "Sheet1");

        FluentActions.Invoking(() => sheet.WorksheetPart).Should().Throw<InvalidOperationException>();
    }

    /// <summary>Cellsはワークシート要素がない場合InvalidDataExceptionを投げます。</summary>
    [Fact]
    public void Cellsはワークシート要素がない場合InvalidDataExceptionを投げます()
    {
        using var book = Workbook.Open(@"TestData\ワークシート要素省略.xlsx");

        FluentActions.Invoking(() => book.Sheets["Sheet1"].Cells["A1"])
            .Should().Throw<InvalidDataException>();
    }

    /// <summary>Cellsはセル参照属性のないセルを空白と扱わず拒否します。</summary>
    [Fact]
    public void Cellsはセル参照属性のないセルを空白と扱わず拒否します()
    {
        using var book = Workbook.Open(@"TestData\セル参照属性省略.xlsx");

        FluentActions.Invoking(() => book.Sheets["Sheet1"].Cells["A1"])
            .Should().Throw<NotSupportedException>();
    }

    /// <summary>Cellsは同じ参照を持つセルが複数ある場合に拒否します。</summary>
    [Fact]
    public void Cellsは同じ参照を持つセルが複数ある場合に拒否します()
    {
        using var book = Workbook.Open(@"TestData\セル参照重複.xlsx");
        var tested = book.Sheets["いろいろなデータ"];

        FluentActions.Invoking(() => tested.Cells["A1"]).Should().Throw<InvalidOperationException>();
    }
}
