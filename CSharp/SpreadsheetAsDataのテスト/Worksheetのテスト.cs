using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

public class Worksheetのテスト : IDisposable
{

    readonly Workbook book;
    readonly Worksheet tested;
    readonly Worksheet data;

    public Worksheetのテスト()
    {
        book = Workbook.Open(@"TestData\Book1.xlsx");
        tested = book.Sheets["Sheet1"];
        data = book.Sheets["いろいろなデータ"];
    }

    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void Nameはシート名を返します()
    {
        tested.Name.Should().Be("Sheet1");
    }

    [Fact]
    public void Nameは日本語で指定したシート名も適切に扱います()
    {
        data.Name.Should().Be("いろいろなデータ");
    }

    [Fact]
    public void ToStringはシート名を返します()
    {
        tested.ToString().Should().Be("Sheet1");
        data.ToString().Should().Be("いろいろなデータ");
    }

    [Fact]
    public void Bookは所属しているWorkbookを取得します()
    {
        tested.Book.Should().BeSameAs(book);
    }

    [Fact]
    public void Cellsはセルの参照文字列を文字列を指定してセル取得します()
    {
        tested.Cells["C3"].Reference.Should().Be("C3");
    }

    [Fact]
    public void Cellsはワークシート要素がない場合InvalidDataExceptionを投げます()
    {
        using var book = Workbook.Open(@"TestData\ワークシート要素省略.xlsx");

        FluentActions.Invoking(() => book.Sheets["Sheet1"].Cells["A1"])
            .Should().Throw<InvalidDataException>();
    }

    [Fact]
    public void Cellsはセル参照属性のないセルを空白と扱わず拒否します()
    {
        using var book = Workbook.Open(@"TestData\セル参照属性省略.xlsx");

        FluentActions.Invoking(() => book.Sheets["Sheet1"].Cells["A1"])
            .Should().Throw<NotSupportedException>();
    }

    [Fact]
    public void Cellsは同じ参照を持つセルが複数ある場合に拒否します()
    {
        data.WorksheetXml.Descendants<Spreadsheet.Cell>()
            .Single(it => it.CellReference?.Value == "B1").CellReference = "A1";

        FluentActions.Invoking(() => data.Cells["A1"])
            .Should().Throw<InvalidOperationException>();
    }

    [Fact]
    public void Cellsはセルの参照文字列に存在しないセル名を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => tested.Cells["a1"]
        ).Should().Throw<FormatException>();
    }

    [Fact]
    public void Cellsは一文字の列名称の列を取得します()
    {
        tested.Cells["A1"].Reference.Should().Be("A1");
        tested.Cells["Z1"].Reference.Should().Be("Z1");
    }

    [Fact]
    public void Cellsは二文字の列名称の列を取得します()
    {
        tested.Cells["AA1"].Reference.Should().Be("AA1");
        tested.Cells["ZZ1"].Reference.Should().Be("ZZ1");
    }

    [Fact]
    public void Cellsは三文字の列名称の列を取得します()
    {
        tested.Cells["AAA1"].Reference.Should().Be("AAA1");
        tested.Cells["XFD1"].Reference.Should().Be("XFD1");
    }

    [Fact]
    public void Cellsは大きすぎる列名を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => tested.Cells["XFE1"]
        ).Should().Throw<FormatException>();
        FluentActions.Invoking(
            () => tested.Cells["ZZZ1"]
        ).Should().Throw<FormatException>();
        FluentActions.Invoking(
            () => tested.Cells["AAAA1"]
        ).Should().Throw<FormatException>();
    }

    [Fact]
    public void Cellsは大きな行番号のセルを取得します()
    {
        tested.Cells["A1048576"].Reference.Should().Be("A1048576");
    }

    [Fact]
    public void Cellsは大きすぎる行番号を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => tested.Cells["A1048577"]
        ).Should().Throw<FormatException>();
    }

    [Fact]
    public void Cellsは空のセルも取得します()
    {
        tested.Cells["B1"].Reference.Should().Be("B1");
    }

    [Fact]
    public void Cellsはは同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells["A1"].Should().BeSameAs(tested.Cells["A1"]);
    }

    [Fact]
    public void Cellsはセルの座標を数値で指定してセル取得します()
    {
        tested.Cells[3, 3].Reference.Should().Be("C3");
    }

    [Fact]
    public void Cellsは指定方法が違っても同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells[1, 1].Should().BeSameAs(tested.Cells["A1"]);
    }

    [Fact]
    public void CellsはCellNameを指定してセル取得します()
    {
        tested.Cells[CellName.Parse("C3")].Reference.Should().Be("C3");
    }

    [Fact]
    public void CellsはCellNameと文字列で同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells[CellName.Parse("A1")].Should().BeSameAs(tested.Cells["A1"]);
    }

    [Fact]
    public void Rangeは2引数を指定して範囲を取得します()
    {
        tested.Range["A1", "C3"].ToString().Should().Be("A1:C3");
        tested.Range["B2", "B2"].ToString().Should().Be("B2:B2");
    }

    [Fact]
    public void Rangeは単一セル参照を単一セル範囲として取得します()
    {
        tested.Range["A1"].ToString().Should().Be("A1:A1");
    }

    [Fact]
    public void Rangeは2引数を指定して同じ範囲を指定した場合に同じセルを返します()
    {
        tested.Range["A1", "C3"].Should().BeSameAs(tested.Range["A1", "C3"]);
    }

    [Fact]
    public void RangeはCellNameを指定して範囲を取得します()
    {
        tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .ToString().Should().Be("A1:C3");
    }

    [Fact]
    public void RangeはCellNameと文字列で同じ範囲の場合に同じオブジェクトを取得します()
    {
        tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .Should().BeSameAs(tested.Range["A1", "C3"]);
    }
}
