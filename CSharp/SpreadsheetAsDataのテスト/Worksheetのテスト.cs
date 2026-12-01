using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>ワークシートと親ブックの関係、およびシートを起点として取得できるセルや範囲を検証します。</summary>
public class Worksheetのテスト : IDisposable
{

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>各テストが入力ブックから取得して検証する Worksheet です。</summary>
    readonly Worksheet tested;
    /// <summary>複数の種類のセルを含む、読み取り対象のシートです。</summary>
    readonly Worksheet data;

    /// <summary>単純な参照用のSheet1と、異なる種類のセルを持つ「いろいろなデータ」シートを用意します。</summary>
    public Worksheetのテスト()
    {
        book = Workbook.Open(@"TestData\Book1.xlsx");
        tested = book.Sheets["Sheet1"];
        data = book.Sheets["いろいろなデータ"];
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>Nameはシート名を返します。</summary>
    [Fact]
    public void Nameはシート名を返します()
    {
        tested.Name.Should().Be("Sheet1");
    }

    /// <summary>Nameは日本語で指定したシート名も適切に扱います。</summary>
    [Fact]
    public void Nameは日本語で指定したシート名も適切に扱います()
    {
        data.Name.Should().Be("いろいろなデータ");
    }

    /// <summary>ToStringはシート名を返します。</summary>
    [Fact]
    public void ToStringはシート名を返します()
    {
        tested.ToString().Should().Be("Sheet1");
        data.ToString().Should().Be("いろいろなデータ");
    }

    /// <summary>Bookは所属しているWorkbookを取得します。</summary>
    [Fact]
    public void Bookは所属しているWorkbookを取得します()
    {
        tested.Book.Should().BeSameAs(book);
    }

    /// <summary>Cellsはセルの参照文字列を文字列を指定してセル取得します。</summary>
    [Fact]
    public void Cellsはセルの参照文字列を文字列を指定してセル取得します()
    {
        tested.Cells["C3"].Reference.Should().Be("C3");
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
        data.WorksheetXml.Descendants<Spreadsheet.Cell>()
            .Single(it => it.CellReference?.Value == "B1").CellReference = "A1";

        FluentActions.Invoking(() => data.Cells["A1"])
            .Should().Throw<InvalidOperationException>();
    }

    /// <summary>Cellsはセルの参照文字列に存在しないセル名を指定した時にFormatExceptionを投げます。</summary>
    [Fact]
    public void Cellsはセルの参照文字列に存在しないセル名を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => tested.Cells["a1"]
        ).Should().Throw<FormatException>();
    }

    /// <summary>Cellsは一文字の列名称の列を取得します。</summary>
    [Fact]
    public void Cellsは一文字の列名称の列を取得します()
    {
        tested.Cells["A1"].Reference.Should().Be("A1");
        tested.Cells["Z1"].Reference.Should().Be("Z1");
    }

    /// <summary>Cellsは二文字の列名称の列を取得します。</summary>
    [Fact]
    public void Cellsは二文字の列名称の列を取得します()
    {
        tested.Cells["AA1"].Reference.Should().Be("AA1");
        tested.Cells["ZZ1"].Reference.Should().Be("ZZ1");
    }

    /// <summary>Cellsは三文字の列名称の列を取得します。</summary>
    [Fact]
    public void Cellsは三文字の列名称の列を取得します()
    {
        tested.Cells["AAA1"].Reference.Should().Be("AAA1");
        tested.Cells["XFD1"].Reference.Should().Be("XFD1");
    }

    /// <summary>Cellsは大きすぎる列名を指定した時にFormatExceptionを投げます。</summary>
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

    /// <summary>Cellsは大きな行番号のセルを取得します。</summary>
    [Fact]
    public void Cellsは大きな行番号のセルを取得します()
    {
        tested.Cells["A1048576"].Reference.Should().Be("A1048576");
    }

    /// <summary>Cellsは大きすぎる行番号を指定した時にFormatExceptionを投げます。</summary>
    [Fact]
    public void Cellsは大きすぎる行番号を指定した時にFormatExceptionを投げます()
    {
        FluentActions.Invoking(
            () => tested.Cells["A1048577"]
        ).Should().Throw<FormatException>();
    }

    /// <summary>Cellsは空のセルも取得します。</summary>
    [Fact]
    public void Cellsは空のセルも取得します()
    {
        tested.Cells["B1"].Reference.Should().Be("B1");
    }

    /// <summary>Cellsはは同じセルの場合は同じオブジェクトを取得します。</summary>
    [Fact]
    public void Cellsはは同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells["A1"].Should().BeSameAs(tested.Cells["A1"]);
    }

    /// <summary>Cellsはセルの座標を数値で指定してセル取得します。</summary>
    [Fact]
    public void Cellsはセルの座標を数値で指定してセル取得します()
    {
        tested.Cells[3, 3].Reference.Should().Be("C3");
    }

    /// <summary>Cellsは指定方法が違っても同じセルの場合は同じオブジェクトを取得します。</summary>
    [Fact]
    public void Cellsは指定方法が違っても同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells[1, 1].Should().BeSameAs(tested.Cells["A1"]);
    }

    /// <summary>CellsはCellNameを指定してセル取得します。</summary>
    [Fact]
    public void CellsはCellNameを指定してセル取得します()
    {
        tested.Cells[CellName.Parse("C3")].Reference.Should().Be("C3");
    }

    /// <summary>CellsはCellNameと文字列で同じセルの場合は同じオブジェクトを取得します。</summary>
    [Fact]
    public void CellsはCellNameと文字列で同じセルの場合は同じオブジェクトを取得します()
    {
        tested.Cells[CellName.Parse("A1")].Should().BeSameAs(tested.Cells["A1"]);
    }

    /// <summary>Rangeは2引数を指定して範囲を取得します。</summary>
    [Fact]
    public void Rangeは2引数を指定して範囲を取得します()
    {
        tested.Range["A1", "C3"].ToString().Should().Be("A1:C3");
        tested.Range["B2", "B2"].ToString().Should().Be("B2:B2");
    }

    /// <summary>Rangeは単一セル参照を単一セル範囲として取得します。</summary>
    [Fact]
    public void Rangeは単一セル参照を単一セル範囲として取得します()
    {
        tested.Range["A1"].ToString().Should().Be("A1:A1");
    }

    /// <summary>Rangeは2引数を指定して同じ範囲を指定した場合に同じセルを返します。</summary>
    [Fact]
    public void Rangeは2引数を指定して同じ範囲を指定した場合に同じセルを返します()
    {
        tested.Range["A1", "C3"].Should().BeSameAs(tested.Range["A1", "C3"]);
    }

    /// <summary>RangeはCellNameを指定して範囲を取得します。</summary>
    [Fact]
    public void RangeはCellNameを指定して範囲を取得します()
    {
        tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .ToString().Should().Be("A1:C3");
    }

    /// <summary>RangeはCellNameと文字列で同じ範囲の場合に同じオブジェクトを取得します。</summary>
    [Fact]
    public void RangeはCellNameと文字列で同じ範囲の場合に同じオブジェクトを取得します()
    {
        tested.Range[CellName.Parse("A1"), CellName.Parse("C3")]
            .Should().BeSameAs(tested.Range["A1", "C3"]);
    }
}
