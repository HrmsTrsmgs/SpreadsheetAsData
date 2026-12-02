using AwesomeAssertions;
using Xunit;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>日時の組み込み書式を持つセルの読み取りを検証します。</summary>
public sealed class Cellの日時書式のテスト : IDisposable
{
    /// <summary>組み込み時刻書式ID 18のセルを含むテスト用ブックです。</summary>
    readonly Workbook book = Workbook.Open(@"TestData\CellDates1900.xlsx");

    /// <summary>明示された書式コードを組み込みIDの既定書式より優先します。</summary>
    [Fact]
    public void 組み込み時刻書式のIDに明示的な数値書式があれば数値を返します()
    {
        var stylesheet = book.WorkbookPart.WorkbookStylesPart?.Stylesheet
            ?? throw new InvalidOperationException("日時用のテストブックにスタイルがありません。");
        (stylesheet.NumberingFormats ??= new()).Append(
            new Spreadsheet.NumberingFormat { NumberFormatId = 18u, FormatCode = "0.00" });

        book.Cell["BuiltInTime"].TypedValue.Value.Should().Be(46356.4375);
    }

    /// <summary>不正な数値表記を日時書式で隠さず、数値読み取りの例外を伝えます。</summary>
    [Fact]
    public void 時刻書式でも数値を解析できなければFormatExceptionが発生します()
    {
        var tested = book.Cell["BuiltInTime"];
        tested.Xml.CellValue = new("不正な数値");

        var read = () => tested.TypedValue;
        read.Should().ThrowExactly<FormatException>();
    }

    /// <summary>数値として読める値でも、エラー型のセルは日時へ変換しません。</summary>
    [Fact]
    public void 時刻書式のエラー型セルに数値表記があれば数値を返します()
    {
        var tested = book.Cell["BuiltInTime"];
        tested.Xml.DataType = Spreadsheet.CellValues.Error;

        tested.TypedValue.Value.Should().Be(46356.4375);
    }

    /// <summary>テストで開いたブックを閉じます。</summary>
    public void Dispose() => book.Dispose();
}
