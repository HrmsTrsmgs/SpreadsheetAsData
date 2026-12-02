using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>座標、A1参照、定義名でブックやシートから指定したセルに到達できる条件を検証します。</summary>
public class Cell参照のテスト : IDisposable
{
    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>シートローカルの名前とブックスコープの名前を区別するためのシートです。</summary>
    readonly Worksheet sheet2;

    /// <summary>定義名を含むブックを開き、シートローカルの参照に使うSheet2を取得します。</summary>
    public Cell参照のテスト()
    {
        book = Workbook.Open(@"TestData\定義名.xlsx");
        sheet2 = book.Sheets["Sheet2"];
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>Cellはブックスコープの単一セル名からセルを取得します。</summary>
    [Fact]
    public void Cellはブックスコープの単一セル名からセルを取得します()
    {
        var tested = book.Cell["book_cell"];

        tested.Should().BeSameAs(sheet2.Cells["F33"]);
    }

    /// <summary>Cellはワークシートスコープの単一セル名からセルを取得します。</summary>
    [Fact]
    public void Cellはワークシートスコープの単一セル名からセルを取得します()
    {
        var tested = sheet2.Cell["cell_name"];

        tested.Should().BeSameAs(sheet2.Cells["E25"]);
    }

    /// <summary>座標専用のCellsは、シートローカルに存在する定義名もセル参照としては受け付けません。</summary>
    [Fact]
    public void WorksheetのCellsはシートローカルの定義名を拒否します()
    {
        var read = () => sheet2.Cells["cell_name"];

        read.Should().Throw<FormatException>();
    }

    /// <summary>WorkbookのCellはシート名と列番号と行番号からWorksheetと同じセルを取得します。</summary>
    [Fact]
    public void WorkbookのCellはシート名と列番号と行番号からWorksheetと同じセルを取得します()
    {
        var fromBook = book.Cell["Sheet2", 6, 33];
        var fromWorksheet = sheet2.Cells["F33"];

        fromBook.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>WorkbookのCellはシート名とCellNameからWorksheetと同じセルを取得します。</summary>
    [Fact]
    public void WorkbookのCellはシート名とCellNameからWorksheetと同じセルを取得します()
    {
        var fromBook = book.Cell["Sheet2", CellName.Parse("F33")];
        var fromWorksheet = sheet2.Cells["F33"];

        fromBook.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>Cellは存在しないブックスコープの名前を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Cellは存在しないブックスコープの名前を指定した場合に失敗します()
    {
        var action = () => book.Cell["not_found"];

        action.Should().Throw<KeyNotFoundException>();
    }

    /// <summary>WorkbookのCellではシート名付きA1形式の単一引数も未定義名として扱います。</summary>
    [Fact]
    public void WorkbookのCellは単一引数のシート名付きA1参照を未定義名として扱います()
    {
        var read = () => book.Cell["Sheet2!F33"];

        read.Should().ThrowExactly<KeyNotFoundException>();
    }

    /// <summary>WorkbookのCellは存在する定義名の式をセル参照として解析できない場合に失敗します。</summary>
    [Fact]
    public void WorkbookのCellは範囲として解析できない定義名を拒否します()
    {
        using var tested = Workbook.Open(@"TestData\定義名の数式\定義名自体が数式.xlsx");

        var read = () => tested.Cell["CalculatedTotal"];

        read.Should().ThrowExactly<FormatException>();
    }

    /// <summary>Cellは存在しないワークシートスコープの名前を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Cellは存在しないワークシートスコープの名前を指定した場合に失敗します()
    {
        var action = () => sheet2.Cell["not_found"];

        action.Should().Throw<KeyNotFoundException>();
    }

    /// <summary>Cellはブックスコープの複数セル名では<see cref="InvalidOperationException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Cellはブックスコープの複数セル名では失敗します()
    {
        var action = () => book.Cell["book_range"];

        action.Should().Throw<InvalidOperationException>();
    }

    /// <summary>Cellはワークシートスコープの複数セル名では<see cref="InvalidOperationException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Cellはワークシートスコープの複数セル名では失敗します()
    {
        var action = () => sheet2.Cell["range_name"];

        action.Should().Throw<InvalidOperationException>();
    }

    /// <summary>WorksheetのCellはA1形式のセル参照へ値を書き込めます。</summary>
    [Fact]
    public void WorksheetのCellはA1形式のセル参照へ値を書き込めます()
    {
        var tested = sheet2.Cell["A1"];

        tested.Value = 9.9;

        (sheet2.Cells["A1"].Value as object).Should().Be(9.9);
    }

    /// <summary>WorksheetのCellは列番号と行番号からCellsと同じセルを取得します。</summary>
    [Fact]
    public void WorksheetのCellは列番号と行番号からCellsと同じセルを取得します()
    {
        var fromCell = sheet2.Cell[6, 33];
        var fromCells = sheet2.Cells["F33"];

        fromCell.Should().BeSameAs(fromCells);
    }

    /// <summary>WorksheetのCellはCellNameからCellsと同じセルを取得します。</summary>
    [Fact]
    public void WorksheetのCellはCellNameからCellsと同じセルを取得します()
    {
        var fromCell = sheet2.Cell[CellName.Parse("F33")];
        var fromCells = sheet2.Cells["F33"];

        fromCell.Should().BeSameAs(fromCells);
    }

}
