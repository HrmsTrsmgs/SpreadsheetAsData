using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>テーブル内の行位置とシート上の行番号を区別し、名前・位置・列定義から取得したセルを検証します。</summary>
public class TableRowのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>検証対象の行や列が所属するExcelテーブルです。</summary>
    readonly Table table;
    /// <summary>各テストが入力ブックから取得して検証する TableRow です。</summary>
    readonly TableRow tested;
    /// <summary>列オブジェクトを使うセル取得と名前による取得を比較するための列です。</summary>
    readonly TableColumn secondColumn;
    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>テーブルの先頭データ行と「数値2」列を用意します。</summary>
    public TableRowのテスト()
    {
        book = Workbook.Open(TestFilePath);
        table = book.Tables["型付き行マッピング"];
        tested = table.Rows.First();
        secondColumn = table.Columns["数値2"];
    }

    /// <summary>ブックを閉じてから、このテストで使った一時ファイルを削除します。</summary>
    public void Dispose()
    {
        book.Close();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>Ordinalはテーブル内の0始まりのデータ行位置を返します。</summary>
    [Fact]
    public void Ordinalはテーブル内の0始まりのデータ行位置を返します()
    {
        tested.Ordinal.Should().Be(0);
    }

    /// <summary>WorksheetRowIndexはワークシート上の1始まりの行番号を返します。</summary>
    [Fact]
    public void WorksheetRowIndexはワークシート上の1始まりの行番号を返します()
    {
        tested.WorksheetRowIndex.Should().Be(7u);
    }

    /// <summary>Tableは行が属するExcelテーブルを返します。</summary>
    [Fact]
    public void Tableは行が属するExcelテーブルを返します()
    {
        tested.Table.Should().BeSameAs(table);
    }

    /// <summary>列名を指定すると対応するセルを返します。</summary>
    [Fact]
    public void 列名を指定すると対応するセルを返します()
    {
        tested["数値2"]
            .Reference.Should().Be("C7");
    }

    /// <summary>TableRowの列名とWorksheetのセル参照から取得した同じセルは同一オブジェクトです。</summary>
    [Fact]
    public void TableRowの列名とWorksheetのセル参照から取得した同じセルは同一オブジェクトです()
    {
        var fromTableRow = tested["数値2"];
        var fromWorksheet = table.Worksheet.Cells["C7"];

        fromTableRow.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>TableColumnを指定すると対応するセルを返します。</summary>
    [Fact]
    public void TableColumnを指定すると対応するセルを返します()
    {
        tested[secondColumn]
            .Reference.Should().Be("C7");
    }

    /// <summary>TableRowのTableColumnとWorksheetのセル参照から取得した同じセルは同一オブジェクトです。</summary>
    [Fact]
    public void TableRowのTableColumnとWorksheetのセル参照から取得した同じセルは同一オブジェクトです()
    {
        var fromTableRow = tested[secondColumn];
        var fromWorksheet = table.Worksheet.Cells["C7"];

        fromTableRow.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>列位置を指定すると対応するセルを返します。</summary>
    [Fact]
    public void 列位置を指定すると対応するセルを返します()
    {
        tested[1]
            .Reference.Should().Be("C7");
    }

    /// <summary>TableRowの列位置とWorksheetのセル参照から取得した同じセルは同一オブジェクトです。</summary>
    [Fact]
    public void TableRowの列位置とWorksheetのセル参照から取得した同じセルは同一オブジェクトです()
    {
        var fromTableRow = tested[1];
        var fromWorksheet = table.Worksheet.Cells["C7"];

        fromTableRow.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>存在しない列名を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 存在しない列名を指定した場合に失敗します()
    {
        var action = () => _ = tested["not_found"];

        action.Should().Throw<KeyNotFoundException>();
    }

    /// <summary>別のExcelテーブルに属するTableColumnを指定した場合に<see cref="ArgumentException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 別のExcelテーブルに属するTableColumnを指定した場合に失敗します()
    {
        var foreignColumn =
            book.Tables["別テーブル列検証"]
                .Columns["数値2"];

        var action = () => _ = tested[foreignColumn];

        action.Should().Throw<ArgumentException>();
    }

    /// <summary>範囲外の列位置を指定した場合に<see cref="ArgumentOutOfRangeException"/> が報告されることを確認します。</summary>
    [Fact]
    public void 範囲外の列位置を指定した場合に失敗します()
    {
        var action = () => _ = tested[4];

        action.Should().Throw<ArgumentOutOfRangeException>();
    }

    /// <summary>列名を指定して対応するセルへ値を書き込めます。</summary>
    [Fact]
    public void 列名を指定して対応するセルへ値を書き込めます()
    {
        string filePath;
        using (var book = ArrangeFor列名を指定して対応するセルへ値を書き込めます(out filePath))
        {
            book.Tables["型付き行マッピング"].Rows.First()["数値2"].Value = 99;
            book.Save();
        }

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Sheets["Sheet1"].Cells["C7"].Value as object).Should().Be(99d);
    }

    /// <summary>保存先を元のExcelファイルから分離し、一時ファイルにあるテーブルを開きます。</summary>
    /// <param name="filePath">保存結果を開き直す際に使う一時ファイルのパス。</param>
    /// <returns>一時ファイルから開いたブック。呼び出し元で閉じます。</returns>
    Workbook ArrangeFor列名を指定して対応するセルへ値を書き込めます(out string filePath)
    {
        filePath = temporaryFiles.Copy("テーブル.xlsx");
        return Workbook.Open(filePath);
    }
}
