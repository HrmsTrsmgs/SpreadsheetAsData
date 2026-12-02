using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>ブック内の複数シートに属するテーブルを列挙し、名前から同じテーブルを取得できることを検証します。</summary>
public class TableCollectionのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;

    /// <summary>各テストでテーブルを参照できるように入力ブックを開きます。</summary>
    public TableCollectionのテスト()
    {
        book = Workbook.Open(TestFilePath);
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>Tablesはブック内のExcelテーブルを列挙します。</summary>
    [Fact]
    public void Tablesはブック内のExcelテーブルを列挙します()
    {
        string[] expectedNames =
            [
                "プロパティ名マッピング", "型付き行マッピング", "別テーブル列検証",
                "空行マッピング", "左下空テーブル", "中央空テーブル", "右下空テーブル",
                "別シート行列挙", "空白数値マッピング"
            ];

        book.Tables.Select(it => it.Name).Should().BeEquivalentTo(expectedNames);
    }

    /// <summary>Tablesは名前からExcelテーブルを取得します。</summary>
    [Fact]
    public void Tablesは名前からExcelテーブルを取得します()
    {
        var tested = book.Tables["型付き行マッピング"];

        tested.Name.Should().Be("型付き行マッピング");
    }

    /// <summary>Tablesは列挙したExcelテーブルと名前から取得したExcelテーブルに同じオブジェクトを返します。</summary>
    [Fact]
    public void Tablesは列挙したExcelテーブルと名前から取得したExcelテーブルに同じオブジェクトを返します()
    {
        var enumerated =
            (
                from table in book.Tables
                where table.Name == "型付き行マッピング"
                select table
            ).Single();

        var tested = book.Tables["型付き行マッピング"];

        tested.Should().BeSameAs(enumerated);
    }

    /// <summary>Tablesは異なるワークシートにあるExcelテーブルも列挙します。</summary>
    [Fact]
    public void Tablesは異なるワークシートにあるExcelテーブルも列挙します()
    {
        var tested =
            (
                from table in book.Tables
                where table.Name == "別シート行列挙"
                select table
            ).Single();

        tested.Worksheet.Should().BeSameAs(book.Sheets["Sheet3"]);
    }

    /// <summary>Tablesは存在しない名前を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Tablesは存在しない名前を指定した場合に失敗します()
    {
        var action = () => _ = book.Tables["not_found"];

        action.Should().Throw<KeyNotFoundException>();
    }
}
