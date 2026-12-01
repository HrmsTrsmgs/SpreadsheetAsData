using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>テーブル内の列を定義順に列挙し、列名または位置で同じ列を取得できることを検証します。</summary>
public class TableColumnCollectionのテスト : IDisposable
{
    /// <summary>列対応や行の列挙を検証するテーブルを含む入力ブックのパスです。</summary>
    const string TestFilePath = @"TestData\テーブル.xlsx";

    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>各テストが入力ブックから取得して検証する TableColumnCollection です。</summary>
    readonly TableColumnCollection tested;

    /// <summary>「型付き行マッピング」テーブルの列定義を、名前と位置で参照できる状態にします。</summary>
    public TableColumnCollectionのテスト()
    {
        book = Workbook.Open(TestFilePath);
        tested = book.Tables["型付き行マッピング"].Columns;
    }

    /// <summary>このテストが開いたブックを閉じます。</summary>
    public void Dispose()
    {
        book.Close();
        GC.SuppressFinalize(this);
    }

    /// <summary>Columnsは名前から列を取得します。</summary>
    [Fact]
    public void Columnsは名前から列を取得します()
    {
        var byName = tested["数値2"];

        byName.Name.Should().Be("数値2");
    }

    /// <summary>Columnsは0始まりの位置から列を取得します。</summary>
    [Fact]
    public void Columnsは0始まりの位置から列を取得します()
    {
        var byOrdinal = tested[1];

        byOrdinal.Name.Should().Be("数値2");
    }

    /// <summary>Columnsは名前と位置から同じ列オブジェクトを取得します。</summary>
    [Fact]
    public void Columnsは名前と位置から同じ列オブジェクトを取得します()
    {
        var byName = tested["数値2"];
        var byOrdinal = tested[1];

        byName.Should().BeSameAs(byOrdinal);
    }

    /// <summary>Columnsは存在しない名前を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Columnsは存在しない名前を指定した場合に失敗します()
    {
        var action = () => _ = tested["not_found"];

        action.Should().Throw<KeyNotFoundException>();
    }

    /// <summary>Containsは指定した名前の列が存在するかを返します。</summary>
    [Fact]
    public void Containsは指定した名前の列が存在するかを返します()
    {
        tested.Contains("数値2").Should().BeTrue();
        tested.Contains("not_found").Should().BeFalse();
    }

    /// <summary>CountはExcelテーブルの列数を返します。</summary>
    [Fact]
    public void CountはExcelテーブルの列数を返します()
    {
        tested.Count.Should().Be(4);
    }

    /// <summary>列定義のないExcelテーブルはInvalidDataExceptionで拒否します。</summary>
    [Fact]
    public void 列定義のないExcelテーブルはInvalidDataExceptionで拒否します()
    {
        using var book = Workbook.Open(@"TestData\テーブル列定義省略.xlsx");

        FluentActions.Invoking(() => book.Tables["型付き行マッピング"])
            .Should().Throw<InvalidDataException>();
    }

    /// <summary>Columnsは範囲外の位置を指定した場合に<see cref="ArgumentOutOfRangeException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Columnsは範囲外の位置を指定した場合に失敗します()
    {
        var action = () => _ = tested[4];

        action.Should().Throw<ArgumentOutOfRangeException>();
    }
}
