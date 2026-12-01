using System.Collections;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>シートの名前・位置による取得と、一覧・辞書としての列挙を検証します。</summary>
public class WorkSheetCollectionのテスト
{
    /// <summary>各テストが入力ブックから取得して検証する WorksheetCollection です。</summary>
    readonly WorksheetCollection tested;

    /// <summary>3シートを持つBook1.xlsxからワークシートの一覧を取得します。</summary>
    public WorkSheetCollectionのテスト()
    {
        using var book = Workbook.Open(@"TestData\Book1.xlsx");
        tested = book.Sheets;
    }

    /// <summary>位置0で先頭のSheet1を取得できることを確認します。</summary>
    [Fact]
    public void インデクサに数字でアクセスできます()
    {
        tested[0].Name.Should().Be("Sheet1");
    }

    /// <summary>Sheet1を名前で取得しても位置0と同じインスタンスを返すことを確認します。</summary>
    [Fact]
    public void インデクサにシート名でアクセスできます()
    {
        tested["Sheet1"].Should().BeSameAs(tested[0]);
    }

    /// <summary>ブックにある3シートがすべて件数に含まれることを確認します。</summary>
    [Fact]
    public void Countで個数を取得できます()
    {
        tested.Count.Should().Be(3);
    }

    /// <summary>キーの列挙にSheet1とSheet2の名前が含まれることを確認します。</summary>
    [Fact]
    public void Keysでシート名の一覧が取得できます()
    {
        tested.Keys.Should().Contain("Sheet1");
        tested.Keys.Should().Contain("Sheet2");
    }

    /// <summary>値の列挙にインデクサで取得したシートが含まれることを確認します。</summary>
    [Fact]
    public void Valuesでシートの一覧が取得できます()
    {
        tested.Values.Should().Contain(tested[0]);
        tested.Values.Should().Contain(tested[1]);
    }

    /// <summary>存在するシート名にはtrue、存在しない名前にはfalseを返すことを確認します。</summary>
    [Fact]
    public void ContainsKeyでシート名の有無が確認できます()
    {
        tested.ContainsKey("Sheet1").Should().BeTrue();
        tested.ContainsKey("").Should().BeFalse();
    }

    /// <summary>既知の名前では対応するシートを返し、未知の名前では検索が失敗することを確認します。</summary>
    [Fact]
    public void TryGetValueでシート名の有無が確認しつつシートの取得ができます()
    {
        tested.TryGetValue("Sheet1", out var sheet).Should().BeTrue();
        sheet.Should().BeSameAs(tested[0]);
        tested.TryGetValue("", out _).Should().BeFalse();
    }

    /// <summary>シートをインデクサの位置と同じ順序で列挙できることを確認します。</summary>
    [Fact]
    public void シートはforeachで取得できます()
    {
        var index = 0;
        foreach (var sheet in tested)
        {
            sheet.Should().Be(tested[index++]);
        }
    }

    /// <summary>非ジェネリックな列挙でもシートの並び順が変わらないことを確認します。</summary>
    [Fact]
    public void 非ジェネリックのforeachでがシートが取得できます()
    {
        var index = 0;
        foreach (var sheet in (IEnumerable)tested)
        {
            sheet.Should().Be(tested[index++]);
        }
    }

    /// <summary>辞書として列挙した各組のキーがシート名で、値が同じ位置のシートであることを確認します。</summary>
    [Fact]
    public void Dictionaryに対するのforeachでがシートが取得できます()
    {
        var index = 0;
        foreach (var entry in (IReadOnlyDictionary<string, Worksheet>)tested)
        {
            entry.Key.Should().Be(tested[index].Name);
            entry.Value.Should().Be(tested[index++]);
        }
    }
}
