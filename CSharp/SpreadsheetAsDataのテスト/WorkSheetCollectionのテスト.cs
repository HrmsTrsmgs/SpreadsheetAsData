using System.Collections;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>シートの名前・位置による取得と、一覧・辞書としての列挙を検証します。</summary>
public class WorkSheetCollectionのテスト : IDisposable
{
    /// <summary>一覧と要素を確認する間、入力ブックを保持します。</summary>
    readonly Workbook book;

    /// <summary>各テストが入力ブックから取得して検証する WorksheetCollection です。</summary>
    readonly WorksheetCollection tested;

    /// <summary>3シートを持つBook1.xlsxからワークシートの一覧を取得します。</summary>
    public WorkSheetCollectionのテスト()
    {
        book = Workbook.Open(@"TestData\Book1.xlsx");
        tested = book.Sheets;
    }

    /// <summary>テストが取得したシートを使い終えた後に入力ブックを閉じます。</summary>
    public void Dispose()
    {
        book.Dispose();
        GC.SuppressFinalize(this);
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

    /// <summary>キーの列挙にすべてのシート名がブック内の順序で現れることを確認します。</summary>
    [Fact]
    public void Keysでシート名の一覧が取得できます()
    {
        tested.Keys.Should().Equal("Sheet1", "Sheet2", "いろいろなデータ");
    }

    /// <summary>値の列挙では位置で取得した全シートと同じインスタンスを順番に返します。</summary>
    [Fact]
    public void Valuesでシートの一覧が取得できます()
    {
        tested.Values.Should().Equal(tested[0], tested[1], tested[2]);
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
        ((IEnumerable<Worksheet>)tested).Should().Equal(tested[0], tested[1], tested[2]);
    }

    /// <summary>非ジェネリックな列挙でもシートの並び順が変わらないことを確認します。</summary>
    [Fact]
    public void 非ジェネリックのforeachでシートが取得できます()
    {
        var sheets = new List<object?>();
        foreach (var sheet in (IEnumerable)tested)
        {
            sheets.Add(sheet);
        }

        sheets.Should().Equal(tested[0], tested[1], tested[2]);
    }

    /// <summary>辞書として列挙した各組のキーがシート名で、値が同じ位置のシートであることを確認します。</summary>
    [Fact]
    public void 辞書として全シートを順に列挙できます()
    {
        var entries = ((IReadOnlyDictionary<string, Worksheet>)tested).ToArray();

        entries.Should().Equal(
            new KeyValuePair<string, Worksheet>("Sheet1", tested[0]),
            new KeyValuePair<string, Worksheet>("Sheet2", tested[1]),
            new KeyValuePair<string, Worksheet>("いろいろなデータ", tested[2]));
    }
}
