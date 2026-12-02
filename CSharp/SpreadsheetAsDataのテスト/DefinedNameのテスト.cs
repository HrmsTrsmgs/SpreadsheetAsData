using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>定義名のスコープと、セル参照・定数・外部参照から取得する値を検証します。</summary>
public class DefinedNameのテスト
{
    /// <summary>ToStringはブックスコープとワークシートスコープの定義名をExcel上の名前で返します。</summary>
    /// <param name="name">Excel上の定義名。</param>
    /// <param name="worksheetName">ワークシートスコープに絞る場合のシート名。</param>
    [Theory]
    [InlineData("book_cell", null)]
    [InlineData("cell_name", "Sheet2")]
    public void ToStringはExcel上の定義名を返します(string name, string? worksheetName)
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        FindDefinedName(book, name, worksheetName).ToString().Should().Be(name);
    }

    /// <summary>Worksheetはブックスコープの定義名ではnullを返します。</summary>
    [Fact]
    public void Worksheetはブックスコープの定義名ではnullを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        FindDefinedName(book, "book_cell").Worksheet.Should().BeNull();
    }

    /// <summary>Worksheetはワークシートスコープの定義名が属するシートを返します。</summary>
    [Fact]
    public void Worksheetはワークシートスコープの定義名が属するシートを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        FindDefinedName(book, "cell_name").Worksheet.Should().BeSameAs(book.Sheets["Sheet2"]);
    }

    /// <summary>ブックスコープの定義名とブックのRangeは取得順にかかわらず同じ範囲を返します。</summary>
    /// <param name="rangeFirst">ブックのRangeから先に取得する場合はtrue。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Rangeはブックスコープの定義名に対応するブックの範囲を返します(bool rangeFirst)
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        var (first, second) = rangeFirst
            ? (book.Range["book_cell"], FindDefinedName(book, "book_cell").Range)
            : (FindDefinedName(book, "book_cell").Range, book.Range["book_cell"]);

        second.Should().BeSameAs(first);
    }

    /// <summary>ローカル定義名とシートのRangeは取得順にかかわらず同じ範囲を返します。</summary>
    /// <param name="rangeFirst">シートのRangeから先に取得する場合はtrue。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Rangeはワークシートスコープの定義名に対応するシートの範囲を返します(bool rangeFirst)
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");
        var sheet = book.Sheets["Sheet2"];

        var (first, second) = rangeFirst
            ? (sheet.Range["cell_name"], FindDefinedName(book, "cell_name", worksheetName: "Sheet2").Range)
            : (FindDefinedName(book, "cell_name", worksheetName: "Sheet2").Range, sheet.Range["cell_name"]);

        second.Should().BeSameAs(first);
    }

    /// <summary>同じスコープに重複した名前がある場合は、範囲を指す定義を列挙した時点で失敗します。</summary>
    /// <param name="worksheetScope">シートのローカルスコープで重複させる場合はtrue。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefinedNamesは重複名の範囲を解決する時点で失敗します(bool worksheetScope)
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");
        book.WorkbookXml.DefinedNames =
            new(
                new Spreadsheet.DefinedName("SUM(1,2)") { Name = "Repeated", LocalSheetId = worksheetScope ? 1u : null },
                new Spreadsheet.DefinedName("Sheet2!$B$23") { Name = "Repeated", LocalSheetId = worksheetScope ? 1u : null });

        using var definitions = book.DefinedNames.GetEnumerator();
        definitions.MoveNext().Should().BeTrue();

        var next = definitions.MoveNext;

        next.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>解析できるセル参照でも、参照先シートを含まない定義名は列挙時に解決できません。</summary>
    [Fact]
    public void DefinedNamesは参照先シートを指定しないセル参照の定義名を拒否します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");
        book.WorkbookXml.DefinedNames =
            new(new Spreadsheet.DefinedName("$B$23") { Name = "Unqualified" });

        var enumerate = () => book.DefinedNames.Single();

        enumerate.Should().ThrowExactly<NotImplementedException>();
    }

    /// <summary>Valueは定義名の数値定数を返します。</summary>
    [Fact]
    public void Valueは定義名の数値定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = FindDefinedName(book, "TaxRate");

        tested.Value.Should().BeOfType<double>().Which.Should().Be(0.1);
    }

    /// <summary>Valueは定義名の文字列定数を返します。</summary>
    [Fact]
    public void Valueは定義名の文字列定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\文字列定数.xlsx");
        var tested = FindDefinedName(book, "Greeting");

        tested.Value.Should().BeOfType<string>().Which.Should().Be("Hello");
    }

    /// <summary>Valueは定義名の文字列定数の引用符を復元します。</summary>
    [Fact]
    public void Valueは定義名の文字列定数の引用符を復元します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\引用符を含む文字列定数.xlsx");

        FindDefinedName(book, "QuotedText").Value.Should().BeOfType<string>().Which.Should().Be("He said \"OK\"");
    }

    /// <summary>Valueは空文字列の定数を空文字列として返します。</summary>
    [Fact]
    public void Valueは空文字列の定数を空文字列として返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\空文字列定数.xlsx");

        FindDefinedName(book, "EmptyText").Value.Should().BeOfType<string>().Which.Should().Be(string.Empty);
    }

    /// <summary>Valueは定義名のTRUEを真偽値のtrueとして返します。</summary>
    [Fact]
    public void Valueは定義名のTRUEを真偽値のtrueとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\真の定数.xlsx");

        FindDefinedName(book, "Enabled").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    /// <summary>Valueは定義名のFALSEを真偽値のfalseとして返します。</summary>
    [Fact]
    public void Valueは定義名のFALSEを真偽値のfalseとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\偽の定数.xlsx");

        FindDefinedName(book, "Disabled").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    /// <summary>Rangeは数値定数の定義名に対してNotSupportedExceptionをスローします。</summary>
    [Fact]
    public void Rangeは数値定数の定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = FindDefinedName(book, "TaxRate");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }

    /// <summary>Valueは定義名が参照する数式セルの保存済み計算結果を返します。</summary>
    [Fact]
    public void Valueは定義名が参照する数式セルの保存済み計算結果を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存した数式セル.xlsx");

        FindDefinedName(book, "CachedTotal").Value.Should().Be(3d);
    }

    /// <summary>Valueは定義名が参照する数式セルに保存済み計算結果がなければエラーにします。</summary>
    [Fact]
    public void Valueは定義名が参照する数式セルに保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存していない数式セル.xlsx");
        var tested = FindDefinedName(book, "PendingTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは定義名自体が数式で保存済み計算結果がなければエラーにします。</summary>
    [Fact]
    public void Valueは定義名自体が数式で保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\定義名自体が数式.xlsx");
        var tested = FindDefinedName(book, "CalculatedTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>外部参照の保存値が欠けていても、定義名をブックから列挙できます。</summary>
    [Fact]
    public void DefinedNamesは保存値のない外部参照の名前も列挙します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュなし.xlsx");

        book.DefinedNames.Select(it => it.Name).Should().Equal("RemoteAmount");
    }

    /// <summary>同じブックの定義名をExcelで記録された順に列挙します。</summary>
    [Fact]
    public void DefinedNamesは定義名をブック内の順に列挙します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Select(it => it.Name).Should().Equal("RemoteLabel", "RemoteApproved", "RemotePending");
    }

    /// <summary>Valueは外部セルの保存値を返します。</summary>
    [Fact]
    public void Valueは外部セルの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");

        FindDefinedName(book, "RemoteAmount").Value.Should().Be(142d);
    }

    /// <summary>Valueは外部の参照先セルに保存値がなければエラーにします。</summary>
    [Fact]
    public void Valueは外部の参照先セルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュなし.xlsx");
        var tested = FindDefinedName(book, "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは外部セルに保存された文字列を返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された文字列を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        FindDefinedName(book, "RemoteLabel").Value.Should().BeOfType<string>().Which.Should().Be("Ready");
    }

    /// <summary>Valueは外部セルに保存された真偽値のtrueを返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された真偽値のtrueを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        FindDefinedName(book, "RemoteApproved").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    /// <summary>Valueは外部セルに保存された真偽値のfalseを返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された真偽値のfalseを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        FindDefinedName(book, "RemotePending").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    /// <summary>Valueは外部リンクにシートキャッシュがなければエラーにします。</summary>
    [Fact]
    public void Valueは外部リンクにシートキャッシュがなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\シートキャッシュなし.xlsx");
        var tested = FindDefinedName(book, "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは外部のキャッシュセルに保存値がなければエラーにします。</summary>
    [Fact]
    public void Valueは外部のキャッシュセルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\キャッシュセルに値なし.xlsx");
        var tested = FindDefinedName(book, "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>引用された外部シート名が感嘆符を含んでも、指定したセルの保存値を返します。</summary>
    [Fact]
    public void Valueは引用された外部シート名に感嘆符があっても保存値を返します()
    {
        using var stream = new MemoryStream();
        PrepareExternalSheetName(stream, "North!Region");
        using var book = Workbook.Open(stream);

        FindDefinedName(book, "RemoteAmount").Value.Should().Be(56d);
    }

    /// <summary>外部参照の式とキャッシュのシート名を一致させたブックを作ります。</summary>
    static void PrepareExternalSheetName(Stream destination, string sheetName)
    {
        using (var source = File.OpenRead(@"TestData\定義名の外部キャッシュ\引用された外部シート名.xlsx"))
        {
            source.CopyTo(destination);
        }

        destination.Position = 0;
        using (var document = Packaging.SpreadsheetDocument.Open(destination, true))
        {
            var part = document.WorkbookPart ?? throw new InvalidDataException();
            var definedNames = part.Workbook?.DefinedNames ?? throw new InvalidDataException();
            var remoteAmount = definedNames.Elements<Spreadsheet.DefinedName>().Single(it => it.Name == "RemoteAmount");
            remoteAmount.Text = $"'[1]{sheetName}'!$B$2";

            var externalBook =
                part.GetPartsOfType<Packaging.ExternalWorkbookPart>().Single()
                    .ExternalLink?.GetFirstChild<Spreadsheet.ExternalBook>()
                ?? throw new InvalidDataException();
            var sheetNames = externalBook.SheetNames ?? throw new InvalidDataException();
            sheetNames.Elements<Spreadsheet.SheetName>().Single().Val = sheetName;
        }

        destination.Position = 0;
    }

    /// <summary>Valueは空白を含む外部シート名が引用されていても保存値を返します。</summary>
    [Fact]
    public void Valueは空白を含む外部シート名が引用されていても保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\引用された外部シート名.xlsx");

        FindDefinedName(book, "RemoteAmount").Value.Should().Be(56d);
    }

    /// <summary>Valueはブックの外部参照順で選んだリンクの保存値を返します。</summary>
    [Fact]
    public void Valueはブックの外部参照順で選んだリンクの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\外部リンクの順序が異なる.xlsx");

        FindDefinedName(book, "RemoteAmount").Value.Should().Be(305d);
    }

    /// <summary>Rangeは外部セルを参照する定義名に対してNotSupportedExceptionをスローします。</summary>
    [Fact]
    public void Rangeは外部セルを参照する定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");
        var tested = FindDefinedName(book, "RemoteAmount");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }

    /// <summary>ブックの定義名から名前と、指定された場合はワークシートスコープで一件を選びます。</summary>
    static DefinedName FindDefinedName(Workbook book, string name, string? worksheetName = null) =>
        book.DefinedNames.Single(
            it => (worksheetName is null || it.Worksheet?.Name == worksheetName) && it.Name == name);
}
