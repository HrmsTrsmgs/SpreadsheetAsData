using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Xunit;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>定義名のスコープと、セル参照・定数・外部参照から取得する値を検証します。</summary>
public class DefinedNameのテスト
{
    /// <summary>ToStringはExcel上の定義名を返します。</summary>
    [Fact]
    public void ToStringはExcel上の定義名を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        book.DefinedNames
            .Single(it => it.Name == "book_cell")
            .ToString().Should().Be("book_cell");
        book.DefinedNames
            .Single(it => it.Name == "cell_name")
            .ToString().Should().Be("cell_name");
    }

    /// <summary>Valueは定義名の数値定数を返します。</summary>
    [Fact]
    public void Valueは定義名の数値定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "TaxRate");

        tested.Value.Should().BeOfType<double>().Which.Should().Be(0.1);
    }

    /// <summary>Valueは定義名の文字列定数を返します。</summary>
    [Fact]
    public void Valueは定義名の文字列定数を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\文字列定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "Greeting");

        tested.Value.Should().BeOfType<string>().Which.Should().Be("Hello");
    }

    /// <summary>Valueは定義名の文字列定数の引用符を復元します。</summary>
    [Fact]
    public void Valueは定義名の文字列定数の引用符を復元します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\引用符を含む文字列定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "QuotedText").Value.Should().BeOfType<string>().Which.Should().Be("He said \"OK\"");
    }

    /// <summary>Valueは空文字列の定数を空文字列として返します。</summary>
    [Fact]
    public void Valueは空文字列の定数を空文字列として返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\空文字列定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "EmptyText").Value.Should().BeOfType<string>().Which.Should().Be(string.Empty);
    }

    /// <summary>Valueは定義名のTRUEを真偽値のtrueとして返します。</summary>
    [Fact]
    public void Valueは定義名のTRUEを真偽値のtrueとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\真の定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "Enabled").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    /// <summary>Valueは定義名のFALSEを真偽値のfalseとして返します。</summary>
    [Fact]
    public void Valueは定義名のFALSEを真偽値のfalseとして返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\偽の定数.xlsx");

        book.DefinedNames.Single(it => it.Name == "Disabled").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    /// <summary>Rangeは数値定数の定義名に対してNotSupportedExceptionをスローします。</summary>
    [Fact]
    public void Rangeは数値定数の定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の定数\数値定数.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "TaxRate");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }

    /// <summary>Valueは定義名が参照する数式セルの保存済み計算結果を返します。</summary>
    [Fact]
    public void Valueは定義名が参照する数式セルの保存済み計算結果を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存した数式セル.xlsx");

        book.DefinedNames.Single(it => it.Name == "CachedTotal").Value.Should().Be(3d);
    }

    /// <summary>Valueは定義名が参照する数式セルに保存済み計算結果がなければエラーにします。</summary>
    [Fact]
    public void Valueは定義名が参照する数式セルに保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\計算結果を保存していない数式セル.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "PendingTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは定義名自体が数式で保存済み計算結果がなければエラーにします。</summary>
    [Fact]
    public void Valueは定義名自体が数式で保存済み計算結果がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の数式\定義名自体が数式.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "CalculatedTotal");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは外部セルの保存値を返します。</summary>
    [Fact]
    public void Valueは外部セルの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(142d);
    }

    /// <summary>Valueは外部の参照先セルに保存値がなければエラーにします。</summary>
    [Fact]
    public void Valueは外部の参照先セルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュなし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは外部セルに保存された文字列を返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された文字列を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteLabel").Value.Should().BeOfType<string>().Which.Should().Be("Ready");
    }

    /// <summary>Valueは外部セルに保存された真偽値のtrueを返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された真偽値のtrueを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteApproved").Value.Should().BeOfType<bool>().Which.Should().BeTrue();
    }

    /// <summary>Valueは外部セルに保存された真偽値のfalseを返します。</summary>
    [Fact]
    public void Valueは外部セルに保存された真偽値のfalseを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\文字列と真偽値のキャッシュ.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemotePending").Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    /// <summary>Valueは外部リンクにシートキャッシュがなければエラーにします。</summary>
    [Fact]
    public void Valueは外部リンクにシートキャッシュがなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\シートキャッシュなし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Value;

        action.Should().ThrowExactly<InvalidOperationException>();
    }

    /// <summary>Valueは外部のキャッシュセルに保存値がなければエラーにします。</summary>
    [Fact]
    public void Valueは外部のキャッシュセルに保存値がなければエラーにします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\キャッシュセルに値なし.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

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

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(56d);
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

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(56d);
    }

    /// <summary>Valueはブックの外部参照順で選んだリンクの保存値を返します。</summary>
    [Fact]
    public void Valueはブックの外部参照順で選んだリンクの保存値を返します()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\外部リンクの順序が異なる.xlsx");

        book.DefinedNames.Single(it => it.Name == "RemoteAmount").Value.Should().Be(305d);
    }

    /// <summary>Rangeは外部セルを参照する定義名に対してNotSupportedExceptionをスローします。</summary>
    [Fact]
    public void Rangeは外部セルを参照する定義名に対してNotSupportedExceptionをスローします()
    {
        using var book = Workbook.Open(@"TestData\定義名の外部キャッシュ\参照先のキャッシュあり.xlsx");
        var tested = book.DefinedNames.Single(it => it.Name == "RemoteAmount");

        var action = () => tested.Range;

        action.Should().ThrowExactly<NotSupportedException>();
    }
}
