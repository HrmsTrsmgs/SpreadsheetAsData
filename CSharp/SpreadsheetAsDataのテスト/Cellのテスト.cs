using System.Globalization;
using FluentAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

public class Cellのテスト : IDisposable
{
    readonly Worksheet いろいろなデータ;
    readonly Cell a1;
    readonly Cell b1;
    readonly Cell a2;
    readonly Cell b2;
    readonly Cell a3;
    readonly Cell b3;
    readonly TemporaryExcelFiles temporaryFiles = new();
    public Cellのテスト()
    {
        var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));

        いろいろなデータ = book.Sheets["いろいろなデータ"];

        a1 = いろいろなデータ.Cells["A1"];
        b1 = いろいろなデータ.Cells["B1"];
        a2 = いろいろなデータ.Cells["A2"];
        b2 = いろいろなデータ.Cells["B2"];
        a3 = いろいろなデータ.Cells["A3"];
        b3 = いろいろなデータ.Cells["B3"];

    }
    public void Dispose()
    {
        いろいろなデータ.Book.Close();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void Bookプロパティはブックを取得できます()
    {
        a1.Book.Should().BeSameAs(いろいろなデータ.Book);
    }

    [Fact]
    public void Sheetプロパティはシートを取得できます()
    {
        a1.Sheet.Should().BeSameAs(いろいろなデータ);
    }

    [Fact]
    public void TypedValueプロパティはValueと同じセル値を読み書きできます()
    {
        a1.TypedValue.Value.Should().Be(1.1);

        a1.TypedValue = "変更後";

        (a1.Value as object).Should().Be("変更後");
    }

    [Fact]
    public void Valueプロパティは数字の値を取得できます()
    {
        var a1Value = a1.Value as object;
        var b1Value = b1.Value as object;

        a1Value.Should().BeOfType<double>().Which.Should().Be(1.1);
        b1Value.Should().BeOfType<double>().Which.Should().Be(2.2);
    }

    [Fact]
    public void Valueプロパティは現在カルチャーに依存せず数値を読み込めます()
    {
        var originalCulture = CultureInfo.CurrentCulture;

        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");

            (a1.Value as object).Should().Be(1.1);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }

    [Theory]
    [InlineData("A2", 9, 15, 20)]
    [InlineData("C2", 10, 30, 0)]
    public void Valueプロパティは日時書式のシリアル値を日時として読み込みます(
        string address, int hour, int minute, int second)
    {
        using var book = Workbook.Open(@"TestData\DateTimeTable.xlsx");

        (book.Sheets["SalesData"].Cells[address].Value as object)
            .Should().Be(new DateTime(2026, 11, 30, hour, minute, second));
    }

    /// <summary>組み込み書式はブック内に書式コードを持たないため、スタイルの書式IDから時刻書式を解決する。</summary>
    [Fact(Skip = "Excel日時セル読取 01: 組み込み時刻書式の読み取りに着手したら解除")]
    public void Valueプロパティは組み込み時刻書式の数値を日時として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1900.xlsx");

        (book.Cell["BuiltInTime"].Value as object).Should().Be(new DateTime(2026, 11, 30, 10, 30, 0));
    }

    /// <summary>シリアル値46356.4375を、ブックの1904日付システムで暦日時に変換する。</summary>
    [Fact(Skip = "Excel日時セル読取 02: ブックの1904設定を日時変換に使うときに解除")]
    public void Valueプロパティは1904日付システムの起点で日時を読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1904.xlsx");

        (book.Cell["EpochSample"].Value as object).Should().Be(new DateTime(2030, 12, 1, 10, 30, 0));
    }

    /// <summary>1900日付システムなら範囲内にある2957004も、1904日付システムでは数値として返す。</summary>
    [Fact(Skip = "Excel日時セル読取 03: ブックの1904設定を範囲判定に渡すときに解除")]
    public void Valueプロパティは1904日付システムの上限を超えたセルを数値として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1904.xlsx");

        (book.Cell["DayAfterLast1904"].Value as object).Should().Be(2957004d);
    }


    /// <summary>Strict形式で <c>t="d"</c> が示すISO形式の日時・日付は、1904日付システムのブックでも記載どおりに読む。</summary>
    [Theory]
    [InlineData(
        "EpochSample", 2030, 12, 1, 10, 30,
        Skip = "Excel日時セル読取 04: Strict形式のISO日時の読み取りに着手したら解除")]
    [InlineData(
        "SerialZero", 1904, 1, 1, 0, 0,
        Skip = "Excel日時セル読取 05: Strict形式の時刻のないISO日付の読み取りに着手したら解除")]
    public void ValueプロパティはStrict形式の日付型のセルを保存された暦日時として読み込みます(
        string definedName, int year, int month, int day, int hour, int minute)
    {
        using var book = Workbook.Open(@"TestData\CellDatesStrict1904.xlsx");
        object? value = book.Cell[definedName].Value;

        value.Should().BeOfType<DateTime>().Which.Should().Be(new DateTime(year, month, day, hour, minute, 0));
    }

    /// <summary>Strict形式で <c>t="str"</c> として保存された文字列は、ISO日時と同じ表記でも文字列として返す。</summary>
    [Fact(Skip = "Excel日時セル読取 06: Strict形式のISO日時に見える文字列の確認に着手したら解除")]
    public void ValueプロパティはStrict形式のISO日時に見える文字列を文字列として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDatesStrict1904.xlsx");
        object? value = book.Cell["IsoText"].Value;

        value.Should().BeOfType<string>().Which.Should().Be("2030-12-01T10:30:00.000");
    }

    [Theory]
    [InlineData("yyyy-mm-dd hh:mm:ss")]
    [InlineData("dd/mm/yyyy")]
    [InlineData("hh:mm:ss.000", Skip = "Excel日時セル読取 07: セル型に数値を明示した時刻書式の読み取りに着手したら解除")]
    public void Valueプロパティは異なるユーザー定義日時書式も日時として読み込みます(string formatCode)
    {
        using var book = Workbook.Open(CopyWithNumberFormat(formatCode));

        (book.Sheets["SalesData"].Cells["A2"].Value as object)
            .Should().Be(new DateTime(2026, 11, 30, 9, 15, 20));
    }

    [Theory]
    [InlineData("""0.00 "days" """)]
    [InlineData("""0.00\y""")]
    [InlineData("[Red]0.00")]
    [InlineData("0.00;-0.00;0.00;@")]
    public void Valueプロパティは装飾付きのユーザー定義数値書式を数値として読み込みます(string formatCode)
    {
        using var book = Workbook.Open(CopyWithNumberFormat(formatCode));

        (book.Sheets["SalesData"].Cells["A2"].Value as object)
            .Should().Be(46356.38564814815);
    }

    [Theory]
    [InlineData(14u)]
    [InlineData(15u)]
    [InlineData(16u)]
    [InlineData(17u)]
    public void Valueプロパティは組み込み日付書式のシリアル値を日時として読み込みます(uint formatId)
    {
        using var book = Workbook.Open(CopyWithBuiltInNumberFormat(formatId));

        (book.Sheets["SalesData"].Cells["C2"].Value as object)
            .Should().Be(new DateTime(2026, 11, 30, 10, 30, 0));
    }

    [Fact]
    public void Valueプロパティは組み込み数値書式の値を数値として読み込みます()
    {
        using var book = Workbook.Open(CopyWithBuiltInNumberFormat(2));

        (book.Sheets["SalesData"].Cells["C2"].Value as object).Should().Be(46356.4375);
    }

    string CopyWithBuiltInNumberFormat(uint formatId)
    {
        var filePath = temporaryFiles.Copy("DateTimeTable.xlsx");
        using var document = Packaging.SpreadsheetDocument.Open(filePath, true);
        var stylesheet = document.WorkbookPart?.WorkbookStylesPart?.Stylesheet
            ?? throw new InvalidOperationException();
        var format = stylesheet.Descendants<Spreadsheet.CellFormat>()
            .Single(it => it.NumberFormatId?.Value == 22u);
        format.NumberFormatId = formatId;
        return filePath;
    }

    string CopyWithNumberFormat(string formatCode)
    {
        var filePath = temporaryFiles.Copy("DateTimeTable.xlsx");
        using var document = Packaging.SpreadsheetDocument.Open(filePath, true);
        document.WorkbookPart.Should().NotBeNull();
        document.WorkbookPart.WorkbookStylesPart.Should().NotBeNull();
        document.WorkbookPart.WorkbookStylesPart.Stylesheet.Should().NotBeNull();
        var format = document.WorkbookPart.WorkbookStylesPart.Stylesheet
            .Descendants<Spreadsheet.NumberingFormat>().Single();
        format.FormatCode = formatCode;
        return filePath;
    }

    [Fact]
    public void Valueプロパティで日時を書き込んで保存できます()
    {
        var filePath = temporaryFiles.Copy("DateTimeTable.xlsx");
        var dateTime = new DateTime(2026, 12, 1, 14, 30, 45);
        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["SalesData"].Cells["A2"].Value = dateTime;
            book.Save();
        }

        using var savedBook = Workbook.Open(filePath);
        (savedBook.Sheets["SalesData"].Cells["A2"].Value as object).Should().Be(dateTime);
    }

    [Fact]
    public void Valueプロパティはboolの値を取得できます()
    {
        var a2Value = a2.Value as object;
        var b2Value = b2.Value as object;

        a2Value.Should().BeOfType<bool>().Which.Should().BeTrue();
        b2Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    [Fact]
    public void Valueプロパティは共有文字列セルの値を取得できます()
    {
        var a3Value = a3.Value as object;
        var b3Value = b3.Value as object;

        a3Value.Should().BeOfType<string>().Which.Should().Be("あいうえお");
        b3Value.Should().BeOfType<string>().Which.Should().Be("かきくけこ");
    }

    [Fact]
    public void Valueプロパティは文字列セルの値を取得できます()
    {
        using var book = Workbook.Open(@"TestData\文字列セル.xlsx");
        var tested = book.Sheets["Sheet1"].Cells["A1"].Value as object;

        tested.Should().Be("直接文字列");
    }

    [Theory]
    [InlineData("A1", "インライン文字列")]
    [InlineData("A2", "東京駅")]
    [InlineData("B2", "東京駅")]
    public void Valueプロパティはインライン文字列と複数runの本文をふりがなを含めず文字列で取得できます(
        string cellReference,
        string text)
    {
        using var book = Workbook.Open(@"TestData\インラインとリッチテキスト.xlsx");

        (book.Sheets["Sheet1"].Cells[cellReference].Value as object)
            .Should().BeOfType<string>().Which.Should().Be(text);
    }

    [Theory]
    [InlineData("A2")]
    [InlineData("B2")]
    public void Valueプロパティは複数runのセルを新しい文字列で置換して保存できます(string cellReference)
    {
        var filePath = temporaryFiles.Copy("インラインとリッチテキスト.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            var tested = book.Sheets["Sheet1"].Cells[cellReference];
            tested.Value = "置換後の文字列";

            (tested.Value as object).Should().Be("置換後の文字列");
            book.Save();
        }

        using var saved = Workbook.Open(filePath);

        (saved.Sheets["Sheet1"].Cells[cellReference].Value as object)
            .Should().Be("置換後の文字列");
    }

    [Fact]
    public void Valueプロパティは数値を設定すると同じセルから取得できます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
        var tested = book.Sheets["いろいろなデータ"].Cells["A1"];

        tested.Value = 12.34;

        (tested.Value as object).Should().Be(12.34);
    }

    [Fact]
    public void Valueプロパティは整数を設定すると同じセルから数値として取得できます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
        var tested = book.Sheets["いろいろなデータ"].Cells["A1"];

        tested.Value = 123;

        (tested.Value as object).Should().Be(123d);
    }

    [Theory]
    [InlineData("インラインとリッチテキスト.xlsx", "Sheet1", "B2")]
    [InlineData("文字列セル.xlsx", "Sheet1", "A1")]
    [InlineData("Book1.xlsx", "いろいろなデータ", "A2")]
    public void Valueプロパティは文字列や真偽値のセルを数値で上書きできます(
        string excelFileName,
        string sheetName,
        string cellReference)
    {
        using var book = Workbook.Open(temporaryFiles.Copy(excelFileName));
        var tested = book.Sheets[sheetName].Cells[cellReference];

        tested.Value = 12.34;

        (tested.Value as object).Should().Be(12.34);
    }

    [Fact]
    public void Valueプロパティは現在カルチャーに依存せず数値を書き込めます()
    {
        var originalCulture = CultureInfo.CurrentCulture;

        try
        {
            using var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
            var tested = book.Sheets["いろいろなデータ"].Cells["A1"];

            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");

            tested.Value = 12.34;

            CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

            (tested.Value as object).Should().Be(12.34);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }

    [Fact]
    public void Valueプロパティは文字列を書き込めます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
        var tested = book.Sheets["いろいろなデータ"].Cells["A3"];

        tested.Value = "書き込み";

        (tested.Value as object).Should().Be("書き込み");
    }

    [Fact]
    public void Valueプロパティは真偽値を書き込めます()
    {
        using var book = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
        var tested = book.Sheets["いろいろなデータ"].Cells["A2"];

        tested.Value = false;

        (tested.Value as object).Should().Be(false);
    }

    [Fact]
    public void Valueプロパティにnullを指定すると空白セルとして保存します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["いろいろなデータ"].Cells["A1"].Value = null;
            book.Save();
        }

        using var tested = Workbook.Open(filePath);

        (tested.Sheets["いろいろなデータ"].Cells["A1"].Value as object)
            .Should().BeOfType<BlankValue>();
    }

    [Theory]
    [InlineData(42d)]
    [InlineData("固定値")]
    [InlineData(false)]
    [InlineData(null)]
    public void Valueプロパティへの代入は数式を削除して指定した値を保存します(object? value)
    {
        var filePath = temporaryFiles.Copy("数式セル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells["A1"].Value = value;
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var worksheet = document.WorkbookPart.WorksheetParts.Single().Worksheet;
        worksheet.Should().NotBeNull();
        var tested = worksheet.Descendants<Spreadsheet.Cell>().Single();

        tested.CellFormula.Should().BeNull();

        using var saved = Workbook.Open(filePath);
        (saved.Sheets["Sheet1"].Cells["A1"].Value as object)
            .Should().Be(value ?? new BlankValue());
    }

    [Fact]
    public void Valueプロパティに対応しない値を代入して例外が発生しても数式を保持します()
    {
        var filePath = temporaryFiles.Copy("数式セル.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            var tested = book.Sheets["Sheet1"].Cells["A1"];
            var action = () => tested.Value = new object();

            action.Should().Throw<Exception>();
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var worksheet = document.WorkbookPart.WorksheetParts.Single().Worksheet;
        worksheet.Should().NotBeNull();
        var cell = worksheet.Descendants<Spreadsheet.Cell>().Single();

        cell.CellFormula.Should().NotBeNull();
        cell.CellFormula.Text.Should().Be("1+2");
    }

    [Fact]
    public void Referenceプロパティがセル参照の名称を取得できます()
    {
        a1.Reference.Should().Be("A1");
        b1.Reference.Should().Be("B1");
    }

    [Fact]
    public void Valueの変更はExcelで開く際に数式を再計算するよう要求します()
    {
        var filePath = temporaryFiles.Copy("参照元を持つ数式.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells["A1"].Value = 30d;
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var workbook = document.WorkbookPart.Workbook;
        workbook.Should().NotBeNull();
        var tested = workbook.CalculationProperties;

        tested.Should().NotBeNull();
        tested.FullCalculationOnLoad?.Value.Should().BeTrue();
    }

    [Fact]
    public void Valueプロパティは数式セルの保存済みの計算結果を返します()
    {
        using var book = Workbook.Open(@"TestData\数式セル.xlsx");

        (book.Sheets["Sheet1"].Cells["A1"].Value as object).Should().Be(3d);
    }

    [Fact]
    public void Valueで参照元を変更しても別セルの数式と保存済みの計算結果を保持します()
    {
        var filePath = temporaryFiles.Copy("参照元を持つ数式.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells["A1"].Value = 30d;

            (book.Sheets["Sheet1"].Cells["B1"].Value as object).Should().Be(20d);
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var worksheet = document.WorkbookPart.WorksheetParts.Single().Worksheet;
        worksheet.Should().NotBeNull();
        var tested = worksheet.Descendants<Spreadsheet.Cell>()
            .Single(it => it.CellReference?.Value == "B1");

        tested.CellFormula.Should().NotBeNull();
        tested.CellFormula.Text.Should().Be("A1*2");
        tested.CellValue.Should().NotBeNull();
        tested.CellValue.Text.Should().Be("20");
    }

    [Fact]
    public void Valueを読み取るだけではExcelでの再計算を要求しません()
    {
        var filePath = temporaryFiles.Copy("参照元を持つ数式.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            _ = book.Sheets["Sheet1"].Cells["B1"].Value;
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var tested = document.WorkbookPart.Workbook;

        tested.Should().NotBeNull();
        tested.CalculationProperties?.FullCalculationOnLoad?.Value.Should().NotBe(true);
    }

    [Fact]
    public void Valueの変更は既存の計算設定を保持して再計算を要求します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["いろいろなデータ"].Cells["A1"].Value = 30d;
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var workbook = document.WorkbookPart.Workbook;
        workbook.Should().NotBeNull();
        var tested = workbook.CalculationProperties;

        tested.Should().NotBeNull();
        tested.CalculationId?.Value.Should().Be(125725U);
        tested.FullCalculationOnLoad?.Value.Should().BeTrue();
    }

    [Theory]
    [InlineData("B1")]
    [InlineData("B2")]
    [InlineData("D4")]
    public void Valueプロパティは未格納のセルへの書き込みも保存します(string cellReference)
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells[cellReference].Value = 42d;
            book.Save();
        }

        using var tested = Workbook.Open(filePath, validate: true);

        (tested.Sheets["Sheet1"].Cells[cellReference].Value as object).Should().Be(42d);
    }

    [Fact]
    public void ToStringはA1形式のセル参照を返します()
    {
        a1.ToString().Should().Be("A1");
        b1.ToString().Should().Be("B1");
    }

    [Fact]
    public void RowIndexプロパティが行番号を取得できます()
    {
        a1.RowIndex.Should().Be(1U);
        a2.RowIndex.Should().Be(2U);
    }

    [Fact]
    public void RowIndexは行番号属性がなくてもセル参照から行番号を取得します()
    {
        using var book = Workbook.Open(@"TestData\行番号属性省略.xlsx");

        book.Sheets["Sheet1"].Cells["A1"].RowIndex.Should().Be(1U);
    }

    [Fact]
    public void Valueは行番号属性のない行に新しいセルを追加します()
    {
        var filePath = temporaryFiles.Copy("行番号属性省略.xlsx");
        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells["B1"].Value = 42d;
            book.Save();
        }

        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        var worksheet = document.WorkbookPart.WorksheetParts
            .Single(it => it.Uri.ToString().EndsWith("/sheet1.xml"))
            .Worksheet;
        worksheet.Should().NotBeNull();
        var row = worksheet.Descendants<Spreadsheet.Row>().First();

        row.Elements<Spreadsheet.Cell>().Select(it => it.CellReference?.Value)
            .Should().Equal("A1", "B1", "C1");
    }

    [Fact]
    public void ColumnIndexプロパティが列番号を取得できます()
    {
        a1.ColumnIndex.Should().Be(1U);
        b1.ColumnIndex.Should().Be(2U);
    }
}
