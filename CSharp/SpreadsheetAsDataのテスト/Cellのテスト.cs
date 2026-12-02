using System.Globalization;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>ワークシート上のセルの位置、値の型、書き込みと保存後の結果を検証します。</summary>
public class Cellのテスト : IDisposable
{
    /// <summary>「いろいろなデータ」を必要とするテストだけで開く書き込み可能なブックです。</summary>
    Workbook? dataBook;

    /// <summary>異なる型のセルを読み書きするための共通シートです。</summary>
    Worksheet データシート =>
        (dataBook ??= Workbook.Open(temporaryFiles.Copy("Book1.xlsx"))).Sheets["いろいろなデータ"];

    /// <summary>元のファイルを変更せずにセルの編集・保存を検証するための一時ファイルです。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>ブックを閉じてから、このテストで使った一時ファイルを削除します。</summary>
    public void Dispose()
    {
        dataBook?.Dispose();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>Bookプロパティはブックを取得できます。</summary>
    [Fact]
    public void Bookプロパティはブックを取得できます()
    {
        データシート.Cells["A1"].Book.Should().BeSameAs(データシート.Book);
    }

    /// <summary>Sheetプロパティはシートを取得できます。</summary>
    [Fact]
    public void Sheetプロパティはシートを取得できます()
    {
        データシート.Cells["A1"].Sheet.Should().BeSameAs(データシート);
    }

    /// <summary>TypedValueプロパティはValueと同じセル値を読み書きできます。</summary>
    [Fact]
    public void TypedValueプロパティはValueと同じセル値を読み書きできます()
    {
        var tested = データシート.Cells["A1"];
        tested.TypedValue.Value.Should().Be(1.1);

        tested.TypedValue = "変更後";

        (tested.Value as object).Should().Be("変更後");
    }

    /// <summary>Valueプロパティは数字の値を取得できます。</summary>
    [Fact]
    public void Valueプロパティは数字の値を取得できます()
    {
        var a1Value = データシート.Cells["A1"].Value as object;
        var b1Value = データシート.Cells["B1"].Value as object;

        a1Value.Should().BeOfType<double>().Which.Should().Be(1.1);
        b1Value.Should().BeOfType<double>().Which.Should().Be(2.2);
    }

    /// <summary>Valueプロパティは現在カルチャーに依存せず数値を読み込めます。</summary>
    [Fact]
    public void Valueプロパティは現在カルチャーに依存せず数値を読み込めます()
    {
        var tested = データシート.Cells["A1"];
        using var culture = new CultureScope(CultureInfo.GetCultureInfo("de-DE"));

        (tested.Value as object).Should().Be(1.1);
    }

    /// <summary>保存されたシリアル値を指定セルから取得し、時分秒を含む日時に変換します。</summary>
    /// <param name="address">読み取るセルのA1参照。</param>
    /// <param name="hour">期待する時。</param>
    /// <param name="minute">期待する分。</param>
    /// <param name="second">期待する秒。</param>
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
    [Fact]
    public void Valueプロパティは組み込み時刻書式の数値を日時として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1900.xlsx");

        (book.Cell["BuiltInTime"].Value as object).Should().Be(new DateTime(2026, 11, 30, 10, 30, 0));
    }

    /// <summary>シリアル値46356.4375を、ブックの1904日付システムで暦日時に変換する。</summary>
    [Fact]
    public void Valueプロパティは1904日付システムの起点で日時を読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1904.xlsx");

        (book.Cell["EpochSample"].Value as object).Should().Be(new DateTime(2030, 12, 1, 10, 30, 0));
    }

    /// <summary>1904日付システムで日時を書き換えて保存しても、再読込時の暦日時がずれないことを確認します。</summary>
    [Fact]
    public void Valueプロパティは1904日付システムで設定した日時を保存後も保持します()
    {
        using var book = Workbook.Open(@"TestData\CellDates1904.xlsx");
        using var destination = new MemoryStream();
        var expectedDate = new DateTime(2030, 12, 1, 10, 30, 0);

        book.Cell["EpochSample"].Value = expectedDate;
        book.SaveAs(destination);

        destination.Position = 0;
        using var reopened = Workbook.Open(destination);
        var tested = reopened.Cell["EpochSample"];
        tested.TypedValue.Value.Should().Be(expectedDate);
        (tested.Xml.CellValue?.Text).Should().Be("46356.4375");
    }

    /// <summary>1900日付システムなら範囲内にある2957004も、1904日付システムでは数値として返す。</summary>
    [Fact]
    public void Valueプロパティは1904日付システムの上限を超えたセルを数値として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDates1904.xlsx");

        (book.Cell["DayAfterLast1904"].Value as object).Should().Be(2957004d);
    }


    /// <summary>Strict形式で <c>t="d"</c> が示すISO形式の日時・日付は、1904日付システムのブックでも記載どおりに読む。</summary>
    [Theory]
    [InlineData(
        "EpochSample", 2030, 12, 1, 10, 30)]
    [InlineData("SerialZero", 1904, 1, 1, 0, 0)]
    public void ValueプロパティはStrict形式の日付型のセルを保存された暦日時として読み込みます(
        string definedName, int year, int month, int day, int hour, int minute)
    {
        using var book = Workbook.Open(@"TestData\CellDatesStrict1904.xlsx");
        object? value = book.Cell[definedName].Value;

        value.Should().BeOfType<DateTime>().Which.Should().Be(new DateTime(year, month, day, hour, minute, 0));
    }

    /// <summary>Strict形式で <c>t="str"</c> として保存された文字列は、ISO日時と同じ表記でも文字列として返す。</summary>
    [Fact]
    public void ValueプロパティはStrict形式のISO日時に見える文字列を文字列として読み込みます()
    {
        using var book = Workbook.Open(@"TestData\CellDatesStrict1904.xlsx");
        object? value = book.Cell["IsoText"].Value;

        value.Should().BeOfType<string>().Which.Should().Be("2030-12-01T10:30:00.000");
    }

    /// <summary>異なるユーザー定義の日時書式で、同じ数値を同じ日時として読み取ります。</summary>
    /// <param name="formatCode">保存前に置き換えるユーザー定義の日時書式。</param>
    [Theory]
    [InlineData("yyyy-mm-dd hh:mm:ss")]
    [InlineData("dd/mm/yyyy")]
    [InlineData("hh:mm:ss.000")]
    public void Valueプロパティは異なるユーザー定義日時書式も日時として読み込みます(string formatCode)
    {
        using var book = Workbook.Open(CopyWithNumberFormat(formatCode));

        (book.Sheets["SalesData"].Cells["A2"].Value as object)
            .Should().Be(new DateTime(2026, 11, 30, 9, 15, 20));
    }

    /// <summary>引用、色、区切りなどを含む数値書式で元の数値を読み取ります。</summary>
    /// <param name="formatCode">保存前に置き換える装飾付き数値書式。</param>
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

    /// <summary>組み込み書式IDの異なる日付セルを同じ日時として読み取ります。</summary>
    /// <param name="formatId">セルに設定する組み込み日付書式ID。</param>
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

    /// <summary>同じシリアル値に数値の組み込み書式を設定し、数値として読み取ります。</summary>
    [Fact]
    public void Valueプロパティは組み込み数値書式の値を数値として読み込みます()
    {
        using var book = Workbook.Open(CopyWithBuiltInNumberFormat(2));

        (book.Sheets["SalesData"].Cells["C2"].Value as object).Should().Be(46356.4375);
    }

    /// <summary>日時用ブックの組み込み書式ID 22を指定したIDに差し替えます。</summary>
    string CopyWithBuiltInNumberFormat(uint formatId) =>
        CopyWithEditedStylesheet(stylesheet =>
        {
            var format =
                stylesheet.Descendants<Spreadsheet.CellFormat>()
                    .Single(it => it.NumberFormatId?.Value == 22u);
            format.NumberFormatId = formatId;
        });

    /// <summary>日時用ブックのユーザー定義書式コードを書き換えます。</summary>
    string CopyWithNumberFormat(string formatCode) =>
        CopyWithEditedStylesheet(stylesheet =>
        {
            var format = stylesheet.Descendants<Spreadsheet.NumberingFormat>().Single();
            format.FormatCode = formatCode;
        });

    /// <summary>日時用ブックのコピーのスタイルを編集し、閉じてからファイルパスを返します。</summary>
    string CopyWithEditedStylesheet(Action<Spreadsheet.Stylesheet> edit)
    {
        var filePath = temporaryFiles.Copy("DateTimeTable.xlsx");
        using var document = Packaging.SpreadsheetDocument.Open(filePath, true);
        var stylesheet =
            document.WorkbookPart?.WorkbookStylesPart?.Stylesheet
                ?? throw new InvalidOperationException("日時用のテストブックにスタイルがありません。");
        edit(stylesheet);
        return filePath;
    }

    /// <summary>日時セルへ書き込んだ値を保存し、再読込で同じ日時を取得します。</summary>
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

    /// <summary>Valueプロパティはboolの値を取得できます。</summary>
    [Fact]
    public void Valueプロパティはboolの値を取得できます()
    {
        var a2Value = データシート.Cells["A2"].Value as object;
        var b2Value = データシート.Cells["B2"].Value as object;

        a2Value.Should().BeOfType<bool>().Which.Should().BeTrue();
        b2Value.Should().BeOfType<bool>().Which.Should().BeFalse();
    }

    /// <summary>Valueプロパティは共有文字列セルの値を取得できます。</summary>
    [Fact]
    public void Valueプロパティは共有文字列セルの値を取得できます()
    {
        var a3Value = データシート.Cells["A3"].Value as object;
        var b3Value = データシート.Cells["B3"].Value as object;

        a3Value.Should().BeOfType<string>().Which.Should().Be("あいうえお");
        b3Value.Should().BeOfType<string>().Which.Should().Be("かきくけこ");
    }

    /// <summary>Valueプロパティは文字列セルの値を取得できます。</summary>
    [Fact]
    public void Valueプロパティは文字列セルの値を取得できます()
    {
        using var book = Workbook.Open(@"TestData\文字列セル.xlsx");
        var tested = book.Sheets["Sheet1"].Cells["A1"].Value as object;

        tested.Should().Be("直接文字列");
    }

    /// <summary>Valueプロパティはインライン文字列と複数runの本文をふりがなを含めず文字列で取得できます。</summary>
    /// <param name="cellReference">テストで読み書きするセルのA1参照。</param>
    /// <param name="text">ふりがなを除いたセル本文の期待値。</param>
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

    /// <summary>Valueプロパティは複数runのセルを新しい文字列で置換して保存できます。</summary>
    /// <param name="cellReference">テストで読み書きするセルのA1参照。</param>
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

    /// <summary>Valueプロパティは数値を設定すると同じセルから取得できます。</summary>
    [Fact]
    public void Valueプロパティは数値を設定すると同じセルから取得できます()
    {
        var tested = データシート.Cells["A1"];

        tested.Value = 12.34;

        (tested.Value as object).Should().Be(12.34);
    }

    /// <summary>Valueプロパティは整数を設定すると同じセルから数値として取得できます。</summary>
    [Fact]
    public void Valueプロパティは整数を設定すると同じセルから数値として取得できます()
    {
        var tested = データシート.Cells["A1"];

        tested.Value = 123;

        (tested.Value as object).Should().Be(123d);
    }

    /// <summary>Valueプロパティは文字列や真偽値のセルを数値で上書きできます。</summary>
    /// <param name="excelFileName">対象セルを含むテストブックのファイル名。</param>
    /// <param name="sheetName">対象のワークシート名。</param>
    /// <param name="cellReference">テストで読み書きするセルのA1参照。</param>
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

    /// <summary>Valueプロパティは現在カルチャーに依存せず数値を書き込めます。</summary>
    [Fact]
    public void Valueプロパティは現在カルチャーに依存せず数値を書き込めます()
    {
        var tested = データシート.Cells["A1"];

        using (new CultureScope(CultureInfo.GetCultureInfo("de-DE")))
        {
            tested.Value = 12.34;
        }

        using var readCulture = new CultureScope(CultureInfo.InvariantCulture);

        (tested.Value as object).Should().Be(12.34);
    }

    /// <summary>Valueプロパティは文字列を書き込めます。</summary>
    [Fact]
    public void Valueプロパティは文字列を書き込めます()
    {
        var tested = データシート.Cells["A3"];

        tested.Value = "書き込み";

        (tested.Value as object).Should().Be("書き込み");
    }

    /// <summary>Valueプロパティは真偽値を書き込めます。</summary>
    [Fact]
    public void Valueプロパティは真偽値を書き込めます()
    {
        var tested = データシート.Cells["A2"];

        tested.Value = false;

        (tested.Value as object).Should().Be(false);
    }

    /// <summary>Excelの空白セルを読み取ったときの値の型を確認します。</summary>
    [Fact]
    public void Valueプロパティは空白セルをBlankValueとして読み込みます()
    {
        using var book = Workbook.Open(@"TestData\Book1.xlsx");
        object value = book.Sheets["Sheet1"].Cells["B1"].Value;

        value.Should().BeOfType<BlankValue>();
    }

    /// <summary>Valueプロパティにnullを指定すると空白セルとして保存します。</summary>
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

    /// <summary>Valueプロパティへの代入は数式を削除して指定した値を保存します。</summary>
    /// <param name="value">このケースで変換または判定する入力値。</param>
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

        ReadSavedFormulaCell(filePath, "A1").Formula.Should().BeNull();

        using var saved = Workbook.Open(filePath);
        (saved.Sheets["Sheet1"].Cells["A1"].Value as object)
            .Should().Be(value ?? new BlankValue());
    }

    /// <summary>Valueプロパティに対応しない値を代入して例外が発生しても数式を保持します。</summary>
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

        ReadSavedFormulaCell(filePath, "A1").Formula.Should().Be("1+2");
    }

    /// <summary>Referenceプロパティがセル参照の名称を取得できます。</summary>
    [Fact]
    public void Referenceプロパティがセル参照の名称を取得できます()
    {
        データシート.Cells["A1"].Reference.Should().Be("A1");
        データシート.Cells["B1"].Reference.Should().Be("B1");
    }

    /// <summary>Valueの変更はExcelで開く際に数式を再計算するよう要求します。</summary>
    [Fact]
    public void Valueの変更はExcelで開く際に数式を再計算するよう要求します()
    {
        var filePath = temporaryFiles.Copy("参照元を持つ数式.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["Sheet1"].Cells["A1"].Value = 30d;
            book.Save();
        }

        ReadSavedCalculationSettings(filePath).FullCalculationOnLoad.Should().Be(true);
    }

    /// <summary>Valueプロパティは数式セルの保存済みの計算結果を返します。</summary>
    [Fact]
    public void Valueプロパティは数式セルの保存済みの計算結果を返します()
    {
        using var book = Workbook.Open(@"TestData\数式セル.xlsx");

        (book.Sheets["Sheet1"].Cells["A1"].Value as object).Should().Be(3d);
    }

    /// <summary>Valueで参照元を変更しても別セルの数式と保存済みの計算結果を保持します。</summary>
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

        var (formula, cachedValue) = ReadSavedFormulaCell(filePath, "B1");
        formula.Should().Be("A1*2");
        cachedValue.Should().Be("20");
    }

    /// <summary>Valueを読み取るだけではExcelでの再計算を要求しません。</summary>
    [Fact]
    public void Valueを読み取るだけではExcelでの再計算を要求しません()
    {
        var filePath = temporaryFiles.Copy("参照元を持つ数式.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            _ = book.Sheets["Sheet1"].Cells["B1"].Value;
            book.Save();
        }

        ReadSavedCalculationSettings(filePath).FullCalculationOnLoad.Should().NotBe(true);
    }

    /// <summary>Valueの変更は既存の計算設定を保持して再計算を要求します。</summary>
    [Fact]
    public void Valueの変更は既存の計算設定を保持して再計算を要求します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");

        using (var book = Workbook.Open(filePath))
        {
            book.Sheets["いろいろなデータ"].Cells["A1"].Value = 30d;
            book.Save();
        }

        var (calculationId, fullCalculationOnLoad) = ReadSavedCalculationSettings(filePath);
        calculationId.Should().Be(125725U);
        fullCalculationOnLoad.Should().Be(true);
    }

    /// <summary>単一シートの数式用ブックから、指定セルの数式と保存済み計算結果を取得します。</summary>
    /// <param name="filePath">保存済みブックのパス。</param>
    /// <param name="cellReference">検証するセルのA1参照。</param>
    /// <returns>ファイルに記録された数式と計算結果の文字列。</returns>
    static (string? Formula, string? CachedValue) ReadSavedFormulaCell(string filePath, string cellReference) =>
        ReadSavedXml(
            filePath,
            part =>
            {
                var worksheet = part.WorksheetParts.Single().Worksheet;
                worksheet.Should().NotBeNull();
                var cell = worksheet
                    .Descendants<Spreadsheet.Cell>()
                    .Single(it => it.CellReference?.Value == cellReference);
                return (cell.CellFormula?.Text, cell.CellValue?.Text);
            });

    /// <summary>保存済みのブックに記録された計算設定を取得します。</summary>
    /// <param name="filePath">保存済みブックのパス。</param>
    /// <returns>計算IDと、ブックを開く際の再計算の指定。</returns>
    static (uint? CalculationId, bool? FullCalculationOnLoad) ReadSavedCalculationSettings(string filePath) =>
        ReadSavedXml(
            filePath,
            part =>
            {
                var workbook = part.Workbook;
                workbook.Should().NotBeNull();
                var settings = workbook.CalculationProperties;
                return (settings?.CalculationId?.Value, settings?.FullCalculationOnLoad?.Value);
            });

    /// <summary>SDKで保存済みブックを開き、閉じる前に検証に必要な値を読み取ります。</summary>
    /// <typeparam name="T">保存されたXMLから取得する値の型。</typeparam>
    /// <param name="filePath">保存済みブックのパス。</param>
    /// <param name="read">ブックパーツから必要な値を読み取る処理。</param>
    /// <returns>XMLから読み取った値。</returns>
    static T ReadSavedXml<T>(string filePath, Func<Packaging.WorkbookPart, T> read)
    {
        using var document = Packaging.SpreadsheetDocument.Open(filePath, false);
        document.WorkbookPart.Should().NotBeNull();
        return read(document.WorkbookPart);
    }

    /// <summary>Valueプロパティは未格納のセルへの書き込みも保存します。</summary>
    /// <param name="cellReference">テストで読み書きするセルのA1参照。</param>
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

    /// <summary>ToStringはA1形式のセル参照を返します。</summary>
    [Fact]
    public void ToStringはA1形式のセル参照を返します()
    {
        データシート.Cells["A1"].ToString().Should().Be("A1");
        データシート.Cells["B1"].ToString().Should().Be("B1");
    }

    /// <summary>RowIndexプロパティが行番号を取得できます。</summary>
    [Fact]
    public void RowIndexプロパティが行番号を取得できます()
    {
        データシート.Cells["A1"].RowIndex.Should().Be(1U);
        データシート.Cells["A2"].RowIndex.Should().Be(2U);
    }

    /// <summary>RowIndexは行番号属性がなくてもセル参照から行番号を取得します。</summary>
    [Fact]
    public void RowIndexは行番号属性がなくてもセル参照から行番号を取得します()
    {
        using var book = Workbook.Open(@"TestData\行番号属性省略.xlsx");

        book.Sheets["Sheet1"].Cells["A1"].RowIndex.Should().Be(1U);
    }

    /// <summary>Valueは行番号属性のない行に新しいセルを追加します。</summary>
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
        var worksheet =
            document.WorkbookPart.WorksheetParts
                .Single(it => it.Uri.ToString().EndsWith("/sheet1.xml"))
                .Worksheet;
        worksheet.Should().NotBeNull();
        var row = worksheet.Descendants<Spreadsheet.Row>().First();

        row.Elements<Spreadsheet.Cell>().Select(it => it.CellReference?.Value)
            .Should().Equal("A1", "B1", "C1");
    }

    /// <summary>ColumnIndexプロパティが列番号を取得できます。</summary>
    [Fact]
    public void ColumnIndexプロパティが列番号を取得できます()
    {
        データシート.Cells["A1"].ColumnIndex.Should().Be(1U);
        データシート.Cells["B1"].ColumnIndex.Should().Be(2U);
    }

    /// <summary>テスト実行中に現在のカルチャーを変更し、スコープを抜けると復元します。</summary>
    sealed class CultureScope : IDisposable
    {
        /// <summary>スコープ開始時のカルチャーです。</summary>
        readonly CultureInfo originalCulture = CultureInfo.CurrentCulture;

        /// <summary>現在のカルチャーを指定されたカルチャーに変更します。</summary>
        /// <param name="culture">スコープ内で使用するカルチャー。</param>
        public CultureScope(CultureInfo culture) => CultureInfo.CurrentCulture = culture;

        /// <summary>スコープ開始時のカルチャーに戻します。</summary>
        public void Dispose() => CultureInfo.CurrentCulture = originalCulture;
    }
}
