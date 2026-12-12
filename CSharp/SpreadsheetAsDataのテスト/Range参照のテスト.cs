using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>A1形式と定義名でセル範囲を取得する際のスコープ、同一性、範囲の読み書きを検証します。</summary>
public class Range参照のテスト : IDisposable
{
    /// <summary>各テストが対象のシートやテーブルを取得する元のブックです。</summary>
    readonly Workbook book;
    /// <summary>シートローカルの名前とブックスコープの名前を区別するためのシートです。</summary>
    readonly Worksheet sheet2;
    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();
    /// <summary>値を書き込むテストでのみ開く、Book1の一時コピーです。</summary>
    Workbook? editableDataBook;
    /// <summary>数値と真偽値が並ぶ範囲を持つ、編集用の共通シートです。</summary>
    Worksheet EditableDataSheet =>
        (editableDataBook ??= Workbook.Open(temporaryFiles.Copy("Book1.xlsx"))).Sheets["いろいろなデータ"];

    /// <summary>定義名を含むブックを開き、シートローカルの参照に使うSheet2を取得します。</summary>
    public Range参照のテスト()
    {
        book = Workbook.Open(@"TestData\定義名.xlsx");
        sheet2 = book.Sheets["Sheet2"];
    }

    /// <summary>このテストで確保した一時ファイルを片付けます。</summary>
    public void Dispose()
    {
        book.Dispose();
        editableDataBook?.Dispose();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>RangeはA1形式の範囲参照から名前なし範囲を取得します。</summary>
    [Fact]
    public void RangeはA1形式の範囲参照から名前なし範囲を取得します()
    {
        var tested = sheet2.Range["C32:D36"];

        tested.Should().BeSameAs(sheet2.Range["C32", "D36"]);
    }

    /// <summary>A1形式の範囲参照の後ろに改行があるとWorksheetのRangeは失敗します。</summary>
    [Fact]
    public void Rangeは末尾に改行がある範囲参照を拒否します()
    {
        Action tested = () => _ = sheet2.Range["C32:D36\n"];

        tested.Should().Throw<FormatException>();
    }

    /// <summary>WorksheetのRangeはシート名付きA1形式の範囲参照から範囲を取得します。</summary>
    [Fact]
    public void WorksheetのRangeはシート名付きA1形式の範囲参照から範囲を取得します()
    {
        var tested = sheet2.Range["Sheet2!C32:D36"];

        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["C32"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["D36"]);
    }

    /// <summary>WorksheetのRangeはシート名の有無によらず同じ範囲を取得します。</summary>
    [Fact]
    public void WorksheetのRangeはシート名の有無によらず同じ範囲を取得します()
    {
        var qualified = sheet2.Range["Sheet2!C32:D36"];
        var unqualified = sheet2.Range["C32:D36"];

        qualified.Should().BeSameAs(unqualified);
    }

    /// <summary>WorkbookのRangeは参照先シートを特定できないA1形式の範囲参照を拒否します。</summary>
    [Fact]
    public void WorkbookのRangeは参照先シートを特定できないA1形式の範囲参照を拒否します()
    {
        var action = () => book.Range["C32:D36"];

        action.Should().Throw<InvalidOperationException>();
    }

    /// <summary>WorkbookのRangeはシート名付きA1形式の範囲参照から範囲を取得します。</summary>
    [Fact]
    public void WorkbookのRangeはシート名付きA1形式の範囲参照から範囲を取得します()
    {
        var tested = book.Range["Sheet2!C32:D36"];

        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["C32"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["D36"]);
    }

    /// <summary>WorkbookのRangeはシート名付きA1形式の範囲参照からWorksheetと同じ範囲を取得します。</summary>
    [Fact]
    public void WorkbookのRangeはシート名付きA1形式の範囲参照からWorksheetと同じ範囲を取得します()
    {
        var fromBook = book.Range["Sheet2!C32:D36"];
        var fromWorksheet = sheet2.Range["C32", "D36"];

        fromBook.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>WorkbookのRangeは引用符付きシート名からも同じ範囲を取得します。</summary>
    [Fact]
    public void WorkbookのRangeは引用符付きシート名からも同じ範囲を取得します()
    {
        var quoted = book.Range["'Sheet2'!$C$32:$D$36"];
        var unquoted = book.Range["Sheet2!C32:D36"];

        quoted.Should().BeSameAs(unquoted);
    }

    /// <summary>WorksheetのRangeは別シートを指定したA1形式の範囲参照から範囲を取得します。</summary>
    [Fact]
    public void WorksheetのRangeは別シートを指定したA1形式の範囲参照から範囲を取得します()
    {
        var tested = book.Sheets["Sheet1"].Range["Sheet2!C32:D36"];

        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["C32"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["D36"]);
    }

    /// <summary>WorksheetのRangeは別シートから参照しても同じ範囲を取得します。</summary>
    [Fact]
    public void WorksheetのRangeは別シートから参照しても同じ範囲を取得します()
    {
        var fromSheet1 = book.Sheets["Sheet1"].Range["Sheet2!C32:D36"];
        var fromSheet2 = sheet2.Range["C32:D36"];

        fromSheet1.Should().BeSameAs(fromSheet2);
    }

    /// <summary>WorkbookのRangeはシート名と両端のA1形式のセル参照からWorksheetと同じ範囲を取得します。</summary>
    [Fact]
    public void WorkbookのRangeはシート名と両端のA1形式のセル参照からWorksheetと同じ範囲を取得します()
    {
        var fromBook = book.Range["Sheet2", "C32", "D36"];
        var fromWorksheet = sheet2.Range["C32", "D36"];

        fromBook.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>WorkbookのRangeはシート名と両端のCellNameからWorksheetと同じ範囲を取得します。</summary>
    [Fact]
    public void WorkbookのRangeはシート名と両端のCellNameからWorksheetと同じ範囲を取得します()
    {
        var fromBook = book.Range["Sheet2", CellName.Parse("C32"), CellName.Parse("D36")];
        var fromWorksheet = sheet2.Range["C32", "D36"];

        fromBook.Should().BeSameAs(fromWorksheet);
    }

    /// <summary>Rangeは無効なA1形式の範囲参照を指定した場合に<see cref="FormatException"/> が報告されることを確認します。</summary>
    [Fact]
    public void Rangeは無効なA1形式の範囲参照を指定した場合に失敗します()
    {
        var action = () => _ = sheet2.Range["A1:B2:C3"];

        action.Should().Throw<FormatException>();
    }

    /// <summary>Rangeはブックスコープの名前参照から名前付き範囲を取得します。</summary>
    [Fact]
    public void Rangeはブックスコープの名前参照から名前付き範囲を取得します()
    {
        var tested = book.Range["book_range"];

        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["C32"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["D36"]);
    }

    /// <summary>RangeはA1形式のセル参照と同じ名前の定義名を優先します。</summary>
    [Fact]
    public void RangeはA1形式のセル参照と同じ名前の定義名を優先します()
    {
        var tested = book.Range["A1"];

        tested.Name.Should().Be("A1");
        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["B23"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["C27"]);
    }

    /// <summary>Rangeはブックスコープの単一セル名を名前付き範囲として取得します。</summary>
    [Fact]
    public void Rangeはブックスコープの単一セル名を名前付き範囲として取得します()
    {
        var tested = book.Range["book_cell"];

        tested.TopLeftCell.Should().BeSameAs(sheet2.Cells["F33"]);
        tested.BottomRightCell.Should().BeSameAs(sheet2.Cells["F33"]);
    }

    /// <summary>Rangeはワークシートスコープの名前参照から名前付き範囲を取得します。</summary>
    [Fact]
    public void Rangeはワークシートスコープの名前参照から名前付き範囲を取得します()
    {
        var range = sheet2.Range["range_name"];
        var cell = sheet2.Range["cell_name"];

        range.TopLeftCell.Should().BeSameAs(sheet2.Cells["B23"]);
        range.BottomRightCell.Should().BeSameAs(sheet2.Cells["C27"]);
        cell.TopLeftCell.Should().BeSameAs(sheet2.Cells["E25"]);
        cell.BottomRightCell.Should().BeSameAs(sheet2.Cells["E25"]);
    }

    /// <summary>Rangeは同じ名前参照から取得した範囲を同一オブジェクトとして扱います。</summary>
    [Fact]
    public void Rangeは同じ名前参照から取得した範囲を同一オブジェクトとして扱います()
    {
        book.Range["book_range"].Should().BeSameAs(book.Range["book_range"]);
        sheet2.Range["range_name"].Should().BeSameAs(sheet2.Range["range_name"]);
    }

    /// <summary>名前付き範囲のキャッシュは未解決の名前を再検索し解決した範囲だけを再利用します。</summary>
    [Fact]
    public void 名前付き範囲のキャッシュは未解決の名前を再検索し解決した範囲だけを再利用します()
    {
        var range = book.Range["book_range"];
        CellRange? resolved = null;
        var cache = new NamedRangeCache(_ => resolved);

        cache.Find("book_range").Should().BeNull();
        resolved = range;
        cache.Find("book_range").Should().BeSameAs(range);
        resolved = null;
        cache.Find("book_range").Should().BeSameAs(range);
    }

    /// <summary>Rangeは同じA1形式の範囲参照から取得した範囲を同一オブジェクトとして扱います。</summary>
    [Fact]
    public void Rangeは同じA1形式の範囲参照から取得した範囲を同一オブジェクトとして扱います()
    {
        sheet2.Range["C32:D36"].Should().BeSameAs(sheet2.Range["C32:D36"]);
    }

    /// <summary>Rangeは名前参照と同じ位置を指すA1形式の範囲参照を別オブジェクトとして扱います。</summary>
    [Fact]
    public void Rangeは名前参照と同じ位置を指すA1形式の範囲参照を別オブジェクトとして扱います()
    {
        book.Range["book_range"].Should().NotBeSameAs(sheet2.Range["C32", "D36"]);
        sheet2.Range["range_name"].Should().NotBeSameAs(sheet2.Range["B23", "C27"]);
    }

    /// <summary>NameはA1形式の範囲参照から取得した範囲ではnullを返します。</summary>
    [Fact]
    public void NameはA1形式の範囲参照から取得した範囲ではnullを返します()
    {
        var tested = sheet2.Range["C32:D36"];

        tested.Name.Should().BeNull();
    }

    /// <summary>Nameはブックスコープの名前参照から取得した範囲では名前を返します。</summary>
    [Fact]
    public void Nameはブックスコープの名前参照から取得した範囲では名前を返します()
    {
        var range = book.Range["book_range"];
        var cell = book.Range["book_cell"];

        range.Name.Should().Be("book_range");
        cell.Name.Should().Be("book_cell");
    }

    /// <summary>Nameはワークシートスコープの名前参照から取得した範囲では名前を返します。</summary>
    [Fact]
    public void Nameはワークシートスコープの名前参照から取得した範囲では名前を返します()
    {
        var range = sheet2.Range["range_name"];
        var cell = sheet2.Range["cell_name"];

        range.Name.Should().Be("range_name");
        cell.Name.Should().Be("cell_name");
    }

    /// <summary>ToStringは名前なし範囲ではA1形式の範囲参照を返します。</summary>
    [Fact]
    public void ToStringは名前なし範囲ではA1形式の範囲参照を返します()
    {
        var tested = sheet2.Range["C32", "D36"];

        tested.ToString().Should().Be("C32:D36");
    }

    /// <summary>ToStringは名前付き範囲では名前を返します。</summary>
    [Fact]
    public void ToStringは名前付き範囲では名前を返します()
    {
        var tested = book.Range["book_range"];

        tested.ToString().Should().Be("book_range");
    }

    /// <summary>Valuesは範囲内のセル値を行ごとに列挙します。</summary>
    [Fact]
    public void Valuesは範囲内のセル値を行ごとに列挙します()
    {
        using var book = Workbook.Open(@"TestData\Book1.xlsx");

        var rows =
            book.Sheets["いろいろなデータ"].Range["A1:B2"].Values
                .Select(it => it.ToArray())
                .ToArray();

        rows.Should().HaveCount(2);
        rows.First().Should().Equal(1.1, 2.2);
        rows.Last().Should().Equal(true, false);
    }

    /// <summary>Valuesから取得したセル値はキャストせず数値として計算できます。</summary>
    [Fact]
    public void Valuesから取得したセル値はキャストせず数値として計算できます()
    {
        using var book = Workbook.Open(@"TestData\Book1.xlsx");

        double tested = book.Sheets["いろいろなデータ"].Range["A1:B2"].Values.First().First() * 2;

        tested.Should().Be(2.2);
    }

    /// <summary>ValuesはA1形式の範囲へ行ごとの値を書き込めます。</summary>
    [Fact]
    public void ValuesはA1形式の範囲へ行ごとの値を書き込めます()
    {
        var sheet = EditableDataSheet;

        sheet.Range["A1:B2"].Values =
            [
                [1, "a"],
                [false, null]
            ];

        (sheet.Cells["A1"].Value as object).Should().Be(1d);
        (sheet.Cells["B1"].Value as object).Should().Be("a");
        (sheet.Cells["A2"].Value as object)
            .Should().BeOfType<bool>().Which.Should().BeFalse();
        (sheet.Cells["B2"].Value as object).Should().BeOfType<BlankValue>();
    }

    /// <summary>範囲や定義名で取得した空白と、明示的に変換した数値の0を区別して保存します。</summary>
    /// <param name="useDefinedName">定義名で範囲を取得する場合はtrue。</param>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Valuesは空白の書き戻しと数値の0を区別して保存します(bool useDefinedName)
    {
        var range = useDefinedName ? book.Range["book_cell"] : sheet2.Range["F33:F33"];
        range.TopLeftCell.Value = null;
        var blank = (BlankValue)range.Values.Single().Single()!;

        range.Values = [[blank]];
        using var blankFile = new MemoryStream();
        book.SaveAs(blankFile);

        range.Values = [[(double)blank]];
        using var zeroFile = new MemoryStream();
        book.SaveAs(zeroFile);

        blankFile.Position = 0;
        zeroFile.Position = 0;
        using var blankBook = Workbook.Open(blankFile);
        using var zeroBook = Workbook.Open(zeroFile);
        ((object)blankBook.Sheets["Sheet2"].Cells["F33"].Value).Should().BeOfType<BlankValue>();
        ((object)zeroBook.Sheets["Sheet2"].Cells["F33"].Value).Should().Be(0d);
    }

    /// <summary>行だけ足りない入力と、後続行の列だけ足りない入力を用意します。</summary>
    public static TheoryData<string, string[][]> 寸法が足りない範囲入力 =>
        new()
        {
            { "行数が不足", [["a", "b"]] },
            { "第2行の列数が不足", [["a", "b"], ["c"]] }
        };

    /// <summary>書き込み全体の寸法が正しい場合に限り、既存のセル値を更新します。</summary>
    /// <param name="condition">入力のどの寸法が不足しているか。</param>
    /// <param name="values">A1:B2に書こうとする各行の値。</param>
    [Theory]
    [MemberData(nameof(寸法が足りない範囲入力))]
    public void Valuesは範囲と寸法が違う場合に既存のセルを変更しません(
        string condition,
        string[][] values)
    {
        var sheet = EditableDataSheet;
        var tested = sheet.Range["A1:B2"];

        Action write = () => tested.Values = values;

        write.Should().Throw<ArgumentException>("入力は{0}しているため", condition);
        (sheet.Cells["A1"].Value as object).Should().Be(1.1);
        (sheet.Cells["B1"].Value as object).Should().Be(2.2);
        (sheet.Cells["A2"].Value as object).Should().Be(true);
        (sheet.Cells["B2"].Value as object).Should().Be(false);
    }

    /// <summary>型付き範囲の端点を取得する際に既定座標を無効な参照として扱います。</summary>
    /// <param name="topLeft">左上の端点を検証する場合はtrue。falseの場合は右下を検証します。</param>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void 型付き範囲の端点に既定座標を指定した場合は取得時に失敗します(bool topLeft)
    {
        var range = sheet2.Range[default(CellName), default(CellName)];
        var action = () => topLeft ? range.TopLeftCell : range.BottomRightCell;

        action.Should().Throw<FormatException>();
    }
}
