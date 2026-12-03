using System.Globalization;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Marimo.SpreadsheetAsData;

/// <summary>開いているブックに保存された外部リンクからセルのキャッシュを読み取ります。</summary>
static class ExternalWorkbookCache
{
    /// <summary>外部参照を解釈し、参照先セルの保存値を取得します。</summary>
    internal static object ReadCellValue(Workbook book, string formula)
    {
        var reference = ExternalCellReference.Parse(formula);
        return ReadValue(FindCell(FindExternalBook(book, reference.WorkbookIndex), reference));
    }

    /// <summary>ブックに記録された外部参照の順から対応するリンクの保存内容を取得します。</summary>
    static Spreadsheet.ExternalBook FindExternalBook(Workbook book, int workbookIndex)
    {
        // 外部参照の番号はパーツの順とは限りません。有効なリンクではExternalReferencesと参照のIdが存在します。
        var relationshipId =
            book.WorkbookXml.ExternalReferences!
                .Elements<Spreadsheet.ExternalReference>()
                .ElementAt(workbookIndex)
                .Id!.Value!;
        // 外部ブックへのリンクではExternalLinkの内容にExternalBookが存在します。
        return ((Packaging.ExternalWorkbookPart)book.WorkbookPart.GetPartById(relationshipId))
            .ExternalLink!
            .GetFirstChild<Spreadsheet.ExternalBook>()!;
    }

    /// <summary>保存されたシート名の順とセル参照で、参照先セルのキャッシュを検索します。</summary>
    static Spreadsheet.ExternalCell FindCell(Spreadsheet.ExternalBook externalBook, ExternalCellReference reference)
    {
        // セルを参照する有効な外部ブックでは、シート名一覧と各シート名のVal属性が存在します。
        var sheetId =
            externalBook.SheetNames!
                .Elements<Spreadsheet.SheetName>()
                .Select((it, index) => (Name: it.Val!.Value, Index: index))
                .Single(it => it.Name == reference.SheetName)
                .Index;
        return (externalBook.SheetDataSet ?? throw new InvalidOperationException())
            .Elements<Spreadsheet.ExternalSheetData>()
            .Single(it => it.SheetId?.Value == sheetId)
            .Elements<Spreadsheet.ExternalRow>()
            .SelectMany(it => it.Elements<Spreadsheet.ExternalCell>())
            .Single(it => it.CellReference?.Value == reference.CellReference);
    }

    /// <summary>外部セルの保存内容をExcelの数値、文字列、真偽値に変換します。</summary>
    static object ReadValue(Spreadsheet.ExternalCell cell)
    {
        var value = cell.GetFirstChild<Spreadsheet.Xstring>()?.Text ?? throw new InvalidOperationException();
        var dataType = cell.DataType?.Value;
        return dataType == Spreadsheet.CellValues.String
            ? value
        : dataType == Spreadsheet.CellValues.Boolean
            ? value != "0"
        : double.Parse(value, CultureInfo.InvariantCulture);
    }
}
