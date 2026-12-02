using DocumentFormat.OpenXml.Packaging;

namespace Marimo.SpreadsheetAsData.Testing;

/// <summary>テスト用ブックのテーブル名を変更します。</summary>
static class TestWorkbookTables
{
    /// <summary>既存の列構成とデータを保ち、テーブルの名前と表示名を指定順に変更します。</summary>
    /// <param name="filePath">書き換えるテスト用ブックのパス。</param>
    /// <param name="names">それぞれのテーブルの元の名前と新しい名前。</param>
    internal static void Rename(string filePath, params (string Original, string Replacement)[] names)
    {
        using var document = SpreadsheetDocument.Open(filePath, true);
        var workbookPart = document.WorkbookPart
            ?? throw new InvalidDataException("テストブックにワークブックパーツがありません。");
        var tables =
            from sheet in workbookPart.WorksheetParts
            from part in sheet.TableDefinitionParts
            select part.Table;

        foreach (var (original, replacement) in names)
        {
            var table = tables.Single(it => it.Name?.Value == original);
            table.Name = replacement;
            table.DisplayName = replacement;
        }
    }
}
