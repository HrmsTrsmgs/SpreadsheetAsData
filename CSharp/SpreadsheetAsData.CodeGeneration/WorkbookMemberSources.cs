using Marimo.SpreadsheetAsData;

namespace Marimo.SpreadsheetAsData.CodeGeneration;

/// <summary>テンプレートと名前診断で使う、BookとSheetの生成対象を選びます。</summary>
static class WorkbookMemberSources
{
    /// <summary>ブック全体から参照できる定義名をブック内の順序で返します。</summary>
    internal static IEnumerable<DefinedName> BookScopedDefinedNames(Workbook book) =>
        ScopedDefinedNames(book, null);

    /// <summary>指定シートの定義名をブック内の順序で返します。</summary>
    internal static IEnumerable<DefinedName> SheetScopedDefinedNames(Worksheet sheet) =>
        ScopedDefinedNames(sheet.Book, sheet.Name);

    /// <summary>指定シートに属するテーブルをブック内の順序で返します。</summary>
    internal static IEnumerable<Table> SheetTables(Worksheet sheet) =>
        from table in sheet.Book.Tables
        where table.Worksheet.Name == sheet.Name
        select table;

    /// <summary>定義名を宣言したシート名で絞り込みます。nullはブックスコープです。</summary>
    static IEnumerable<DefinedName> ScopedDefinedNames(Workbook book, string? sheetName) =>
        from definedName in book.DefinedNames
        where definedName.Worksheet?.Name == sheetName
        select definedName;
}
