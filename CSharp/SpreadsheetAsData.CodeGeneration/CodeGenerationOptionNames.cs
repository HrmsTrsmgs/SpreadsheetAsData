using Marimo.SpreadsheetAsData;

namespace Marimo.SpreadsheetAsData.CodeGeneration;

/// <summary>
/// コード生成設定から、生成コード上の名前を解決します。
/// </summary>
static class CodeGenerationOptionNames
{
    /// <summary>生成設定の名前辞書を、ブック・シート・列の文脈に応じて適用します。</summary>
    extension(CodeGenerationOptions self)
    {
        /// <summary>
        /// 単純な名前設定を優先して、生成コード上の名前を決定します。
        /// </summary>
        internal string GeneratedName(string sourceName) =>
            self.NameMappings.GetValueOrDefault(sourceName)
                ?? sourceName.ToCSharpIdentifier();

        /// <summary>
        /// 文脈付き名前設定を優先して、生成コード上の名前を決定します。
        /// </summary>
        internal string GeneratedName(string contextName, string sourceName) =>
            self.NameMappings.GetValueOrDefault($"{contextName}.{sourceName}")
                ?? self.GeneratedName(sourceName);

        /// <summary>
        /// Data型へ平坦化する定義名も、元のスコープに従って名前を決定します。
        /// </summary>
        internal string GeneratedName(DefinedName definedName) =>
            definedName.Worksheet is { } sheet
                ? self.SheetDefinedName(sheet, definedName)
                : self.BookDefinedName(definedName);

        /// <summary>
        /// ブックスコープ定義名に対応する生成プロパティ名を決定します。
        /// </summary>
        internal string BookDefinedName(DefinedName definedName) =>
            self.GeneratedName("book", definedName.Name);

        /// <summary>
        /// ワークシートスコープ定義名に対応する生成プロパティ名を決定します。
        /// </summary>
        internal string SheetDefinedName(Worksheet sheet, DefinedName definedName) =>
            self.GeneratedName(sheet.Name, definedName.Name);

        /// <summary>
        /// Excelテーブル列に対応する生成プロパティ名を決定します。
        /// </summary>
        internal string TableColumn(Table table, TableColumn column) =>
            self.GeneratedName(table.Name, column.Name);
    }
}
