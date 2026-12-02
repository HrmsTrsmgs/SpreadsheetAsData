using Marimo.SpreadsheetAsData;
using static Marimo.SpreadsheetAsData.CodeGeneration.GeneratedTypeNames;
using static Marimo.SpreadsheetAsData.CodeGeneration.PropertyTypeInference;

namespace Marimo.SpreadsheetAsData.CodeGeneration;

/// <summary>
/// Workbookラッパー生成で使用するテンプレート部品です。
/// </summary>
static class WorkbookWrapperComponents
{
    /// <summary>
    /// 生成するC#ソースファイル全体を表すテンプレート部品です。
    /// </summary>
    internal static string SourceFile(
        string filePath,
        CodeGenerationOptions options,
        Workbook book) =>
        $$"""
        #nullable enable

        using System;
        using System.Collections.Generic;
        using System.IO;
        using System.Linq;
        using Marimo.SpreadsheetAsData;

        namespace {{options.Namespace}};

        {{BookDeclaration(filePath, book, options)}}
        {{BookDataDeclaration(filePath, book, options)}}
        {{JoinLines(
            from sheet in book.Sheets.Values
            select SheetDeclaration(sheet, options))}}
        {{JoinLines(
            from table in book.Tables
            select TableDeclaration(table, options))}}
        {{JoinLines(
            from table in book.Tables
            select RowDeclaration(table, options))}}
        """;

    /// <summary>
    /// Excelブックを型付きで表すクラスの宣言を生成します。
    /// </summary>
    internal static string BookDeclaration(
        string filePath,
        Workbook book,
        CodeGenerationOptions options)
    {
        var bookFileName = Path.GetFileNameWithoutExtension(filePath);
        var bookTypeName = BookTypeName(filePath);
        var dataTypeName = DataTypeName(filePath);

        return
            $$"""
        /// <summary>
        /// Excelブック「{{XmlCommentText(bookFileName)}}」を型付きで表します。
        /// </summary>
        public partial class {{bookTypeName}} : {{ReferencedTypeName("Workbook", book, options)}}
        {
            public {{bookTypeName}}() : this({{ReferencedTypeName("System.IO.Path", book, options, usedAsExpression: true)}}.Combine({{ReferencedTypeName("System.AppContext", book, options, usedAsExpression: true)}}.BaseDirectory, {{StringLiteral(options.RuntimeWorkbookPath ?? filePath)}}))
            {
            }

            public {{bookTypeName}}(string filePath) : this(filePath, allowMissingTargets: false)
            {
            }

            {{bookTypeName}}(string filePath, bool allowMissingTargets) : base(filePath, allowMissingTargets)
            {
            }

            /// <summary>
            /// 指定したファイルのExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="filePath">開くExcelファイルのパス。</param>
            /// <remarks>生成元との構造を照合します。</remarks>
            public static new {{bookTypeName}} Open(string filePath) =>
                Open(filePath, allowMissingTargets: false);

            /// <summary>
            /// 指定したファイルのExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="filePath">開くExcelファイルのパス。</param>
            /// <param name="allowMissingTargets">欠落した書き込み先を許容する場合は <see langword="true"/>。</param>
            /// <exception cref="{{ReferencedTypeName("System.IO.InvalidDataException", book, options)}}">構造の照合時に、生成元のシート、テーブルとその列、両スコープの定義名のいずれかが存在しないか、単一セルの定義名が複数セルを参照しています。</exception>
            public static new {{bookTypeName}} Open(string filePath, bool allowMissingTargets) =>
                ValidateStructure(new(filePath, allowMissingTargets), allowMissingTargets);

            {{bookTypeName}}({{ReferencedTypeName("System.IO.Stream", book, options)}} stream, bool allowMissingTargets) : base(stream, allowMissingTargets)
            {
            }

            /// <summary>
            /// 指定したストリーム上のExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="stream">開くExcelブックのストリーム。ブックを閉じるまで開いておいてください。</param>
            /// <remarks>生成元との構造を照合します。</remarks>
            public static new {{bookTypeName}} Open({{ReferencedTypeName("System.IO.Stream", book, options)}} stream) =>
                Open(stream, allowMissingTargets: false);

            /// <summary>
            /// 指定したストリーム上のExcelブックを型付きで開きます。
            /// </summary>
            /// <param name="stream">開くExcelブックのストリーム。ブックを閉じるまで開いておいてください。</param>
            /// <param name="allowMissingTargets">欠落した書き込み先を許容する場合は <see langword="true"/>。</param>
            /// <exception cref="{{ReferencedTypeName("System.IO.InvalidDataException", book, options)}}">構造の照合時に、生成元のシート、テーブルとその列、両スコープの定義名のいずれかが存在しないか、単一セルの定義名が複数セルを参照しています。</exception>
            public static {{bookTypeName}} Open({{ReferencedTypeName("System.IO.Stream", book, options)}} stream, bool allowMissingTargets) =>
                ValidateStructure(new(stream, allowMissingTargets), allowMissingTargets);
        {{BookStructureValidationDeclaration(bookTypeName, book, options)}}

            /// <summary>
            /// Excelブック全体のデータを読み込みます。
            /// </summary>
            public {{dataTypeName}} Read() =>
                base.Read<{{dataTypeName}}>();

            /// <summary>
            /// Excelブック全体のデータを置換します。
            /// </summary>
            public void Replace({{dataTypeName}} data) =>
                base.Replace(data);
        {{JoinLines([
            .. from item in SingleCellsThenRanges(BookScopedDefinedNames(book))
               select item.IsSingleCell
                   ? BookCellDefinedNamePropertyDeclaration(item.Definition, options)
                   : BookCellRangeDefinedNamePropertyDeclaration(item.Definition, options),
            .. from sheet in book.Sheets.Values
               select SheetPropertyDeclaration(sheet, options),
            .. from table in book.Tables
               select BookTablePropertyDeclaration(table, options)
        ])}}
        }
        """;
    }

    /// <summary>
    /// Bookの宣言から独立して、生成元との構造照合と検証失敗時の解放処理を生成します。
    /// </summary>
    static string BookStructureValidationDeclaration(
        string bookTypeName,
        Workbook book,
        CodeGenerationOptions options) =>
        $$"""

            /// <summary>
            /// 指定された場合に生成元との構造を照合し、照合中に例外が発生した場合は開いたブックを破棄します。
            /// </summary>
            static {{bookTypeName}} ValidateStructure({{bookTypeName}} book, bool allowMissingTargets)
            {
        {{ExpectedDefinedNameFunction}}

                try
                {
                    if ({{MissingRequiredStructureCondition(book)}}
                        || {{InvalidDefinedNameCondition(book)}})
                    {
                        throw new {{ReferencedTypeName("System.IO.InvalidDataException", book, options)}}();
                    }

                    return book;
                }
                catch
                {
                    book.Dispose();
                    throw;
                }
            }
        """;

    /// <summary>
    /// 必須のシート・テーブル・列の欠落を判定する条件を生成します。
    /// </summary>
    static string MissingRequiredStructureCondition(Workbook book) =>
        $$"""
        new string[] { {{string.Join(
                        ", ",
                        from sheet in book.Sheets.Values
                        select StringLiteral(sheet.Name))}} }
                        .Any(sheetName => !allowMissingTargets && !book.Sheets.ContainsKey(sheetName))
                        || new string[] { {{string.Join(
                            ", ",
                            from table in book.Tables
                            select StringLiteral(table.Name))}} }
                            .Any(tableName => !allowMissingTargets
                                && !book.Tables.Any(table => table.Name == tableName))
                        || new (string TableName, string ColumnName)[] { {{string.Join(
                            ", ",
                            from table in book.Tables
                            from column in table.Columns
                            select $"({StringLiteral(table.Name)}, {StringLiteral(column.Name)})")}} }
                            .Any(column => !allowMissingTargets
                                && !book.Tables[column.TableName].Columns.Contains(column.ColumnName))
        """;

    /// <summary>
    /// 指定スコープの定義名について、欠落の許容と単一セルの条件を判定するローカル関数を生成します。
    /// </summary>
    const string ExpectedDefinedNameFunction =
        """
                bool HasExpectedDefinedName(string? sheetName, string name, bool requiresSingleCell)
                {
                    var namedRanges = book.DefinedNames.Where(definedName => definedName.Name == name
                        && definedName.Worksheet?.Name == sheetName);
                    return namedRanges.Any()
                        ? namedRanges.Any(definedName => !requiresSingleCell
                            || definedName.Range.TopLeftCell == definedName.Range.BottomRightCell)
                        : allowMissingTargets;
                }
        """;

    /// <summary>
    /// ブックスコープとシートスコープそれぞれの定義名を照合する条件を生成します。
    /// </summary>
    static string InvalidDefinedNameCondition(Workbook book) =>
        $$"""
        new (string Name, bool RequiresSingleCell)[] { {{string.Join(
                            ", ",
                            from definedName in BookScopedDefinedNames(book)
                            select $"({StringLiteral(definedName.Name)}, {(IsSingleCellDefinedName(definedName) ? "true" : "false")})")}} }
                            .Any(name => !HasExpectedDefinedName(null, name.Name, name.RequiresSingleCell))
                        || new (string SheetName, string Name, bool RequiresSingleCell)[] { {{string.Join(
                            ", ",
                            from sheet in book.Sheets.Values
                            from definedName in SheetScopedDefinedNames(sheet)
                            select $"({StringLiteral(sheet.Name)}, {StringLiteral(definedName.Name)}, {(IsSingleCellDefinedName(definedName) ? "true" : "false")})")}} }
                            .Any(name => !HasExpectedDefinedName(name.SheetName, name.Name, name.RequiresSingleCell))
        """;

    /// <summary>
    /// Excelブック全体のデータを表す型の宣言を生成します。
    /// </summary>
    internal static string BookDataDeclaration(
        string filePath,
        Workbook book,
        CodeGenerationOptions options) =>
        $$"""

        /// <summary>
        /// Excelブック「{{XmlCommentText(Path.GetFileNameWithoutExtension(filePath))}}」のデータを表します。
        /// </summary>
        public partial class {{DataTypeName(filePath)}}
        {
        {{JoinLines([
            .. from item in BookDataDefinedNames(book)
               select BookDataDefinedNamePropertyDeclaration(book, item.Definition, item.IsSingleCell, options),
            .. from table in book.Tables
               select BookDataTablePropertyDeclaration(table, options)
        ])}}
        }
        """;

    /// <summary>
    /// BookData型へ平坦化する定義名を、スコープごとに単一セル、セル範囲の順で列挙します。
    /// </summary>
    static IEnumerable<(DefinedName Definition, bool IsSingleCell)> BookDataDefinedNames(Workbook book) =>
    [
        .. SingleCellsThenRanges(BookScopedDefinedNames(book)),
        .. SingleCellsThenRanges(
            from sheet in book.Sheets.Values
            from definedName in SheetScopedDefinedNames(sheet)
            select definedName)
    ];

    /// <summary>
    /// 宣言順を単一セル、範囲の順に揃え、それぞれの中では元の列挙順を維持します。
    /// </summary>
    static IEnumerable<(DefinedName Definition, bool IsSingleCell)> SingleCellsThenRanges(
        IEnumerable<DefinedName> definedNames)
    {
        var ranges = new List<DefinedName>();

        foreach (var definition in definedNames)
        {
            if (IsSingleCellDefinedName(definition))
            {
                yield return (definition, true);
            }
            else
            {
                ranges.Add(definition);
            }
        }

        foreach (var range in ranges)
        {
            yield return (range, false);
        }
    }

    /// <summary>
    /// ブックデータ型に、Excelテーブルの行データを表すプロパティを生成します。
    /// </summary>
    internal static string BookDataTablePropertyDeclaration(
        Table table,
        CodeGenerationOptions options)
    {
        var propertyName = options.GeneratedName(table.Name);
        var attributeDeclaration =
            MatchesAutomaticDataPropertyName(table.Name, propertyName)
                ? ""
                : $"    [{ReferencedAttributeName(table.Worksheet.Book, options)}({StringLiteral(table.Name)})]{Environment.NewLine}";

        return $$"""

            /// <summary>
            /// Excelテーブル「{{XmlCommentText(table.Name)}}」の行データを取得または設定します。
            /// </summary>
        {{attributeDeclaration}}    public IEnumerable<{{propertyName}}> {{propertyName}} { get; set; } = [];
        """;
    }

    /// <summary>
    /// ブックデータ型に、定義名が表す値のプロパティを生成します。
    /// </summary>
    internal static string BookDataDefinedNamePropertyDeclaration(
        Workbook book,
        DefinedName definedName,
        bool isSingleCell,
        CodeGenerationOptions options)
    {
        var propertyTypeName =
            isSingleCell
                ? CellValueTypeName(definedName.Range.TopLeftCell.TypedValue)
                : "IEnumerable<IEnumerable<dynamic?>>";
        var propertyName = options.GeneratedName(definedName);
        var scopeDescription =
            definedName.Worksheet is { } worksheet
                ? $"ワークシート「{worksheet.Name}」の"
                : "";
        var rangeDescription = isSingleCell ? "セル" : "セル範囲";

        return
            $$"""

                /// <summary>
                /// {{XmlCommentText(scopeDescription)}}定義名「{{XmlCommentText(definedName.Name)}}」が表す{{rangeDescription}}の値を取得または設定します。
                /// </summary>
                {{BookDataDefinedNameAttribute(
                    book,
                    definedName,
                    propertyName,
                    options)}}public {{propertyTypeName}} {{propertyName}} { get; set; }{{(isSingleCell ? PropertyInitializer(propertyTypeName) : " = [];")}}
            """;
    }

    /// <summary>コンパイル後にもExcel名から自動で対応付けられるプロパティ名かどうかを返します。</summary>
    static bool MatchesAutomaticDataPropertyName(string sourceName, string propertyName) =>
        sourceName.ToCSharpIdentifier() == propertyName && propertyName.IdentifierValue == propertyName;

    /// <summary>
    /// 自動名前変換では対応できない定義名の属性を生成します。
    /// </summary>
    static string BookDataDefinedNameAttribute(
        Workbook book,
        DefinedName definedName,
        string propertyName,
        CodeGenerationOptions options)
    {
        // コンパイル後の識別子では書式文字が無視されるため、属性で元の定義名を保持します。
        if (MatchesAutomaticDataPropertyName(definedName.Name, propertyName))
        {
            return "";
        }

        var worksheetArgument =
            definedName.Worksheet is null
                ? ""
                : $", WorksheetName = {StringLiteral(definedName.Worksheet.Name)}";

        return $"[{ReferencedAttributeName(book, options)}({StringLiteral(definedName.Name)}{worksheetArgument})]{Environment.NewLine}    ";
    }

    /// <summary>
    /// Book型から指定ワークシート型を取得するプロパティ宣言を生成します。
    /// </summary>
    internal static string SheetPropertyDeclaration(
        Worksheet sheet,
        CodeGenerationOptions options) =>
        $$"""

            /// <summary>
            /// ワークシート「{{XmlCommentText(sheet.Name)}}」を取得します。
            /// </summary>
            public {{SheetTypeName(sheet, options)}} {{options.GeneratedName(sheet.Name)}} => new(this);
        """;

    /// <summary>
    /// Book型から指定Excelテーブル型を取得するプロパティ宣言を生成します。
    /// </summary>
    internal static string BookTablePropertyDeclaration(
        Table table,
        CodeGenerationOptions options) =>
        TablePropertyDeclaration(table, options, "Tables");

    /// <summary>
    /// 所有するテーブルコレクションへのアクセス以外は、BookとSheetで同じ宣言を使用します。
    /// </summary>
    static string TablePropertyDeclaration(
        Table table,
        CodeGenerationOptions options,
        string tableCollection) =>
        $$"""

            /// <summary>
            /// Excelテーブル「{{XmlCommentText(table.Name)}}」を取得します。
            /// </summary>
            public {{TableTypeName(options.GeneratedName(table.Name))}} {{options.GeneratedName(table.Name)}} => new({{tableCollection}}[{{StringLiteral(table.Name)}}]);
        """;

    /// <summary>
    /// ワークシートを表す派生Sheet型の宣言を生成します。
    /// </summary>
    internal static string SheetDeclaration(
        Worksheet sheet,
        CodeGenerationOptions options)
        => $$"""

        /// <summary>
        /// ワークシート「{{XmlCommentText(sheet.Name)}}」を型付きで表します。
        /// </summary>
        public partial class {{SheetTypeName(sheet, options)}} : {{ReferencedTypeName("Worksheet", sheet.Book, options)}}
        {
            public {{SheetTypeName(sheet, options)}}({{ReferencedTypeName("Workbook", sheet.Book, options)}} book) : base(book, {{StringLiteral(sheet.Name)}})
            {
            }
        {{JoinLines([
            .. from item in SingleCellsThenRanges(SheetScopedDefinedNames(sheet))
               select item.IsSingleCell
                   ? SheetCellDefinedNamePropertyDeclaration(sheet, item.Definition, options)
                   : SheetCellRangeDefinedNamePropertyDeclaration(sheet, item.Definition, options),
            .. from table in sheet.Book.Tables
               where table.Worksheet.Name == sheet.Name
               select SheetTablePropertyDeclaration(table, options)
        ])}}
        }
        """;

    /// <summary>
    /// Excelテーブルを表す派生Table型の宣言を生成します。
    /// </summary>
    internal static string TableDeclaration(
        Table table,
        CodeGenerationOptions options)
    {
        var rowTypeName = options.GeneratedName(table.Name);
        var tableTypeName = TableTypeName(rowTypeName);

        return $$"""

        /// <summary>
        /// Excelテーブル「{{XmlCommentText(table.Name)}}」を型付きで表します。
        /// </summary>
        public partial class {{tableTypeName}} : Table<{{rowTypeName}}>
        {
            public {{tableTypeName}}({{ReferencedTypeName("Table", table.Worksheet.Book, options)}} source) : base(source)
            {
            }
        }
        """;
    }

    /// <summary>
    /// Excelテーブルの1行を表す行データ型の宣言を生成します。
    /// </summary>
    internal static string RowDeclaration(
        Table table,
        CodeGenerationOptions options)
        => $$"""

        /// <summary>
        /// Excelテーブル「{{XmlCommentText(table.Name)}}」の1行を表します。
        /// </summary>
        public partial class {{options.GeneratedName(table.Name)}}
        {
        {{RowPropertyDeclarations(table, options)}}
        }
        """;

    /// <summary>
    /// データ行がある場合に、列定義の順序で行データ型のプロパティを生成します。
    /// </summary>
    static string RowPropertyDeclarations(Table table, CodeGenerationOptions options) =>
        table.Columns.Count == 0 || !table.Rows.Any()
            ? ""
            : JoinLines(
                from column in table.Columns
                select RowPropertyDeclaration(column, options));

    /// <summary>
    /// Excelテーブル列に対応する行データプロパティ宣言を生成します。
    /// </summary>
    internal static string RowPropertyDeclaration(
        TableColumn column,
        CodeGenerationOptions options)
    {
        var propertyTypeName = ColumnPropertyTypeName(column);
        var propertyName = options.TableColumn(column);

        return
            $$"""

                /// <summary>
                /// Excel列「{{XmlCommentText(column.Name.ReplaceLineEndings(" "))}}」の値を取得または設定します。
                /// </summary>
            {{ColumnAttributeDeclaration(column, propertyName, options)}}    public {{propertyTypeName}} {{propertyName}} { get; set; }{{PropertyInitializer(propertyTypeName)}}
            """;
    }

    /// <summary>
    /// 生成プロパティ名とExcel列名が一致しない場合に、既存の型付きTableマッピングへ列名を伝える属性を生成します。
    /// </summary>
    internal static string ColumnAttributeDeclaration(
        TableColumn column,
        string propertyName,
        CodeGenerationOptions options) =>
        column.Name == propertyName
            ? ""
            : $"    [{ReferencedAttributeName(column.Table.Worksheet.Book, options)}({StringLiteral(column.Name)})]{Environment.NewLine}";

    /// <summary>
    /// 生成プロパティがコンパイル時の初期化警告を出さないための初期値を返します。
    /// </summary>
    internal static string PropertyInitializer(string propertyTypeName) =>
        propertyTypeName == "string"
            ? " = \"\";"
            : "";

    /// <summary>
    /// ブック全体から参照できる定義名だけを選びます。
    /// </summary>
    static IEnumerable<DefinedName> BookScopedDefinedNames(Workbook book) =>
        from definedName in book.DefinedNames
        where definedName.Worksheet == null
        select definedName;

    /// <summary>
    /// 指定ワークシートだけで参照できる定義名を選びます。
    /// </summary>
    static IEnumerable<DefinedName> SheetScopedDefinedNames(Worksheet sheet) =>
        from definedName in sheet.Book.DefinedNames
        where definedName.Worksheet?.Name == sheet.Name
        select definedName;

    /// <summary>
    /// 生成する読み書きプロパティのために、定義名が単一セルを指すかどうかを判定します。
    /// </summary>
    /// <exception cref="NotSupportedException">ブック内のセル範囲を表さない場合。</exception>
    static bool IsSingleCellDefinedName(DefinedName definedName) =>
        definedName.Kind == DefinedNameKind.LocalRange
            ? definedName.Range.IsSingleCell
            : throw new NotSupportedException();

    /// <summary>
    /// ブックスコープの単一セル定義名が表す値を読み書きするプロパティ宣言を生成します。
    /// </summary>
    internal static string BookCellDefinedNamePropertyDeclaration(
        DefinedName definedName,
        CodeGenerationOptions options) =>
        CellDefinedNamePropertyDeclaration(definedName, options.BookDefinedName(definedName), "");

    /// <summary>
    /// スコープごとに決めた名前と説明を使い、単一セル値への読み書きを生成します。
    /// </summary>
    static string CellDefinedNamePropertyDeclaration(
        DefinedName definedName,
        string propertyName,
        string scopeDescription) =>
        $$"""

            /// <summary>
            /// {{XmlCommentText(scopeDescription)}}定義名「{{XmlCommentText(definedName.Name)}}」が表すセルの値を取得または設定します。
            /// </summary>
            public dynamic {{propertyName}}
            {
                get => Cell[{{StringLiteral(definedName.Name)}}].Value;
                set => Cell[{{StringLiteral(definedName.Name)}}].Value = value;
            }
        """;

    /// <summary>
    /// ブックスコープのセル範囲定義名が表す値を読み書きするプロパティ宣言を生成します。
    /// </summary>
    internal static string BookCellRangeDefinedNamePropertyDeclaration(
        DefinedName definedName,
        CodeGenerationOptions options) =>
        CellRangeDefinedNamePropertyDeclaration(definedName, options.BookDefinedName(definedName), "");

    /// <summary>
    /// スコープごとに決めた名前と説明を使い、セル範囲の値への読み書きを生成します。
    /// </summary>
    static string CellRangeDefinedNamePropertyDeclaration(
        DefinedName definedName,
        string propertyName,
        string scopeDescription) =>
        $$"""

            /// <summary>
            /// {{XmlCommentText(scopeDescription)}}定義名「{{XmlCommentText(definedName.Name)}}」が表すセル範囲の値を取得または設定します。
            /// </summary>
            public IEnumerable<IEnumerable<dynamic?>> {{propertyName}}
            {
                get => Range[{{StringLiteral(definedName.Name)}}].Values;
                set => Range[{{StringLiteral(definedName.Name)}}].Values = value;
            }
        """;

    /// <summary>
    /// ワークシートスコープの単一セル定義名が表す値を読み書きするプロパティ宣言を生成します。
    /// </summary>
    internal static string SheetCellDefinedNamePropertyDeclaration(
        Worksheet sheet,
        DefinedName definedName,
        CodeGenerationOptions options) =>
        CellDefinedNamePropertyDeclaration(
            definedName,
            options.SheetDefinedName(sheet, definedName),
            $"ワークシート「{sheet.Name}」の");

    /// <summary>
    /// ワークシートスコープのセル範囲定義名が表す値を読み書きするプロパティ宣言を生成します。
    /// </summary>
    internal static string SheetCellRangeDefinedNamePropertyDeclaration(
        Worksheet sheet,
        DefinedName definedName,
        CodeGenerationOptions options) =>
        CellRangeDefinedNamePropertyDeclaration(
            definedName,
            options.SheetDefinedName(sheet, definedName),
            $"ワークシート「{sheet.Name}」の");

    /// <summary>
    /// Sheet型から指定Excelテーブル型を取得するプロパティ宣言を生成します。
    /// </summary>
    internal static string SheetTablePropertyDeclaration(
        Table table,
        CodeGenerationOptions options) =>
        TablePropertyDeclaration(table, options, "Book.Tables");

    /// <summary>
    /// 複数のテンプレート部品を、生成ソース上の行単位で連結します。
    /// </summary>
    internal static string JoinLines(IEnumerable<string> generatedBlocks) =>
        string.Join(Environment.NewLine, generatedBlocks);

    /// <summary>Excel上の名前を、生成するXMLコメントの本文に埋め込める表記にします。</summary>
    static string XmlCommentText(string value) =>
        value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    /// <summary>
    /// 生成コード内へ埋め込む文字列リテラルを作ります。
    /// </summary>
    internal static string StringLiteral(string value) =>
        "\"" + value
            .Replace("\\", "\\\\")
            .Replace("\"", "\\\"")
            .Replace("\r", "\\r")
            .Replace("\n", "\\n") + "\"";
}
