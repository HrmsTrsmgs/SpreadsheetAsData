using System.Reflection;

namespace Marimo.SpreadsheetAsData;

/// <summary>
/// ブック内の定義名とExcelテーブルを、データオブジェクトのプロパティへ対応付けます。
/// </summary>
sealed class WorkbookDataMapper(Workbook book)
{
    readonly union PropertyTarget(Table, Cell, CellRange);

    internal T Read<T>()
    {
        // 値型でも各SetValueが同じインスタンスを更新するよう、一度だけボックス化します。
        object? data = Activator.CreateInstance<T>();

        foreach (var (property, value) in
            from property in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
            select (property, Value: ReadPropertyValue(property)))
        {
            property.SetValue(data, value);
        }

        // Tとして作った値を戻します。nullの場合も元のTが許すnullのまま返します。
        return (T)data!;
    }

    object? ReadPropertyValue(PropertyInfo property) =>
        ResolveTarget(property) switch
        {
            Table table => CreateTypedTable(table, TableRowType(property)),
            Cell cell => ReadCellValue(cell.TypedValue, property.PropertyType),
            CellRange range => range.Values
        };

    static object? ReadCellValue(TypedValue value, Type propertyType) =>
        value is BlankValue && propertyType == typeof(string) ? "" : value.Value;

    internal void Replace<T>(
        T data,
        bool allowMissingTables,
        bool allowMissingColumns,
        bool allowMissingDefinedNames)
    {
        var replacements = (
            from property in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
            where property.CanRead
            where !CanSkipMissingTarget(property, allowMissingTables, allowMissingDefinedNames)
            select (property, Target: ResolveReplacementTarget(property, allowMissingColumns))
        ).ToArray();

        foreach (var (property, target) in replacements)
        {
            ReplacePropertyValue(property, target, data);
        }
    }

    bool CanSkipMissingTarget(PropertyInfo property, bool allowMissingTables, bool allowMissingDefinedNames)
    {
        var isTableRows = property.PropertyType.IsGenericType
            && property.PropertyType.GetGenericTypeDefinition() == typeof(IEnumerable<>)
            && property.PropertyType.GenericTypeArguments.Single() is { IsClass: true } rowType
            && rowType != typeof(string);
        if (!(isTableRows ? allowMissingTables : allowMissingDefinedNames))
        {
            return false;
        }

        var attribute = property.GetCustomAttribute<SpreadsheetNameAttribute>();
        return !FindTables(property, attribute?.Name).Any() && !HasRangeTarget(property, attribute);
    }

    bool HasRangeTarget(PropertyInfo property, SpreadsheetNameAttribute? attribute) =>
        attribute is not null
            ? book.DefinedNames.Any(definedName =>
                definedName.Name == attribute.Name
                    && definedName.Worksheet?.Name == attribute.WorksheetName)
                || CellRangeReference.TryParse(attribute.Name, out _)
            : book.DefinedNames.Any(definedName => definedName.Name.ToCSharpIdentifier() == property.Name);

    /// <summary>
    /// 書き込み先を解決し、テーブルは列対応を検証済みの型付きテーブルにします。
    /// </summary>
    PropertyTarget ResolveReplacementTarget(PropertyInfo property, bool allowMissingTargets)
    {
        var target = ResolveTarget(property, requireUniqueTable: true);
        // Enumerate<T>は型付きテーブルのインスタンスを返します。
        return target is Table table
            ? (Table)CreateTypedTable(table, TableRowType(property), allowMissingTargets)!
            : target;
    }

    static void ReplacePropertyValue<T>(PropertyInfo property, PropertyTarget target, T data)
    {
        switch (target)
        {
            case Table table:
                ReplaceTableRows(table, TableRowType(property), property.GetValue(data));
                break;
            case Cell cell:
                cell.TypedValue = Cell.NormalizeValue(property.GetValue(data));
                break;
            case CellRange range:
                range.Values =
                    (IEnumerable<IEnumerable<object?>>)(
                        property.GetValue(data) ?? Array.Empty<IEnumerable<object?>>());
                break;
        }
    }

    /// <summary>
    /// テーブルを定義名より優先します。二次元の値を受け取る場合は一セルでも範囲として扱います。
    /// </summary>
    PropertyTarget ResolveTarget(PropertyInfo property, bool requireUniqueTable = false)
    {
        var attribute = property.GetCustomAttribute<SpreadsheetNameAttribute>();
        var tables = FindTables(property, attribute?.Name);
        var table = requireUniqueTable ? tables.SingleOrDefault() : tables.FirstOrDefault();
        if (table is not null)
        {
            return table;
        }

        var range = DefinedNameRange(property, attribute);
        var topLeft = range.TopLeftCell;
        return topLeft == range.BottomRightCell
            && property.PropertyType != typeof(IEnumerable<IEnumerable<object?>>)
            ? topLeft
            : range;
    }

    /// <summary>
    /// 属性で指定した名前を優先し、対応するExcelテーブルを検索します。
    /// </summary>
    IEnumerable<Table> FindTables(PropertyInfo property, string? tableName) =>
        from candidate in book.Tables
        where tableName is not null
            ? candidate.Name == tableName
            : candidate.Name.ToCSharpIdentifier() == property.Name
        select candidate;

    /// <summary>
    /// Excelテーブルへ対応付けるプロパティから行データ型を取得します。
    /// </summary>
    static Type TableRowType(PropertyInfo property) =>
        property.PropertyType.GenericTypeArguments.Single();

    /// <summary>
    /// 実行時に決まる行データ型を使用して型付きテーブルを作成します。
    /// </summary>
    static object? CreateTypedTable(Table table, Type rowType, bool allowMissingColumns = false) =>
        (
            from method in typeof(Table).GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)
            where method.Name == (allowMissingColumns
                ? nameof(Table.EnumerateForReplacement)
                : nameof(Table.Enumerate))
            where method.IsGenericMethodDefinition
            select method
        ).Single()
        .MakeGenericMethod(rowType)
        .Invoke(table, null);

    /// <summary>
    /// 実行時に決まる行データ型に対応した置換処理を呼び出します。
    /// </summary>
    static void ReplaceTableRows(Table typedTable, Type rowType, object? rows) =>
        (
            from method in typeof(Table<>).MakeGenericType(rowType).GetMethods()
            where method.Name == nameof(Table<>.Replace)
            select method
        ).Single()
        .Invoke(typedTable, [rows]);

    CellRange DefinedNameRange(PropertyInfo property, SpreadsheetNameAttribute? attribute)
    {
        if (attribute is not null)
        {
            return attribute.WorksheetName is string worksheetName
                ? book.Sheets[worksheetName].Range[attribute.Name]
                : book.Range[attribute.Name];
        }

        return
            (
                from definedName in book.DefinedNames
                where definedName.Name.ToCSharpIdentifier() == property.Name
                select definedName.Range
            ).Single();
    }
}
