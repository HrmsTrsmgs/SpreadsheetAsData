using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;
using Validation = DocumentFormat.OpenXml.Validation;
namespace Marimo.SpreadsheetAsData;
/// <summary>
/// Spreadsheet ファイルとして開いたブックを表します。
/// </summary>
public partial class Workbook : IDisposable
{
    /// <summary>
    /// Open XML ドキュメントと、元ファイルへの明示保存に必要な状態を保持します。
    /// </summary>
    readonly DocumentSession documentSession;

    /// <summary>
    /// ブック内の定義名とExcelテーブルをデータオブジェクトへ対応付けます。
    /// </summary>
    readonly WorkbookDataMapper dataMapper;
    /// <summary>同じワークシートのラッパーが、未格納セルのXMLを共有するための表です。</summary>
    readonly ConditionalWeakTable<Spreadsheet.Worksheet, Dictionary<CellName, Spreadsheet.Cell>> pendingCells = [];

    /// <summary>置換時に、対応するExcelテーブルが存在しない項目を飛ばすかを示します。</summary>
    readonly bool allowMissingTables;
    /// <summary>生成Bookで選択した欠落列の許容設定です。通常のWorkbookでは未指定です。</summary>
    readonly bool? allowMissingColumns;
    /// <summary>置換時に、対応する定義名が存在しない項目を飛ばすかを示します。</summary>
    readonly bool allowMissingDefinedNames;

    /// <summary>
    /// <see cref="Dispose(bool)"/> の多重実行を防ぐための状態です。
    /// </summary>
    bool disposedValue;

    /// <summary>セルが新たに格納されるたびに進む、行一覧の更新に使う版番号です。</summary>
    internal int CellStructureVersion { get; private set; }

    /// <summary>セルがワークシートに新しく格納されたことを記録します。</summary>
    internal void NotifyCellAttached() => CellStructureVersion++;

    /// <summary>ワークシートにまだ格納されていないセルのXMLを、同じ座標を参照するすべてのラッパーに返します。</summary>
    /// <param name="worksheet">セルを格納するワークシートのXML。</param>
    /// <param name="cellName">セルの座標。</param>
    /// <returns>初回書き込みでワークシートに格納されるセルのXML。</returns>
    internal Spreadsheet.Cell PendingCell(Spreadsheet.Worksheet worksheet, CellName cellName) =>
        pendingCells.GetValue(worksheet, static _ => [])
            .GetValue(cellName, () => new() { CellReference = cellName.ToString() });

    /// <summary>
    /// 指定したファイルをブックとして開きます。
    /// </summary>
    /// <param name="filePath">開く Spreadsheet ファイルのパス。</param>
    /// <returns>開いたブック。</returns>
    /// <remarks>
    /// 読み取り共有で元ファイルを保持し、他からの書き込みを禁止します。
    /// Save中は保存のため一時的にファイルの保持を解除します。
    /// </remarks>
    public static Workbook Open(string filePath) =>
        new(DocumentSession.Open(filePath));

    /// <summary>
    /// 指定したファイルをブックとして開きます。
    /// </summary>
    /// <param name="filePath">開く Spreadsheet ファイルのパス。</param>
    /// <param name="validate">Open XMLとして検証する場合はtrue。</param>
    /// <returns>開いたブック。</returns>
    /// <exception cref="InvalidDataException">検証を指定し、文書がOpen XMLの検証を通らなかった場合。</exception>
    public static Workbook Open(string filePath, bool validate) =>
        ValidateIfRequested(Open(filePath), validate);

    /// <summary>
    /// 指定したストリーム上の Spreadsheet ファイルをブックとして開きます。
    /// </summary>
    /// <param name="stream">開く Spreadsheet ファイルを格納したストリーム。</param>
    /// <returns>開いたブック。</returns>
    /// <remarks>
    /// ブックを使い終えるまで入力ストリームを開いておき、ブックの後で入力ストリームを破棄してください。
    /// 元Streamの内容は変更せず、CloseまたはDisposeでも元Stream自体は閉じません。
    /// Saveは使用できません。編集結果を出力する場合はSaveAsを使用してください。
    /// </remarks>
    public static Workbook Open(Stream stream) =>
        new(DocumentSession.Open(stream));

    /// <summary>
    /// 派生した型付きブックから、指定したファイルをブックとして開きます。
    /// </summary>
    /// <param name="filePath">開く Spreadsheet ファイルのパス。</param>
    protected Workbook(string filePath) : this(filePath, allowMissingTargets: false)
    {
    }

    /// <summary>
    /// 派生した型付きブックから、指定したファイルを開き、欠落した書き込み先の扱いを設定します。
    /// </summary>
    /// <param name="filePath">開く Spreadsheet ファイルのパス。</param>
    /// <param name="allowMissingTargets">置換時に存在しないテーブルや列を飛ばす場合は <see langword="true"/>。欠落した定義名には適用しません。</param>
    protected Workbook(string filePath, bool allowMissingTargets)
        : this(
            DocumentSession.Open(filePath),
            allowMissingTables: allowMissingTargets,
            allowMissingColumns: allowMissingTargets,
            allowMissingDefinedNames: false)
    {
    }

    /// <summary>
    /// 派生した型付きブックから、指定したストリーム上のファイルを開きます。
    /// </summary>
    /// <param name="stream">開く Spreadsheet ファイルを格納したストリーム。</param>
    protected Workbook(Stream stream) : this(stream, allowMissingTargets: false)
    {
    }

    /// <summary>
    /// 派生した型付きブックから、指定したストリーム上のファイルを開き、欠落した書き込み先の扱いを設定します。
    /// </summary>
    /// <param name="stream">開く Spreadsheet ファイルを格納したストリーム。</param>
    /// <param name="allowMissingTargets">置換時に存在しないテーブルや列を飛ばす場合は <see langword="true"/>。欠落した定義名には適用しません。</param>
    protected Workbook(Stream stream, bool allowMissingTargets)
        : this(
            DocumentSession.Open(stream),
            allowMissingTables: allowMissingTargets,
            allowMissingColumns: allowMissingTargets,
            allowMissingDefinedNames: false)
    {
    }

    /// <summary>
    /// 既に開かれた Open XML ドキュメントのセッションを所有するブックを作成します。
    /// </summary>
    /// <param name="session">ブックとして扱う Open XML ドキュメントのセッション。</param>
    /// <param name="allowMissingTables">置換時に対応するテーブルがないプロパティを無視する場合はtrue。</param>
    /// <param name="allowMissingColumns">置換時に対応するExcel列を省略できるか。未指定の場合はブック全体の置換だけで許容します。</param>
    /// <param name="allowMissingDefinedNames">置換時に対応する定義名がないプロパティを無視する場合はtrue。</param>
    Workbook(
        DocumentSession session,
        bool allowMissingTables = true,
        bool? allowMissingColumns = null,
        bool allowMissingDefinedNames = true)
    {
        documentSession = session;
        this.allowMissingTables = allowMissingTables;
        this.allowMissingColumns = allowMissingColumns;
        this.allowMissingDefinedNames = allowMissingDefinedNames;
        Document = session.Document;
        NamedRanges = new(name => FindNamedRange(name));
        Range = new(this);
        Cell = new(this);
        Tables = new(this);
        dataMapper = new(this);
    }

    /// <summary>検証を要求された場合にSDKで文書を検査し、不正な文書は閉じてから失敗を通知します。</summary>
    static Workbook ValidateIfRequested(Workbook opened, bool validate)
    {
        if (!validate || !new Validation.OpenXmlValidator().Validate(opened.Document).Any())
        {
            return opened;
        }

        opened.Dispose();
        throw new InvalidDataException();
    }

    /// <summary>
    /// このブックが保持する Open XML ドキュメントを取得します。
    /// </summary>
    internal Packaging.SpreadsheetDocument Document { get; }

    /// <summary>
    /// このブックの Open XML ブックパートを取得します。
    /// </summary>
    internal Packaging.WorkbookPart WorkbookPart =>
        Document.WorkbookPart ?? throw new InvalidOperationException();

    /// <summary>
    /// Open XML のブック要素を取得します。
    /// </summary>
    internal Spreadsheet.Workbook WorkbookXml =>
        WorkbookPart.Workbook ?? throw new InvalidDataException();

    /// <summary>
    /// Open XML のシート一覧から遅延作成したワークシートコレクションです。
    /// </summary>
    WorksheetCollection? sheets;

    /// <summary>
    /// ブックに含まれるワークシートの一覧を取得します。
    /// </summary>
    public WorksheetCollection Sheets =>
        sheets ??= new WorksheetCollection(
                    from sheet in (WorkbookXml.Sheets ?? throw new InvalidOperationException()).Elements<Spreadsheet.Sheet>()
                    select new Worksheet(this, sheet.Name?.Value ?? throw new InvalidOperationException()));

    /// <summary>指定した名前のシート要素の関係IDからワークシートパートを取得します。</summary>
    /// <param name="name">対象のワークシート名。</param>
    /// <returns>シート要素が参照するワークシートパート。</returns>
    internal Packaging.WorksheetPart GetWorksheetPart(string name) =>
        WorkbookPart.GetPartById(GetSheetTag(name).Id?.Value ?? throw new InvalidOperationException()) as Packaging.WorksheetPart
            ?? throw new InvalidOperationException();

    /// <summary>
    /// 名前だけで作られたワークシートも、ブック内のシート要素を名前で一意に特定します。
    /// 公開一覧のスナップショットと異なり、現在のXMLの子孫を検索します。
    /// </summary>
    /// <param name="name">特定するワークシート名。</param>
    /// <returns>一致するシート要素。</returns>
    Spreadsheet.Sheet GetSheetTag(string name) =>
        (
            from sheet in WorkbookXml.Descendants<Spreadsheet.Sheet>()
            where sheet.Name == name
            select sheet
        ).Single();

    /// <summary>
    /// ブック内の定義名を列挙します。
    /// セルや範囲の参照のほか、定数や外部参照を含みます。Excelテーブル名とは別に扱います。
    /// </summary>
    public IEnumerable<DefinedName> DefinedNames =>
        from definedName in WorkbookXml.DefinedNames?.Elements<Spreadsheet.DefinedName>() ?? []
        select CreateDefinedName(definedName);

    /// <summary>SDKの定義名をスコープと参照内容に応じてブックの定義名に変換します。</summary>
    DefinedName CreateDefinedName(Spreadsheet.DefinedName definedName)
    {
        var name = definedName.Name?.Value ?? throw new InvalidOperationException();
        var worksheet = DefinedNameWorksheet(definedName.LocalSheetId?.Value);

        if (ExternalCellReference.IsExternal(definedName.Text))
        {
            return new(
                name,
                worksheet,
                range: null,
                externalValue: () => ExternalWorkbookCache.ReadCellValue(this, definedName.Text));
        }

        var constantValue = DefinedNameConstant(definedName.Text);
        if (constantValue is not null)
        {
            return new(name, worksheet, range: null, constantValue: constantValue);
        }

        return CellRangeReference.TryParse(definedName.Text, out var rangeReference)
            ? new(name, worksheet, ResolveDefinedNameRange(name, worksheet, rangeReference))
            : new(name, worksheet, range: null);
    }

    /// <summary>
    /// 列挙で解析した参照を、定義名のスコープに対応する範囲キャッシュで使います。
    /// 未登録の場合は名前からの参照と同じ時点で定義名の一意性を確認します。
    /// </summary>
    CellRange? ResolveDefinedNameRange(string name, Worksheet? worksheet, CellRangeReference rangeReference) =>
        (worksheet?.NamedRanges ?? NamedRanges).Find(
            name,
            () => FindNamedRange(name, worksheet?.LocalSheetId, rangeReference));

    /// <summary>定義名の式からサポートする定数を取り出します。参照先のセルを評価する処理ではありません。</summary>
    static object? DefinedNameConstant(string text)
    {
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            && double.IsFinite(value))
        {
            return value;
        }

        if (bool.TryParse(text, out var logicalValue))
        {
            return logicalValue;
        }

        var match = PlainStringConstantPattern().Match(text);
        return match.Success ? match.Groups["value"].Value.Replace("\"\"", "\"") : null;
    }

    /// <summary>Excel式の引用符で囲まれた文字列定数を照合します。二重の引用符は本文の一部です。</summary>
    [GeneratedRegex("""\A"(?<value>(?:""|[^"])*)"\z""")]
    private static partial Regex PlainStringConstantPattern();

    /// <summary>ローカルシート番号をシートに変換します。番号のないブックスコープではnullを返します。</summary>
    Worksheet? DefinedNameWorksheet(uint? localSheetId) =>
        localSheetId.HasValue
            ? Sheets[(int)localSheetId.Value]
            : null;

    /// <summary>
    /// 指定したスコープの定義名を解決します。セルの名前参照では未定義名を拒否します。
    /// </summary>
    /// <param name="name">解決する定義名。</param>
    /// <param name="localSheetId">シートの位置。省略時はブックスコープ。</param>
    /// <returns>定義名が表すセル範囲。</returns>
    internal CellRange ResolveNamedRange(string name, uint? localSheetId = null) =>
        FindNamedRange(name, localSheetId) ?? throw new KeyNotFoundException();

    /// <summary>
    /// 定義名の不在だけを null で表し、無効な参照の解析エラーはそのまま返します。
    /// </summary>
    /// <param name="name">解決する定義名。</param>
    /// <param name="localSheetId">シートの位置。省略時はブックスコープ。</param>
    /// <param name="rangeReference">列挙で解析済みの参照。省略時は選んだ定義名から解析します。</param>
    /// <returns>定義名が表すセル範囲。未定義の場合は null。</returns>
    internal CellRange? FindNamedRange(
        string name,
        uint? localSheetId = null,
        CellRangeReference? rangeReference = null)
    {
        var definedName = FindDefinedName(name, localSheetId);

        if (definedName == null)
        {
            return null;
        }

        var reference = rangeReference ?? CellRangeReference.Parse(definedName.Text);
        var targetSheet = Sheets[reference.SheetName ?? throw new NotImplementedException()];
        return new(
            targetSheet,
            reference.TopLeft,
            reference.BottomRight,
            name);
    }

    /// <summary>同じ名前でも、指定したシートまたはブックのスコープに属する定義だけを探します。</summary>
    Spreadsheet.DefinedName? FindDefinedName(string name, uint? localSheetId) =>
        (
            from definedName in WorkbookXml.DefinedNames?.Elements<Spreadsheet.DefinedName>() ?? []
            where definedName.Name == name && HasLocalSheetId(definedName, localSheetId)
            select definedName
        ).SingleOrDefault();

    /// <summary>定義名のローカルシート番号が一致するか、双方ともブックスコープかを判定します。</summary>
    static bool HasLocalSheetId(Spreadsheet.DefinedName definedName, uint? localSheetId) =>
        localSheetId.HasValue
            ? definedName.LocalSheetId?.Value == localSheetId.Value
            : definedName.LocalSheetId == null;

    /// <summary>
    /// ブック上で有効な範囲参照を解決するコレクションを取得します。
    /// </summary>
    public WorkbookCellRangeCollection Range { get; }

    /// <summary>ブックスコープの定義名から取得した範囲の同一性を保持します。</summary>
    internal NamedRangeCache NamedRanges { get; }

    /// <summary>
    /// ブック上で有効なセル参照を解決するコレクションを取得します。
    /// </summary>
    public WorkbookCellCollection Cell { get; }

    /// <summary>
    /// ワークシートをまたいでExcelテーブルを列挙し、名前で取得できるコレクションです。
    /// </summary>
    public TableCollection Tables { get; }

    /// <summary>
    /// 指定した名前の Excel テーブルを、各データ行を <typeparamref name="T"/> へ対応付ける型付きテーブルとして取得します。
    /// </summary>
    /// <typeparam name="T">各データ行を対応付ける型。</typeparam>
    /// <param name="name">取得する Excel テーブル名。</param>
    /// <returns>指定した Excel テーブルの型付き列挙。</returns>
    public Table<T> ReadTable<T>(string name) =>
        new(Tables[name]);

    /// <summary>
    /// ブック内の定義名とExcelテーブルを、同じC#識別子となるpublicなインスタンスプロパティへ対応付けて読み込みます。
    /// <see cref="SpreadsheetNameAttribute"/> による明示的な対応付けを優先します。
    /// </summary>
    /// <typeparam name="T">ブックのデータを読み込む型。</typeparam>
    /// <returns>ブックのデータを読み込んだオブジェクト。</returns>
    /// <remarks>
    /// 手書きの型でも、属性なしでExcel名をC#識別子へ自動変換して対応付けます。
    /// 例えば定義名cell_nameはCellNameへ対応します。シートローカル定義名も検索対象で、一意に対応する必要があります。
    /// </remarks>
    public T Read<T>() =>
        dataMapper.Read<T>();

    /// <summary>
    /// オブジェクトのpublicなインスタンスプロパティを、同じC#識別子となるブック内の定義名またはExcelテーブルへ書き込みます。
    /// <see cref="SpreadsheetNameAttribute"/> による明示的な対応付けを優先します。
    /// </summary>
    /// <typeparam name="T">ブックへ書き込むデータの型。</typeparam>
    /// <param name="data">ブックへ書き込むデータ。</param>
    /// <remarks>
    /// 読み取りと同じ名前対応を使用します。例えば属性のないCellNameは、cell_nameという定義名へ書き込みます。
    /// getterを持たない書き込み専用プロパティは無視します。
    /// シートローカル定義名を明示する場合は、属性のWorksheetNameも指定してください。
    /// 書き込みを始める前に、対象の定義名・テーブルとテーブル列の対応を検証します。
    /// <see cref="Open(string)"/>または<see cref="Open(Stream)"/>で開いたブックでは、対応するテーブル、列、定義名がないプロパティを飛ばします。
    /// 生成Bookでは、<c>Open(..., allowMissingTargets: true)</c>を指定すると、対応するテーブルや列がないプロパティを書き込みません。
    /// </remarks>
    public void Replace<T>(T data) =>
        dataMapper.Replace(data, allowMissingTables, allowMissingColumns ?? true, allowMissingDefinedNames);

    /// <summary>生成された型付きテーブルでの置換時に欠落列を許容するかを示します。</summary>
    internal bool AllowsMissingColumnsInTypedTables => allowMissingColumns is true;

    /// <summary>
    /// 指定した位置のワークシートを取得します。
    /// </summary>
    /// <param name="index">取得するワークシートの 0 始まりの位置。</param>
    /// <returns>指定した位置のワークシート。</returns>
    public Worksheet this[int index] => Sheets[index];

    /// <summary>
    /// 指定した名前のワークシートを取得します。
    /// </summary>
    /// <param name="sheetName">取得するワークシート名。</param>
    /// <returns>指定した名前のワークシート。</returns>
    public Worksheet this[string sheetName] => Sheets[sheetName];

    /// <summary>
    /// 変更を保存せず、ブックが使用しているリソースを解放します。
    /// </summary>
    /// <remarks>呼び出し側から渡されたStream自体は閉じません。</remarks>
    public void Close() => documentSession.Dispose();

    /// <summary>
    /// ブックへの変更を、開いているファイルへ保存します。
    /// </summary>
    /// <remarks>
    /// 正常終了時点で保存を完了します。CloseまたはDisposeを待つ必要はありません。
    /// 元ファイルの置換時には保持を一時解除します。その間の他からの書き込み禁止と変更の検出は保証しません。
    /// Streamから開いた場合は元Streamを変更する前に拒否します。編集結果の出力にはSaveAsを使用してください。
    /// </remarks>
    /// <exception cref="NotSupportedException">Streamから開いたブックの場合。</exception>
    /// <exception cref="ObjectDisposedException">ファイルから開いたブックを既に閉じている場合。</exception>
    public void Save() =>
        documentSession.Save();

    /// <summary>
    /// ブックへの変更を、指定した別ファイルへ保存します。
    /// </summary>
    /// <param name="filePath">保存先のファイルパス。</param>
    /// <remarks>Streamから開いた場合も利用できます。元Streamの内容は変更しません。</remarks>
    /// <exception cref="ObjectDisposedException">ブックは既に閉じられています。</exception>
    public void SaveAs(string filePath) =>
        documentSession.SaveAs(filePath);

    /// <summary>
    /// ブックへの変更を、指定した出力Streamへ保存します。
    /// </summary>
    /// <param name="destination">読み取りと書き込みが可能な保存先のStream。</param>
    /// <remarks>
    /// 正常終了時点で出力を完了します。ブックを閉じる必要はありません。
    /// 元ファイル・元Streamは変更せず、出力先のStreamも閉じません。
    /// 出力先の現在位置によらず先頭から保存し、古い末尾は残しません。
    /// 保存後のPositionは保証しません。読み直す場合は呼び出し側で先頭へ戻してください。
    /// 出力途中で失敗しても元データは変更せず、出力先も閉じません。
    /// 出力先には途中までの内容が残り得ます。巻き戻しは保証しません。
    /// </remarks>
    /// <exception cref="NotSupportedException">入力と同じStreamを指定した場合、または出力先のStreamに書き込めない場合。</exception>
    /// <exception cref="IOException">出力先への書き込み中にI/Oエラーが発生した場合。</exception>
    /// <exception cref="ObjectDisposedException">ブックを既に閉じている場合。</exception>
    public void SaveAs(Stream destination) =>
        documentSession.SaveAs(destination);

    /// <summary>
    /// ブックが使用しているリソースを解放します。
    /// </summary>
    /// <param name="disposing">マネージドリソースを解放する場合は true。</param>
    protected virtual void Dispose(bool disposing)
    {
        if (!disposedValue)
        {
            if (disposing)
            {
                Close();
            }
            disposedValue = true;
        }
    }

    /// <summary>
    /// 変更を保存せず、ブックが使用しているリソースを解放します。
    /// </summary>
    /// <remarks>呼び出し側から渡されたStream自体は閉じません。</remarks>
    public void Dispose()
    {
        Dispose(disposing: true);
        GC.SuppressFinalize(this);
    }
}
