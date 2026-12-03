using System.Collections;
using System.Diagnostics.CodeAnalysis;

namespace Marimo.SpreadsheetAsData;
/// <summary>
/// ワークシートの読み取り専用コレクションです。
/// </summary>
public class WorksheetCollection : IReadOnlyList<Worksheet>, IReadOnlyDictionary<string, Worksheet>
{
    /// <summary>
    /// 受け取ったワークシート列挙を固定化した読み取り専用リストです。
    /// </summary>
    readonly Worksheet[] items;

    /// <summary>
    /// 指定したワークシート列挙からコレクションを作成します。
    /// </summary>
    /// <param name="collection">コレクションに含めるワークシート。</param>
    internal WorksheetCollection(IEnumerable<Worksheet> collection)
    {
        items = [.. collection];
    }

    /// <summary>
    /// 指定した名前のワークシートを取得します。
    /// </summary>
    /// <param name="sheetName">取得するワークシート名。</param>
    /// <returns>指定した名前のワークシート。</returns>
    /// <exception cref="KeyNotFoundException">指定した名前のワークシートが存在しません。</exception>
    public Worksheet this[string sheetName] =>
        TryGetValue(sheetName, out var sheet)
            ? sheet
            : throw new KeyNotFoundException();

    /// <summary>
    /// 指定した位置のワークシートを取得します。
    /// </summary>
    /// <param name="index">取得するワークシートの 0 始まりの位置。</param>
    /// <returns>指定した位置のワークシート。</returns>
    public Worksheet this[int index] => items[index];

    /// <summary>
    /// コレクション内のワークシート数を取得します。
    /// </summary>
    public int Count => items.Length;

    /// <summary>
    /// ワークシート名の一覧を取得します。
    /// </summary>
    public IEnumerable<string> Keys =>
        from sheet in items
        select sheet.Name;

    /// <summary>
    /// ワークシートの一覧を取得します。
    /// </summary>
    public IEnumerable<Worksheet> Values => items;

    /// <summary>
    /// 指定した名前のワークシートが存在するかどうかを返します。
    /// </summary>
    /// <param name="key">確認するワークシート名。</param>
    /// <returns>存在する場合は true。</returns>
    public bool ContainsKey(string key) => FindByName(key).Any();

    /// <summary>
    /// 指定した名前のワークシートを取得します。
    /// </summary>
    /// <param name="key">取得するワークシート名。</param>
    /// <param name="value">取得したワークシート。存在しない場合は null。</param>
    /// <returns>指定した名前のワークシートが存在する場合は true。</returns>
    public bool TryGetValue(string key, [MaybeNullWhen(false)] out Worksheet value)
    {
        value = FindByName(key).Select(it => it.Item).SingleOrDefault();
        return value != null;
    }

    /// <summary>名前に一意に対応するワークシートの、一覧内での0始まりの位置を取得します。</summary>
    /// <param name="name">位置を取得するワークシート名。</param>
    /// <returns>一覧内での位置。</returns>
    internal int GetIndex(string name) =>
        FindByName(name).Select(it => it.Index).Single();

    /// <summary>指定名に一致するワークシートと一覧内の位置を、現在の配列から列挙します。</summary>
    /// <param name="name">一致を調べるワークシート名。</param>
    /// <returns>名前が一致したワークシートとその位置。</returns>
    IEnumerable<(int Index, Worksheet Item)> FindByName(string name) =>
        items.Index().Where(it => it.Item.Name == name);

    /// <summary>
    /// ワークシートを列挙する列挙子を返します。
    /// </summary>
    /// <returns>ワークシートを列挙する列挙子。</returns>
    public IEnumerator<Worksheet> GetEnumerator() =>
        ((IEnumerable<Worksheet>)items).GetEnumerator();

    /// <inheritdoc />
    IEnumerator<KeyValuePair<string, Worksheet>> IEnumerable<KeyValuePair<string, Worksheet>>.GetEnumerator() =>
        items.ToDictionary(it => it.Name, it => it).GetEnumerator();

    /// <inheritdoc />
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
