using DocumentFormat.OpenXml.Packaging;
using Packaging = DocumentFormat.OpenXml.Packaging;

namespace Marimo.SpreadsheetAsData;

/// <summary>
/// ファイルまたはストリーム上の Open XML ドキュメントと保存先を管理します。
/// </summary>
sealed class DocumentSession : IDisposable
{
    /// <summary>ファイルとして開いた場合の元の保存先です。ストリーム入力には保存先がありません。</summary>
    readonly string? filePath;

    /// <summary>
    /// SDKによるZIPの書き直しを元データへ漏らさない作業用Streamです。
    /// </summary>
    readonly CopyOnWriteStream stream;
    /// <summary>元ファイルへの外部からの書き込みを制限するために保持する読み取りハンドルです。</summary>
    FileStream? fileLock;
    /// <summary>セッションが解放済みかを示し、閉じた文書の保存と二重解放を防ぎます。</summary>
    bool disposedValue;

    /// <summary>開いた文書と作業ストリーム、およびファイル入力時のロックの所有権を引き受けます。</summary>
    DocumentSession(
        string? filePath,
        FileStream? fileLock,
        CopyOnWriteStream stream,
        Packaging.SpreadsheetDocument document)
    {
        this.filePath = filePath;
        this.fileLock = fileLock;
        this.stream = stream;
        Document = document;
    }

    /// <summary>ブックの読み書きに使うSDK文書です。セッションとともに解放します。</summary>
    internal Packaging.SpreadsheetDocument Document { get; }

    /// <summary>元ファイルを読み取り共有で開き、開いた時点の内容を独立した作業コピーに保持します。</summary>
    internal static DocumentSession Open(string filePath)
    {
        filePath = Path.GetFullPath(filePath);
        var fileLock = Lock(filePath);
        var stream = new CopyOnWriteStream(fileLock);

        try
        {
            // ファイル版は、Open時点の内容を元ファイルと切り離して保持します。
            stream.CreateWorkingCopy();

            return new(
                filePath,
                fileLock,
                stream,
                OpenDocument(stream));
        }
        catch
        {
            stream.Dispose();
            fileLock.Dispose();
            throw;
        }
    }

    /// <summary>入力を所有せず、SDKからの書き込みが元ストリームに届かない文書を開きます。</summary>
    internal static DocumentSession Open(Stream stream)
    {
        var documentStream = new CopyOnWriteStream(stream);
        try
        {
            return new(
                filePath: null,
                fileLock: null,
                documentStream,
                OpenDocument(documentStream));
        }
        catch
        {
            documentStream.Dispose();
            throw;
        }
    }

    /// <summary>
    /// 空の入力を拒否し、明示的な保存だけを行うSDKドキュメントを開きます。
    /// </summary>
    static Packaging.SpreadsheetDocument OpenDocument(CopyOnWriteStream stream)
    {
        if (stream.Length == 0)
        {
            throw new InvalidDataException();
        }

        return Packaging.SpreadsheetDocument.Open(
            stream,
            isEditable: true,
            new Packaging.OpenSettings { AutoSave = false });
    }

    /// <summary>他の読み取りは許可し、書き込みを許可しないハンドルを開きます。</summary>
    static FileStream Lock(string filePath) =>
        File.Open(
            filePath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.Read);

    /// <summary>作業中の文書を元ファイルに保存します。元のストリームへの書き戻しは許可しません。</summary>
    internal void Save()
    {
        if (filePath is null)
        {
            throw new NotSupportedException();
        }

        ObjectDisposedException.ThrowIf(disposedValue, this);
        try
        {
            SaveToFile(filePath, temporaryPath =>
            {
                fileLock?.Dispose();
                fileLock = null;
                File.Replace(temporaryPath, filePath, null);
            });
        }
        finally
        {
            fileLock ??= Lock(filePath);
        }
    }

    /// <summary>作業中の文書を指定のパスへ保存し、元の保存先との関連付けは変更しません。</summary>
    internal void SaveAs(string filePath)
    {
        ObjectDisposedException.ThrowIf(disposedValue, this);
        SaveToFile(filePath, temporaryPath =>
        {
            if (File.Exists(filePath))
            {
                File.Replace(temporaryPath, filePath, null);
            }
            else
            {
                File.Move(temporaryPath, filePath);
            }
        });
    }

    /// <summary>
    /// 同じディレクトリへ出力を完了してから保存先に反映します。失敗時も一時ファイルを削除します。
    /// </summary>
    void SaveToFile(string filePath, Action<string> publish)
    {
        var temporaryPath = filePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            WriteDocument(temporaryPath);
            publish(temporaryPath);
        }
        finally
        {
            File.Delete(temporaryPath);
        }
    }

    /// <summary>
    /// 複製したドキュメントを閉じ、置換に使用できるファイルとして出力を完了します。
    /// </summary>
    void WriteDocument(string filePath)
    {
        using var document = Document.Clone(filePath);
    }

    /// <summary>
    /// 編集中の文書を出力先へ複製し、複製側を閉じて出力を完了します。
    /// </summary>
    internal void SaveAs(Stream destination)
    {
        if (ReferenceEquals(destination, stream.Source) || !destination.CanWrite)
        {
            throw new NotSupportedException();
        }

        using var document = Document.Clone(destination);
    }

    /// <summary>文書、作業領域、ファイルロックを解放します。未保存の変更は書き戻しません。</summary>
    public void Dispose()
    {
        if (!disposedValue)
        {
            Document.Dispose();
            stream.Dispose();
            fileLock?.Dispose();
            disposedValue = true;
        }
    }
}
