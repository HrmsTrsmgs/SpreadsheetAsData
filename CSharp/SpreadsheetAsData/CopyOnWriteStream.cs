namespace Marimo.SpreadsheetAsData;

/// <summary>
/// 元のStreamを借りて読み込み、最初の変更から拡張可能なコピーへ切り替えます。
/// コピーだけを所有し、元のStreamへの書き込みと破棄は行いません。
/// </summary>
sealed class CopyOnWriteStream : Stream
{
    /// <summary>呼び出し側が所有する入力です。書き込みと破棄は転送しません。</summary>
    readonly Stream source;

    /// <summary>
    /// Openへ渡された時点の位置を、文書の先頭として扱います。
    /// </summary>
    readonly long sourceOffset;
    /// <summary>SDKによる変更を受けるメモリ上のコピーです。作成前は入力から直接読みます。</summary>
    MemoryStream? workingCopy;

    /// <summary>現在位置からの入力を作業領域として公開し、シークできない入力だけは先にコピーします。</summary>
    internal CopyOnWriteStream(Stream source)
    {
        this.source = source;
        if (source.CanSeek)
        {
            sourceOffset = source.Position;
        }
        else
        {
            // SDKがランダムアクセスできるよう、シーク不可の場合は先にコピーします。
            CreateWorkingCopy();
        }
    }

    /// <summary>読み取りと位置操作の対象です。作業コピーの作成後は元の入力を使いません。</summary>
    Stream Current => workingCopy ?? source;

    /// <summary>
    /// 保存先が入力元そのものかを判定するための、呼び出し側から借りたStreamです。
    /// </summary>
    internal Stream Source => source;

    /// <summary>現在の読み取り元からデータを読めるかを示します。</summary>
    public override bool CanRead => Current.CanRead;
    /// <summary>現在の読み取り元で位置を変更できるかを示します。</summary>
    public override bool CanSeek => Current.CanSeek;
    /// <summary>元の入力の書き込み可否とは独立に、作業コピーへ書き込めるかを示します。</summary>
    public override bool CanWrite => workingCopy?.CanWrite ?? true;
    /// <summary>入力開始位置を先頭とした作業領域の長さをバイト単位で返します。</summary>
    public override long Length => workingCopy?.Length ?? source.Length - sourceOffset;

    /// <summary>入力開始位置、または作業コピーの先頭を0とするバイト位置です。</summary>
    public override long Position
    {
        get => workingCopy?.Position ?? source.Position - sourceOffset;
        set => Current.Position = workingCopy is null ? sourceOffset + value : value;
    }

    /// <summary>元の入力または作業コピーの現在位置からバッファーへ読み取ります。</summary>
    public override int Read(byte[] buffer, int offset, int count) =>
        Current.Read(buffer, offset, count);

    /// <summary>作業領域を基準に位置を変更し、移動後の相対バイト位置を返します。</summary>
    public override long Seek(long offset, SeekOrigin origin) =>
        workingCopy is not null
            ? workingCopy.Seek(offset, origin)
            : source.Seek(origin == SeekOrigin.Begin ? sourceOffset + offset : offset, origin) - sourceOffset;

    /// <summary>指定されたバイト列を作業コピーへ書き込みます。元の入力は変更しません。</summary>
    public override void Write(byte[] buffer, int offset, int count) =>
        CreateWorkingCopy().Write(buffer, offset, count);

    /// <summary>作業コピーの長さを指定バイト数に変更します。</summary>
    public override void SetLength(long value) =>
        CreateWorkingCopy().SetLength(value);

    /// <summary>作業コピーがある場合だけフラッシュし、元の入力には書き戻しません。</summary>
    public override void Flush() => workingCopy?.Flush();

    /// <summary>
    /// 読み書き位置を維持したままコピーへ切り替え、以降は同じコピーを使います。
    /// </summary>
    internal MemoryStream CreateWorkingCopy()
    {
        if (workingCopy is null)
        {
            var position = source.CanSeek ? Position : 0;
            if (source.CanSeek)
            {
                source.Position = sourceOffset;
            }

            var copy = new MemoryStream();
            try
            {
                source.CopyTo(copy);
                copy.Position = position;
                workingCopy = copy;
            }
            catch
            {
                copy.Dispose();
                throw;
            }
        }

        return workingCopy;
    }

    /// <summary>作業コピーだけを解放し、呼び出し側の入力ストリームは開いたままにします。</summary>
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            workingCopy?.Dispose();
        }
        base.Dispose(disposing);
    }
}
