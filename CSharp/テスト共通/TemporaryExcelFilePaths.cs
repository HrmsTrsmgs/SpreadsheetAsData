namespace Marimo.SpreadsheetAsData.Testing;

/// <summary>
/// テスト用の一時Excelファイルパスを予約し、終了時に作成済みのファイルを削除します。
/// </summary>
sealed class TemporaryExcelFilePaths(string directoryName) : IDisposable
{
    /// <summary>テストで使用する一時Excelファイルのパスを管理します。</summary>
    readonly List<string> filePaths = [];

    /// <summary>
    /// ファイルを作成せず、終了時に削除する対象としてパスを登録します。
    /// </summary>
    internal string Reserve()
    {
        var directory = Path.Combine(Path.GetTempPath(), directoryName);
        Directory.CreateDirectory(directory);

        var filePath = Path.Combine(directory, $"{Guid.NewGuid():N}.xlsx");
        filePaths.Add(filePath);
        return filePath;
    }

    /// <summary>このテストで確保した一時ファイルを片付けます。</summary>
    public void Dispose()
    {
        foreach (var filePath in filePaths.Where(File.Exists))
        {
            File.Delete(filePath);
        }
    }
}
