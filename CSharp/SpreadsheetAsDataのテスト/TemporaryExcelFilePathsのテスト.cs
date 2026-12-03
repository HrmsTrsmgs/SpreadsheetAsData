using AwesomeAssertions;
using Marimo.SpreadsheetAsData.Testing;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>一時ファイル名の予約と、予約したファイルだけを破棄時に削除することを検証します。</summary>
public sealed class TemporaryExcelFilePathsのテスト
{
    /// <summary>一時パス管理の検証を他のテストから分離するディレクトリ名です。</summary>
    const string DirectoryName = "SpreadsheetAsData.TemporaryExcelFilePaths.Tests";

    /// <summary>予約は同じディレクトリにファイルを作成せず異なるExcelファイルパスを返します。</summary>
    [Fact]
    public void 予約は同じディレクトリにファイルを作成せず異なるExcelファイルパスを返します()
    {
        using var tested = Arrange();
        var filePath = tested.Reserve();

        Path.GetDirectoryName(filePath).Should().Be(Path.Combine(Path.GetTempPath(), DirectoryName));
        Path.GetExtension(filePath).Should().Be(".xlsx");
        File.Exists(filePath).Should().BeFalse();
        tested.Reserve().Should().NotBe(filePath);
    }

    /// <summary>破棄時は自身の予約から作成されたファイルだけを削除します。</summary>
    [Fact]
    public void 破棄時は自身の予約から作成されたファイルだけを削除します()
    {
        using var other = Arrange();
        var otherFilePath = ArrangeReservedFile(other);
        string filePath;
        using (var tested = Arrange())
        {
            tested.Reserve();
            filePath = ArrangeReservedFile(tested);
        }

        File.Exists(filePath).Should().BeFalse();
        File.Exists(otherFilePath).Should().BeTrue();
    }

    /// <summary>既定の一時ディレクトリ名を使うパスの管理対象を用意します。</summary>
    static TemporaryExcelFilePaths Arrange() => new(DirectoryName);

    /// <summary>管理対象でパスを予約し、破棄時に削除できるファイルを作ります。</summary>
    static string ArrangeReservedFile(TemporaryExcelFilePaths paths)
    {
        var filePath = paths.Reserve();
        File.WriteAllText(filePath, string.Empty);
        return filePath;
    }
}
