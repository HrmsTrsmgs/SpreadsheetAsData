using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using FluentAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Microsoft.CSharp.RuntimeBinder;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

[Collection(nameof(CurrentDirectoryCollection))]
public class Workbookのテスト : IDisposable
{

    readonly Workbook tested;
    readonly TemporaryExcelFiles temporaryFiles = new();

    public const string コピーパス = @"TestData\Book1-Copy.xlsx";

    public Workbookのテスト()
    {
        if (!File.Exists(コピーパス))
        {
            File.Copy(@"TestData\Book1.xlsx", コピーパス);
        }
        tested = Workbook.Open(temporaryFiles.Copy("Book1.xlsx"));
    }

    public void Dispose()
    {
        tested.Close();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void Openはファイルを束縛します()
    {
        var tested = Workbook.Open(コピーパス);
        try
        {
            FluentActions.Invoking(
                () => File.Delete(コピーパス)
            ).Should().Throw<IOException>();
        }
        finally
        {
            tested.Close();
        }
    }

    [Fact]
    public void Open中は元ファイルへの他からの書き込みを禁止します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        using var tested = Workbook.Open(filePath);

        var action = () =>
        {
            using var stream = File.Open(filePath, FileMode.Open, FileAccess.Write, FileShare.ReadWrite);
        };

        action.Should().Throw<IOException>();
    }

    [Fact]
    public void Save後も元ファイルへの他からの書き込みを禁止します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        using var tested = Workbook.Open(filePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;
        tested.Save();

        var action = () =>
        {
            using var stream = File.Open(filePath, FileMode.Open, FileAccess.Write, FileShare.ReadWrite);
        };

        action.Should().Throw<IOException>();
    }

    [Fact]
    public void 同じファイルを二つのWorkbookで開いている間は保存できず片方を閉じれば保存できます()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        var originalBytes = File.ReadAllBytes(filePath);
        using var tested = Workbook.Open(filePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;

        using (var other = Workbook.Open(filePath))
        {
            var save = () => tested.Save();

            save.Should().Throw<IOException>();
            File.ReadAllBytes(filePath).Should().Equal(originalBytes);
        }

        tested.Save();
        using var saved = Workbook.Open(filePath);
        (saved.Sheets["いろいろなデータ"].Cell["A1"].Value as object).Should().Be(9.9);
    }

    [Fact]
    public void Saveは既存の読み取りハンドルを変更せず元ファイルを切り替えます()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        using var tested = Workbook.Open(filePath);
        using var reader = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var originalBytes = File.ReadAllBytes(filePath);

        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;
        tested.Save();

        reader.Position = 0;
        using var savedBefore = new MemoryStream();
        reader.CopyTo(savedBefore);
        savedBefore.ToArray().Should().Equal(originalBytes);
        File.ReadAllBytes(filePath).Should().NotEqual(originalBytes);
    }

    [Fact]
    public void Save失敗時は元ファイルと書き込み禁止を維持し原因を除けば再保存できます()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        var originalBytes = File.ReadAllBytes(filePath);
        using var tested = Workbook.Open(filePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;

        using (var reader = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var save = () => tested.Save();
            save.Should().Throw<IOException>();
        }

        File.ReadAllBytes(filePath).Should().Equal(originalBytes);

        var write = () =>
        {
            using var stream = File.Open(filePath, FileMode.Open, FileAccess.Write, FileShare.ReadWrite);
        };
        write.Should().Throw<IOException>();

        tested.Save();
        using var savedBook = Workbook.Open(filePath);
        (savedBook.Sheets["いろいろなデータ"].Cell["A1"].Value as object).Should().Be(9.9);
    }

    [Fact]
    public void OpenはMemoryStream上のブックを開きます()
    {
        using var stream = new MemoryStream(
            File.ReadAllBytes(@"TestData\Book1.xlsx"));
        using var tested = Workbook.Open(stream);

        tested.Sheets.Keys
            .Should().Equal("Sheet1", "Sheet2", "いろいろなデータ");
    }

    [Fact]
    public void Openは空ファイルを拒否し失敗後にファイルを解放します()
    {
        var filePath = temporaryFiles.Copy("空ファイル.xlsx");
        var tested = () =>
        {
            using var book = Workbook.Open(filePath);
        };

        tested.Should().Throw<Exception>();
        using var stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        stream.Length.Should().Be(0);
    }

    [Fact]
    public void Openは読み取り専用のStream上のブックを開きます()
    {
        using var stream = new MemoryStream(
            File.ReadAllBytes(@"TestData\文字列セル.xlsx"), writable: false);
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    [Fact]
    public void OpenはシークできないStream上のブックを開きます()
    {
        using var stream = new NonSeekableReadStream(
            File.OpenRead(@"TestData\文字列セル.xlsx"));
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    [Theory]
    [InlineData(1)]
    [InlineData(17)]
    public void OpenはStreamの現在位置をブックの先頭として読み込みます(int prefixLength)
    {
        using var stream = new MemoryStream(
            [.. new byte[prefixLength], .. File.ReadAllBytes(@"TestData\文字列セル.xlsx")]);
        stream.Position = prefixLength;
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Openは空のStreamで失敗しても呼び出し側のStreamを閉じません(bool seekable)
    {
        using var source = new MemoryStream();
        using Stream stream = seekable ? source : new NonSeekableReadStream(source);
        var tested = () =>
        {
            using var book = Workbook.Open(stream);
        };

        tested.Should().Throw<Exception>();
        stream.CanRead.Should().BeTrue();
        source.ToArray().Should().BeEmpty();
    }

    [Fact]
    public void Openは読み取り不可のStreamを内容を変更せず閉じずに拒否します()
    {
        var filePath = temporaryFiles.Copy("文字列セル.xlsx");
        var original = File.ReadAllBytes(filePath);

        using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Write))
        {
            var tested = () =>
            {
                using var book = Workbook.Open(stream);
            };

            tested.Should().Throw<Exception>();
            stream.CanWrite.Should().BeTrue();
        }

        File.ReadAllBytes(filePath).Should().Equal(original);
    }

    [Fact]
    public void Openは再圧縮でサイズが増えるブックも固定容量のMemoryStreamで開いて閉じられます()
    {
        using var stream = new MemoryStream(
            File.ReadAllBytes(@"TestData\再圧縮でサイズが増えるブック.xlsx"));

        var tested = () =>
        {
            using var book = Workbook.Open(stream);
        };

        tested.Should().NotThrow();
    }

    [Fact]
    public void OpenはFileStream上のブックを開きます()
    {
        using var stream = File.Open(
            temporaryFiles.Copy("Book1.xlsx"),
            FileMode.Open,
            FileAccess.ReadWrite);
        using var tested = Workbook.Open(stream);

        tested.Sheets.Keys
            .Should().Equal("Sheet1", "Sheet2", "いろいろなデータ");
    }

    [Fact]
    public void Openは検証指定を省略した場合不正なOOXMLも開きます()
    {
        var action = () =>
        {
            using var book = Workbook.Open(
                temporaryFiles.Copy("不正なOOXML.xlsx"));
        };

        action.Should().NotThrow();
    }

    [Fact]
    public void Openは検証しない場合不正なOOXMLも開きます()
    {
        var action = () =>
        {
            using var book = Workbook.Open(
                temporaryFiles.Copy("不正なOOXML.xlsx"),
                validate: false);
        };

        action.Should().NotThrow();
    }

    [Fact]
    public void Openは検証する場合正常なOOXMLを開きます()
    {
        var action = () =>
        {
            using var book = Workbook.Open(
                temporaryFiles.Copy("文字列セル.xlsx"),
                validate: true);
        };

        action.Should().NotThrow();
    }

    [Fact]
    public void Openは不正なOOXMLの検証で失敗するとファイルの束縛を解除します()
    {
        var filePath = temporaryFiles.Copy("不正なOOXML.xlsx");
        var action = () =>
        {
            using var book = Workbook.Open(
                filePath,
                validate: true);
        };

        action.Should().Throw<InvalidDataException>();
        FluentActions.Invoking(() => File.Delete(filePath)).Should().NotThrow();
    }

    [Fact]
    public void Disposeは呼び出し側から渡されたStreamを閉じません()
    {
        using var stream = new MemoryStream(
            File.ReadAllBytes(@"TestData\Book1.xlsx"));
        var tested = Workbook.Open(stream);

        tested.Dispose();

        stream.CanRead.Should().BeTrue();
        stream.CanWrite.Should().BeTrue();
    }

    [Fact]
    public void Stream版でも定義名からオブジェクトを読み込みます()
    {
        using var stream = new MemoryStream(
            File.ReadAllBytes(@"TestData\定義名.xlsx"));
        using var tested = Workbook.Open(stream);

        tested.Read<WorkbookData>()
            .Should().BeEquivalentTo(
                new WorkbookData
                {
                    CustomerName = "山田太郎"
                });
    }

    [Fact]
    public void Stream版のSaveAsは元のStreamを変更せず別ファイルへ保存します()
    {
        var original = File.ReadAllBytes(@"TestData\定義名.xlsx");
        using var stream = new MemoryStream([.. original]);
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(stream))
        {
            tested.Replace(
                new WorkbookData
                {
                    CustomerName = "佐藤花子"
                });
            tested.SaveAs(savedPath);
            stream.ToArray().Should().Equal(original);

            using var savedBook = Workbook.Open(savedPath);

            (savedBook.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
        }

        stream.ToArray().Should().Equal(original);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsは書き込み不可のStreamからも元データを変更せず編集結果を保存します(bool seekable)
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var source = new MemoryStream([.. original], writable: false);
        using Stream stream = seekable ? source : new NonSeekableReadStream(source);
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(stream))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(savedPath);

            using var savedBook = Workbook.Open(savedPath);

            (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
            source.ToArray().Should().Equal(original);
        }

        source.ToArray().Should().Equal(original);
        stream.CanRead.Should().BeTrue();
    }

    [Fact]
    public void SaveAsは途中位置から開いたStreamの前置データと元ブックを変更せず編集結果を保存します()
    {
        byte[] prefix = [1, 2, 3, 4];
        byte[] original = [.. prefix, .. File.ReadAllBytes(@"TestData\文字列セル.xlsx")];
        using var stream = new MemoryStream([.. original]);
        stream.Position = prefix.Length;
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(stream))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(savedPath);

            using var savedBook = Workbook.Open(savedPath);

            (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
            stream.ToArray().Should().Equal(original);
        }

        stream.ToArray().Should().Equal(original);
        stream.CanRead.Should().BeTrue();
    }

    [Fact]
    public void SaveAs後に編集して再びSaveAsすると各保存時点の内容を別々に保持します()
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var stream = new MemoryStream([.. original]);
        var firstPath = temporaryFiles.NewFilePath();
        var secondPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(stream))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "一回目";
            tested.SaveAs(firstPath);
            tested.Sheets["Sheet1"].Cell["A1"].Value = "二回目";
            tested.SaveAs(secondPath);
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存しない変更";
        }

        using var first = Workbook.Open(firstPath);
        using var second = Workbook.Open(secondPath);

        (first.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("一回目");
        (second.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("二回目");
        stream.ToArray().Should().Equal(original);
    }

    [Fact]
    public void SaveAsが保存先を開けず失敗しても元Streamと編集内容を保持して再保存できます()
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var stream = new MemoryStream([.. original]);
        var blockedPath = temporaryFiles.NewFilePath();
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(stream))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";

            using (var blockedFile = File.Create(blockedPath))
            {
                var action = () => tested.SaveAs(blockedPath);

                action.Should().Throw<IOException>();
            }

            stream.CanRead.Should().BeTrue();
            stream.ToArray().Should().Equal(original);
            tested.SaveAs(savedPath);

            using var saved = Workbook.Open(savedPath);

            (saved.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
        }

        stream.ToArray().Should().Equal(original);
        stream.CanRead.Should().BeTrue();
    }

    [Fact]
    public void SaveAsはシリアライズに失敗しても既存の保存先を変更しません()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.Copy("Book1.xlsx");
        var originalBytes = File.ReadAllBytes(savedPath);
        using var tested = Workbook.Open(sourcePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = "invalid\u0001text";

        var save = () => tested.SaveAs(savedPath);

        save.Should().Throw<Exception>();
        File.ReadAllBytes(savedPath).Should().Equal(originalBytes);
    }

    [Fact]
    public void SaveAsは書き出し中に失敗しても新しい保存先を残しません()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.NewFilePath();
        using var tested = Workbook.Open(sourcePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = "invalid\u0001text";

        var save = () => tested.SaveAs(savedPath);

        save.Should().Throw<Exception>();
        File.Exists(savedPath).Should().BeFalse();
    }

    [Fact]
    public void DisposeはSaveしていない変更を元のStreamへ書き込みません()
    {
        var original = File.ReadAllBytes(@"TestData\定義名.xlsx");
        using var stream = new MemoryStream([.. original]);

        using (var tested = Workbook.Open(stream))
        {
            tested.Cell["CustomerName"].Value = "保存しない変更";
        }

        stream.ToArray().Should().Equal(original);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Stream版のSaveは拡張可否によらず元のStreamを変更せずに拒否します(bool expandable)
    {
        var original = File.ReadAllBytes(@"TestData\定義名.xlsx");
        using var stream = expandable
            ? new MemoryStream()
            : new MemoryStream(new byte[original.Length]);
        stream.Write(original);
        stream.Position = 0;

        using (var tested = Workbook.Open(stream))
        {
            tested.Cell["CustomerName"].Value = "佐藤花子";
            var action = () => tested.Save();

            action.Should().Throw<NotSupportedException>();
            stream.ToArray().Should().Equal(original);
        }

        stream.ToArray().Should().Equal(original);
    }

    [Fact]
    public void Closeはファイルの束縛を解除します()
    {
        var tested = Workbook.Open(コピーパス);

        tested.Close();
        FluentActions.Invoking(
            () => File.Delete(コピーパス)
        ).Should().NotThrow();
    }

    [Fact]
    public void Disposeはファイルの束縛を解除します()
    {
        using (var tested = Workbook.Open(コピーパス))
        {
        }
        FluentActions.Invoking(
            () => File.Delete(コピーパス)
        ).Should().NotThrow();
    }

    [Fact]
    public void Sheetsでシートが取得できます()
    {
        tested.Sheets.Count.Should().Be(3);
    }

    [Fact]
    public void Sheetsはブック要素がない場合InvalidDataExceptionを投げます()
    {
        using var tested = Workbook.Open(@"TestData\ブック要素省略.xlsx");

        FluentActions.Invoking(() => tested.Sheets["Sheet1"])
            .Should().Throw<InvalidDataException>();
    }

    [Fact]
    public void Sheetsに数字を指定してシートが取得できます()
    {
        tested.Sheets[0].Name.Should().Be("Sheet1");
    }

    [Fact]
    public void Sheetsにシート名を指定してシートが取得できます()
    {
        tested.Sheets["Sheet1"].Name.Should().Be("Sheet1");
    }

    [Fact]
    public void インデクサに数字を指定してシートが取得できます()
    {
        tested[0].Name.Should().Be("Sheet1");
    }

    [Fact]
    public void インデクサにシート名を指定してシートが取得できます()
    {
        tested["Sheet1"].Name.Should().Be("Sheet1");
    }

    [Fact]
    public void ReadTableは存在しないテーブル名を指定した場合に失敗します()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        var action = () =>
        {
            _ = tested.ReadTable<TestMappedRow>("missing")
                .ToArray();
        };

        action
            .Should().Throw<KeyNotFoundException>();
    }

    [Fact]
    public void Saveはブックを閉じる前に元ファイルへ変更を反映します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        using var tested = Workbook.Open(filePath);
        tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
        tested.Save();

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object)
            .Should().Be(9.9);
    }

    [Fact]
    public void Saveは相対パスで開いた後に作業ディレクトリを変更しても元ファイルだけを更新します()
    {
        var originalDirectory = Environment.CurrentDirectory;
        var temporaryDirectory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        var openedDirectory = Directory.CreateDirectory(Path.Combine(temporaryDirectory, "opened")).FullName;
        var changedDirectory = Directory.CreateDirectory(Path.Combine(temporaryDirectory, "changed")).FullName;
        var openedFilePath = Path.Combine(openedDirectory, "Book1.xlsx");
        var otherFilePath = Path.Combine(changedDirectory, "Book1.xlsx");

        try
        {
            File.Copy(@"TestData\Book1.xlsx", openedFilePath);
            File.Copy(@"TestData\Book1.xlsx", otherFilePath);
            Environment.CurrentDirectory = openedDirectory;

            using (var tested = Workbook.Open("Book1.xlsx"))
            {
                tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
                Environment.CurrentDirectory = changedDirectory;
                tested.Save();
            }

            using var savedBook = Workbook.Open(openedFilePath);
            using var otherBook = Workbook.Open(otherFilePath);

            (savedBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object).Should().Be(9.9);
            (otherBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object).Should().Be(1.1);
        }
        finally
        {
            Environment.CurrentDirectory = originalDirectory;
            Directory.Delete(temporaryDirectory, recursive: true);
        }
    }

    [Fact]
    public void SaveはDispose後に呼び出すとファイルを再束縛せずに失敗します()
    {
        var filePath = temporaryFiles.Copy("Book1.xlsx");
        using var tested = Workbook.Open(filePath);
        tested.Dispose();

        var action = () => tested.Save();

        action.Should().Throw<ObjectDisposedException>();
        FluentActions.Invoking(() => File.Delete(filePath)).Should().NotThrow();
    }

    [Fact]
    public void SaveAsはDispose後に呼び出すと保存先を変更せずに失敗します()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.Copy("Book1.xlsx");
        var originalBytes = File.ReadAllBytes(savedPath);
        using var tested = Workbook.Open(sourcePath);
        tested.Dispose();

        var action = () => tested.SaveAs(savedPath);

        action.Should().Throw<ObjectDisposedException>();
        File.ReadAllBytes(savedPath).Should().Equal(originalBytes);
    }

    [Fact]
    public void SaveAsは変更したセル値を別ファイルへ保存します()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(sourcePath))
        {
            tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
            tested.SaveAs(savedPath);
        }

        using var savedBook = Workbook.Open(savedPath);

        (savedBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object)
            .Should().Be(9.9);
    }

    [Fact]
    public void SaveAsは既存の読み取りハンドルを変更せず保存先を切り替えます()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.Copy("Book1.xlsx");
        var originalBytes = File.ReadAllBytes(savedPath);
        using var reader = File.Open(savedPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var tested = Workbook.Open(sourcePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;

        tested.SaveAs(savedPath);

        reader.Position = 0;
        using var savedBefore = new MemoryStream();
        reader.CopyTo(savedBefore);
        savedBefore.ToArray().Should().Equal(originalBytes);
        using var savedBook = Workbook.Open(savedPath);
        (savedBook.Sheets["いろいろなデータ"].Cell["A1"].Value as object).Should().Be(9.9);
    }

    [Fact]
    public void SaveAsは保存元ファイルを変更しません()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = temporaryFiles.NewFilePath();

        using (var tested = Workbook.Open(sourcePath))
        {
            tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
            tested.SaveAs(savedPath);
        }

        using var originalBook = Workbook.Open(sourcePath);

        (originalBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object)
            .Should().Be(1.1);
    }

    [Fact]
    public void SaveAsはWorkbookを閉じる前に変更したセル値を出力Streamへ保存します()
    {
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");
        using var destination = new MemoryStream();
        tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";

        tested.SaveAs(destination);
        destination.Position = 0;
        using var savedBook = Workbook.Open(destination);

        (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
    }

    [Fact]
    public void SaveAsは出力Streamの現在位置によらず先頭から文書を保存します()
    {
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");
        using var destination = new MemoryStream();
        destination.Write([1, 2, 3, 4]);
        tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";

        tested.SaveAs(destination);

        // xlsxのZIPヘッダーが、既存の4バイトより後ではなく先頭にあることを確認します。
        destination.ToArray().Take(4).Should().Equal([0x50, 0x4b, 0x03, 0x04]);
        destination.Position = 0;
        using var savedBook = Workbook.Open(destination);
        (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
    }

    [Fact]
    public void SaveAsは保存結果より長い出力Streamの古い末尾を残さず読み直せます()
    {
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");
        using var destination = new MemoryStream();
        tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
        tested.SaveAs(destination);
        var savedLength = destination.Length;
        destination.SetLength(savedLength + 1024);
        destination.Position = 0;

        tested.SaveAs(destination);

        destination.Length.Should().Be(savedLength);
        destination.Position = 0;
        using var savedBook = Workbook.Open(destination);
        (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
    }

    [Fact]
    public void SaveAsで別Streamへ保存しても元ファイルは変更しません()
    {
        var sourcePath = temporaryFiles.Copy("文字列セル.xlsx");
        var original = File.ReadAllBytes(sourcePath);
        using var destination = new MemoryStream();

        using (var tested = Workbook.Open(sourcePath))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(destination);

            File.ReadAllBytes(sourcePath).Should().Equal(original);
        }

        File.ReadAllBytes(sourcePath).Should().Equal(original);
    }

    [Fact]
    public void SaveAsで別Streamへ保存しても元Streamは変更しません()
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var source = new MemoryStream([.. original]);
        using var destination = new MemoryStream();

        using (var tested = Workbook.Open(source))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(destination);

            source.ToArray().Should().Equal(original);
        }

        source.ToArray().Should().Equal(original);
    }

    [Fact]
    public void SaveAsとWorkbookのDisposeは出力Streamを閉じません()
    {
        using var destination = new MemoryStream();

        using (var tested = Workbook.Open(@"TestData\文字列セル.xlsx"))
        {
            tested.SaveAs(destination);

            destination.CanRead.Should().BeTrue();
            destination.CanWrite.Should().BeTrue();
        }

        destination.CanRead.Should().BeTrue();
        destination.CanWrite.Should().BeTrue();
    }

    [Fact]
    public void SaveAsで異なるStreamへ保存すると各保存時点の内容を別々に保持します()
    {
        using var firstStream = new MemoryStream();
        using var secondStream = new MemoryStream();

        using (var tested = Workbook.Open(@"TestData\文字列セル.xlsx"))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "一回目";
            tested.SaveAs(firstStream);
            tested.Sheets["Sheet1"].Cell["A1"].Value = "二回目";
            tested.SaveAs(secondStream);
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存しない変更";
        }

        firstStream.Position = 0;
        secondStream.Position = 0;
        using var first = Workbook.Open(firstStream);
        using var second = Workbook.Open(secondStream);

        (first.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("一回目");
        (second.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("二回目");
    }

    [Fact]
    public void SaveAsはDispose後に呼び出すと出力Streamを変更せずに失敗します()
    {
        byte[] original = [1, 2, 3, 4];
        using var destination = new MemoryStream([.. original]);
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");
        tested.Dispose();

        var action = () => tested.SaveAs(destination);

        action.Should().Throw<ObjectDisposedException>();
        destination.ToArray().Should().Equal(original);
    }

    [Fact]
    public void SaveAsはStreamへの出力途中の失敗を通知し元ファイルを変更せず出力Streamを閉じません()
    {
        var sourcePath = temporaryFiles.Copy("文字列セル.xlsx");
        var original = File.ReadAllBytes(sourcePath);
        using var destination = new FailingWriteStream(bytesBeforeFailure: 128);

        using (var tested = Workbook.Open(sourcePath))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存できない文字列";

            var action = () => tested.SaveAs(destination);

            action.Should().Throw<IOException>();
            destination.WrittenByteCount.Should().Be(128);
            destination.CanWrite.Should().BeTrue();
            File.ReadAllBytes(sourcePath).Should().Equal(original);
        }

        destination.CanWrite.Should().BeTrue();
        File.ReadAllBytes(sourcePath).Should().Equal(original);
    }

    [Fact]
    public void SaveAsはStreamへの出力途中の失敗を通知し元Streamを変更せず出力Streamを閉じません()
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var source = new MemoryStream([.. original]);
        using var destination = new FailingWriteStream(bytesBeforeFailure: 128);

        using (var tested = Workbook.Open(source))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存できない文字列";

            var action = () => tested.SaveAs(destination);

            action.Should().Throw<IOException>();
            destination.WrittenByteCount.Should().Be(128);
            destination.CanWrite.Should().BeTrue();
            source.ToArray().Should().Equal(original);
        }

        destination.CanWrite.Should().BeTrue();
        source.ToArray().Should().Equal(original);
    }

    [Fact]
    public void SaveAsは入力と同じStreamへの保存を元の内容を変更せずに拒否します()
    {
        var original = File.ReadAllBytes(@"TestData\文字列セル.xlsx");
        using var source = new MemoryStream();
        source.Write(original);
        source.Position = 0;

        using (var tested = Workbook.Open(source))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存しない文字列";

            var action = () => tested.SaveAs(source);

            action.Should().Throw<NotSupportedException>();
            source.ToArray().Should().Equal(original);
        }

        source.ToArray().Should().Equal(original);
    }

    [Fact]
    public void SaveAsは書き込み不可の出力Streamを変更せずに拒否します()
    {
        byte[] original = [1, 2, 3, 4];
        using var destination = new MemoryStream([.. original], writable: false);
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");

        var action = () => tested.SaveAs(destination);

        action.Should().Throw<NotSupportedException>();
        destination.ToArray().Should().Equal(original);
    }

    [Fact]
    public void Readはプロパティ名と同じブックスコープの単一セル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        tested.Read<WorkbookData>()
            .Should().BeEquivalentTo(
                new WorkbookData
                {
                    CustomerName = "山田太郎"
                });
    }

    [Fact]
    public void Readは空白の単一セル定義名をstringプロパティの空文字列として読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Cell["CustomerName"].Value = null;

        tested.Read<WorkbookData>().CustomerName.Should().BeEmpty();
    }

    [Fact]
    public void Readは構造体のプロパティへ読み込んだ値を保持します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        tested.Read<StructWorkbookData>().CustomerName.Should().Be("山田太郎");
    }

    [Fact]
    public void Readはstaticプロパティを書き換えません()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        var original = StaticWorkbookData.CustomerName;
        try
        {
            tested.Read<StaticWorkbookData>();

            StaticWorkbookData.CustomerName.Should().Be(original);
        }
        finally
        {
            StaticWorkbookData.CustomerName = original;
        }
    }

    [Fact]
    public void Readは文字列セルをUri型のプロパティへ読み込めません()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        var action = () => tested.Read<UriWorkbookData>();

        action.Should().Throw<Exception>();
    }

    [Fact]
    public void ReadはSpreadsheetName属性で指定した定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        tested.Read<AttributedWorkbookData>()
            .Should().BeEquivalentTo(
                new AttributedWorkbookData
                {
                    Name = "山田太郎"
                });
    }

    [Fact]
    public void ReadはSpreadsheetName属性で指定したシートローカルの単一セル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Sheets["Sheet2"].Cell["cell_name"].Value = "シートローカル";

        tested.Read<SheetScopedWorkbookData>()
            .Value.Should().Be("シートローカル");
    }

    [Fact]
    public void Readは自動変換したプロパティ名と一致するシートローカル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Sheets["Sheet2"].Cell["cell_name"].Value = "シートローカル";

        tested.Read<ConventionWorkbookData>()
            .CellName.Should().Be("シートローカル");
    }

    [Fact]
    public void ReadはSpreadsheetName属性で指定した複数セル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        var expected = tested.Range["book_range"].Values
            .Select(it => it.ToArray())
            .ToArray();

        tested.Read<AttributedWorkbookRangeData>()
            .Values
            .Select(it => it.ToArray())
            .Should().BeEquivalentTo(
                expected,
                options => options.WithStrictOrdering());
    }

    [Fact]
    public void 二次元のプロパティは単一セルの定義名も一行一列の範囲として読み書きします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(new SingleCellRangeData { Values = [["一セル"]] });

        (tested.Cell["book_cell"].Value as object).Should().Be("一セル");
        tested.Read<SingleCellRangeData>().Values.Single().Single().Should().Be("一セル");
    }

    [Fact]
    public void Readはプロパティ名と同じExcelテーブルから行データを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        tested.Read<WorkbookTableData>()
            .型付き行マッピング
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    [Fact]
    public void Readはテーブルのnullableプロパティへ値と空白を読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");
        var rows = tested.Read<NullableWorkbookTableData>().空白数値マッピング.ToArray();

        rows.Select(it => it.数値).Should().Equal(0, null);
        rows.Select(it => it.小数).Should().Equal(1.5, null);
        rows.Select(it => it.真偽値).Should().Equal(false, null);
    }

    [Fact]
    public void Replaceはテーブルのnullableプロパティの値とnullを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        tested.Replace(
            new NullableWorkbookTableData
            {
                空白数値マッピング =
                [
                    new NullableTableRowData { 数値 = null, 小数 = null, 真偽値 = null },
                    new NullableTableRowData { 数値 = 10, 小数 = 2.5, 真偽値 = true }
                ]
            });

        var rows = tested.Tables["空白数値マッピング"].Rows.ToArray();
        rows.Select(it => it["数値"].Value as object)
            .Should().Equal(new BlankValue(), 10d);
        rows.Select(it => it["小数"].Value as object)
            .Should().Equal(new BlankValue(), 2.5);
        rows.Select(it => it["真偽値"].Value as object)
            .Should().Equal(new BlankValue(), true);
    }

    [Fact]
    public void ReadはSpreadsheetName属性で指定したExcelテーブルから行データを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        tested.Read<AttributedWorkbookTableData>()
            .OrderLines
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    [Fact]
    public void Replaceはプロパティ名と同じExcelテーブルへ行データを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        tested.Replace(
            new WorkbookTableData
            {
                型付き行マッピング =
                [
                    new TestMappedRow { IntegerValue = 4 },
                    new TestMappedRow { IntegerValue = 5 },
                    new TestMappedRow { IntegerValue = 6 }
                ]
            });

        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(4d, 5d, 6d);
    }

    [Fact]
    public void Replaceはテーブル欠落時にどの書き込み先も変更しません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => tested.Replace(new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        replace.Should().Throw<Exception>();
        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    [Fact]
    public void Replaceは列欠落時にどの書き込み先も変更しません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];
        IEnumerable<MissingColumnRow> otherRows = [new() { 存在しない列 = 5 }];

        var replace = () => tested.Replace(new { 型付き行マッピング = rows, 別テーブル列検証 = otherRows });

        var mappingFailure = replace.Should().ThrowExactly<TargetInvocationException>().Which
            .InnerException.Should().BeOfType<TableMappingException>().Which;
        mappingFailure.TableName.Should().Be("別テーブル列検証");
        mappingFailure.ColumnName.Should().Be("存在しない列");
        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    [Fact]
    public void Replaceは定義名欠落時にどの書き込み先も変更しません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => tested.Replace(
            new { 型付き行マッピング = rows, 存在しない定義名 = "新しい値" });

        replace.Should().Throw<Exception>();
        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    [Fact(Skip = "Workbook既定の欠落許容 01: テーブルの欠落を既定で許し、存在するテーブルを更新できるようになったら解除。")]
    public void Replaceは既定で欠落したテーブルを飛ばします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        tested.Replace(new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(4d, 2d, 3d);
    }

    [Fact(Skip = "Workbook既定の欠落許容 02: 列の欠落を既定で許し、同じテーブルの存在する列を更新できるようになったら解除。")]
    public void Replaceは既定で欠落した列を飛ばします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<PartiallyMappedRow> rows = [new() { 数値2 = 4, 存在しない列 = 5 }];

        tested.Replace(new { 型付き行マッピング = rows });

        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(4d, 2d, 3d);
    }

    [Fact(Skip = "Workbook既定の欠落許容 03: 定義名の欠落を既定で許し、存在する定義名を更新できるようになったら解除。")]
    public void Replaceは既定で欠落した定義名を飛ばします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(new { CustomerName = "佐藤花子", 存在しない定義名 = "書き込み先なし" });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact(Skip = "Replace欠落診断 01: テーブルを属性で指定した場合の診断が未実装。Excel上のテーブル名を例外で示せるようになったら解除。")]
    public void Replaceは欠落したテーブルを属性で指定したExcel名で報告します()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        var replace = () => tested.Replace(new MissingAttributedTableData
        {
            Rows = [new() { IntegerValue = 4 }]
        });

        replace.Should().Throw<Exception>().WithMessage("*missing_orders*");
    }

    [Fact(Skip = "Replace欠落診断 02: ブック定義名を属性で指定した場合の診断が未実装。Excel上の定義名を例外で示せるようになったら解除。")]
    public void Replaceは欠落したブック定義名を属性で指定したExcel名で報告します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        var replace = () => tested.Replace(new MissingWorkbookNameData { MissingValue = "更新" });

        replace.Should().Throw<Exception>().WithMessage("*not_found*");
    }

    [Fact(Skip = "Replace欠落診断 03: シートローカル定義名の診断が未実装。指定したスコープと定義名を例外で示せるようになったら解除。")]
    public void Replaceは欠落したシートローカル定義名をスコープ付きで報告します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        var replace = () => tested.Replace(new MissingLocalNameData { MissingValue = "更新" });

        var message = replace.Should().Throw<Exception>().Which.Message;
        message.Should().Contain("Sheet1").And.Contain("CustomerName");
    }

    [Fact(Skip = "Replace欠落診断 04: 定義名を指定するシートがない場合の診断が未実装。欠落したシート名を例外で示せるようになったら解除。")]
    public void Replaceはシートローカル定義名の所属シートがなければシート名を報告します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        var replace = () => tested.Replace(new MissingNameScopeData { MissingValue = "更新" });

        replace.Should().Throw<Exception>().WithMessage("*MissingSheet*");
    }

    [Fact(Skip = "Replace欠落診断 06: 自動名前対応で欠落したテーブルの診断は保留。対応先の名前が例外に含まれるようにする段階で解除。")]
    public void Replaceは自動名前対応で欠落したテーブルの名前を報告します()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => tested.Replace(new { 存在しないテーブル = rows });

        replace.Should().Throw<Exception>().WithMessage("*存在しないテーブル*");
    }

    [Fact(Skip = "Replace欠落診断 07: 自動名前対応で欠落した定義名の診断は保留。対応先の名前が例外に含まれるようにする段階で解除。")]
    public void Replaceは自動名前対応で欠落した定義名を報告します()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        var replace = () => tested.Replace(new { 存在しない定義名 = "新しい値" });

        replace.Should().Throw<Exception>().WithMessage("*存在しない定義名*");
    }

    [Fact(Skip = "Replace欠落許容 02: 書き込み先の欠落を許す指定が未実装。存在する列だけに書き込めるようになったら解除。")]
    public void Replaceは欠落を許したとき存在する列に書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<PartiallyMappedRow> rows = [new() { 数値2 = 4, 存在しない列 = 5 }];

        ReplaceAllowingMissingTargets(tested, new { 型付き行マッピング = rows });

        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(4d, 2d, 3d);
    }

    [Fact(Skip = "Replace欠落許容 03: 書き込み先の欠落を許す指定が未実装。欠落したブック定義名を飛ばせるようになったら解除。")]
    public void Replaceは欠落を許したとき存在しないブック定義名を飛ばします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        ReplaceAllowingMissingTargets(tested, new MissingWorkbookNameData
        {
            CustomerName = "佐藤花子",
            MissingValue = "書き込み先なし"
        });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact(Skip = "Replace欠落許容 04: 書き込み先の欠落を許す指定が未実装。スコープ内の欠落を同名の別スコープで補わずに飛ばせるようになったら解除。")]
    public void Replaceは欠落を許してもシートローカル定義名を別スコープの同名で代用しません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        ReplaceAllowingMissingTargets(tested, new MissingLocalNameData
        {
            CellName = "シートローカルの更新",
            MissingValue = "別スコープには書き込まない値"
        });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object).Should().Be("シートローカルの更新");
        (tested.Cell["CustomerName"].Value as object).Should().Be("山田太郎");
    }

    [Fact(Skip = "Replace欠落許容 05: 書き込み先の欠落を許す指定が未実装。対応プロパティのない既存列を保持できるようになったら解除。")]
    public void Replaceは欠落を許してもデータにない既存列を保持します()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<PartiallyMappedRow> rows = [new() { 数値2 = 4, 存在しない列 = 5 }];

        ReplaceAllowingMissingTargets(tested, new { 型付き行マッピング = rows });

        (tested.Tables["型付き行マッピング"].Rows.First()["文字列"].Value as object)
            .Should().Be("さしすせそ");
    }

    [Fact(Skip = "Replace欠落許容 06: 書き込み先の欠落を許す指定が未実装。データに対応しないテーブルを保持できるようになったら解除。")]
    public void Replaceは欠落を許してもデータにない既存テーブルを保持します()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        ReplaceAllowingMissingTargets(tested, new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        tested.Tables["別テーブル列検証"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    [Fact(Skip = "Replace欠落許容 07: 書き込み先の欠落を許す指定が未実装。テーブルに対応するデータを同名の定義名へ誤って書き込まないことを検証できるようになったら解除。")]
    public void Replaceは欠落を許しても定義名を書き込み対象のテーブルとして扱いません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => ReplaceAllowingMissingTargets(tested, new { CustomerName = rows });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    [Fact(Skip = "Replace欠落許容 08: 書き込み先の欠落を許す指定が未実装。定義名に対応するデータと同名のテーブルを誤って選ばないことを検証できるようになったら解除。")]
    public void Replaceは欠落を許してもテーブルを定義名として扱いません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        var replace = () => ReplaceAllowingMissingTargets(tested, new { 型付き行マッピング = "定義名に書き込む値" });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    [Fact(Skip = "Replace欠落許容 11: 書き込み先の欠落を許す指定が未実装。定義名の所属シートがない場合にその書き込み先を飛ばせるようになったら解除。")]
    public void Replaceは欠落を許したとき所属シートが存在しない定義名を飛ばします()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        ReplaceAllowingMissingTargets(tested, new MissingNameScopeData
        {
            CustomerName = "佐藤花子",
            MissingValue = "存在しないシートには書き込まない値"
        });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact(Skip = "Replace欠落許容 12: 書き込み先の欠落を許す指定が未実装。複数のテーブルが同じプロパティに対応するときにエラーを返せるようになったら解除。")]
    public void Replaceは欠落を許しても複数のテーブルが対応する場合は失敗します()
    {
        var filePath = temporaryFiles.Copy("テーブル.xlsx");
        RenameTables(filePath, ("型付き行マッピング", "replacement_rows"), ("別テーブル列検証", "ReplacementRows"));
        using var tested = Workbook.Open(filePath);
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => ReplaceAllowingMissingTargets(tested, new { ReplacementRows = rows });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    /// <summary>
    /// 既存の列構成とデータを保ったまま、コピー内に指定した名前のテーブルを用意します。
    /// </summary>
    static void RenameTables(string filePath, params (string Original, string Replacement)[] names)
    {
        using var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filePath, true);
        var workbookPart = document.WorkbookPart ?? throw new InvalidDataException();
        var tables =
            from sheet in workbookPart.WorksheetParts
            from part in sheet.TableDefinitionParts
            select part.Table;

        foreach (var (original, replacement) in names)
        {
            var table = tables.Single(it => it.Name?.Value == original);
            table.Name = replacement;
            table.DisplayName = replacement;
        }
    }

    /// <summary>
    /// 通常のWorkbookで欠落許容を指定する公開APIが決まるまで、Skipテストで仮の呼び出しを表します。
    /// </summary>
    static void ReplaceAllowingMissingTargets<T>(Workbook book, T data)
    {
        dynamic receiver = book;
        receiver.Replace(data, allowMissingTargets: true);
    }

    [Fact]
    public void ReplaceはSpreadsheetName属性で指定したExcelテーブルへ行データを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("テーブル.xlsx"));

        tested.Replace(
            new AttributedWorkbookTableData
            {
                OrderLines =
                [
                    new TestMappedRow { IntegerValue = 4 },
                    new TestMappedRow { IntegerValue = 5 },
                    new TestMappedRow { IntegerValue = 6 }
                ]
            });

        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(4d, 5d, 6d);
    }

    [Fact]
    public void Replaceはプロパティ名と同じブックスコープの単一セル定義名へオブジェクトを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(
            new WorkbookData
            {
                CustomerName = "佐藤花子"
            });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact]
    public void ReplaceはSpreadsheetName属性で指定した定義名へオブジェクトを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(
            new AttributedWorkbookData
            {
                Name = "佐藤花子"
            });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact]
    public void Replaceはstaticプロパティをセルへ書き込みません()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(new StaticWorkbookData());

        (tested.Cell["CustomerName"].Value as object).Should().Be("山田太郎");
    }

    [Fact]
    public void Replaceは書き込み専用プロパティを無視して読み取り可能なプロパティを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(new WriteOnlyWorkbookData { Name = "佐藤花子" });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    [Fact]
    public void ReplaceはSpreadsheetName属性で指定したシートローカルの単一セル定義名へオブジェクトを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(
            new SheetScopedWorkbookData
            {
                Value = "シートローカル"
            });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object)
            .Should().Be("シートローカル");
    }

    [Fact]
    public void Replaceは自動変換したプロパティ名と一致するシートローカル定義名へオブジェクトを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));

        tested.Replace(
            new ConventionWorkbookData
            {
                CellName = "シートローカル"
            });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object)
            .Should().Be("シートローカル");
    }

    [Fact]
    public void ReplaceはSpreadsheetName属性で指定した複数セル定義名へオブジェクトを書き込みます()
    {
        using var tested = Workbook.Open(temporaryFiles.Copy("定義名.xlsx"));
        IEnumerable<IEnumerable<object?>> replacement =
        [
            ["a", "b"],
            ["c", "d"],
            ["e", "f"],
            ["g", "h"],
            ["i", "j"]
        ];

        tested.Replace(
            new AttributedWorkbookRangeData
            {
                Values = replacement
            });

        tested.Range["book_range"].Values
            .Should().BeEquivalentTo(
                replacement,
                options => options.WithStrictOrdering());
    }

    [Fact]
    public void DefinedNamesはブック内の定義名を列挙します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        tested.DefinedNames
            .Select(it => it.Name)
            .Should().Equal(
                "A1",
                "book_cell",
                "book_range",
                "cell_name",
                "range_name",
                "CustomerName");
    }

    [Fact]
    public void DefinedNameはブックスコープではWorksheetを返しません()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");

        var tested =
            (
                from definedName in book.DefinedNames
                where definedName.Name == "book_cell"
                select definedName
            ).Single();

        tested.Worksheet.Should().BeNull();
        tested.Range.Should().BeSameAs(book.Range["book_cell"]);
    }

    [Fact]
    public void DefinedNameはワークシートスコープではWorksheetを返します()
    {
        using var book = Workbook.Open(@"TestData\定義名.xlsx");
        var sheet2 = book.Sheets["Sheet2"];

        var tested =
            (
                from definedName in book.DefinedNames
                where definedName.Name == "cell_name"
                select definedName
            ).Single();

        tested.Worksheet.Should().BeSameAs(sheet2);
        tested.Range.Should().BeSameAs(sheet2.Range["cell_name"]);
    }

    public sealed class WorkbookData
    {
        public string CustomerName { get; set; } = "";
    }

    public sealed class AttributedWorkbookData
    {
        [SpreadsheetName("CustomerName")]
        public string Name { get; set; } = "";
    }

    public struct StructWorkbookData
    {
        public string CustomerName { get; set; }
    }

    public sealed class StaticWorkbookData
    {
        public static string CustomerName { get; set; } = "静的な値";
    }

    public sealed class UriWorkbookData
    {
        public Uri? CustomerName { get; set; }
    }

    public sealed class WriteOnlyWorkbookData
    {
        [SuppressMessage("Performance", "CA1822", Justification = "インスタンスの書き込み専用プロパティを検証するため。")]
        public string CustomerName { set => throw new InvalidOperationException(); }

        [SpreadsheetName("CustomerName")]
        public string Name { get; set; } = "";
    }

    public sealed class AttributedWorkbookRangeData
    {
        [SpreadsheetName("book_range")]
        public IEnumerable<IEnumerable<object?>> Values { get; set; } = [];
    }

    public sealed class SingleCellRangeData
    {
        [SpreadsheetName("book_cell")]
        public IEnumerable<IEnumerable<object?>> Values { get; set; } = [];
    }

    public sealed class SheetScopedWorkbookData
    {
        [SpreadsheetName("cell_name", WorksheetName = "Sheet2")]
        public string Value { get; set; } = "";
    }

    public sealed class ConventionWorkbookData
    {
        public string CellName { get; set; } = "";
    }

    public sealed class MissingAttributedTableData
    {
        [SpreadsheetName("missing_orders")]
        public IEnumerable<TestMappedRow> Rows { get; set; } = [];
    }

    public sealed class MissingWorkbookNameData
    {
        public string CustomerName { get; set; } = "";

        [SpreadsheetName("not_found")]
        public string MissingValue { get; set; } = "";
    }

    public sealed class MissingLocalNameData
    {
        [SpreadsheetName("cell_name", WorksheetName = "Sheet2")]
        public string CellName { get; set; } = "";

        [SpreadsheetName("CustomerName", WorksheetName = "Sheet1")]
        public string MissingValue { get; set; } = "";
    }

    public sealed class MissingNameScopeData
    {
        public string CustomerName { get; set; } = "";

        [SpreadsheetName("cell_name", WorksheetName = "MissingSheet")]
        public string MissingValue { get; set; } = "";
    }

    public sealed class PartiallyMappedRow
    {
        public int 数値2 { get; set; }

        public int 存在しない列 { get; set; }
    }

    public sealed class MissingColumnRow
    {
        public int 存在しない列 { get; set; }
    }

    public sealed class WorkbookTableData
    {
        public IEnumerable<TestMappedRow> 型付き行マッピング { get; set; } = [];
    }

    public sealed class NullableWorkbookTableData
    {
        public IEnumerable<NullableTableRowData> 空白数値マッピング { get; set; } = [];
    }

    public sealed class NullableTableRowData
    {
        public int? 数値 { get; set; }
        public double? 小数 { get; set; }
        public bool? 真偽値 { get; set; }
    }

    public sealed class AttributedWorkbookTableData
    {
        [SpreadsheetName("型付き行マッピング")]
        public IEnumerable<TestMappedRow> OrderLines { get; set; } = [];
    }

}
