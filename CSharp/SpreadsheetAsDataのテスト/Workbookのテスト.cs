using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using AwesomeAssertions;
using Marimo.SpreadsheetAsData;
using Marimo.SpreadsheetAsData.Test.テスト補助;
using Microsoft.CSharp.RuntimeBinder;
using Xunit;

namespace Marimo.SpreadsheetAsData.Test;

/// <summary>ブックを開いてから閉じるまでの所有権・保存・ロックと、ブック単位のデータの読み書きを検証します。</summary>
[Collection(nameof(CurrentDirectoryCollection))]
public class Workbookのテスト : IDisposable
{

    /// <summary>元のテストデータを変更せず、書き込みや保存を確認するための作業ファイルを管理します。</summary>
    readonly TemporaryExcelFiles temporaryFiles = new();

    /// <summary>このテストでファイルロックの取得と解放を確認するコピーのパスです。</summary>
    string? fileLockPath;

    /// <summary>ファイルロックの確認で最初に使うときだけ、一時コピーを作ります。</summary>
    string FileLockPath => fileLockPath ??= temporaryFiles.Copy("Book1.xlsx");

    /// <summary>シートを読み取るテストでだけ保持する既定のブックです。</summary>
    Workbook? defaultBook;

    /// <summary>3シートを持つ既定のブックを必要になったときに開きます。</summary>
    Workbook DefaultBook => defaultBook ??= Workbook.Open(@"TestData\Book1.xlsx");

    /// <summary>ブックを閉じ、テストで使った一時ファイルを削除します。</summary>
    public void Dispose()
    {
        defaultBook?.Dispose();
        temporaryFiles.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <summary>Openはファイルを束縛します。</summary>
    [Fact]
    public void Openはファイルを束縛します()
    {
        var tested = Workbook.Open(FileLockPath);
        try
        {
            FluentActions.Invoking(
                () => File.Delete(FileLockPath)
            ).Should().Throw<IOException>();
        }
        finally
        {
            tested.Close();
        }
    }

    /// <summary>Open中は元ファイルへの他からの書き込みを禁止します。</summary>
    [Fact]
    public void Open中は元ファイルへの他からの書き込みを禁止します()
    {
        using var tested = Workbook.Open(FileLockPath);

        FluentActions.Invoking(() => TryOpenForWriting(FileLockPath)).Should().Throw<IOException>();
    }

    /// <summary>Save後も元ファイルへの他からの書き込みを禁止します。</summary>
    [Fact]
    public void Save後も元ファイルへの他からの書き込みを禁止します()
    {
        using var tested = ArrangeEditableBook(out var filePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;
        tested.Save();

        FluentActions.Invoking(() => TryOpenForWriting(filePath)).Should().Throw<IOException>();
    }

    /// <summary>同じファイルを二つのWorkbookで開いている間は保存できず片方を閉じれば保存できます。</summary>
    [Fact]
    public void 同じファイルを二つのWorkbookで開いている間は保存できず片方を閉じれば保存できます()
    {
        using var tested = ArrangeEditableBookWithOriginalBytes(out var filePath, out var originalBytes);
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

    /// <summary>Saveは既存の読み取りハンドルを変更せず元ファイルを切り替えます。</summary>
    [Fact]
    public void Saveは既存の読み取りハンドルを変更せず元ファイルを切り替えます()
    {
        using var tested = ArrangeEditableBook(out var filePath);
        using var reader = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var originalBytes = File.ReadAllBytes(filePath);

        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;
        tested.Save();

        ReadFromBeginning(reader).Should().Equal(originalBytes);
        File.ReadAllBytes(filePath).Should().NotEqual(originalBytes);
    }

    /// <summary>Save失敗時は元ファイルと書き込み禁止を維持し原因を除けば再保存できます。</summary>
    [Fact]
    public void Save失敗時は元ファイルと書き込み禁止を維持し原因を除けば再保存できます()
    {
        using var tested = ArrangeEditableBookWithOriginalBytes(out var filePath, out var originalBytes);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;

        using (var reader = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var save = () => tested.Save();
            save.Should().Throw<IOException>();
        }

        File.ReadAllBytes(filePath).Should().Equal(originalBytes);

        FluentActions.Invoking(() => TryOpenForWriting(filePath)).Should().Throw<IOException>();

        tested.Save();
        using var savedBook = Workbook.Open(filePath);
        (savedBook.Sheets["いろいろなデータ"].Cell["A1"].Value as object).Should().Be(9.9);
    }

    /// <summary>外部からの書き込み操作に必要なファイルハンドルを開き、閉じます。</summary>
    /// <param name="filePath">書き込みを試すファイルのパス。</param>
    static void TryOpenForWriting(string filePath)
    {
        using var stream = File.Open(filePath, FileMode.Open, FileAccess.Write, FileShare.ReadWrite);
    }

    /// <summary>すでに開いているハンドルを先頭に戻し、ファイルの内容を読み取ります。</summary>
    /// <param name="reader">保存操作の前に開いた読み取りストリーム。</param>
    /// <returns>そのハンドルから読み取れる内容。</returns>
    static byte[] ReadFromBeginning(Stream reader)
    {
        reader.Position = 0;
        using var contents = new MemoryStream();
        reader.CopyTo(contents);
        return contents.ToArray();
    }

    /// <summary>OpenはMemoryStream上のブックを開きます。</summary>
    [Fact]
    public void OpenはMemoryStream上のブックを開きます()
    {
        using var stream = ArrangeInputStream();
        using var tested = Workbook.Open(stream);

        tested.Sheets.Keys
            .Should().Equal("Sheet1", "Sheet2", "いろいろなデータ");
    }

    /// <summary>Openは空ファイルを拒否し失敗後にファイルを解放します。</summary>
    [Fact]
    public void Openは空ファイルを拒否し失敗後にファイルを解放します()
    {
        var filePath = temporaryFiles.Copy("空ファイル.xlsx");
        AssertOpenFails(() => Workbook.Open(filePath));
        using var stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        stream.Length.Should().Be(0);
    }

    /// <summary>Openは読み取り専用のStream上のブックを開きます。</summary>
    [Fact]
    public void Openは読み取り専用のStream上のブックを開きます()
    {
        using var stream = ArrangeInputStream("文字列セル.xlsx", writable: false);
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    /// <summary>OpenはシークできないStream上のブックを開きます。</summary>
    [Fact]
    public void OpenはシークできないStream上のブックを開きます()
    {
        using var stream = ArrangeForOpenはシークできないStream上のブックを開きます();
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    /// <summary>既知の文字列セルを含むファイルを、シークできない読み取りストリームとして開きます。</summary>
    static NonSeekableReadStream ArrangeForOpenはシークできないStream上のブックを開きます() =>
        new(File.OpenRead(@"TestData\文字列セル.xlsx"));

    /// <summary>OpenはStreamの現在位置をブックの先頭として読み込みます。</summary>
    /// <param name="prefixLength">ブックのバイト列の前に付けるデータのバイト数。</param>
    [Theory]
    [InlineData(1)]
    [InlineData(17)]
    public void OpenはStreamの現在位置をブックの先頭として読み込みます(int prefixLength)
    {
        using var stream = ArrangePositionedInputStream(new byte[prefixLength], out _);
        using var tested = Workbook.Open(stream);

        (tested.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("直接文字列");
    }

    /// <summary>Openは空のStreamで失敗しても呼び出し側のStreamを閉じません。</summary>
    /// <param name="seekable">入力ストリームでシークが可能かどうか。</param>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Openは空のStreamで失敗しても呼び出し側のStreamを閉じません(bool seekable)
    {
        using var source = new MemoryStream();
        using Stream stream = seekable ? source : new NonSeekableReadStream(source);
        AssertOpenFails(() => Workbook.Open(stream));
        stream.CanRead.Should().BeTrue();
        source.ToArray().Should().BeEmpty();
    }

    /// <summary>Openは読み取り不可のStreamを内容を変更せず閉じずに拒否します。</summary>
    [Fact]
    public void Openは読み取り不可のStreamを内容を変更せず閉じずに拒否します()
    {
        var filePath = ArrangeCopyWithOriginalBytes(out var original, "文字列セル.xlsx");

        using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Write))
        {
            AssertOpenFails(() => Workbook.Open(stream));
            stream.CanWrite.Should().BeTrue();
        }

        File.ReadAllBytes(filePath).Should().Equal(original);
    }

    /// <summary>Openによる失敗だけを検証し、開けてしまった場合は検証後に閉じます。</summary>
    static void AssertOpenFails(Func<Workbook> open)
    {
        Workbook? opened = null;
        Action attempt = () => opened = open();

        try
        {
            attempt.Should().Throw<Exception>();
        }
        finally
        {
            opened?.Dispose();
        }
    }

    /// <summary>Openは再圧縮でサイズが増えるブックも固定容量のMemoryStreamで開いて閉じられます。</summary>
    [Fact]
    public void Openは再圧縮でサイズが増えるブックも固定容量のMemoryStreamで開いて閉じられます()
    {
        using var stream = ArrangeInputStream("再圧縮でサイズが増えるブック.xlsx");

        var tested =
            () =>
            {
                using var book = Workbook.Open(stream);
            };

        tested.Should().NotThrow();
    }

    /// <summary>OpenはFileStream上のブックを開きます。</summary>
    [Fact]
    public void OpenはFileStream上のブックを開きます()
    {
        using var stream = ArrangeForOpenはFileStream上のブックを開きます();
        using var tested = Workbook.Open(stream);

        tested.Sheets.Keys
            .Should().Equal("Sheet1", "Sheet2", "いろいろなデータ");
    }

    /// <summary>既定のExcelファイルを一時コピーし、読み書き可能なファイルストリームを用意します。</summary>
    FileStream ArrangeForOpenはFileStream上のブックを開きます() =>
        File.Open(temporaryFiles.Copy("Book1.xlsx"), FileMode.Open, FileAccess.ReadWrite);

    /// <summary>Openは検証指定を省略した場合不正なOOXMLも開きます。</summary>
    [Fact]
    public void Openは検証指定を省略した場合不正なOOXMLも開きます()
    {
        var filePath = temporaryFiles.Copy("不正なOOXML.xlsx");

        var action =
            () =>
            {
                using var book = Workbook.Open(filePath);
            };

        action.Should().NotThrow();
    }

    /// <summary>Openは検証しない場合不正なOOXMLも開きます。</summary>
    [Fact]
    public void Openは検証しない場合不正なOOXMLも開きます()
    {
        var filePath = temporaryFiles.Copy("不正なOOXML.xlsx");

        var action =
            () =>
            {
                using var book = Workbook.Open(filePath, validate: false);
            };

        action.Should().NotThrow();
    }

    /// <summary>Openは検証する場合正常なOOXMLを開きます。</summary>
    [Fact]
    public void Openは検証する場合正常なOOXMLを開きます()
    {
        var filePath = temporaryFiles.Copy("文字列セル.xlsx");

        var action =
            () =>
            {
                using var book = Workbook.Open(filePath, validate: true);
            };

        action.Should().NotThrow();
    }

    /// <summary>Openは不正なOOXMLの検証で失敗するとファイルの束縛を解除します。</summary>
    [Fact]
    public void Openは不正なOOXMLの検証で失敗するとファイルの束縛を解除します()
    {
        var filePath = temporaryFiles.Copy("不正なOOXML.xlsx");
        var action =
            () =>
            {
                using var book =
                    Workbook.Open(
                        filePath,
                        validate: true);
            };

        action.Should().Throw<InvalidDataException>();
        FluentActions.Invoking(() => File.Delete(filePath)).Should().NotThrow();
    }

    /// <summary>Disposeは呼び出し側から渡されたStreamを閉じません。</summary>
    [Fact]
    public void Disposeは呼び出し側から渡されたStreamを閉じません()
    {
        using var stream = ArrangeInputStream();
        var tested = Workbook.Open(stream);

        tested.Dispose();

        stream.CanRead.Should().BeTrue();
        stream.CanWrite.Should().BeTrue();
    }

    /// <summary>Stream版でも定義名からオブジェクトを読み込みます。</summary>
    [Fact]
    public void Stream版でも定義名からオブジェクトを読み込みます()
    {
        using var stream = ArrangeInputStream("定義名.xlsx");
        using var tested = Workbook.Open(stream);

        tested.Read<WorkbookData>()
            .Should().BeEquivalentTo(
                new WorkbookData
                {
                    CustomerName = "山田太郎"
                });
    }

    /// <summary>Stream版のSaveAsは元のStreamを変更せず別ファイルへ保存します。</summary>
    [Fact]
    public void Stream版のSaveAsは元のStreamを変更せず別ファイルへ保存します()
    {
        using var stream = ArrangeInputStream(out var original, "定義名.xlsx");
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

    /// <summary>SaveAsは書き込み不可のStreamからも元データを変更せず編集結果を保存します。</summary>
    /// <param name="seekable">入力ストリームでシークが可能かどうか。</param>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsは書き込み不可のStreamからも元データを変更せず編集結果を保存します(bool seekable)
    {
        using var source = ArrangeInputStream(out var original, "文字列セル.xlsx", writable: false);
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

    /// <summary>SaveAsは途中位置から開いたStreamの前置データと元ブックを変更せず編集結果を保存します。</summary>
    [Fact]
    public void SaveAsは途中位置から開いたStreamの前置データと元ブックを変更せず編集結果を保存します()
    {
        byte[] prefix = [1, 2, 3, 4];
        using var stream = ArrangePositionedInputStream(prefix, out var original);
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

    /// <summary>SaveAs後に編集して再びSaveAsすると各保存時点の内容を別々に保持します。</summary>
    [Fact]
    public void SaveAs後に編集して再びSaveAsすると各保存時点の内容を別々に保持します()
    {
        using var stream = ArrangeInputStream(out var original, "文字列セル.xlsx");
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

    /// <summary>SaveAsが保存先を開けず失敗しても元Streamと編集内容を保持して再保存できます。</summary>
    [Fact]
    public void SaveAsが保存先を開けず失敗しても元Streamと編集内容を保持して再保存できます()
    {
        using var stream = ArrangeInputStream(out var original, "文字列セル.xlsx");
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

    /// <summary>SaveAsはシリアライズに失敗しても既存の保存先を変更しません。</summary>
    [Fact]
    public void SaveAsはシリアライズに失敗しても既存の保存先を変更しません()
    {
        var savedPath = ArrangeCopyWithOriginalBytes(out var originalBytes);
        using var tested = ArrangeWorkbookThatCannotBeSerialized();

        var save = () => tested.SaveAs(savedPath);

        save.Should().Throw<Exception>();
        File.ReadAllBytes(savedPath).Should().Equal(originalBytes);
    }

    /// <summary>SaveAsは書き出し中に失敗しても新しい保存先を残しません。</summary>
    [Fact]
    public void SaveAsは書き出し中に失敗しても新しい保存先を残しません()
    {
        var savedPath = temporaryFiles.NewFilePath();
        using var tested = ArrangeWorkbookThatCannotBeSerialized();

        var save = () => tested.SaveAs(savedPath);

        save.Should().Throw<Exception>();
        File.Exists(savedPath).Should().BeFalse();
    }

    /// <summary>DisposeはSaveしていない変更を元のStreamへ書き込みません。</summary>
    [Fact]
    public void DisposeはSaveしていない変更を元のStreamへ書き込みません()
    {
        using var stream = ArrangeInputStream(out var original, "定義名.xlsx");

        using (var tested = Workbook.Open(stream))
        {
            tested.Cell["CustomerName"].Value = "保存しない変更";
        }

        stream.ToArray().Should().Equal(original);
    }

    /// <summary>Stream版のSaveは拡張可否によらず元のStreamを変更せずに拒否します。</summary>
    /// <param name="expandable">入力に使うメモリストリームの容量が拡張可能かどうか。</param>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Stream版のSaveは拡張可否によらず元のStreamを変更せずに拒否します(bool expandable)
    {
        using var stream = ArrangeExpandableInputStream(out var original, "定義名.xlsx", expandable);

        using (var tested = Workbook.Open(stream))
        {
            tested.Cell["CustomerName"].Value = "佐藤花子";
            var action = () => tested.Save();

            action.Should().Throw<NotSupportedException>();
            stream.ToArray().Should().Equal(original);
        }

        stream.ToArray().Should().Equal(original);
    }

    /// <summary>Closeはファイルの束縛を解除します。</summary>
    [Fact]
    public void Closeはファイルの束縛を解除します()
    {
        var tested = Workbook.Open(FileLockPath);

        tested.Close();
        FluentActions.Invoking(
            () => File.Delete(FileLockPath)
        ).Should().NotThrow();
    }

    /// <summary>Disposeはファイルの束縛を解除します。</summary>
    [Fact]
    public void Disposeはファイルの束縛を解除します()
    {
        using (var tested = Workbook.Open(FileLockPath))
        {
        }
        FluentActions.Invoking(
            () => File.Delete(FileLockPath)
        ).Should().NotThrow();
    }

    /// <summary>Sheetsはブック要素がない場合InvalidDataExceptionを投げます。</summary>
    [Fact]
    public void Sheetsはブック要素がない場合InvalidDataExceptionを投げます()
    {
        using var tested = Workbook.Open(@"TestData\ブック要素省略.xlsx");

        FluentActions.Invoking(() => tested.Sheets["Sheet1"])
            .Should().Throw<InvalidDataException>();
    }

    /// <summary>ReadTableは存在しないテーブル名を指定した場合に<see cref="KeyNotFoundException"/> が報告されることを確認します。</summary>
    [Fact]
    public void ReadTableは存在しないテーブル名を指定した場合に失敗します()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        Action action = () => tested.ReadTable<TestMappedRow>("missing");

        action.Should().Throw<KeyNotFoundException>();
    }

    /// <summary>Saveはブックを閉じる前に元ファイルへ変更を反映します。</summary>
    [Fact]
    public void Saveはブックを閉じる前に元ファイルへ変更を反映します()
    {
        using var tested = ArrangeEditableBook(out var filePath);
        tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
        tested.Save();

        using var savedBook = Workbook.Open(filePath);

        (savedBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object)
            .Should().Be(9.9);
    }

    /// <summary>Saveは相対パスで開いた後に作業ディレクトリを変更しても元ファイルだけを更新します。</summary>
    [Fact]
    public void Saveは相対パスで開いた後に作業ディレクトリを変更しても元ファイルだけを更新します()
    {
        using var files = ArrangeForSaveは相対パスで開いた後に作業ディレクトリを変更しても元ファイルだけを更新します();
        Environment.CurrentDirectory = files.OpenedDirectory;

        using (var tested = Workbook.Open("Book1.xlsx"))
        {
            tested.Sheets["いろいろなデータ"].Cells["A1"].Value = 9.9;
            Environment.CurrentDirectory = files.ChangedDirectory;
            tested.Save();
        }

        using var savedBook = Workbook.Open(files.OpenedFile);
        using var otherBook = Workbook.Open(files.OtherFile);

        (savedBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object).Should().Be(9.9);
        (otherBook.Sheets["いろいろなデータ"].Cells["A1"].Value as object).Should().Be(1.1);
    }

    /// <summary>作業ディレクトリを切り替えて保存できるよう、両方に同名のブックを用意します。</summary>
    /// <returns>呼び出し元で破棄する、二つのディレクトリとブックのコピー。</returns>
    static RelativeSaveFiles ArrangeForSaveは相対パスで開いた後に作業ディレクトリを変更しても元ファイルだけを更新します()
    {
        var files = new RelativeSaveFiles();
        try
        {
            files.PrepareBookCopies();
            return files;
        }
        catch
        {
            files.Dispose();
            throw;
        }
    }

    /// <summary>二つの作業ディレクトリと元のカレントディレクトリを所有します。</summary>
    sealed class RelativeSaveFiles : IDisposable
    {
        /// <summary>テスト開始時の作業ディレクトリです。</summary>
        readonly string originalDirectory = Environment.CurrentDirectory;

        /// <summary>このテスト専用に作成した、ブックのコピーを置くルートです。</summary>
        readonly DirectoryInfo root = Directory.CreateTempSubdirectory("SpreadsheetAsData.Tests-");

        /// <summary>相対パスでブックを開く時点の作業ディレクトリです。</summary>
        public string OpenedDirectory => Path.Combine(root.FullName, "opened");

        /// <summary>保存する時点の作業ディレクトリです。</summary>
        public string ChangedDirectory => Path.Combine(root.FullName, "changed");

        /// <summary>開いた元のブックのファイルです。</summary>
        public string OpenedFile => Path.Combine(OpenedDirectory, "Book1.xlsx");

        /// <summary>切り替え後のディレクトリに置く同名のファイルです。</summary>
        public string OtherFile => Path.Combine(ChangedDirectory, "Book1.xlsx");

        /// <summary>それぞれの作業ディレクトリに同名のブックを用意します。</summary>
        public void PrepareBookCopies()
        {
            Directory.CreateDirectory(OpenedDirectory);
            Directory.CreateDirectory(ChangedDirectory);
            File.Copy(@"TestData\Book1.xlsx", OpenedFile);
            File.Copy(@"TestData\Book1.xlsx", OtherFile);
        }

        /// <summary>作業ディレクトリを元に戻してから、このテスト専用のルートを削除します。</summary>
        public void Dispose()
        {
            Environment.CurrentDirectory = originalDirectory;
            root.Delete(recursive: true);
        }
    }

    /// <summary>SaveはDispose後に呼び出すとファイルを再束縛せずに<see cref="ObjectDisposedException"/> が報告されることを確認します。</summary>
    [Fact]
    public void SaveはDispose後に呼び出すとファイルを再束縛せずに失敗します()
    {
        using var tested = ArrangeEditableBook(out var filePath);
        tested.Dispose();

        var action = () => tested.Save();

        action.Should().Throw<ObjectDisposedException>();
        FluentActions.Invoking(() => File.Delete(filePath)).Should().NotThrow();
    }

    /// <summary>SaveAsはDispose後に呼び出すと保存先を変更せずに<see cref="ObjectDisposedException"/> が報告されることを確認します。</summary>
    [Fact]
    public void SaveAsはDispose後に呼び出すと保存先を変更せずに失敗します()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = ArrangeCopyWithOriginalBytes(out var originalBytes);
        using var tested = Workbook.Open(sourcePath);
        tested.Dispose();

        var action = () => tested.SaveAs(savedPath);

        action.Should().Throw<ObjectDisposedException>();
        File.ReadAllBytes(savedPath).Should().Equal(originalBytes);
    }

    /// <summary>SaveAsは変更したセル値を別ファイルへ保存します。</summary>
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

    /// <summary>SaveAsは既存の読み取りハンドルを変更せず保存先を切り替えます。</summary>
    [Fact]
    public void SaveAsは既存の読み取りハンドルを変更せず保存先を切り替えます()
    {
        var sourcePath = temporaryFiles.Copy("Book1.xlsx");
        var savedPath = ArrangeCopyWithOriginalBytes(out var originalBytes);
        using var reader = File.Open(savedPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var tested = Workbook.Open(sourcePath);
        tested.Sheets["いろいろなデータ"].Cell["A1"].Value = 9.9;

        tested.SaveAs(savedPath);

        ReadFromBeginning(reader).Should().Equal(originalBytes);
        using var savedBook = Workbook.Open(savedPath);
        (savedBook.Sheets["いろいろなデータ"].Cell["A1"].Value as object).Should().Be(9.9);
    }

    /// <summary>SaveAsは保存元ファイルを変更しません。</summary>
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

    /// <summary>SaveAsはWorkbookを閉じる前に変更したセル値を出力Streamへ保存します。</summary>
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

    /// <summary>SaveAsは出力Streamの現在位置によらず先頭から文書を保存します。</summary>
    [Fact]
    public void SaveAsは出力Streamの現在位置によらず先頭から文書を保存します()
    {
        using var tested = Workbook.Open(@"TestData\文字列セル.xlsx");
        using var destination = ArrangeForSaveAsは出力Streamの現在位置によらず先頭から文書を保存します([1, 2, 3, 4]);
        tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";

        tested.SaveAs(destination);

        // xlsxのZIPヘッダーが、既存の4バイトより後ではなく先頭にあることを確認します。
        destination.ToArray().Take(4).Should().Equal([0x50, 0x4b, 0x03, 0x04]);
        destination.Position = 0;
        using var savedBook = Workbook.Open(destination);
        (savedBook.Sheets["Sheet1"].Cell["A1"].Value as object).Should().Be("保存した文字列");
    }

    /// <summary>出力先に既存データを書き込み、現在位置が先頭以外になるようにします。</summary>
    static MemoryStream ArrangeForSaveAsは出力Streamの現在位置によらず先頭から文書を保存します(byte[] existingBytes)
    {
        var stream = new MemoryStream();
        stream.Write(existingBytes);
        return stream;
    }

    /// <summary>SaveAsは保存結果より長い出力Streamの古い末尾を残さず読み直せます。</summary>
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

    /// <summary>SaveAsで別Streamへ保存しても元ファイルは変更しません。</summary>
    [Fact]
    public void SaveAsで別Streamへ保存しても元ファイルは変更しません()
    {
        var sourcePath = ArrangeCopyWithOriginalBytes(out var original, "文字列セル.xlsx");
        using var destination = new MemoryStream();

        using (var tested = Workbook.Open(sourcePath))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(destination);

            File.ReadAllBytes(sourcePath).Should().Equal(original);
        }

        File.ReadAllBytes(sourcePath).Should().Equal(original);
    }

    /// <summary>SaveAsで別Streamへ保存しても元Streamは変更しません。</summary>
    [Fact]
    public void SaveAsで別Streamへ保存しても元Streamは変更しません()
    {
        using var source = ArrangeInputStream(out var original, "文字列セル.xlsx");
        using var destination = new MemoryStream();

        using (var tested = Workbook.Open(source))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存した文字列";
            tested.SaveAs(destination);

            source.ToArray().Should().Equal(original);
        }

        source.ToArray().Should().Equal(original);
    }

    /// <summary>SaveAsとWorkbookのDisposeは出力Streamを閉じません。</summary>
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

    /// <summary>SaveAsで異なるStreamへ保存すると各保存時点の内容を別々に保持します。</summary>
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

    /// <summary>SaveAsはDispose後に呼び出すと出力Streamを変更せずに<see cref="ObjectDisposedException"/> が報告されることを確認します。</summary>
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

    /// <summary>SaveAsはStreamへの出力途中の失敗を通知し元ファイルを変更せず出力Streamを閉じません。</summary>
    [Fact]
    public void SaveAsはStreamへの出力途中の失敗を通知し元ファイルを変更せず出力Streamを閉じません()
    {
        var sourcePath = ArrangeCopyWithOriginalBytes(out var original, "文字列セル.xlsx");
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

    /// <summary>SaveAsはStreamへの出力途中の失敗を通知し元Streamを変更せず出力Streamを閉じません。</summary>
    [Fact]
    public void SaveAsはStreamへの出力途中の失敗を通知し元Streamを変更せず出力Streamを閉じません()
    {
        using var source = ArrangeInputStream(out var original, "文字列セル.xlsx");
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

    /// <summary>SaveAsは入力と同じStreamへの保存を元の内容を変更せずに拒否します。</summary>
    [Fact]
    public void SaveAsは入力と同じStreamへの保存を元の内容を変更せずに拒否します()
    {
        using var source = ArrangeExpandableInputStream(out var original, "文字列セル.xlsx");

        using (var tested = Workbook.Open(source))
        {
            tested.Sheets["Sheet1"].Cell["A1"].Value = "保存しない文字列";

            var action = () => tested.SaveAs(source);

            action.Should().Throw<NotSupportedException>();
            source.ToArray().Should().Equal(original);
        }

        source.ToArray().Should().Equal(original);
    }

    /// <summary>SaveAsは書き込み不可の出力Streamを変更せずに拒否します。</summary>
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

    /// <summary>Readはプロパティ名と同じブックスコープの単一セル定義名からオブジェクトを読み込みます。</summary>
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

    /// <summary>Readは空白の単一セル定義名をstringプロパティの空文字列として読み込みます。</summary>
    [Fact]
    public void Readは空白の単一セル定義名をstringプロパティの空文字列として読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Cell["CustomerName"].Value = null;

        tested.Read<WorkbookData>().CustomerName.Should().BeEmpty();
    }

    /// <summary>Readは構造体のプロパティへ読み込んだ値を保持します。</summary>
    [Fact]
    public void Readは構造体のプロパティへ読み込んだ値を保持します()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");

        tested.Read<StructWorkbookData>().CustomerName.Should().Be("山田太郎");
    }

    /// <summary>Readはstaticプロパティを書き換えません。</summary>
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

    /// <summary>Readは文字列セルをUri型のプロパティへ読み込めません。</summary>
    [Fact]
    public void Readは文字列セルをUri型のプロパティへ読み込めません()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        var action = () => tested.Read<UriWorkbookData>();

        action.Should().Throw<Exception>();
    }

    /// <summary>ReadはSpreadsheetName属性で指定した定義名からオブジェクトを読み込みます。</summary>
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

    /// <summary>ReadはSpreadsheetName属性で指定したシートローカルの単一セル定義名からオブジェクトを読み込みます。</summary>
    [Fact]
    public void ReadはSpreadsheetName属性で指定したシートローカルの単一セル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Sheets["Sheet2"].Cell["cell_name"].Value = "シートローカル";

        tested.Read<SheetScopedWorkbookData>()
            .Value.Should().Be("シートローカル");
    }

    /// <summary>Readは自動変換したプロパティ名と一致するシートローカル定義名からオブジェクトを読み込みます。</summary>
    [Fact]
    public void Readは自動変換したプロパティ名と一致するシートローカル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        tested.Sheets["Sheet2"].Cell["cell_name"].Value = "シートローカル";

        tested.Read<ConventionWorkbookData>()
            .CellName.Should().Be("シートローカル");
    }

    /// <summary>ReadはSpreadsheetName属性で指定した複数セル定義名からオブジェクトを読み込みます。</summary>
    [Fact]
    public void ReadはSpreadsheetName属性で指定した複数セル定義名からオブジェクトを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\定義名.xlsx");
        ArrangeForReadはSpreadsheetName属性で指定した複数セル定義名からオブジェクトを読み込みます(tested.Sheets["Sheet2"]);
        object[][] expected =
            [
                ["C32", "D32"],
                ["C33", "D33"],
                ["C34", "D34"],
                ["C35", "D35"],
                ["C36", "D36"]
            ];

        tested.Read<AttributedWorkbookRangeData>()
            .Values
            .Select(it => it.ToArray())
            .Should().BeEquivalentTo(
                expected,
                options => options.WithStrictOrdering());
    }

    /// <summary>行・列の取り違えを検出できる値を直接セルに設定します。</summary>
    static void ArrangeForReadはSpreadsheetName属性で指定した複数セル定義名からオブジェクトを読み込みます(Worksheet sheet)
    {
        foreach (var row in Enumerable.Range(32, 5))
        {
            sheet.Cells[$"C{row}"].Value = $"C{row}";
            sheet.Cells[$"D{row}"].Value = $"D{row}";
        }
    }

    /// <summary>二次元のプロパティは単一セルの定義名も一行一列の範囲として読み書きします。</summary>
    [Fact]
    public void 二次元のプロパティは単一セルの定義名も一行一列の範囲として読み書きします()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new SingleCellRangeData { Values = [["一セル"]] });

        (tested.Cell["book_cell"].Value as object).Should().Be("一セル");
        tested.Read<SingleCellRangeData>().Values.Single().Single().Should().Be("一セル");
    }

    /// <summary>定義名に空白を書き戻す場合と数値に変換して書く場合を、保存後に区別します。</summary>
    /// <param name="convertToNumber">明示的に数値へ変換して書く場合はtrue。</param>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 定義名の空白は明示的に数値化した場合だけ数値として保存します(bool convertToNumber)
    {
        using var book = ArrangeEditableBook(out _, "定義名.xlsx");
        book.Cell["book_cell"].Value = null;
        var data = book.Read<SingleDefinedCellData>();
        var blank = (BlankValue)data.Value;
        data.Value = convertToNumber ? (object)(double)blank : blank;

        book.Replace(data);
        using var saved = new MemoryStream();
        book.SaveAs(saved);

        saved.Position = 0;
        using var reopened = Workbook.Open(saved);
        reopened.Read<SingleDefinedCellData>().Value.Should()
            .Be(convertToNumber ? (object)0d : new BlankValue());
    }

    /// <summary>単一セルを参照する定義名に対応するデータです。</summary>
    public sealed class SingleDefinedCellData
    {
        /// <summary>定義名のセル値を、読み取った型のまま保持します。</summary>
        [SpreadsheetName("book_cell")]
        public object Value { get; set; } = new BlankValue();
    }

    /// <summary>Readはプロパティ名と同じExcelテーブルから行データを読み込みます。</summary>
    [Fact]
    public void Readはプロパティ名と同じExcelテーブルから行データを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        tested.Read<WorkbookTableData>()
            .型付き行マッピング
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>Readはテーブルのnullableプロパティへ値と空白を読み込みます。</summary>
    [Fact]
    public void Readはテーブルのnullableプロパティへ値と空白を読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");
        var rows = tested.Read<NullableWorkbookTableData>().空白数値マッピング.ToArray();

        rows.Select(it => it.数値).Should().Equal(0, null);
        rows.Select(it => it.小数).Should().Equal(1.5, null);
        rows.Select(it => it.真偽値).Should().Equal(false, null);
    }

    /// <summary>Replaceはテーブルのnullableプロパティの値とnullを書き込みます。</summary>
    [Fact]
    public void Replaceはテーブルのnullableプロパティの値とnullを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");

        tested.Replace(ArrangeForReplaceはテーブルのnullableプロパティの値とnullを書き込みます(
            (数値: null, 小数: null, 真偽値: null),
            (数値: 10, 小数: 2.5, 真偽値: true)));

        var rows = tested.Tables["空白数値マッピング"].Rows.ToArray();
        rows.Select(it => it["数値"].Value as object)
            .Should().Equal(new BlankValue(), 10d);
        rows.Select(it => it["小数"].Value as object)
            .Should().Equal(new BlankValue(), 2.5);
        rows.Select(it => it["真偽値"].Value as object)
            .Should().Equal(new BlankValue(), true);
    }

    /// <summary>指定した数値・小数・真偽値を、空白を保持できるテーブルの行データにします。</summary>
    static NullableWorkbookTableData ArrangeForReplaceはテーブルのnullableプロパティの値とnullを書き込みます(
        params (int? 数値, double? 小数, bool? 真偽値)[] values) =>
        new()
        {
            空白数値マッピング =
                [
                    .. from value in values
                    select new NullableTableRowData { 数値 = value.数値, 小数 = value.小数, 真偽値 = value.真偽値 }
                ]
        };

    /// <summary>ReadはSpreadsheetName属性で指定したExcelテーブルから行データを読み込みます。</summary>
    [Fact]
    public void ReadはSpreadsheetName属性で指定したExcelテーブルから行データを読み込みます()
    {
        using var tested = Workbook.Open(@"TestData\テーブル.xlsx");

        tested.Read<AttributedWorkbookTableData>()
            .OrderLines
            .Select(it => it.IntegerValue)
            .Should().Equal(1, 2, 3);
    }

    /// <summary>Replaceはプロパティ名と同じExcelテーブルへ行データを書き込みます。</summary>
    [Fact]
    public void Replaceはプロパティ名と同じExcelテーブルへ行データを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");

        tested.Replace(
            new WorkbookTableData
            {
                型付き行マッピング =
                    ArrangeMappedRows(4, 5, 6)
            });

        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(4d, 5d, 6d);
    }

    /// <summary>欠落を許さないReplaceでは表の不足が見つかると、対応する表への書き込みも始めません。</summary>
    [Fact]
    public void Replaceは厳格な設定でテーブルが欠落すると部分更新しません()
    {
        using var tested = ArrangeStrictReplaceWorkbook();
        IEnumerable<TestMappedRow> rows = [ArrangeReplacementRow()];

        var replace = () => tested.Replace(new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        replace.Should().Throw<Exception>();
        AssertMappedRowsUnchanged(tested);
    }

    /// <summary>欠落を許さないReplaceで列が不足すると、列の情報を返し、既存の表の値を保ちます。</summary>
    [Fact]
    public void Replaceは厳格な設定で列が欠落すると部分更新しません()
    {
        using var tested = ArrangeStrictReplaceWorkbook();
        IEnumerable<TestMappedRow> rows = [ArrangeReplacementRow()];
        IEnumerable<MissingColumnRow> missingColumns = [new() { 存在しない列 = 5 }];

        var replace = () => tested.Replace(new { 型付き行マッピング = rows, 別テーブル列検証 = missingColumns });

        var mappingFailure = replace.Should().ThrowExactly<TargetInvocationException>().Which
            .InnerException.Should().BeOfType<TableMappingException>().Which;
        mappingFailure.TableName.Should().Be("別テーブル列検証");
        mappingFailure.ColumnName.Should().Be("存在しない列");
        AssertMappedRowsUnchanged(tested);
    }

    /// <summary>欠落を許さないReplaceでは定義名の不足が見つかると、対応する表への書き込みも始めません。</summary>
    [Fact]
    public void Replaceは厳格な設定で定義名が欠落すると部分更新しません()
    {
        using var tested = ArrangeStrictReplaceWorkbook();
        IEnumerable<TestMappedRow> rows = [ArrangeReplacementRow()];

        var replace = () => tested.Replace(new { 型付き行マッピング = rows, 存在しない定義名 = "新しい値" });

        replace.Should().Throw<Exception>();
        AssertMappedRowsUnchanged(tested);
    }

    /// <summary>他の書き込み先に問題があるとき、更新対象の先頭行と後続行の全列が保持されることを確認します。</summary>
    static void AssertMappedRowsUnchanged(Workbook book)
    {
        var rows =
            from row in book.Tables["型付き行マッピング"].Rows
            select (row["数値"].TypedValue.Value, row["数値2"].TypedValue.Value,
                row["文字列"].TypedValue.Value, row["真偽値"].TypedValue.Value);

        rows.Should().Equal(
            (4.4, 1d, "さしすせそ", false),
            (5.5, 2d, "たちつてと", true),
            (6.6, 3d, "なにぬねの", false));
    }

    /// <summary>型生成を経ずに、欠落を許さないWorkbookの公開Replaceを検証するためのブックです。</summary>
    /// <param name="filePath">編集する一時ブックのパス。</param>
    sealed class StrictReplaceWorkbook(string filePath) : Workbook(filePath, allowMissingTargets: false)
    {
    }

    /// <summary>Excelに存在しない列を指定する行型です。</summary>
    sealed class MissingColumnRow
    {
        /// <summary>列が見つからないときの振る舞いを検証するための項目です。</summary>
        public int 存在しない列 { get; set; }
    }

    /// <summary>Replaceは既定で欠落したテーブルを飛ばします。</summary>
    [Fact]
    public void Replaceは既定で欠落したテーブルを飛ばします()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        tested.Replace(new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(4d, 2d, 3d);
    }

    /// <summary>Replaceは既定で欠落した列を飛ばします。</summary>
    [Fact]
    public void Replaceは既定で欠落した列を飛ばします()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");
        IEnumerable<PartiallyMappedRow> rows = [new() { 数値2 = 4, 存在しない列 = 5 }];

        tested.Replace(new { 型付き行マッピング = rows });

        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(4d, 2d, 3d);
    }

    /// <summary>Replaceは既定で欠落した定義名を飛ばします。</summary>
    [Fact]
    public void Replaceは既定で欠落した定義名を飛ばします()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new { CustomerName = "佐藤花子", 存在しない定義名 = "書き込み先なし" });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    /// <summary>Replaceは属性で指定したブック定義名がなければ既定で飛ばします。</summary>
    [Fact]
    public void Replaceは属性で指定したブック定義名がなければ既定で飛ばします()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new MissingWorkbookNameData
        {
            CustomerName = "佐藤花子",
            MissingValue = "書き込み先なし"
        });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    /// <summary>Replaceは欠落したシートローカル定義名を別スコープの同名で代用しません。</summary>
    [Fact]
    public void Replaceは欠落したシートローカル定義名を別スコープの同名で代用しません()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new MissingLocalNameData
        {
            CellName = "シートローカルの更新",
            MissingValue = "別スコープには書き込まない値"
        });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object).Should().Be("シートローカルの更新");
        (tested.Cell["CustomerName"].Value as object).Should().Be("山田太郎");
    }

    /// <summary>Replaceは入力データに対応するプロパティがない既存列を保持します。</summary>
    [Fact]
    public void Replaceは入力データに対応するプロパティがない既存列を保持します()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");
        IEnumerable<PartiallyMappedRow> rows = [new() { 数値2 = 4, 存在しない列 = 5 }];

        tested.Replace(new { 型付き行マッピング = rows });

        (tested.Tables["型付き行マッピング"].Rows.First()["文字列"].Value as object)
            .Should().Be("さしすせそ");
    }

    /// <summary>Replaceは入力データに対応しない既存テーブルを保持します。</summary>
    [Fact]
    public void Replaceは入力データに対応しない既存テーブルを保持します()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        tested.Replace(new { 型付き行マッピング = rows, 存在しないテーブル = rows });

        tested.Tables["別テーブル列検証"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    /// <summary>Replaceは欠落を許しても定義名を書き込み対象のテーブルとして扱いません。</summary>
    [Fact]
    public void Replaceは欠落を許しても定義名を書き込み対象のテーブルとして扱いません()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => tested.Replace(new { CustomerName = rows });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
        (tested.Cell["CustomerName"].Value as object).Should().Be("山田太郎");
    }

    /// <summary>Replaceは欠落を許してもテーブルを定義名として扱いません。</summary>
    [Fact]
    public void Replaceは欠落を許してもテーブルを定義名として扱いません()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");

        var replace = () => tested.Replace(new { 型付き行マッピング = "定義名に書き込む値" });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
        tested.Tables["型付き行マッピング"].Rows.Select(it => it["数値2"].Value)
            .Should().Equal(1d, 2d, 3d);
    }

    /// <summary>Replaceは所属シートが存在しない定義名を既定で飛ばします。</summary>
    [Fact]
    public void Replaceは所属シートが存在しない定義名を既定で飛ばします()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");
        var sameNameOnOtherSheet = tested.Sheets["Sheet2"].Cells["E25"];
        sameNameOnOtherSheet.Value = "維持する値";

        tested.Replace(new MissingNameScopeData
        {
            CustomerName = "佐藤花子",
            MissingValue = "存在しないシートには書き込まない値"
        });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
        sameNameOnOtherSheet.TypedValue.Value.Should().Be("維持する値");
    }

    /// <summary>Replaceは同じプロパティに複数のテーブルが対応すると失敗します。</summary>
    [Fact]
    public void Replaceは同じプロパティに複数のテーブルが対応すると失敗します()
    {
        using var tested = Workbook.Open(@"TestData\変換後のテーブル名衝突.xlsx");
        IEnumerable<TestMappedRow> rows = [new() { IntegerValue = 4 }];

        var replace = () => tested.Replace(new { ReplacementRows = rows });

        replace.Should().Throw<Exception>().Which.Should().NotBeOfType<RuntimeBinderException>();
    }

    /// <summary>ReplaceはSpreadsheetName属性で指定したExcelテーブルへ行データを書き込みます。</summary>
    [Fact]
    public void ReplaceはSpreadsheetName属性で指定したExcelテーブルへ行データを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "テーブル.xlsx");

        tested.Replace(
            new AttributedWorkbookTableData
            {
                OrderLines =
                    ArrangeMappedRows(4, 5, 6)
            });

        tested.Tables["型付き行マッピング"].Rows
            .Select(it => it["数値2"].Value)
            .Should().Equal(4d, 5d, 6d);
    }

    /// <summary>Replaceはプロパティ名と同じブックスコープの単一セル定義名へオブジェクトを書き込みます。</summary>
    [Fact]
    public void Replaceはプロパティ名と同じブックスコープの単一セル定義名へオブジェクトを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(
            new WorkbookData
            {
                CustomerName = "佐藤花子"
            });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    /// <summary>ReplaceはSpreadsheetName属性で指定した定義名へオブジェクトを書き込みます。</summary>
    [Fact]
    public void ReplaceはSpreadsheetName属性で指定した定義名へオブジェクトを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(
            new AttributedWorkbookData
            {
                Name = "佐藤花子"
            });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    /// <summary>Replaceはstaticプロパティをセルへ書き込みません。</summary>
    [Fact]
    public void Replaceはstaticプロパティをセルへ書き込みません()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new StaticWorkbookData());

        (tested.Cell["CustomerName"].Value as object).Should().Be("山田太郎");
    }

    /// <summary>Replaceは書き込み専用プロパティを無視して読み取り可能なプロパティを書き込みます。</summary>
    [Fact]
    public void Replaceは書き込み専用プロパティを無視して読み取り可能なプロパティを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(new WriteOnlyWorkbookData { Name = "佐藤花子" });

        (tested.Cell["CustomerName"].Value as object).Should().Be("佐藤花子");
    }

    /// <summary>ReplaceはSpreadsheetName属性で指定したシートローカルの単一セル定義名へオブジェクトを書き込みます。</summary>
    [Fact]
    public void ReplaceはSpreadsheetName属性で指定したシートローカルの単一セル定義名へオブジェクトを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(
            new SheetScopedWorkbookData
            {
                Value = "シートローカル"
            });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object)
            .Should().Be("シートローカル");
    }

    /// <summary>Replaceは自動変換したプロパティ名と一致するシートローカル定義名へオブジェクトを書き込みます。</summary>
    [Fact]
    public void Replaceは自動変換したプロパティ名と一致するシートローカル定義名へオブジェクトを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");

        tested.Replace(
            new ConventionWorkbookData
            {
                CellName = "シートローカル"
            });

        (tested.Sheets["Sheet2"].Cell["cell_name"].Value as object)
            .Should().Be("シートローカル");
    }

    /// <summary>ReplaceはSpreadsheetName属性で指定した複数セル定義名へオブジェクトを書き込みます。</summary>
    [Fact]
    public void ReplaceはSpreadsheetName属性で指定した複数セル定義名へオブジェクトを書き込みます()
    {
        using var tested = ArrangeEditableBook(out _, "定義名.xlsx");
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

    /// <summary>DefinedNamesはブック内の定義名を列挙します。</summary>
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

    /// <summary>属性を使わずプロパティ名で定義名に対応するブックデータです。</summary>
    public sealed class WorkbookData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public string CustomerName { get; set; } = "";
    }

    /// <summary>プロパティ名と異なる定義名を属性で指定したブックデータです。</summary>
    public sealed class AttributedWorkbookData
    {
        /// <summary>Excel上の「CustomerName」に対応付けるプロパティです。</summary>
        [SpreadsheetName("CustomerName")]
        public string Name { get; set; } = "";
    }

    /// <summary>ブックから値型のプロパティへ読み込んだ結果を検証する構造体です。</summary>
    public struct StructWorkbookData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public string CustomerName { get; set; }
    }

    /// <summary>静的プロパティがインスタンスのマッピングから除かれることを確かめる型です。</summary>
    public sealed class StaticWorkbookData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public static string CustomerName { get; set; } = "静的な値";
    }

    /// <summary>セル値をそのまま代入できないプロパティを持つブックデータです。</summary>
    public sealed class UriWorkbookData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public Uri? CustomerName { get; set; }
    }

    /// <summary>置換時に値を取得できないプロパティと、取得可能な比較用プロパティを持つ型です。</summary>
    public sealed class WriteOnlyWorkbookData
    {
        /// <summary>getterを持たず、置換時に読み出せないことを確認するプロパティです。</summary>
        [SuppressMessage("Performance", "CA1822", Justification = "インスタンスの書き込み専用プロパティを検証するため。")]
        public string CustomerName { set => throw new InvalidOperationException(); }

        /// <summary>Excel上の「CustomerName」に対応付けるプロパティです。</summary>
        [SpreadsheetName("CustomerName")]
        public string Name { get; set; } = "";
    }

    /// <summary>複数セルの定義名を二次元の値として受け取る型です。</summary>
    public sealed class AttributedWorkbookRangeData
    {
        /// <summary>Excel上の「book_range」に対応付けるプロパティです。</summary>
        [SpreadsheetName("book_range")]
        public IEnumerable<IEnumerable<object?>> Values { get; set; } = [];
    }

    /// <summary>単一セルでも二次元のプロパティには範囲として対応することを検証する型です。</summary>
    public sealed class SingleCellRangeData
    {
        /// <summary>Excel上の「book_cell」に対応付けるプロパティです。</summary>
        [SpreadsheetName("book_cell")]
        public IEnumerable<IEnumerable<object?>> Values { get; set; } = [];
    }

    /// <summary>属性でシートを指定してローカル定義名に対応付ける型です。</summary>
    public sealed class SheetScopedWorkbookData
    {
        /// <summary>Excel上の「cell_name」に対応付けるプロパティです。</summary>
        [SpreadsheetName("cell_name", WorksheetName = "Sheet2")]
        public string Value { get; set; } = "";
    }

    /// <summary>名前変換規約だけで定義名と対応付けるブックデータです。</summary>
    public sealed class ConventionWorkbookData
    {
        /// <summary>名前変換規約によって対応するセルの値です。</summary>
        public string CellName { get; set; } = "";
    }

    /// <summary>存在する定義名と存在しない定義名の両方を指定した型です。</summary>
    public sealed class MissingWorkbookNameData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public string CustomerName { get; set; } = "";

        /// <summary>Excel上の「not_found」に対応付けるプロパティです。</summary>
        [SpreadsheetName("not_found")]
        public string MissingValue { get; set; } = "";
    }

    /// <summary>指定したシートにないローカル定義名を含む型です。</summary>
    public sealed class MissingLocalNameData
    {
        /// <summary>Excel上の「cell_name」に対応付けるプロパティです。</summary>
        [SpreadsheetName("cell_name", WorksheetName = "Sheet2")]
        public string CellName { get; set; } = "";

        /// <summary>Excel上の「CustomerName」に対応付けるプロパティです。</summary>
        [SpreadsheetName("CustomerName", WorksheetName = "Sheet1")]
        public string MissingValue { get; set; } = "";
    }

    /// <summary>実在しないシートを定義名のスコープに指定した型です。</summary>
    public sealed class MissingNameScopeData
    {
        /// <summary>定義名CustomerNameに対応する顧客名です。</summary>
        public string CustomerName { get; set; } = "";

        /// <summary>Excel上の「cell_name」に対応付けるプロパティです。</summary>
        [SpreadsheetName("cell_name", WorksheetName = "MissingSheet")]
        public string MissingValue { get; set; } = "";
    }

    /// <summary>存在する列と欠落した列を同時に指定する行型です。</summary>
    public sealed class PartiallyMappedRow
    {
        /// <summary>Excelに存在する列に書き込む整数です。</summary>
        public int 数値2 { get; set; }

        /// <summary>列が見つからないときの振る舞いを検証するための項目です。</summary>
        public int 存在しない列 { get; set; }
    }

    /// <summary>テーブル名と同名のプロパティで行データを読み書きする型です。</summary>
    public sealed class WorkbookTableData
    {
        /// <summary>同名のテーブルに対応する行の列挙です。</summary>
        public IEnumerable<TestMappedRow> 型付き行マッピング { get; set; } = [];
    }

    /// <summary>空白を保持できる行型をテーブルに対応付けるブックデータです。</summary>
    public sealed class NullableWorkbookTableData
    {
        /// <summary>空白を保持する行型で扱うテーブルのデータです。</summary>
        public IEnumerable<NullableTableRowData> 空白数値マッピング { get; set; } = [];
    }

    /// <summary>数値・小数・真偽値の空白をnullで受け取る行型です。</summary>
    public sealed class NullableTableRowData
    {
        /// <summary>整数列から読み取った値です。空白はnullで保持します。</summary>
        public int? 数値 { get; set; }
        /// <summary>小数列から読み取った値です。空白はnullで保持します。</summary>
        public double? 小数 { get; set; }
        /// <summary>真偽値列から読み取った値です。空白はnullで保持します。</summary>
        public bool? 真偽値 { get; set; }
    }

    /// <summary>プロパティ名と異なるExcelテーブル名を属性で指定した型です。</summary>
    public sealed class AttributedWorkbookTableData
    {
        /// <summary>Excel上の「型付き行マッピング」に対応付けるプロパティです。</summary>
        [SpreadsheetName("型付き行マッピング")]
        public IEnumerable<TestMappedRow> OrderLines { get; set; } = [];
    }



    /// <summary>Sheetsでシートが取得できます。</summary>
    [Fact]
    public void Sheetsでシートが取得できます()
    {
        DefaultBook.Sheets.Count.Should().Be(3);
    }

    /// <summary>Sheetsに数字を指定してシートが取得できます。</summary>
    [Fact]
    public void Sheetsに数字を指定してシートが取得できます()
    {
        DefaultBook.Sheets[0].Name.Should().Be("Sheet1");
    }

    /// <summary>Sheetsにシート名を指定してシートが取得できます。</summary>
    [Fact]
    public void Sheetsにシート名を指定してシートが取得できます()
    {
        DefaultBook.Sheets["Sheet1"].Name.Should().Be("Sheet1");
    }

    /// <summary>インデクサに数字を指定してシートが取得できます。</summary>
    [Fact]
    public void インデクサに数字を指定してシートが取得できます()
    {
        DefaultBook[0].Name.Should().Be("Sheet1");
    }

    /// <summary>インデクサにシート名を指定してシートが取得できます。</summary>
    [Fact]
    public void インデクサにシート名を指定してシートが取得できます()
    {
        DefaultBook["Sheet1"].Name.Should().Be("Sheet1");
    }

    /// <summary>重複した名前は一覧を取得した後、名前で一意のシートを求めるときに拒否されます。</summary>
    [Fact]
    public void 名前による取得は重複したシート名を拒否します()
    {
        using var book = Workbook.Open(@"TestData\シート名重複.xlsx");
        var sheets = book.Sheets;

        FluentActions.Invoking(() => sheets["Sheet1"]).Should().Throw<InvalidOperationException>();
    }

    /// <summary>シート名の欠落は公開一覧を取得するときに拒否されます。</summary>
    [Fact]
    public void Sheetsは名前のないシートを拒否します()
    {
        using var book = Workbook.Open(@"TestData\不正なOOXML.xlsx");

        FluentActions.Invoking(() => book.Sheets).Should().Throw<InvalidOperationException>();
    }

    /// <summary>元のテストデータを変更しないよう、Book1の一時コピーを開きます。</summary>
    /// <param name="filePath">一時コピーのパス。</param>
    /// <returns>呼び出し元で閉じる、編集可能なブック。</returns>
    Workbook ArrangeEditableBook(out string filePath, string fileName = "Book1.xlsx")
    {
        filePath = temporaryFiles.Copy(fileName);
        return Workbook.Open(filePath);
    }

    /// <summary>セルにXMLへ書き出せない文字を含むブックを用意します。</summary>
    /// <returns>呼び出し元で破棄する、編集済みのブック。</returns>
    Workbook ArrangeWorkbookThatCannotBeSerialized()
    {
        var book = ArrangeEditableBook(out _);
        try
        {
            book.Sheets["いろいろなデータ"].Cell["A1"].Value = "invalid\u0001text";
            return book;
        }
        catch
        {
            book.Dispose();
            throw;
        }
    }

    /// <summary>指定したExcelファイルの内容を先頭から読み込めるメモリストリームを用意します。</summary>
    /// <param name="fileName">入力に使うExcelファイル名。</param>
    /// <param name="writable">入力ストリームへの書き込みを許可するかどうか。</param>
    /// <returns>呼び出し元で閉じる、Excelの内容を持つストリーム。</returns>
    static MemoryStream ArrangeInputStream(string fileName = "Book1.xlsx", bool writable = true) =>
        new(File.ReadAllBytes(Path.Combine("TestData", fileName)), writable);

    /// <summary>書き込みが始まった場合に区別できるよう、対応するすべての列に元と違う値を設定します。</summary>
    static TestMappedRow ArrangeReplacementRow() =>
        new() { IntegerValue = 11, FloatingPointValue = 99.5, TextValue = "更新" };

    /// <summary>保存や編集を比較する前に、一時コピーの内容をバイト列として保持します。</summary>
    string ArrangeCopyWithOriginalBytes(out byte[] originalBytes, string fileName = "Book1.xlsx")
    {
        var filePath = temporaryFiles.Copy(fileName);
        originalBytes = File.ReadAllBytes(filePath);
        return filePath;
    }

    /// <summary>編集前の内容を保持した一時コピーを開きます。呼び出し元で閉じます。</summary>
    Workbook ArrangeEditableBookWithOriginalBytes(out string filePath, out byte[] originalBytes)
    {
        filePath = ArrangeCopyWithOriginalBytes(out originalBytes);
        return Workbook.Open(filePath);
    }

    /// <summary>固定容量の入力ストリームと、入力内容と比較する独立したバイト列を用意します。</summary>
    static MemoryStream ArrangeInputStream(out byte[] original, string fileName, bool writable = true)
    {
        original = File.ReadAllBytes(Path.Combine("TestData", fileName));
        return new([.. original], writable);
    }

    /// <summary>前置データを付けた入力を用意し、ブックの先頭までストリームを進めます。</summary>
    static MemoryStream ArrangePositionedInputStream(byte[] prefix, out byte[] original)
    {
        original = [.. prefix, .. File.ReadAllBytes(@"TestData\文字列セル.xlsx")];
        return new([.. original]) { Position = prefix.Length };
    }

    /// <summary>容量の拡張可否を指定して入力ストリームを作り、先頭から読み取れるようにします。</summary>
    static MemoryStream ArrangeExpandableInputStream(out byte[] original, string fileName, bool expandable = true)
    {
        original = File.ReadAllBytes(Path.Combine("TestData", fileName));
        var stream = expandable ? new MemoryStream() : new MemoryStream(new byte[original.Length]);
        stream.Write(original);
        stream.Position = 0;
        return stream;
    }

    /// <summary>欠落を許さないReplaceのケースで使う編集可能なテーブルブックです。</summary>
    StrictReplaceWorkbook ArrangeStrictReplaceWorkbook() => new(temporaryFiles.Copy("テーブル.xlsx"));

    /// <summary>指定した整数列の値を持つ、共通のテーブル行データを用意します。</summary>
    static TestMappedRow[] ArrangeMappedRows(params int[] integerValues) =>
        [.. integerValues.Select(it => new TestMappedRow { IntegerValue = it })];
}
