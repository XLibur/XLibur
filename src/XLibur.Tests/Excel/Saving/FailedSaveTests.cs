using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using XLibur.Excel;
using XLibur.Excel.Exceptions;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Saving;

/// <summary>
/// A save that throws leaves the caller's file or stream as it was, and the caller sees the
/// exception the save threw (#1121, #1116).
/// </summary>
public class FailedSaveTests
{
    private static readonly byte[] CallerBytes = "what the caller's stream held"u8.ToArray();

    public enum Failure
    {
        EmptyTable,
        Validation,
    }

    public enum Destination
    {
        FileInPlace,
        StreamInPlace,
        FileAsSamePath,
        FileAsOtherPath,
        FileAsStream,
        FileAsEmptyStream,
        StreamAsOtherStream,
        StreamAsEmptyStream,
        StreamAsSameStream,
    }

    [Test]
    [MatrixDataSource]
    public async Task A_save_that_throws_leaves_the_destination_as_it_was(Failure failure, Destination destination)
    {
        var bytes = TwoSheetsWithTable();
        using var source = new TemporaryFile();
        using var other = new TemporaryFile();
        File.WriteAllBytes(source.Path, bytes);
        File.WriteAllBytes(other.Path, CallerBytes);
        using var sourceStream = new MemoryStream();
        sourceStream.Write(bytes);
        using var otherStream = new MemoryStream();
        otherStream.Write(CallerBytes);
        otherStream.Position = 0;
        using var emptyStream = new MemoryStream();

        var loadedFromFile = destination is Destination.FileInPlace or Destination.FileAsSamePath
            or Destination.FileAsOtherPath or Destination.FileAsStream or Destination.FileAsEmptyStream;
        using (var wb = loadedFromFile ? new XLWorkbook(source.Path) : new XLWorkbook(sourceStream))
        {
            var options = new SaveOptions { ValidatePackage = failure == Failure.Validation };
            wb.Worksheet("S1").Cell("C3").Value = 3;
            if (failure == Failure.Validation)
                wb.Worksheet("S1").Cell("A1").Style.Alignment.Indent = 999;
            else
                wb.Worksheet("S2").Row(2).Delete();

            Action save = destination switch
            {
                Destination.FileInPlace or Destination.StreamInPlace => () => wb.Save(options),
                Destination.FileAsSamePath => () => wb.SaveAs(source.Path, options),
                Destination.FileAsOtherPath => () => wb.SaveAs(other.Path, options),
                Destination.StreamAsSameStream => () => wb.SaveAs(sourceStream, options),
                Destination.FileAsEmptyStream or Destination.StreamAsEmptyStream => () => wb.SaveAs(emptyStream, options),
                _ => () => wb.SaveAs(otherStream, options),
            };

            if (failure == Failure.Validation)
                await Assert.That(save).ThrowsExactly<InvalidOperationException>();
            else
                await Assert.That(save).ThrowsExactly<EmptyTableException>();
        }

        var (written, before) = destination switch
        {
            Destination.FileInPlace or Destination.FileAsSamePath => (File.ReadAllBytes(source.Path), bytes),
            Destination.StreamInPlace or Destination.StreamAsSameStream => (sourceStream.ToArray(), bytes),
            Destination.FileAsOtherPath => (File.ReadAllBytes(other.Path), CallerBytes),
            Destination.FileAsEmptyStream or Destination.StreamAsEmptyStream => (emptyStream.ToArray(), Array.Empty<byte>()),
            _ => (otherStream.ToArray(), CallerBytes),
        };

        await Assert.That(written.Length).IsEqualTo(before.Length);
        await Assert.That(written.AsSpan().SequenceEqual(before)).IsTrue();
    }

    /// <summary>
    /// A Strict package is written back once, unchanged, before the save edits it. A save that throws
    /// after that leaves the file as it was all the same.
    /// </summary>
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task A_save_of_a_Strict_package_that_throws_leaves_the_destination_as_it_was(bool fromStream)
    {
        using var resource = TestHelper.GetStreamFromResource(
            TestHelper.GetResourcePath(@"TryToLoad\LO\xlsx\universal-content-strict.xlsx"));
        using var sourceStream = new MemoryStream();
        resource.CopyTo(sourceStream);
        var bytes = sourceStream.ToArray();
        using var source = new TemporaryFile();
        File.WriteAllBytes(source.Path, bytes);

        using (var wb = fromStream ? new XLWorkbook(sourceStream) : new XLWorkbook(source.Path))
        {
            wb.Worksheets.First().Cell("A1").Style.Alignment.Indent = 999;
            await Assert.That(() => wb.Save(new SaveOptions { ValidatePackage = true }))
                .ThrowsExactly<InvalidOperationException>();
        }

        var written = fromStream ? sourceStream.ToArray() : File.ReadAllBytes(source.Path);
        await Assert.That(written.Length).IsEqualTo(bytes.Length);
        await Assert.That(written.AsSpan().SequenceEqual(bytes)).IsTrue();
    }

    /// <summary>
    /// The workbook whose save failed saves once the cause is gone, to the same file or stream: the
    /// failed save may have given the model ids of parts that were never written.
    /// </summary>
    [Test]
    [MatrixDataSource]
    public async Task A_save_after_one_that_threw_writes_the_workbook(Failure failure, bool fromStream)
    {
        var bytes = TwoSheetsWithTable();
        using var source = new TemporaryFile();
        File.WriteAllBytes(source.Path, bytes);
        using var sourceStream = new MemoryStream();
        sourceStream.Write(bytes);

        using (var wb = fromStream ? new XLWorkbook(sourceStream) : new XLWorkbook(source.Path))
        {
            var options = new SaveOptions { ValidatePackage = true };
            var s1 = wb.Worksheet("S1");
            var s2 = wb.Worksheet("S2");
            s1.Cell("C3").Value = 3;
            if (failure == Failure.Validation)
            {
                s1.Cell("A1").Style.Alignment.Indent = 999;
                await Assert.That(() => wb.Save(options)).ThrowsExactly<InvalidOperationException>();
                s1.Cell("A1").Style.Alignment.Indent = 0;
            }
            else
            {
                s2.Row(2).Delete();
                await Assert.That(() => wb.Save(options)).ThrowsExactly<EmptyTableException>();
                s2.Tables.Remove("Table1");
            }

            wb.Save(options);
        }

        using var saved = fromStream ? new XLWorkbook(sourceStream) : new XLWorkbook(source.Path);
        await Assert.That(saved.Worksheet("S1").Cell("C3").Value).IsEqualTo(3);
        await Assert.That(saved.Worksheet("S2").Tables.Count()).IsEqualTo(failure == Failure.Validation ? 1 : 0);
    }

    /// <summary>
    /// An extension XLibur cannot save to is refused before the file at that path is touched, here
    /// for the file a template was opened from (#1116).
    /// </summary>
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task A_save_to_an_unsupported_extension_leaves_the_file_there(bool fromTemplate)
    {
        var bytes = TwoSheetsWithTable();
        using var file = new TemporaryFile(Path.ChangeExtension(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), ".bin"));
        File.WriteAllBytes(file.Path, bytes);

        using (var wb = fromTemplate ? XLWorkbook.OpenFromTemplate(file.Path) : NewWorkbook())
            await Assert.That(() => wb.SaveAs(file.Path)).ThrowsExactly<ArgumentException>();

        await Assert.That(File.Exists(file.Path)).IsTrue();
        await Assert.That(File.ReadAllBytes(file.Path).AsSpan().SequenceEqual(bytes)).IsTrue();

        static XLWorkbook NewWorkbook()
        {
            var wb = new XLWorkbook();
            wb.AddWorksheet().Cell("A1").Value = 1;
            return wb;
        }
    }

    public enum NewDestination
    {
        ExistingFile,
        MissingFile,
        StreamWithContent,
        EmptyStream,
    }

    /// <summary>
    /// A new workbook, or one opened from a template, has no package to edit: the save writes a
    /// whole new one. A save of it that throws leaves the caller's file or stream as it was (#1123).
    /// </summary>
    [Test]
    [MatrixDataSource]
    public async Task A_save_of_a_new_workbook_that_throws_leaves_the_destination_as_it_was(
        Failure failure, NewDestination destination, bool fromTemplate)
    {
        using var template = new TemporaryFile();
        File.WriteAllBytes(template.Path, TwoSheetsWithTable());
        using var file = new TemporaryFile();
        if (destination == NewDestination.ExistingFile)
            File.WriteAllBytes(file.Path, CallerBytes);
        using var stream = new MemoryStream();
        if (destination == NewDestination.StreamWithContent)
            stream.Write(CallerBytes);

        using (var wb = fromTemplate ? XLWorkbook.OpenFromTemplate(template.Path) : NewTwoSheetsWithTable())
        {
            var options = new SaveOptions { ValidatePackage = failure == Failure.Validation };
            if (failure == Failure.Validation)
                wb.Worksheet("S1").Cell("A1").Style.Alignment.Indent = 999;
            else
                wb.Worksheet("S2").Row(2).Delete();

            Action save = destination is NewDestination.ExistingFile or NewDestination.MissingFile
                ? () => wb.SaveAs(file.Path, options)
                : () => wb.SaveAs(stream, options);

            if (failure == Failure.Validation)
                await Assert.That(save).ThrowsExactly<InvalidOperationException>();
            else
                await Assert.That(save).ThrowsExactly<EmptyTableException>();
        }

        switch (destination)
        {
            case NewDestination.ExistingFile:
                await Assert.That(File.ReadAllBytes(file.Path).AsSpan().SequenceEqual(CallerBytes)).IsTrue();
                break;
            case NewDestination.MissingFile:
                await Assert.That(File.Exists(file.Path)).IsFalse();
                break;
            case NewDestination.StreamWithContent:
                await Assert.That(stream.ToArray().AsSpan().SequenceEqual(CallerBytes)).IsTrue();
                break;
            default:
                await Assert.That(stream.Length).IsEqualTo(0);
                break;
        }

        static XLWorkbook NewTwoSheetsWithTable()
        {
            var wb = new XLWorkbook();
            wb.AddWorksheet("S1").Cell("A1").Value = 1;
            wb.AddWorksheet("S2").Cell("A1").InsertTable(new[] { new { Name = "a" } });
            return wb;
        }
    }

    /// <summary>S1 holds a number in A1; S2 holds a table of one data row.</summary>
    private static byte[] TwoSheetsWithTable()
    {
        using var package = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("S1").Cell("A1").Value = 1;
            wb.AddWorksheet("S2").Cell("A1").InsertTable(new[] { new { Name = "a" } });
            wb.SaveAs(package);
        }

        return package.ToArray();
    }
}
