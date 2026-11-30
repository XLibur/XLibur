using System;
using System.IO;
using System.Threading.Tasks;
using XLibur.Excel.IO;

namespace XLibur.Tests.Excel.IO;

public class ByteSegmentsTests
{
    [Test]
    [Arguments(0, 16)]
    [Arguments(1, 16)]
    [Arguments(65_536, 4_096)]
    [Arguments(65_537, 1)]
    [Arguments(200_000, 7)]
    [Arguments(200_000, 8_192)]
    [Arguments(200_000, 150_000)]
    public async Task A_copy_reads_back_as_the_bytes_it_was_made_from(int length, int readLength)
    {
        var bytes = new byte[length];
        new Random(length).NextBytes(bytes);

        var copy = ByteSegments.CopyOf(bytes);
        using var read = new MemoryStream();
        using (var stream = copy.OpenRead())
        {
            var buffer = new byte[readLength];
            int count;
            while ((count = stream.Read(buffer, 0, buffer.Length)) > 0)
                read.Write(buffer, 0, count);
        }

        await Assert.That(copy.Length).IsEqualTo(length);
        await Assert.That(read.ToArray().AsSpan().SequenceEqual(bytes)).IsTrue();
    }
}
