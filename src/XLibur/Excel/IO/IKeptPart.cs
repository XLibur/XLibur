using System.IO;

namespace XLibur.Excel.IO;

/// <summary>
/// The bytes of a worksheet part that a waiting sheet keeps until its cells are read: a lease on the
/// pooled buffer the part was inflated into, or a copy of them (<see cref="ByteSegments"/>).
/// </summary>
internal interface IKeptPart
{
    /// <summary>The bytes this part keeps in memory, which the workbook's budget counts.</summary>
    int HeldBytes { get; }

    /// <summary>A stream over the kept bytes, from their start.</summary>
    Stream OpenRead();

    /// <summary>Lets go of the bytes. Called once.</summary>
    void Release();
}
