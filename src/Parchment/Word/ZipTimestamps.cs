/// <summary>
/// Pins every zip entry timestamp in a finished package to a stable date, in place.
/// </summary>
/// <remarks>
/// Zip entry timestamps come from the wall clock at the format's 2-second resolution. Entries
/// cloned from the registration snapshot keep their original stamps through a save, but a part
/// added during the render — settings, a numbering part for a list, an image — is stamped with
/// now, and <c>[Content_Types].xml</c> is re-stamped on every save. So the byte-identical
/// guarantee held only when two renders landed inside the same 2-second quantum.
/// <para>
/// This rewrites only the four timestamp bytes in each local file header and central directory
/// record. Nothing else moves: no entry reordering, no recompression, no content rewrite.
/// <c>DeterministicIoPackaging.DeterministicPackage</c> was tried first and is deliberately not
/// used — it is built for snapshot normalization and rewrites entry content (png chunks, core
/// properties), which loses document content the render put there on purpose.
/// </para>
/// </remarks>
static class ZipTimestamps
{
    // 2020-01-01 00:00:00, matching DeterministicIoPackaging's StableDate so packages normalized
    // by either read the same. DOS date packs as year-1980 << 9 | month << 5 | day.
    internal static readonly DateTime StableDate = new(2020, 1, 1);
    const ushort stableDosDate = (2020 - 1980) << 9 | 1 << 5 | 1;
    const ushort stableDosTime = 0;

    const uint centralDirectorySignature = 0x02014b50;
    const uint localHeaderSignature = 0x04034b50;
    const uint endOfCentralDirectorySignature = 0x06054b50;

    public static void Pin(Span<byte> package)
    {
        var endOfCentralDirectory = FindEndOfCentralDirectory(package);
        var entryCount = ReadUInt16(package, endOfCentralDirectory + 10);
        var offset = checked((int) ReadUInt32(package, endOfCentralDirectory + 16));

        // 0xFFFF entries / 0xFFFFFFFF offset are the zip64 escape values. A docx never gets close,
        // and silently skipping entries would silently break the guarantee.
        if (entryCount == ushort.MaxValue)
        {
            throw new InvalidOperationException("Zip64 archives are not supported.");
        }

        for (var i = 0; i < entryCount; i++)
        {
            if (ReadUInt32(package, offset) != centralDirectorySignature)
            {
                throw new InvalidOperationException($"Malformed central directory at offset {offset}.");
            }

            WriteUInt16(package, offset + 12, stableDosTime);
            WriteUInt16(package, offset + 14, stableDosDate);

            var localHeader = checked((int) ReadUInt32(package, offset + 42));
            if (ReadUInt32(package, localHeader) != localHeaderSignature)
            {
                throw new InvalidOperationException($"Malformed local header at offset {localHeader}.");
            }

            WriteUInt16(package, localHeader + 10, stableDosTime);
            WriteUInt16(package, localHeader + 12, stableDosDate);

            var nameLength = ReadUInt16(package, offset + 28);
            var extraLength = ReadUInt16(package, offset + 30);
            var commentLength = ReadUInt16(package, offset + 32);
            offset += 46 + nameLength + extraLength + commentLength;
        }
    }

    static int FindEndOfCentralDirectory(ReadOnlySpan<byte> package)
    {
        // The record is 22 bytes plus an optional trailing comment of up to 64k. These packages
        // carry no comment, so the first candidate is the match; the scan is bounded anyway.
        var lowest = Math.Max(0, package.Length - 22 - ushort.MaxValue);
        for (var i = package.Length - 22; i >= lowest; i--)
        {
            if (ReadUInt32(package, i) == endOfCentralDirectorySignature)
            {
                return i;
            }
        }

        throw new InvalidOperationException("End-of-central-directory record not found.");
    }

    static ushort ReadUInt16(ReadOnlySpan<byte> package, int index) =>
        (ushort) (package[index] | package[index + 1] << 8);

    static uint ReadUInt32(ReadOnlySpan<byte> package, int index) =>
        (uint) (package[index] | package[index + 1] << 8 | package[index + 2] << 16 | package[index + 3] << 24);

    static void WriteUInt16(Span<byte> package, int index, ushort value)
    {
        package[index] = (byte) value;
        package[index + 1] = (byte) (value >> 8);
    }
}
