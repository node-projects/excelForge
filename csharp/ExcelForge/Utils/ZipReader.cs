// Corresponds to src/utils/zipReader.ts
using static ExcelForge.Conversions;
using static ExcelForge.ZipReader;

namespace ExcelForge;

/*
 * Minimal ZIP reader — reads ZIP archives produced by Excel and other tools.
 * Handles STORE (method=0) and DEFLATE (method=8) compressed entries.
 */
public record ZipReadEntry
{
    public string Name { get; set; }
    public byte[] Data { get; set; }
}

public static partial class ZipReader
{
    internal static int ReadUint16LE(byte[] buf, int o)
    {
        return buf[o] | buf[o + 1] << 8;
    }

    internal static int ReadUint32LE(byte[] buf, int o)
    {
        return (buf[o] | buf[o + 1] << 8 | buf[o + 2] << 16 | buf[o + 3] << 24) >>> 0;
    }

    private static async Task<byte[]> InflateAsync(byte[] data)
    {
        using var input = new MemoryStream(data);
        using var stream = new System.IO.Compression.DeflateStream(input, System.IO.Compression.CompressionMode.Decompress);
        using var output = new MemoryStream();
        await stream.CopyToAsync(output);
        return output.ToArray();
    }

    public static async Task<Dictionary<string, ZipReadEntry>> ReadZip(byte[] data)
    {
        var dec = Encoding.UTF8;
        var entries = new Dictionary<string, ZipReadEntry>();
        // Find End of Central Directory (search from end)
        var eocdPos = -1;
        for (int i = data.Length - 22; i >= 0; i--)
        {
            if (data[i] == 80 && data[i + 1] == 75 && data[i + 2] == 5 && data[i + 3] == 6)
            {
                eocdPos = i;
                break;
            }
        }

        if (eocdPos < 0)
            throw new InvalidOperationException("Not a valid ZIP file (EOCD not found)");
        var cdOffset = ReadUint32LE(data, eocdPos + 16);
        var cdCount = ReadUint16LE(data, eocdPos + 8);
        var pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            if (ReadUint32LE(data, pos) != 33639248)
                throw new InvalidOperationException("Invalid central directory entry");
            var method = ReadUint16LE(data, pos + 10);
            var compSize = ReadUint32LE(data, pos + 20);
            var uncompSize = ReadUint32LE(data, pos + 24);
            var nameLen = ReadUint16LE(data, pos + 28);
            var extraLen = ReadUint16LE(data, pos + 30);
            var commentLen = ReadUint16LE(data, pos + 32);
            var localOffset = ReadUint32LE(data, pos + 42);
            var nameBytes = data.SliceRange(pos + 46, pos + 46 + nameLen);
            var name = dec.GetString(nameBytes);
            pos += 46 + nameLen + extraLen + commentLen;
            // Read local file header
            var lhBase = localOffset;
            if (ReadUint32LE(data, lhBase) != 67324752)
                throw new InvalidOperationException("Invalid local file header");
            var lhNameLen = ReadUint16LE(data, lhBase + 26);
            var lhExtraLen = ReadUint16LE(data, lhBase + 28);
            var dataStart = lhBase + 30 + lhNameLen + lhExtraLen;
            var compData = data.SliceRange(dataStart, dataStart + compSize);
            byte[] fileData = default;
            if (method == 0)
            {
                // STORE — no compression
                fileData = compData.SliceRange();
            }
            else if (method == 8)
            {
                // DEFLATE
                fileData = await InflateAsync(compData);
            }
            else
            {
                // Unknown method — store raw, best effort
                fileData = compData.SliceRange();
            }

            // Skip directory entries
            if (!name.EndsWith("/"))
            {
                entries[name] = new ZipReadEntry
                {
                    Name = name,
                    Data = fileData
                };
            }
        }

        return entries;
    }

    /* Decode a ZIP entry as UTF-8 string */
    public static string EntryText(ZipReadEntry entry)
    {
        return Encoding.UTF8.GetString(entry.Data);
    }
}
