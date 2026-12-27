// Corresponds to src/vba/ovba.ts
using static ExcelForge.Conversions;
using static ExcelForge.Ovba;

namespace ExcelForge;

public static partial class Ovba
{
    /*
     * MS-OVBA Compression / Decompression
     * Reference: [MS-OVBA] §2.4.1
     *
     * VBA source code inside vbaProject.bin is stored using this custom
     * LZ77-variant compression.  Each compressed container starts with a
     * 0x01 signature byte followed by one or more 4 096-byte chunks.
     */
    // ── helpers ──────────────────────────────────────────────────────────────────
    /* Number of *offset* bits in a CopyToken at a given decompressed position */
    internal static int BitCount(int pos)
    {
        if (pos <= 16)
            return 4;
        if (pos <= 32)
            return 5;
        if (pos <= 64)
            return 6;
        if (pos <= 128)
            return 7;
        if (pos <= 256)
            return 8;
        if (pos <= 512)
            return 9;
        if (pos <= 1024)
            return 10;
        if (pos <= 2048)
            return 11;
        return 12;
    }

    // ── compress ─────────────────────────────────────────────────────────────────
    public static byte[] CompressOvba(byte[] src)
    {
        List<int> @out = new List<int>
        {
            1
        };
        var srcPos = 0;
        while (srcPos < src.Length)
        {
            var chunkStart = srcPos;
            var chunkEnd = Math.Min(srcPos + 4096, src.Length);
            // Try compressing
            var compressed = CompressChunk(src, chunkStart, chunkEnd);
            if (compressed.Count < 4096)
            {
                // compressed form is smaller
                var totalChunkSize = compressed.Count + 2;
                var header = 45056 | totalChunkSize - 3 & 4095;
                @out.AddItems(header & 255, header >> 8 & 255);
                foreach (var b in compressed)
                {
                    @out.Add(b);
                }
            }
            else
            {
                // store raw (pad to 4096 with 0x00)
                var header = 16383;
                @out.AddItems(header & 255, header >> 8 & 255);
                for (int i = chunkStart; i < chunkEnd; i++)
                    @out.Add(src[i]);
                for (int i = chunkEnd - chunkStart; i < 4096; i++)
                    @out.Add(0);
            }

            srcPos = chunkEnd;
        }

        return Bytes(@out);
    }

    internal static List<int> CompressChunk(byte[] src, int start, int end)
    {
        List<int> @out = new List<int>();
        var dp = 0;
        while (start + dp < end)
        {
            var flagByte = 0;
            var flagIdx = @out.Count;
            @out.Add(0);
            for (int bit = 0; bit < 8 && start + dp < end; bit++)
            {
                if (dp == 0)
                {
                    @out.Add(src[start]);
                    dp++;
                    continue;
                }

                var bc = BitCount(dp);
                var maxOff = 1 << bc;
                var lenBits = 16 - bc;
                var maxLen = (1 << lenBits) - 1 + 3;
                // Find longest match
                var searchStart = Math.Max(0, dp - maxOff);
                var bestOff = 0;
                var bestLen = 0;
                for (int s = searchStart; s < dp; s++)
                {
                    var len = 0;
                    while (dp + len < end - start && len < maxLen && src[start + s + len] == src[start + dp + len])
                        len++;
                    if (len > bestLen)
                    {
                        bestLen = len;
                        bestOff = dp - s;
                    }
                }

                if (bestLen >= 3)
                {
                    flagByte |= 1 << bit;
                    var token = bestOff - 1 << lenBits | bestLen - 3;
                    @out.AddItems(token & 255, token >> 8 & 255);
                    dp += bestLen;
                }
                else
                {
                    @out.Add(src[start + dp]);
                    dp++;
                }
            }

            @out[flagIdx] = flagByte;
        }

        return @out;
    }

    // ── decompress ───────────────────────────────────────────────────────────────
    public static byte[] DecompressOvba(byte[] data)
    {
        if (data.Length == 0 || data[0] != 1)
            throw new InvalidOperationException("Invalid OVBA compressed container (bad signature)");
        List<int> @out = new List<int>();
        var pos = 1;
        while (pos < data.Length)
        {
            if (pos + 1 >= data.Length)
                break;
            var header = data[pos] | data[pos + 1] << 8;
            pos += 2;
            var chunkSize = (header & 4095) + 3;
            var isCompressed = header >> 15 & 1;
            var chunkDataSize = chunkSize - 2;
            var chunkEnd = pos + chunkDataSize;
            if (isCompressed == 0)
            {
                for (int i = 0; i < 4096 && pos < data.Length; i++)
                    @out.Add(data[pos++]);
                pos = Math.Max(pos, chunkEnd);
            }
            else
            {
                var chunkDecompStart = @out.Count;
                while (pos < chunkEnd && pos < data.Length)
                {
                    var flagByte = data[pos++];
                    for (int bit = 0; bit < 8 && pos < chunkEnd && pos < data.Length; bit++)
                    {
                        if ((flagByte & 1 << bit) == 0)
                        {
                            @out.Add(data[pos++]);
                        }
                        else
                        {
                            if (pos + 1 >= data.Length)
                                break;
                            var token = data[pos] | data[pos + 1] << 8;
                            pos += 2;
                            var dp = @out.Count - chunkDecompStart;
                            var bc = BitCount(dp);
                            var lb = 16 - bc;
                            var off = (token >> lb) + 1;
                            var len = (token & (1 << lb) - 1) + 3;
                            var copyStart = @out.Count - off;
                            for (int i = 0; i < len; i++)
                                @out.Add(@out.At(copyStart + i));
                        }
                    }
                }
            }
        }

        return Bytes(@out);
    }
}
