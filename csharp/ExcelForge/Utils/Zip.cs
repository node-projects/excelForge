// Corresponds to src/utils/zip.ts
using static ExcelForge.Conversions;
using static ExcelForge.Zip;

namespace ExcelForge;

public static partial class Zip
{
    /*
     * ZIP writer with real DEFLATE compression — zero external dependencies.
     *
     * Compression pipeline:
     *   LZ77 (lazy matching, hash chains) → Huffman coding (dynamic trees)
     *
     * Compression levels:
     *   0  = STORE   (no compression, fastest)
     *   1  = FAST    (LZ77 + fixed Huffman, good speed)
     *   6  = DEFAULT (LZ77 lazy + dynamic Huffman, balanced — default)
     *   9  = BEST    (maximum LZ77 effort + dynamic Huffman, smallest output)
     *
     * The ZIP format uses raw DEFLATE (method 8) inside local file entries.
     * XML entries (the bulk of an XLSX) compress to ~10–20% of original size.
     */
    // ─── CRC-32 ───────────────────────────────────────────────────────────────────
    internal static int[] _crcTable = null;
    internal static int[] Crc32Table()
    {
        if (_crcTable != null)
            return _crcTable;
        _crcTable = new int[256];
        for (int i = 0; i < 256; i++)
        {
            var c = i;
            for (int j = 0; j < 8; j++)
                c = (c & 1) != 0 ? unchecked((int)3988292384u) ^ c >>> 1 : c >>> 1;
            _crcTable[i] = c;
        }

        return _crcTable;
    }

    internal static int Crc32(byte[] data)
    {
        var t = Crc32Table();
        var crc = unchecked((int)4294967295u);
        for (int i = 0; i < data.Length; i++)
            crc = crc >>> 8 ^ t[(crc ^ data[i]) & 255];
        return (crc ^ unchecked((int)4294967295u)) >>> 0;
    }
}

// ─── Bit writer ───────────────────────────────────────────────────────────────
public class BitWriter
{
    public byte[] Buf { get; set; }
    public int Pos { get; set; } = 0;

    private int Bits = 0;
    private int BitLen = 0;
    public BitWriter(int initialSize = 65536)
    {
        Buf = new byte[initialSize];
    }

    private void Grow()
    {
        var next = new byte[(Buf.Length * 2)];
        Buf.CopyTo(next, 0);
        Buf = next;
    }

    public void WriteBits(int val, int n)
    {
        Bits |= (val & (1 << n) - 1) << BitLen;
        BitLen += n;
        while (BitLen >= 8)
        {
            if (Pos >= Buf.Length)
                Grow();
            Buf[Pos++] = (byte)(Bits & 255);
            Bits >>>= 8;
            BitLen -= 8;
        }
    }

    public void WriteByte(int b)
    {
        if (Pos >= Buf.Length)
            Grow();
        Buf[Pos++] = (byte)b;
    }

    public void Flush()
    {
        if (BitLen > 0)
        {
            WriteByte(Bits & 255);
            Bits = 0;
            BitLen = 0;
        }
    }

    public byte[] ToBytes()
    {
        return Buf.SliceRange(0, Pos);
    }
}

public static partial class Zip
{
    // ─── Huffman coding ───────────────────────────────────────────────────────────
    /* Build canonical Huffman code lengths from symbol frequencies */
    internal static byte[] BuildCodeLengths(int[] freq, int maxBits)
    {
        var n = freq.Length;
        var lengths = new byte[n];
        var nonZero = new List<int>();
        for (int i = 0; i < n; i++)
            if (freq[i] > 0)
                nonZero.Add(i);
        if (nonZero.Count == 0)
            return lengths;
        if (nonZero.Count == 1)
        {
            lengths[nonZero.At(0)] = (byte)1;
            return lengths;
        }

        // Standard Huffman + clamp to maxBits, using binary min-heap
        List<HuffmanNode> heap = nonZero.Select((s) => new HuffmanNode { Freq = freq[s], Sym = s }).ToList();
        // Build binary min-heap (heapify)
        void siftDown(List<HuffmanNode> arr, int i, int end)
        {
            while (true)
            {
                var min = i;
                var l = 2 * i + 1;
                var r = 2 * i + 2;
                if (l < end && arr.At(l).Freq < arr.At(min).Freq)
                    min = l;
                if (r < end && arr.At(r).Freq < arr.At(min).Freq)
                    min = r;
                if (min == i)
                    break;
                var tmp = arr.At(i);
                arr[i] = arr.At(min);
                arr[min] = tmp;
                i = min;
            }
        }

        // Heapify
        for (int i = (heap.Count >> 1) - 1; i >= 0; i--)
            siftDown(heap, i, heap.Count);
        // Extract-min and merge
        var hSize = heap.Count;
        while (hSize > 1)
        {
            var a = heap.At(0);
            heap[0] = heap.At(--hSize);
            siftDown(heap, 0, hSize);
            var b = heap.At(0);
            heap[0] = new HuffmanNode
            {
                Freq = a.Freq + b.Freq,
                Sym = -1,
                Left = a,
                Right = b
            };
            siftDown(heap, 0, hSize);
        }

        // Assign depths
        void setDepth(HuffmanNode node, int depth)
        {
            if (node == null)
                return;
            if (node.Sym >= 0)
            {
                lengths[node.Sym] = (byte)Math.Min(depth, maxBits);
                return;
            }

            setDepth(node.Left, depth + 1);
            setDepth(node.Right, depth + 1);
        }

        setDepth(heap.At(0), 0);
        // Verify Kraft inequality: sum of 2^(maxBits - len_i) must equal 2^maxBits.
        // setDepth already clamps to maxBits, but clamping can over-allocate code space.
        {
            int computeKraft()
            {
                var k = 0;
                for (int i = 0; i < n; i++)
                    if (lengths[i] > 0)
                        k += 1 << maxBits - lengths[i];
                return k;
            }

            var target = 1 << maxBits;
            var kraft = computeKraft();
            if (kraft > target)
            {
                // Push symbols at shorter lengths to longer ones until Kraft is satisfied
                var toFix = kraft - target;
                for (int bl = maxBits - 1; bl >= 1 && toFix > 0; bl--)
                {
                    var freed = 1 << maxBits - bl - 1;
                    for (int i = 0; i < n && toFix > 0; i++)
                    {
                        if (lengths[i] == bl)
                        {
                            lengths[i] = (byte)(bl + 1);
                            toFix -= freed;
                        }
                    }
                }
            }

            // Fix under-allocation caused by over-correction:
            // shortening a symbol from maxBits to maxBits-1 adds exactly 1 Kraft unit
            kraft = computeKraft();
            while (kraft < target)
            {
                var @fixed = false;
                for (int i = 0; i < n; i++)
                {
                    if (lengths[i] == maxBits)
                    {
                        lengths[i]--;
                        kraft++;
                        @fixed = true;
                        break;
                    }
                }

                if (!@fixed)
                    break;
            }
        }

        return lengths;
    }

    /* Build canonical codes from lengths */
    internal static int[] BuildCodes(byte[] lengths)
    {
        var maxLen = lengths.Max();
        var blCount = new int[(maxLen + 1)];
        foreach (var l in lengths)
        {
            if (l > 0)
                blCount[l]++;
        }

        var nextCode = new int[(maxLen + 1)];
        var code = 0;
        for (int bits = 1; bits <= maxLen; bits++)
        {
            code = code + blCount[bits - 1] << 1;
            nextCode[bits] = code;
        }

        var codes = new int[lengths.Length];
        for (int i = 0; i < lengths.Length; i++)
        {
            if (lengths[i] > 0)
                codes[i] = nextCode[lengths[i]]++;
        }

        return codes;
    }

    /* Reverse bits (for DEFLATE bit ordering) */
    internal static int ReverseBits(int val, int len)
    {
        var r = 0;
        for (int i = 0; i < len; i++)
        {
            r = r << 1 | val & 1;
            val >>= 1;
        }

        return r;
    }

    // ─── Fixed Huffman tables (DEFLATE spec RFC 1951) ─────────────────────────────
    internal static byte[] FixedLitLengths()
    {
        var l = new byte[288];
        for (int i = 0; i <= 143; i++)
            l[i] = (byte)8;
        for (int i = 144; i <= 255; i++)
            l[i] = (byte)9;
        for (int i = 256; i <= 279; i++)
            l[i] = (byte)7;
        for (int i = 280; i <= 287; i++)
            l[i] = (byte)8;
        return l;
    }

    internal static byte[] FixedDistLengths()
    {
        var l = new byte[32];
        l.Filled((byte)5);
        return l;
    }

    // ─── DEFLATE length/distance tables ───────────────────────────────────────────
    // Length: extra bits and base values for symbols 257–285
    internal static List<int> LENGTH_EXTRA = new List<int>
    {
        0,
        0,
        0,
        0,
        0,
        0,
        0,
        0,
        1,
        1,
        1,
        1,
        2,
        2,
        2,
        2,
        3,
        3,
        3,
        3,
        4,
        4,
        4,
        4,
        5,
        5,
        5,
        5,
        0,
        0,
        0
    };
    internal static List<int> LENGTH_BASE = new List<int>
    {
        3,
        4,
        5,
        6,
        7,
        8,
        9,
        10,
        11,
        13,
        15,
        17,
        19,
        23,
        27,
        31,
        35,
        43,
        51,
        59,
        67,
        83,
        99,
        115,
        131,
        163,
        195,
        227,
        258,
        0,
        0
    };
    // Distance: extra bits and base values for codes 0–29
    internal static List<int> DIST_EXTRA = new List<int>
    {
        0,
        0,
        0,
        0,
        1,
        1,
        2,
        2,
        3,
        3,
        4,
        4,
        5,
        5,
        6,
        6,
        7,
        7,
        8,
        8,
        9,
        9,
        10,
        10,
        11,
        11,
        12,
        12,
        13,
        13
    };
    internal static List<int> DIST_BASE = new List<int>
    {
        1,
        2,
        3,
        4,
        5,
        7,
        9,
        13,
        17,
        25,
        33,
        49,
        65,
        97,
        129,
        193,
        257,
        385,
        513,
        769,
        1025,
        1537,
        2049,
        3073,
        4097,
        6145,
        8193,
        12289,
        16385,
        24577
    };
    // Pre-built lookup table: length (3–258) → [symbol, extraBits, extraVal]
    internal static List<List<int>> _lenLUT = Enumerable.Repeat(default(List<int>), 259).ToList();
    internal static List<int> LenCode(int len)
    {
        return _lenLUT.At(len);
    }

    // Pre-built lookup table: distance (1–32768) → [symbol, extraBits, extraVal]
    internal static List<List<int>> _distLUT = Enumerable.Repeat(default(List<int>), 32769).ToList();
    internal static List<int> DistCode(int dist)
    {
        return _distLUT.At(dist);
    }

    // ─── LZ77 ─────────────────────────────────────────────────────────────────────
    internal static int WSIZE = 32768;
    internal static int MAX_MATCH = 258;
    internal static int MIN_MATCH = 3;
    internal static int CHAIN_LEN_FAST = 8;
    internal static int CHAIN_LEN_DEFAULT = 32;
    internal static int CHAIN_LEN_BEST = 128;
}

/*
 * Compact token storage: avoids per-token object allocation.
 * Tokens are stored in parallel typed arrays:
 *   litLen[i] > 0, dist[i] === 0  → literal (litLen = byte value + 1, so 1–256)
 *   litLen[i] > 0, dist[i] > 0    → match (litLen = length, dist = distance)
 */
public record Tokens
{
    public int[] LitLen { get; set; }
    public int[] Dist { get; set; }
    public int Count { get; set; }
}

public static partial class Zip
{
    internal static Tokens Lz77(byte[] data, int effort)
    {
        int chainLen = effort <= 1 ? CHAIN_LEN_FAST : (effort <= 6 ? CHAIN_LEN_DEFAULT : CHAIN_LEN_BEST);
        var n = data.Length;
        // Worst case: every byte is a literal
        var cap = Math.Min(n + 1, 65536);
        var litLen = new int[cap];
        var dist = new int[cap];
        var count = 0;
        void ensure()
        {
            if (count >= cap)
            {
                cap = cap * 2;
                var nl = new int[cap];
                litLen.CopyTo(nl, 0);
                litLen = nl;
                var nd = new int[cap];
                dist.CopyTo(nd, 0);
                dist = nd;
            }
        }

        // Hash table: 3-byte hash → most recent position
        var HSIZE = 65536;
        var head = new int[HSIZE].Filled(-1);
        var prev = new int[Math.Min(n, WSIZE)].Filled(-1);
        int hash3(int pos)
        {
            return ((data[pos] * 4129 ^ data[pos + 1] * 155 ^ data[pos + 2]) & HSIZE - 1) >>> 0;
        }

        var i = 0;
        void emitLit(int b)
        {
            ensure();
            litLen[count] = b + 1;
            dist[count] = 0;
            count++;
        }

        void emitMatch(int len, int d)
        {
            ensure();
            litLen[count] = len;
            dist[count] = d;
            count++;
        }

        while (i < n)
        {
            if (i + 2 >= n)
            {
                emitLit(data[i++]);
                continue;
            }

            var h = hash3(i);
            var matchLen = MIN_MATCH - 1;
            var matchDist = 0;
            var chain = head[h];
            var steps = 0;
            while (chain >= 0 && steps < chainLen)
            {
                var d = i - chain;
                if (d > WSIZE)
                    break;
                var mLen = 0;
                var limit = Math.Min(MAX_MATCH, n - i);
                while (mLen < limit && data[chain + mLen] == data[i + mLen])
                    mLen++;
                if (mLen > matchLen)
                {
                    matchLen = mLen;
                    matchDist = d;
                }

                if (matchLen == MAX_MATCH)
                    break;
                chain = prev[chain & WSIZE - 1];
                steps++;
            }

            // Update hash chain
            prev[i & WSIZE - 1] = head[h];
            head[h] = i;
            if (matchLen >= MIN_MATCH)
            {
                // Lazy matching: check if next byte produces a longer match
                if (effort >= 6 && i + 3 < n)
                {
                    var h2 = hash3(i + 1);
                    var chain2 = head[h2];
                    var lazyLen = 0;
                    var lazyDist = 0;
                    var steps2 = 0;
                    while (chain2 >= 0 && steps2 < chainLen)
                    {
                        var d2 = i + 1 - chain2;
                        if (d2 > WSIZE)
                            break;
                        var ml = 0;
                        var lim = Math.Min(MAX_MATCH, n - i - 1);
                        while (ml < lim && data[chain2 + ml] == data[i + 1 + ml])
                            ml++;
                        if (ml > lazyLen)
                        {
                            lazyLen = ml;
                            lazyDist = d2;
                        }

                        chain2 = prev[chain2 & WSIZE - 1];
                        steps2++;
                    }

                    if (lazyLen > matchLen + 1)
                    {
                        emitLit(data[i]);
                        i++;
                        prev[i & WSIZE - 1] = head[h2];
                        head[h2] = i;
                        emitMatch(lazyLen, lazyDist);
                        for (int k = 1; k < lazyLen; k++)
                        {
                            i++;
                            if (i + 2 < n)
                            {
                                var hk = hash3(i);
                                prev[i & WSIZE - 1] = head[hk];
                                head[hk] = i;
                            }
                        }

                        i++;
                        continue;
                    }
                }

                emitMatch(matchLen, matchDist);
                for (int k = 0; k < matchLen; k++)
                {
                    if (i + k + 2 < n)
                    {
                        var hk = hash3(i + k);
                        prev[i + k & WSIZE - 1] = head[hk];
                        head[hk] = i + k;
                    }
                }

                i += matchLen;
            }
            else
            {
                emitLit(data[i++]);
            }
        }

        return new Tokens
        {
            LitLen = litLen,
            Dist = dist,
            Count = count
        };
    }

    // ─── DEFLATE block encoder ─────────────────────────────────────────────────────
    /* Encode code-length tree for dynamic Huffman (DEFLATE §3.2.7) */
    internal static void EncodeCodeLengths(List<int> lengths, BitWriter bw, int[] clCodes, byte[] clLens)
    {
        var i = 0;
        while (i < lengths.Count)
        {
            var l = lengths.At(i);
            if (l == 0)
            {
                // Count zeros
                var run = 0;
                while (i + run < lengths.Count && lengths.At(i + run) == 0 && run < 138)
                    run++;
                if (run < 3)
                {
                    bw.WriteBits(ReverseBits(clCodes[0], clLens[0]), clLens[0]);
                    i++;
                }
                else if (run <= 10)
                {
                    bw.WriteBits(ReverseBits(clCodes[17], clLens[17]), clLens[17]);
                    bw.WriteBits(run - 3, 3);
                    i += run;
                }
                else
                {
                    bw.WriteBits(ReverseBits(clCodes[18], clLens[18]), clLens[18]);
                    bw.WriteBits(run - 11, 7);
                    i += run;
                }
            }
            else
            {
                bw.WriteBits(ReverseBits(clCodes[l], clLens[l]), clLens[l]);
                i++;
                // Check for repeat
                var run = 0;
                while (i + run < lengths.Count && lengths.At(i + run) == l && run < 6)
                    run++;
                if (run >= 3)
                {
                    bw.WriteBits(ReverseBits(clCodes[16], clLens[16]), clLens[16]);
                    bw.WriteBits(run - 3, 2);
                    i += run;
                }
            }
        }
    }

    internal static void DeflateBlock(Tokens tokens, BitWriter bw, bool isLast, bool useDynamic)
    {
        // Count frequencies
        var litFreq = new int[286];
        var distFreq = new int[30];
        litFreq[256] = 1;
        var parts1 = tokens;
        var tLitLen = parts1.LitLen;
        var tDist = parts1.Dist;
        var tCount = parts1.Count;
        for (int t = 0; t < tCount; t++)
        {
            if (tDist[t] == 0)
            {
                // literal: stored as byte+1
                litFreq[tLitLen[t] - 1]++;
            }
            else
            {
                var parts2 = LenCode(tLitLen[t]);
                var lSym = parts2.At(0);
                litFreq[lSym]++;
                var parts3 = DistCode(tDist[t]);
                var dSym = parts3.At(0);
                distFreq[dSym]++;
            }
        }

        byte[] litLens = default;
        byte[] distLens = default;
        int[] litCodes = default;
        int[] distCodes = default;
        if (useDynamic)
        {
            // Dynamic Huffman
            litLens = BuildCodeLengths(litFreq, 15);
            distLens = BuildCodeLengths(distFreq, 15);
            // Ensure dist tree is non-empty
            if (distLens.All((l) => l == 0))
            {
                distLens[0] = (byte)1;
            }

            litCodes = BuildCodes(litLens);
            distCodes = BuildCodes(distLens);
            // Build code-length alphabet
            var hlit = FindMaxUsed(litLens, 257, 286) + 1;
            var hdist = FindMaxUsed(distLens, 1, 30) + 1;
            var allLens = (List<int>)[.. litLens.SliceRange(0, hlit), .. distLens.SliceRange(0, hdist)];
            var clFreq = new int[19];
            // Simulate RLE to count frequencies
            SimulateCL(allLens, clFreq);
            var CL_ORDER = new List<int>
            {
                16,
                17,
                18,
                0,
                8,
                7,
                9,
                6,
                10,
                5,
                11,
                4,
                12,
                3,
                13,
                2,
                14,
                1,
                15
            };
            var clLens_ = BuildCodeLengths(clFreq, 7);
            var clCodes = BuildCodes(clLens_);
            var hclen = FindMaxUsedArr(CL_ORDER.Select((i) => (int)clLens_[i]).ToList(), 4, 19) + 1;
            bw.WriteBits(isLast ? 1 : 0, 1);
            bw.WriteBits(2, 2);
            bw.WriteBits(hlit - 257, 5);
            bw.WriteBits(hdist - 1, 5);
            bw.WriteBits(hclen - 4, 4);
            for (int i = 0; i < hclen; i++)
                bw.WriteBits(clLens_[CL_ORDER.At(i)], 3);
            EncodeCodeLengths(allLens, bw, clCodes, clLens_);
        }
        else
        {
            // Fixed Huffman
            litLens = FixedLitLengths();
            distLens = FixedDistLengths();
            litCodes = BuildCodes(litLens);
            distCodes = BuildCodes(distLens);
            bw.WriteBits(isLast ? 1 : 0, 1);
            bw.WriteBits(1, 2);
        }

        // Emit tokens
        for (int t = 0; t < tCount; t++)
        {
            if (tDist[t] == 0)
            {
                var sym = tLitLen[t] - 1;
                var l = litLens[sym];
                bw.WriteBits(ReverseBits(litCodes[sym], l), l);
            }
            else
            {
                var parts4 = LenCode(tLitLen[t]);
                var lSym = parts4.At(0);
                var lExtra = parts4.At(1);
                var lVal = parts4.At(2);
                var ll = litLens[lSym];
                bw.WriteBits(ReverseBits(litCodes[lSym], ll), ll);
                if (lExtra > 0)
                    bw.WriteBits(lVal, lExtra);
                var parts5 = DistCode(tDist[t]);
                var dSym = parts5.At(0);
                var dExtra = parts5.At(1);
                var dVal = parts5.At(2);
                var dl = distLens[dSym];
                bw.WriteBits(ReverseBits(distCodes[dSym], dl), dl);
                if (dExtra > 0)
                    bw.WriteBits(dVal, dExtra);
            }
        }

        // End of block
        var eobLen = litLens[256];
        bw.WriteBits(ReverseBits(litCodes[256], eobLen), eobLen);
    }

    internal static int FindMaxUsed(byte[] arr, int min, int max)
    {
        var r = min - 1;
        for (int i = min; i < Math.Min(arr.Length, max); i++)
            if (arr[i] > 0)
                r = i;
        return Math.Max(r, min - 1);
    }

    internal static int FindMaxUsedArr(List<int> arr, int min, int max)
    {
        var r = min - 1;
        for (int i = min; i < Math.Min(arr.Count, max); i++)
            if (arr.At(i) > 0)
                r = i;
        return Math.Max(r, min - 1);
    }

    internal static void SimulateCL(List<int> lengths, int[] freq)
    {
        var i = 0;
        while (i < lengths.Count)
        {
            var l = lengths.At(i);
            if (l == 0)
            {
                var run = 0;
                while (i + run < lengths.Count && lengths.At(i + run) == 0 && run < 138)
                    run++;
                if (run < 3)
                {
                    freq[0]++;
                    i++;
                }
                else if (run <= 10)
                {
                    freq[17]++;
                    i += run;
                }
                else
                {
                    freq[18]++;
                    i += run;
                }
            }
            else
            {
                freq[l]++;
                i++;
                var run = 0;
                while (i + run < lengths.Count && lengths.At(i + run) == l && run < 6)
                    run++;
                if (run >= 3)
                {
                    freq[16]++;
                    i += run;
                }
            }
        }
    }

    // ─── Main deflate function ─────────────────────────────────────────────────────
    /* BLOCK_SIZE: split input into blocks of this size for better streaming */
    internal static int BLOCK_SIZE = 65536;
    /*
     * Compress data using DEFLATE (raw, no zlib wrapper).
     * @param data  Input bytes
     * @param level 0=store, 1=fast, 6=default, 9=best
     */
    public static byte[] DeflateRaw(byte[] data, int level = 6)
    {
        if (level == 0)
        {
            // STORE blocks
            var bw16 = new BitWriter();
            var offset17 = 0;
            while (offset17 < data.Length || data.Length == 0)
            {
                var size = Math.Min(BLOCK_SIZE, data.Length - offset17);
                var isLast = offset17 + size >= data.Length;
                bw16.Flush();
                bw16.WriteBits(isLast ? 1 : 0, 1);
                bw16.WriteBits(0, 2);
                bw16.Flush();
                // Write len and ~len
                var len = size;
                bw16.WriteByte(len & 255);
                bw16.WriteByte(len >> 8 & 255);
                bw16.WriteByte((~len) & 255);
                bw16.WriteByte((~len) >> 8 & 255);
                // Ensure capacity and copy block
                while (bw16.Pos + size > bw16.Buf.Length)
                {
                    var n = new byte[(bw16.Buf.Length * 2)];
                    bw16.Buf.CopyTo(n, 0);
                    bw16.Buf = n;
                }

                data.SliceRange(offset17, offset17 + size).CopyTo(bw16.Buf, bw16.Pos);
                bw16.Pos += size;
                offset17 += size;
                if (data.Length == 0)
                    break;
            }

            return bw16.ToBytes();
        }

        var effort = Math.Max(1, Math.Min(9, level));
        var useDynamic = effort >= 2;
        var bw = new BitWriter();
        // Split into blocks and compress each
        var offset = 0;
        while (offset < data.Length || data.Length == 0)
        {
            var chunk = data.SliceRange(offset, offset + BLOCK_SIZE);
            var isLast = offset + BLOCK_SIZE >= data.Length;
            var tokens = Lz77(chunk, effort);
            DeflateBlock(tokens, bw, isLast, useDynamic);
            offset += chunk.Length;
            if (data.Length == 0)
            {
                DeflateBlock(new Tokens { LitLen = new int[0], Dist = new int[0], Count = 0 }, bw, true, useDynamic);
                break;
            }
        }

        bw.Flush();
        return bw.ToBytes();
    }

    // ─── ZIP writer ───────────────────────────────────────────────────────────────
    internal static void WriteUint16LE(byte[] buf, int o, int v)
    {
        buf[o] = (byte)(v & 255);
        buf[o + 1] = (byte)(v >> 8 & 255);
    }

    internal static void WriteUint32LE(byte[] buf, int o, int v)
    {
        buf[o] = (byte)(v & 255);
        buf[o + 1] = (byte)(v >> 8 & 255);
        buf[o + 2] = (byte)(v >> 16 & 255);
        buf[o + 3] = (byte)(v >> 24 & 255);
    }

    internal static Encoding textEnc = Encoding.UTF8;
}

public record ZipEntry
{
    public string Name { get; set; }
    public byte[] Data { get; set; }
    /* Override per-entry compression level (0–9). Default: uses buildZip's level */
    public int? Level { get; set; }
}

public record ZipOptions
{
    /*
   * Compression level for all entries (unless overridden per-entry).
   * 0 = STORE (no compression)
   * 1 = fastest
   * 6 = default (good balance — recommended for XLSX)
   * 9 = maximum compression (slower)
   * Default: 6
   */
    public int? Level { get; set; }
    /*
   * File extensions that should always be stored uncompressed
   * (e.g. already-compressed images).
   * Default: ['png', 'jpg', 'jpeg', 'gif', 'tiff', 'emf', 'wmf']
   */
    public List<string> NoCompress { get; set; }
}

public static partial class Zip
{
    internal static HashSet<string> DEFAULT_NO_COMPRESS = new HashSet<string>(new List<string> { "png", "jpg", "jpeg", "gif", "tiff", "emf", "wmf", "bmp", "webp" });
    public static byte[] BuildZip(List<ZipEntry> entries, ZipOptions opts = null)
    {
        opts ??= new ZipOptions();
        var globalLevel = opts.Level ?? 6;
        HashSet<string> noCompress = opts.NoCompress != null ? new HashSet<string>(opts.NoCompress.Select((e) => e.ToLowerInvariant()).ToList()) : DEFAULT_NO_COMPRESS;
        List<byte[]> localParts = new List<byte[]>
        {
        };
        List<byte[]> centralDir = new List<byte[]>
        {
        };
        var offset = 0;
        foreach (var entry in entries)
        {
            var nameBytes = textEnc.GetBytes(entry.Name);
            var ext = entry.Name.SplitParts(".").Pop()?.ToLowerInvariant() ?? "";
            // Decide compression level for this entry
            var entryLevel = entry.Level ?? (noCompress.Contains(ext) ? 0 : globalLevel);
            var useDeflate = entryLevel > 0 && entry.Data.Length > 0;
            var rawCrc = Crc32(entry.Data);
            byte[] compData = default;
            int method = default;
            if (useDeflate)
            {
                compData = DeflateRaw(entry.Data, entryLevel);
                // Only use compressed data if it's actually smaller
                if (compData.Length >= entry.Data.Length)
                {
                    compData = entry.Data;
                    method = 0;
                }
                else
                {
                    method = 8;
                }
            }
            else
            {
                compData = entry.Data;
                method = 0;
            }

            // ── Local file header (30 + name) ───────────────────────────────────────
            var lh = new byte[(30 + nameBytes.Length)];
            WriteUint32LE(lh, 0, 67324752);
            WriteUint16LE(lh, 4, 20);
            WriteUint16LE(lh, 6, 0);
            WriteUint16LE(lh, 8, method);
            WriteUint16LE(lh, 10, 0);
            WriteUint16LE(lh, 12, 0);
            WriteUint32LE(lh, 14, rawCrc);
            WriteUint32LE(lh, 18, compData.Length);
            WriteUint32LE(lh, 22, entry.Data.Length);
            WriteUint16LE(lh, 26, nameBytes.Length);
            WriteUint16LE(lh, 28, 0);
            nameBytes.CopyTo(lh, 30);
            // ── Central directory entry (46 + name) ─────────────────────────────────
            var cd = new byte[(46 + nameBytes.Length)];
            WriteUint32LE(cd, 0, 33639248);
            WriteUint16LE(cd, 4, 20);
            WriteUint16LE(cd, 6, 20);
            WriteUint16LE(cd, 8, 0);
            WriteUint16LE(cd, 10, method);
            WriteUint16LE(cd, 12, 0);
            WriteUint16LE(cd, 14, 0);
            WriteUint32LE(cd, 16, rawCrc);
            WriteUint32LE(cd, 20, compData.Length);
            WriteUint32LE(cd, 24, entry.Data.Length);
            WriteUint16LE(cd, 28, nameBytes.Length);
            WriteUint16LE(cd, 30, 0);
            WriteUint16LE(cd, 32, 0);
            WriteUint16LE(cd, 34, 0);
            WriteUint16LE(cd, 36, 0);
            WriteUint32LE(cd, 38, 0);
            WriteUint32LE(cd, 42, offset);
            nameBytes.CopyTo(cd, 46);
            localParts.AddItems(lh, compData);
            centralDir.Add(cd);
            offset += lh.Length + compData.Length;
        }

        // ── End of central directory ─────────────────────────────────────────────
        var cdStart = offset;
        var cdSize = centralDir.Aggregate(0, (s, c) => s + c.Length);
        var eocd = new byte[22];
        WriteUint32LE(eocd, 0, 101010256);
        WriteUint16LE(eocd, 4, 0);
        WriteUint16LE(eocd, 6, 0);
        WriteUint16LE(eocd, 8, centralDir.Count);
        WriteUint16LE(eocd, 10, centralDir.Count);
        WriteUint32LE(eocd, 12, cdSize);
        WriteUint32LE(eocd, 16, cdStart);
        WriteUint16LE(eocd, 20, 0);
        var all = (List<byte[]>)[.. localParts, .. centralDir, eocd];
        var total = all.Aggregate(0, (s, a) => s + a.Length);
        var @out = new byte[total];
        var pos = 0;
        foreach (var a in all)
        {
            a.CopyTo(@out, pos);
            pos += a.Length;
        }

        return @out;
    }

    static Zip()
    {
        for (int i = 0; i < 29; i++)
        {
            var @base = LENGTH_BASE.At(i);
            var extra = LENGTH_EXTRA.At(i);
            for (int v = @base; v < @base + (1 << extra); v++)
                if (v <= 258)
                    _lenLUT[v] = new List<int>
                    {
                        257 + i,
                        extra,
                        v - @base
                    };
        }

        _lenLUT[258] = new List<int>
        {
            285,
            0,
            0
        };
        for (int i = 0; i < 30; i++)
        {
            var @base = DIST_BASE.At(i);
            var extra = DIST_EXTRA.At(i);
            for (int v = @base; v < @base + (1 << extra); v++)
                if (v <= 32768)
                    _distLUT[v] = new List<int>
                    {
                        i,
                        extra,
                        v - @base
                    };
        }
    }
}

public record HuffmanNode
{
    public HuffmanNode Left { get; set; }
    public HuffmanNode Right { get; set; }
    public int Freq { get; set; }
    public int Sym { get; set; }
}
