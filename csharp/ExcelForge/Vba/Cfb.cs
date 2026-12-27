// Corresponds to src/vba/cfb.ts
using static ExcelForge.Conversions;
using static ExcelForge.Cfb;

namespace ExcelForge;

public record CfbDirEntry
{
    public string Name { get; set; }
    public int Type { get; set; }
    public int Child { get; set; }
    public int Left { get; set; }
    public int Right { get; set; }
    public int StartSector { get; set; }
    public int Size { get; set; }
    public int Index { get; set; }
}

// Flatten into directory entries (BFS)
public record FlatEntry
{
    public DirNode Node { get; set; }
    public int ParentIdx { get; set; }
    public int ChildIdx { get; set; }
    public int LeftIdx { get; set; }
    public int RightIdx { get; set; }
    public int MiniStart { get; set; }
    public int Size { get; set; }
}

public static partial class Cfb
{
    /*
     * Minimal CFB (Compound Binary File / OLE2) reader & writer.
     * Used exclusively for vbaProject.bin.
     *
     * Reference: [MS-CFB] — Microsoft Compound File Binary File Format
     *
     * Implementation constraints (by design):
     *  – v3 only (512-byte sectors, 64-byte mini-sectors)
     *  – All streams < 4096 bytes → mini-stream only
     *  – Single FAT sector (≤ 128 total sectors)
     */
    // ── constants ────────────────────────────────────────────────────────────────
    internal static byte[] SIGNATURE = new byte[]
    {
        208,
        207,
        17,
        224,
        161,
        177,
        26,
        225
    };
    internal static int ENDOFCHAIN = unchecked((int)4294967294u);
    internal static int FREESECT = unchecked((int)4294967295u);
    internal static int FATSECT = unchecked((int)4294967293u);
    internal static int NOSTREAM = unchecked((int)4294967295u);
    internal static int SECTOR_SIZE = 512;
    internal static int MINI_SIZE = 64;
    internal static int MINI_CUTOFF = 4096;
    internal static int DIR_ENTRY_SZ = 128;
}

// ── public types ─────────────────────────────────────────────────────────────
public record CfbStream
{
    public string Name { get; set; }
    public byte[] Data { get; set; }
    public string Storage { get; set; }
}

public static partial class Cfb
{
    // ── helpers ──────────────────────────────────────────────────────────────────
    internal static int U16(byte[] buf, int off)
    {
        return buf[off] | buf[off + 1] << 8;
    }

    internal static int U32(byte[] buf, int off)
    {
        return (buf[off] | buf[off + 1] << 8 | buf[off + 2] << 16 | buf[off + 3] << 24) >>> 0;
    }

    internal static void SetU16(byte[] buf, int off, int v)
    {
        buf[off] = (byte)(v & 255);
        buf[off + 1] = (byte)(v >> 8 & 255);
    }

    internal static void SetU32(byte[] buf, int off, int v)
    {
        buf[off] = (byte)(v & 255);
        buf[off + 1] = (byte)(v >> 8 & 255);
        buf[off + 2] = (byte)(v >> 16 & 255);
        buf[off + 3] = (byte)(v >> 24 & 255);
    }

    /* UTF-16LE encode a name (null-terminated) into 64-byte buffer, return byte size including null. */
    internal static EncUtf16Result EncodeName(string name)
    {
        if (name.Length > 31)
            throw new InvalidOperationException($"CFB entry name too long ({Str(name.Length)} chars, max 31): \"{Str(name)}\"");
        var bytes = new byte[64];
        var i = 0;
        foreach (var ch in name)
        {
            var code = (int)ch;
            bytes[i++] = (byte)(code & 255);
            bytes[i++] = (byte)(code >> 8 & 255);
        }

        // null terminator
        bytes[i++] = (byte)0;
        bytes[i++] = (byte)0;
        return new EncUtf16Result
        {
            Bytes = bytes,
            Size = i
        };
    }

    /* Decode UTF-16LE name from directory entry. */
    internal static string DecodeName(byte[] buf, int off, int nameSize)
    {
        var s = "";
        var len = Math.Max(0, nameSize - 2);
        for (int i = 0; i < len; i += 2)
        {
            var code = buf[off + i] | buf[off + i + 1] << 8;
            if (code == 0)
                break;
            s += CharString(code);
        }

        return s;
    }

    internal static List<int> FollowChain(int[] fat, int start)
    {
        List<int> chain = [];
        var sid = start;
        while (sid != ENDOFCHAIN && sid < fat.Length)
        {
            chain.Add(sid);
            sid = fat[sid];
        }

        return chain;
    }

    internal static int CeilDiv(int a, int b)
    {
        return (int)Math.Ceiling((double)(a / (double)b));
    }

    // ── READ ─────────────────────────────────────────────────────────────────────
    public static List<CfbStream> ReadCfb(byte[] data)
    {
        // ── header ──────────────────────────────────────────────────────────────
        for (int i = 0; i < 8; i++)
            if (data[i] != SIGNATURE[i])
                throw new InvalidOperationException("Not a CFB file");
        var sectorPow = U16(data, 30);
        var sectorSize = 1 << sectorPow;
        var miniPow = U16(data, 32);
        var miniSize = 1 << miniPow;
        var fatSectors = U32(data, 44);
        var dirStart = U32(data, 48);
        var miniFatStart = U32(data, 60);
        int sectorOff(int sid)
        {
            return 512 + sid * sectorSize;
        }

        // ── build FAT ───────────────────────────────────────────────────────────
        List<int> difat = [];
        for (int i = 0; i < 109 && i < fatSectors; i++)
        {
            var sid = U32(data, 76 + i * 4);
            if (sid != FREESECT)
                difat.Add(sid);
        }

        var totalSectors = (int)Math.Floor((double)((data.Length - 512) / (double)sectorSize));
        var fat = new int[totalSectors];
        fat.Filled(FREESECT);
        for (int fi = 0; fi < difat.Count; fi++)
        {
            var off = sectorOff(difat.At(fi));
            var entriesPerSector = sectorSize / 4;
            for (int j = 0; j < entriesPerSector && fi * entriesPerSector + j < totalSectors; j++)
            {
                fat[fi * entriesPerSector + j] = U32(data, off + j * 4);
            }
        }

        // ── read directory ──────────────────────────────────────────────────────
        var dirChain = FollowChain(fat, dirStart);
        var dirBuf = new byte[(dirChain.Count * sectorSize)];
        for (int i = 0; i < dirChain.Count; i++)
        {
            data.SliceRange(sectorOff(dirChain.At(i)), sectorOff(dirChain.At(i)) + sectorSize).CopyTo(dirBuf, i * sectorSize);
        }

        var numEntries = dirBuf.Length / (double)DIR_ENTRY_SZ;
        List<CfbDirEntry> entries = [];
        for (int i = 0; i < numEntries; i++)
        {
            var off = i * DIR_ENTRY_SZ;
            var nameSize = U16(dirBuf, off + 64);
            if (nameSize == 0)
                continue;
            entries.Add(new CfbDirEntry { Name = DecodeName(dirBuf, off, nameSize), Type = dirBuf[off + 66], Child = U32(dirBuf, off + 76), Left = U32(dirBuf, off + 68), Right = U32(dirBuf, off + 72), StartSector = U32(dirBuf, off + 116), Size = U32(dirBuf, off + 120), Index = i });
        }

        // root entry
        var root = entries.Find((e) => e.Type == 5);
        if (root == null)
            throw new InvalidOperationException("No root entry in CFB");
        // ── mini-stream container ───────────────────────────────────────────────
        var miniContainerChain = FollowChain(fat, root.StartSector);
        var miniContainer = new byte[(miniContainerChain.Count * sectorSize)];
        for (int i = 0; i < miniContainerChain.Count; i++)
        {
            data.SliceRange(sectorOff(miniContainerChain.At(i)), sectorOff(miniContainerChain.At(i)) + sectorSize).CopyTo(miniContainer, i * sectorSize);
        }

        // ── mini-FAT ────────────────────────────────────────────────────────────
        var miniFatChain = FollowChain(fat, miniFatStart);
        var numMiniEntries = miniFatChain.Count * (sectorSize / 4);
        var miniFat = new int[numMiniEntries];
        miniFat.Filled(FREESECT);
        for (int i = 0; i < miniFatChain.Count; i++)
        {
            var off = sectorOff(miniFatChain.At(i));
            var count = sectorSize / 4;
            for (int j = 0; j < count; j++)
            {
                miniFat[i * count + j] = U32(data, off + j * 4);
            }
        }

        // ── resolve parent storages ─────────────────────────────────────────────
        var parentMap = new Dictionary<int, string>();
        void collectChildren(int parentIdx, string parentName)
        {
            var parent = entries.Find((e) => e.Index == parentIdx);
            if (parent == null || parent.Child == NOSTREAM)
                return;
            void visit(int idx)
            {
                if (idx == NOSTREAM || idx >= numEntries)
                    return;
                var e = entries.Find((en) => en.Index == idx);
                if (e == null)
                    return;
                parentMap[idx] = parentName;
                if (e.Type == 1)
                    collectChildren(idx, e.Name);
                visit(e.Left);
                visit(e.Right);
            }

            visit(parent.Child);
        }

        collectChildren(root.Index, "");
        // ── extract streams ─────────────────────────────────────────────────────
        List<CfbStream> streams = [];
        foreach (var entry in entries)
        {
            if (entry.Type != 2)
                continue;
            byte[] streamData = default;
            if (entry.Size < MINI_CUTOFF)
            {
                // read from mini-stream
                var chain = FollowChain(miniFat, entry.StartSector);
                var buf = new byte[(chain.Count * miniSize)];
                for (int i = 0; i < chain.Count; i++)
                {
                    var off = chain.At(i) * miniSize;
                    miniContainer.SliceRange(off, off + miniSize).CopyTo(buf, i * miniSize);
                }

                streamData = buf.SliceRange(0, entry.Size);
            }
            else
            {
                // read from regular sectors
                var chain = FollowChain(fat, entry.StartSector);
                var buf = new byte[(chain.Count * sectorSize)];
                for (int i = 0; i < chain.Count; i++)
                {
                    data.SliceRange(sectorOff(chain.At(i)), sectorOff(chain.At(i)) + sectorSize).CopyTo(buf, i * sectorSize);
                }

                streamData = buf.SliceRange(0, entry.Size);
            }

            streams.Add(new CfbStream { Name = entry.Name, Data = streamData, Storage = !string.IsNullOrEmpty(parentMap.GetValueOrDefault(entry.Index)) ? parentMap.GetValueOrDefault(entry.Index) : null });
        }

        return streams;
    }
}

// ── WRITE ────────────────────────────────────────────────────────────────────
public record DirNode
{
    public string Name { get; set; }
    public int Type { get; set; }
    public List<DirNode> Children { get; set; }
    public byte[] Data { get; set; }
}

public static partial class Cfb
{
    public static byte[] BuildCfb(List<CfbStream> streams)
    {
        // ── build tree ──────────────────────────────────────────────────────────
        DirNode root = new DirNode
        {
            Name = "Root Entry",
            Type = 5,
            Children = new List<DirNode>()
        };
        var storages = new Dictionary<string, DirNode>();
        storages[""] = root;
        foreach (var s in streams)
        {
            var parentName = s.Storage ?? "";
            var parent = storages.GetValueOrDefault(parentName);
            if (parent == null)
            {
                parent = new DirNode
                {
                    Name = parentName,
                    Type = 1,
                    Children = new List<DirNode>()
                };
                storages[parentName] = parent;
                root.Children.Add(parent);
            }

            DirNode node = new DirNode
            {
                Name = s.Name,
                Type = 2,
                Data = s.Data
            };
            parent.Children.Add(node);
        }

        // Flatten into directory entries (BFS)
        List<FlatEntry> flat = [];
        List<DirNode> queue = new List<DirNode>
        {
            root
        };
        while (queue.Count != 0)
        {
            var n = queue.Shift();
            flat.Add(new FlatEntry { Node = n, ParentIdx = -1, ChildIdx = NOSTREAM, LeftIdx = NOSTREAM, RightIdx = NOSTREAM, MiniStart = 0, Size = n.Data?.Length ?? 0 });
            if (n.Children != null)
            {
                foreach (var c in n.Children)
                {
                    queue.Add(c);
                }
            }
        }

        // Set child / sibling links.
        // For each storage/root node, set its child to the first child entry,
        // then chain all children as right-siblings.
        for (int i = 0; i < flat.Count; i++)
        {
            var n = flat.At(i).Node;
            if ((n.Children?.Count ?? 0) == 0)
                continue;
            var childIdxs = flat.Select((e, idx) => new CfbItemInfo { E = e, Idx = idx }).Where((item3) =>
            {
                var e = item3.E;
                return n.Children.Contains(e.Node);
            }).Select((item1) =>
            {
                var idx = item1.Idx;
                return idx;
            }).ToList();
            if (childIdxs.Count == 0)
                continue;
            // Build a balanced-ish binary tree for the children
            // MS-CFB §2.6.4: sort by name length first, then by uppercased content
            var sorted = childIdxs.Sorted((a, b) =>
            {
                var na = flat.At(a).Node.Name;
                var nb = flat.At(b).Node.Name;
                if (na.Length != nb.Length)
                    return na.Length - nb.Length;
                return string.CompareOrdinal(na.ToUpperInvariant(), nb.ToUpperInvariant()) < 0 ? -1 : (string.CompareOrdinal(na.ToUpperInvariant(), nb.ToUpperInvariant()) > 0 ? 1 : 0);
            });
            int buildTree(List<int> arr)
            {
                if (arr.Count == 0)
                    return NOSTREAM;
                var mid = arr.Count >> 1;
                flat.At(arr.At(mid)).LeftIdx = buildTree(arr.SliceRange(0, mid));
                flat.At(arr.At(mid)).RightIdx = buildTree(arr.SliceRange(mid + 1));
                return arr.At(mid);
            }

            flat.At(i).ChildIdx = buildTree(sorted);
        }

        // ── pack mini-stream ────────────────────────────────────────────────────
        List<int> miniSectorData = [];
        Dictionary<int, List<int>> miniChains = [];
        var nextMiniSector = 0;
        for (int i = 0; i < flat.Count; i++)
        {
            var d = flat.At(i).Node.Data;
            if (d == null || d.Length == 0)
                continue;
            var numMiniSectors = CeilDiv(d.Length, MINI_SIZE);
            List<int> chain = [];
            for (int m = 0; m < numMiniSectors; m++)
            {
                chain.Add(nextMiniSector++);
                var chunk = d.SliceRange(m * MINI_SIZE, Math.Min((m + 1) * MINI_SIZE, d.Length));
                foreach (var b in chunk)
                {
                    miniSectorData.Add(b);
                }

                // pad mini-sector to 64 bytes
                for (int p = chunk.Length; p < MINI_SIZE; p++)
                    miniSectorData.Add(0);
            }

            flat.At(i).MiniStart = chain.At(0);
            miniChains[i] = chain;
        }

        // ── build mini-FAT ──────────────────────────────────────────────────────
        var totalMiniSectors = nextMiniSector;
        var miniFatEntries = Math.Max(totalMiniSectors, 1);
        var miniFatSectors = CeilDiv(miniFatEntries * 4, SECTOR_SIZE);
        var miniFat = new int[(miniFatSectors * (SECTOR_SIZE / 4))];
        miniFat.Filled(FREESECT);
        foreach (var chain in miniChains.Values.ToList())
        {
            for (int j = 0; j < chain.Count; j++)
            {
                miniFat[chain.At(j)] = j + 1 < chain.Count ? chain.At(j + 1) : ENDOFCHAIN;
            }
        }

        // ── container stream ────────────────────────────────────────────────────
        var containerData = Bytes(miniSectorData);
        var containerSectors = CeilDiv(containerData.Length != 0 ? containerData.Length : 1, SECTOR_SIZE);
        // ── directory ───────────────────────────────────────────────────────────
        var numDirEntries = flat.Count;
        var dirSectors = CeilDiv(numDirEntries * DIR_ENTRY_SZ, SECTOR_SIZE);
        // ── sector layout ──────────────────────────────────────────────────────
        // Sector 0        : FAT
        // Sectors 1..D    : Directory (D sectors)
        // Sectors D+1..MF : Mini-FAT (MF sectors)
        // Sectors MF+1..C : Mini-stream container (C sectors)
        var fatSectorIdx = 0;
        var dirStartSector = 1;
        var miniFatStartSector = dirStartSector + dirSectors;
        var containerStartSector = miniFatStartSector + miniFatSectors;
        var totalSectors = 1 + dirSectors + miniFatSectors + containerSectors;
        // ── build FAT ───────────────────────────────────────────────────────────
        var fat = new int[(SECTOR_SIZE / 4)];
        fat.Filled(FREESECT);
        fat[fatSectorIdx] = FATSECT;
        // directory chain
        for (int i = 0; i < dirSectors; i++)
        {
            fat[dirStartSector + i] = i + 1 < dirSectors ? dirStartSector + i + 1 : ENDOFCHAIN;
        }

        // mini-FAT chain
        for (int i = 0; i < miniFatSectors; i++)
        {
            fat[miniFatStartSector + i] = i + 1 < miniFatSectors ? miniFatStartSector + i + 1 : ENDOFCHAIN;
        }

        // container chain
        for (int i = 0; i < containerSectors; i++)
        {
            fat[containerStartSector + i] = i + 1 < containerSectors ? containerStartSector + i + 1 : ENDOFCHAIN;
        }

        // ── root entry adjustments ──────────────────────────────────────────────
        flat.At(0).MiniStart = containerStartSector;
        flat.At(0).Size = containerData.Length;
        // ── build directory sectors ─────────────────────────────────────────────
        var dirBuf = new byte[(dirSectors * SECTOR_SIZE)];
        for (int i = 0; i < flat.Count; i++)
        {
            var off = i * DIR_ENTRY_SZ;
            var e = flat.At(i);
            var parts5 = EncodeName(e.Node.Name);
            var bytes = parts5.Bytes;
            var nameSize = parts5.Size;
            bytes.CopyTo(dirBuf, off);
            SetU16(dirBuf, off + 64, nameSize);
            dirBuf[off + 66] = (byte)e.Node.Type;
            dirBuf[off + 67] = (byte)1;
            SetU32(dirBuf, off + 68, e.LeftIdx);
            SetU32(dirBuf, off + 72, e.RightIdx);
            SetU32(dirBuf, off + 76, e.ChildIdx);
            // CLSID, state, times = 0 (already zeroed)
            if (e.Node.Type == 5)
            {
                // root: start = first container sector, size = container data length
                SetU32(dirBuf, off + 116, containerStartSector);
                SetU32(dirBuf, off + 120, containerData.Length);
            }
            else if (e.Node.Type == 2 && e.Node.Data != null && e.Node.Data.Length > 0)
            {
                SetU32(dirBuf, off + 116, e.MiniStart);
                SetU32(dirBuf, off + 120, e.Node.Data.Length);
            }
            else if (e.Node.Type == 1)
            {
                // Storage entry: startSector=0, size=0
                SetU32(dirBuf, off + 116, 0);
                SetU32(dirBuf, off + 120, 0);
            }
            else
            {
                SetU32(dirBuf, off + 116, ENDOFCHAIN);
                SetU32(dirBuf, off + 120, 0);
            }
        }

        // ── build header ────────────────────────────────────────────────────────
        var header = new byte[512];
        SIGNATURE.CopyTo(header, 0);
        // minor version
        SetU16(header, 24, 62);
        // major version (3)
        SetU16(header, 26, 3);
        // byte order (little-endian)
        SetU16(header, 28, 65534);
        // sector size power (9 → 512)
        SetU16(header, 30, 9);
        // mini-sector size power (6 → 64)
        SetU16(header, 32, 6);
        // total FAT sectors
        SetU32(header, 44, 1);
        // first directory sector
        SetU32(header, 48, dirStartSector);
        // mini-stream cutoff
        SetU32(header, 56, MINI_CUTOFF);
        // first mini-FAT sector
        SetU32(header, 60, miniFatStartSector);
        // total mini-FAT sectors
        SetU32(header, 64, miniFatSectors);
        // first DIFAT sector (none needed)
        SetU32(header, 68, ENDOFCHAIN);
        // total DIFAT sectors
        SetU32(header, 72, 0);
        // DIFAT array: first entry = FAT sector 0
        SetU32(header, 76, fatSectorIdx);
        for (int i = 1; i < 109; i++)
            SetU32(header, 76 + i * 4, FREESECT);
        // ── assemble file ───────────────────────────────────────────────────────
        var fileSize = 512 + totalSectors * SECTOR_SIZE;
        var file = new byte[fileSize];
        header.CopyTo(file, 0);
        // FAT sector
        var fatBuf = new byte[SECTOR_SIZE];
        for (int i = 0; i < fat.Length; i++)
            SetU32(fatBuf, i * 4, fat[i]);
        fatBuf.CopyTo(file, 512 + fatSectorIdx * SECTOR_SIZE);
        // directory sectors
        dirBuf.CopyTo(file, 512 + dirStartSector * SECTOR_SIZE);
        // mini-FAT sectors
        var miniFatBuf = new byte[(miniFatSectors * SECTOR_SIZE)];
        for (int i = 0; i < miniFat.Length; i++)
            SetU32(miniFatBuf, i * 4, miniFat[i]);
        miniFatBuf.CopyTo(file, 512 + miniFatStartSector * SECTOR_SIZE);
        // container sectors
        var containerBuf = new byte[(containerSectors * SECTOR_SIZE)];
        containerData.CopyTo(containerBuf, 0);
        containerBuf.CopyTo(file, 512 + containerStartSector * SECTOR_SIZE);
        return file;
    }
}

public record CfbItemInfo
{
    public FlatEntry E { get; set; }
    public int Idx { get; set; }
}
