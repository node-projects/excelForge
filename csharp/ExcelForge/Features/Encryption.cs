// Corresponds to src/features/Encryption.ts
using static ExcelForge.Conversions;
using static ExcelForge.Encryption;

namespace ExcelForge;

public record DirEntry
{
    public string Name { get; set; }
    public int Type { get; set; }
    public int ChildId { get; set; }
    public int LeftId { get; set; }
    public int RightId { get; set; }
    public byte[] Data { get; set; }
    public int? StartSector { get; set; }
    public int Size { get; set; }
}

public record StreamInfo
{
    public bool InMini { get; set; }
    public int MiniStart { get; set; }
    public int RegularStart { get; set; }
}

public static partial class Encryption
{
    /*
     * ExcelForge — OOXML Agile Encryption Module (optional, tree-shakeable).
     *
     * Implements ECMA-376 Agile Encryption (EncryptedPackage) for password-protecting
     * .xlsx files. Uses standard Web Crypto API — works in Node.js 18+, browsers,
     * Deno, and Bun.
     *
     * Reference: [MS-OFFCRYPTO] — Office Document Cryptography Structure
     * Reference: ECMA-376 Part 2: Open Packaging Conventions
     *
     * Encryption flow:
     * 1. Generate random salt, key salt, password verifier salt
     * 2. Derive encryption key from password via iterated SHA-512
     * 3. Encrypt the XLSX package bytes with AES-256-CBC
     * 4. Generate HMAC for integrity verification
     * 5. Encrypt the key, verifier, and HMAC
     * 6. Wrap everything in a CFB container with EncryptionInfo + EncryptedPackage streams
     *
     * Decryption flow (reverse):
     * 1. Read CFB container, extract EncryptionInfo + EncryptedPackage
     * 2. Parse EncryptionInfo XML to get salts, IVs, cipher params
     * 3. Derive key from password via iterated SHA-512
     * 4. Decrypt key verifier to check password correctness
     * 5. Decrypt the package to get original XLSX bytes
     */
    // ── CFB helpers (inline minimal version for encryption container) ────────────
    internal static byte[] CFB_SIG = new byte[]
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
    internal static int SECTOR_SZ = 512;
    internal static int MINI_SZ = 64;
    internal static int MINI_CUT = 4096;
    internal static int DIR_SZ = 128;
}

public record CfbEntry
{
    public string Name { get; set; }
    public byte[] Data { get; set; }
}

public static partial class Encryption
{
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

    internal static int U16(byte[] buf, int off)
    {
        return buf[off] | buf[off + 1] << 8;
    }

    internal static int U32(byte[] buf, int off)
    {
        return (buf[off] | buf[off + 1] << 8 | buf[off + 2] << 16 | buf[off + 3] << 24) >>> 0;
    }

    /* UTF-16LE encode name with null terminator */
    internal static EncUtf16Result EncUtf16(string name)
    {
        var bytes = new byte[64];
        var len = Math.Min(name.Length, 31);
        for (int i = 0; i < len; i++)
        {
            SetU16(bytes, i * 2, (int)name[i]);
        }

        SetU16(bytes, len * 2, 0);
        return new EncUtf16Result
        {
            Bytes = bytes,
            Size = (len + 1) * 2
        };
    }

    /* Build a CFB file containing the given named streams */
    internal static byte[] BuildCfb(List<CfbEntry> entries)
    {
        // Single-level directory: Root Entry + streams
        var dirCount = 1 + entries.Count;
        var allStreams = entries.Select((e) => e.Data).ToList();
        // Use mini-stream for everything < 4096, regular for larger
        var miniData = new byte[0];
        List<MiniBlockInfo> miniBlocks = [];
        List<RegularBlockInfo> regularBlocks = [];
        // Lay out FAT, directory, mini-stream, and regular streams
        // For simplicity: FAT sector=0, directory sector=1, mini-stream sectors, regular sectors
        // Compute mini-stream
        var miniOffset = 0;
        foreach (var stream in allStreams)
        {
            if (stream.Length < MINI_CUT)
            {
                var padLen = (int)Math.Ceiling((double)(stream.Length / (double)MINI_SZ)) * MINI_SZ;
                var newMini = new byte[(miniData.Length + padLen)];
                miniData.CopyTo(newMini, 0);
                stream.CopyTo(newMini, miniData.Length);
                miniBlocks.Add(new MiniBlockInfo { Offset = miniOffset, Size = stream.Length });
                miniOffset += padLen;
                miniData = newMini;
            }
            else
            {
                miniBlocks.Add(new MiniBlockInfo { Offset = -1, Size = stream.Length });
            }
        }

        // How many sectors for mini-stream data?
        var miniStreamSectors = (int)Math.Ceiling((double)(miniData.Length / (double)SECTOR_SZ));
        // FAT sector: 0, Dir sectors: depends on dirCount
        var dirSectors = (int)Math.Ceiling((double)(dirCount * DIR_SZ / (double)SECTOR_SZ));
        // Layout: [FAT sector][dir sectors][mini-stream sectors][regular stream sectors]
        var nextSector = 1 + dirSectors + miniStreamSectors;
        List<int> regularStartSectors = [];
        for (int i = 0; i < entries.Count; i++)
        {
            if (miniBlocks.At(i).Offset == -1)
            {
                regularStartSectors.Add(nextSector);
                var sects = (int)Math.Ceiling((double)(allStreams[i].Length / (double)SECTOR_SZ));
                regularBlocks.Add(new RegularBlockInfo { Data = allStreams[i], StartSector = nextSector });
                nextSector += sects;
            }
            else
            {
                regularStartSectors.Add(-1);
            }
        }

        var totalSectors = nextSector;
        // Build FAT
        var fatEntries = new int[Math.Max(totalSectors, 128)];
        fatEntries.Filled(FREESECT);
        fatEntries[0] = FATSECT;
        // Directory chain
        for (int i = 1; i < 1 + dirSectors; i++)
        {
            fatEntries[i] = i < dirSectors ? i + 1 : ENDOFCHAIN;
        }

        // Mini-stream chain (Root Entry data)
        for (int i = 1 + dirSectors; i < 1 + dirSectors + miniStreamSectors; i++)
        {
            fatEntries[i] = i < dirSectors + miniStreamSectors ? i + 1 : ENDOFCHAIN;
        }

        // Regular stream chains
        foreach (var rb in regularBlocks)
        {
            var sects = (int)Math.Ceiling((double)(rb.Data.Length / (double)SECTOR_SZ));
            for (int j = 0; j < sects; j++)
            {
                fatEntries[rb.StartSector + j] = j < sects - 1 ? rb.StartSector + j + 1 : ENDOFCHAIN;
            }
        }

        // Mini-FAT
        var miniSectorCount = (int)Math.Ceiling((double)(miniData.Length / (double)MINI_SZ));
        var miniFat = new int[Math.Max(miniSectorCount, 128)];
        miniFat.Filled(FREESECT);
        for (int i = 0; i < entries.Count; i++)
        {
            if (miniBlocks.At(i).Offset != -1)
            {
                var msectors = (int)Math.Ceiling((double)(allStreams[i].Length / (double)MINI_SZ));
                var startMiniSector = miniBlocks.At(i).Offset / MINI_SZ;
                for (int j = 0; j < msectors; j++)
                {
                    miniFat[startMiniSector + j] = j < msectors - 1 ? startMiniSector + j + 1 : ENDOFCHAIN;
                }
            }
        }

        // Mini-FAT needs its own sector(s) — add after regular streams
        var miniFatSectorCount = (int)Math.Ceiling((double)(miniFat.Length * 4 / (double)SECTOR_SZ));
        var miniFatStartSector = nextSector;
        for (int i = 0; i < miniFatSectorCount; i++)
        {
            fatEntries[miniFatStartSector + i] = i < miniFatSectorCount - 1 ? miniFatStartSector + i + 1 : ENDOFCHAIN;
        }

        var actualTotalSectors = miniFatStartSector + miniFatSectorCount;
        // Build output
        var fileSize = (1 + actualTotalSectors) * SECTOR_SZ;
        var @out = new byte[fileSize];
        // ── Header ──
        CFB_SIG.CopyTo(@out, 0);
        // Minor version = 0x003E, Major = 0x0003 (v3)
        SetU16(@out, 24, 62);
        SetU16(@out, 26, 3);
        SetU16(@out, 28, 65534);
        SetU16(@out, 30, 9);
        SetU16(@out, 32, 6);
        SetU32(@out, 40, dirSectors);
        SetU32(@out, 44, 1);
        SetU32(@out, 48, 1);
        SetU32(@out, 56, MINI_CUT);
        SetU32(@out, 60, miniFatStartSector);
        SetU32(@out, 64, miniFatSectorCount);
        SetU32(@out, 68, ENDOFCHAIN);
        SetU32(@out, 72, 0);
        // DIFAT array at 0x4C: first entry = sector 0 (FAT)
        for (int i = 0; i < 109; i++)
            SetU32(@out, 76 + i * 4, FREESECT);
        SetU32(@out, 76, 0);
        // ── Sector 0: FAT ──
        var fatOff = SECTOR_SZ;
        for (int i = 0; i < 128; i++)
        {
            SetU32(@out, fatOff + i * 4, fatEntries[i]);
        }

        // ── Directory sectors ──
        var dirOff = SECTOR_SZ + SECTOR_SZ;
        // Root Entry
        var root = EncUtf16("Root Entry");
        root.Bytes.CopyTo(@out, dirOff);
        SetU16(@out, dirOff + 64, root.Size);
        @out[dirOff + 66] = (byte)5;
        @out[dirOff + 67] = (byte)1;
        SetU32(@out, dirOff + 68, FREESECT);
        SetU32(@out, dirOff + 72, FREESECT);
        // Child ID: first stream
        SetU32(@out, dirOff + 76, entries.Count > 0 ? 1 : FREESECT);
        // Root entry start sector = mini-stream start
        SetU32(@out, dirOff + 116, miniStreamSectors > 0 ? 1 + dirSectors : ENDOFCHAIN);
        SetU32(@out, dirOff + 120, miniData.Length);
        // Stream entries (using simple left-linear tree)
        for (int i = 0; i < entries.Count; i++)
        {
            var eOff = dirOff + (i + 1) * DIR_SZ;
            var eName = EncUtf16(entries.At(i).Name);
            eName.Bytes.CopyTo(@out, eOff);
            SetU16(@out, eOff + 64, eName.Size);
            @out[eOff + 66] = (byte)2;
            @out[eOff + 67] = (byte)1;
            SetU32(@out, eOff + 68, FREESECT);
            SetU32(@out, eOff + 72, i + 2 < entries.Count + 1 ? i + 2 : FREESECT);
            SetU32(@out, eOff + 76, FREESECT);
            // Start sector and size
            if (miniBlocks.At(i).Offset != -1)
            {
                // Mini-stream
                SetU32(@out, eOff + 116, miniBlocks.At(i).Offset / MINI_SZ);
                SetU32(@out, eOff + 120, allStreams[i].Length);
            }
            else
            {
                // Regular
                SetU32(@out, eOff + 116, regularStartSectors.At(i));
                SetU32(@out, eOff + 120, allStreams[i].Length);
            }
        }

        // ── Mini-stream data sectors ──
        var miniDataOff = SECTOR_SZ + SECTOR_SZ + dirSectors * SECTOR_SZ;
        miniData.SliceRange(0, Math.Min(miniData.Length, miniStreamSectors * SECTOR_SZ)).CopyTo(@out, miniDataOff);
        // ── Regular stream data ──
        foreach (var rb in regularBlocks)
        {
            var off = SECTOR_SZ + rb.StartSector * SECTOR_SZ;
            rb.Data.CopyTo(@out, off);
        }

        // ── Mini-FAT sector(s) ──
        var mfOff = SECTOR_SZ + miniFatStartSector * SECTOR_SZ;
        for (int i = 0; i < miniFat.Length && i * 4 < miniFatSectorCount * SECTOR_SZ; i++)
        {
            SetU32(@out, mfOff + i * 4, miniFat[i]);
        }

        return @out;
    }

    /* Read a CFB file and return named streams */
    internal static List<CfbEntry> ReadCfb(byte[] data)
    {
        // Verify signature
        for (int i = 0; i < 8; i++)
        {
            if (data[i] != CFB_SIG[i])
                throw new InvalidOperationException("Not a CFB file");
        }

        var sectorPow = U16(data, 30);
        var sectorSize = 1 << sectorPow;
        var miniPow = U16(data, 32);
        var miniSize = 1 << miniPow;
        var miniCutoff = U32(data, 56);
        var fatSectors = U32(data, 44);
        var dirStart = U32(data, 48);
        var miniFatStart = U32(data, 60);
        int sectorOff(int s)
        {
            return sectorSize + s * sectorSize;
        }

        // Read FAT
        List<int> fatSectorList = [];
        for (int i = 0; i < 109; i++)
        {
            var s = U32(data, 76 + i * 4);
            if (s == FREESECT || s == ENDOFCHAIN)
                break;
            fatSectorList.Add(s);
        }

        List<int> fat = [];
        foreach (var s in fatSectorList)
        {
            var off = sectorOff(s);
            for (int i = 0; i < sectorSize / (double)4; i++)
            {
                fat.Add(U32(data, off + i * 4));
            }
        }

        // Follow a chain through FAT
        List<int> followChain(int start)
        {
            List<int> chain = [];
            var s = start;
            while (s != ENDOFCHAIN && s != FREESECT && chain.Count < 10000)
            {
                chain.Add(s);
                s = (uint)s < fat.Count ? fat[s] : ENDOFCHAIN;
            }

            return chain;
        }

        // Read stream data from chain
        byte[] readStream(int start, int size)
        {
            var chain = followChain(start);
            var buf = new byte[size];
            var pos = 0;
            foreach (var s in chain)
            {
                var off = sectorOff(s);
                var len = Math.Min(sectorSize, size - pos);
                data.SliceRange(off, off + len).CopyTo(buf, pos);
                pos += len;
            }

            return buf;
        }

        // Read directory
        var dirChain = followChain(dirStart);
        var dirData = new byte[(dirChain.Count * sectorSize)];
        dirChain.ForEach((s, i) => data.SliceRange(sectorOff(s), sectorOff(s) + sectorSize).CopyTo(dirData, i * sectorSize));
        List<DirEntryInfo> dirEntries = [];
        for (int i = 0; i < dirData.Length / (double)DIR_SZ; i++)
        {
            var off = i * DIR_SZ;
            var nameLen = U16(dirData, off + 64);
            if (nameLen == 0)
                continue;
            var name = "";
            for (int j = 0; j < (nameLen - 2) / (double)2; j++)
            {
                name += CharString(U16(dirData, off + j * 2));
            }

            dirEntries.Add(new DirEntryInfo { Name = name, Type = dirData[off + 66], Start = U32(dirData, off + 116), Size = U32(dirData, off + 120), Child = U32(dirData, off + 76) });
        }

        // Read mini-stream (from Root Entry's data)
        var root = dirEntries.At(0);
        byte[] miniStreamData = new byte[0];
        if (root != null && root.Start != ENDOFCHAIN)
        {
            miniStreamData = Bytes(readStream(root.Start, root.Size));
        }

        // Read mini-FAT
        List<int> miniFat = [];
        if (miniFatStart != ENDOFCHAIN)
        {
            var mfChain = followChain(miniFatStart);
            foreach (var s in mfChain)
            {
                var off = sectorOff(s);
                for (int i = 0; i < sectorSize / (double)4; i++)
                {
                    miniFat.Add(U32(data, off + i * 4));
                }
            }
        }

        byte[] readMiniStream(int start, int size)
        {
            var buf = new byte[size];
            var s = start;
            var pos = 0;
            while (s != ENDOFCHAIN && pos < size)
            {
                var off = s * miniSize;
                var len = Math.Min(miniSize, size - pos);
                miniStreamData.SliceRange(off, off + len).CopyTo(buf, pos);
                pos += len;
                s = (uint)s < miniFat.Count ? miniFat[s] : ENDOFCHAIN;
            }

            return buf;
        }

        // Extract streams (skip root)
        List<CfbEntry> result = [];
        for (int i = 1; i < dirEntries.Count; i++)
        {
            var e = dirEntries.At(i);
            if (e.Type != 2)
                continue;
            byte[] streamData = default;
            if (e.Size < miniCutoff)
            {
                streamData = readMiniStream(e.Start, e.Size);
            }
            else
            {
                streamData = readStream(e.Start, e.Size);
            }

            result.Add(new CfbEntry { Name = e.Name, Data = streamData });
        }

        return result;
    }

    // ── Crypto helpers using Web Crypto API ──────────────────────────────────────
    private static byte[] RandomBytes(int n) => RandomNumberGenerator.GetBytes(n);
    private static Task<byte[]> Sha512(byte[] data) => Task.FromResult(SHA512.HashData(data));
    private static Task<byte[]> Sha1(byte[] data) => Task.FromResult(SHA1.HashData(data));
    private static Task<byte[]> HmacSha512(byte[] key, byte[] data) => Task.FromResult(HMACSHA512.HashData(key, data));
    /* Derive encryption key from password using iterated SHA-512 (MS-OFFCRYPTO §2.3.6.2) */
    internal static async Task<byte[]> DeriveKey(string password, byte[] salt, int spinCount, int keyBits, byte[] blockKey)
    {
        // Convert password to UTF-16LE
        var pwBuf = new byte[(password.Length * 2)];
        for (int i = 0; i < password.Length; i++)
        {
            pwBuf[i * 2] = (byte)((int)password[i] & 255);
            pwBuf[i * 2 + 1] = (byte)((int)password[i] >> 8 & 255);
        }

        // H0 = SHA-512(salt + password)
        var h0Input = new byte[(salt.Length + pwBuf.Length)];
        salt.CopyTo(h0Input, 0);
        pwBuf.CopyTo(h0Input, salt.Length);
        var hash = await Sha512(h0Input);
        // Iterate: Hn = SHA-512( iterator(LE32) + H(n-1) )
        for (int i = 0; i < spinCount; i++)
        {
            var iterBuf = new byte[(4 + hash.Length)];
            iterBuf[0] = (byte)(i & 255);
            iterBuf[1] = (byte)(i >> 8 & 255);
            iterBuf[2] = (byte)(i >> 16 & 255);
            iterBuf[3] = (byte)(i >> 24 & 255);
            hash.CopyTo(iterBuf, 4);
            hash = await Sha512(iterBuf);
        }

        // Derive final key: SHA-512(Hlast + blockKey)
        var final = new byte[(hash.Length + blockKey.Length)];
        hash.CopyTo(final, 0);
        blockKey.CopyTo(final, hash.Length);
        var derived = await Sha512(final);
        // Truncate/pad to keyBits/8 bytes
        var keyLen = keyBits / 8;
        if (derived.Length >= keyLen)
            return derived.SliceRange(0, keyLen);
        // Pad with 0x36
        var padded = new byte[keyLen];
        derived.CopyTo(padded, 0);
        Array.Fill(padded, (byte)54, derived.Length, keyLen - derived.Length);
        return padded;
    }

    /* AES-CBC encrypt (no PKCS#7 — data MUST be block-aligned, per MS-OFFCRYPTO) */
    private static Task<byte[]> AesCbcEncrypt(byte[] key, byte[] iv, byte[] data)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        return Task.FromResult(aes.EncryptCbc(data, iv, PaddingMode.None));
    }

    /* AES-CBC decrypt (no PKCS#7 — data MUST be block-aligned, per MS-OFFCRYPTO) */
    private static Task<byte[]> AesCbcDecrypt(byte[] key, byte[] iv, byte[] data)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        return Task.FromResult(aes.DecryptCbc(data, iv, PaddingMode.None));
    }

    /* Pad data to blockSize using PKCS7-like padding (pad with 0x00 for OOXML) */
    internal static byte[] PadToBlockSize(byte[] data, int blockSize)
    {
        var rem = data.Length % blockSize;
        if (rem == 0)
            return data;
        var padded = new byte[(data.Length + (blockSize - rem))];
        data.CopyTo(padded, 0);
        return padded;
    }

    /* Concatenate Uint8Arrays */
    internal static byte[] Concat(params byte[][] arrays)
    {
        var len = 0;
        foreach (var a in arrays)
        {
            len += a.Length;
        }

        var @out = new byte[len];
        var pos = 0;
        foreach (var a in arrays)
        {
            a.CopyTo(@out, pos);
            pos += a.Length;
        }

        return @out;
    }

    // ── Block key constants (MS-OFFCRYPTO §2.3.6.2) ─────────────────────────────
    internal static byte[] BLOCK_KEY_VERIFIER_INPUT = new byte[]
    {
        254,
        167,
        210,
        118,
        59,
        75,
        158,
        121
    };
    internal static byte[] BLOCK_KEY_VERIFIER_VALUE = new byte[]
    {
        215,
        170,
        15,
        109,
        48,
        97,
        52,
        78
    };
    internal static byte[] BLOCK_KEY_ENCRYPTED_KEY = new byte[]
    {
        20,
        110,
        11,
        231,
        171,
        172,
        208,
        214
    };
    internal static byte[] BLOCK_KEY_DATA_INTEGRITY1 = new byte[]
    {
        95,
        178,
        173,
        1,
        12,
        185,
        225,
        246
    };
    internal static byte[] BLOCK_KEY_DATA_INTEGRITY2 = new byte[]
    {
        160,
        103,
        127,
        2,
        178,
        44,
        132,
        51
    };
    // ── Encryption XML builder ───────────────────────────────────────────────────
    internal static string BuildEncryptionInfoXml(byte[] keySalt, byte[] encKeyValue, byte[] encVerifierInput, byte[] encVerifierHash, byte[] encKeyValueHmac, byte[] encKeyValueHmac2, byte[] passwordSalt, int spinCount)
    {
        string b64(byte[] buf)
        {
            var s = "";
            var chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
            for (int i = 0; i < buf.Length; i += 3)
            {
                var b0 = buf[i];
                var b1 = buf.At(i + 1);
                var b2 = buf.At(i + 2);
                var n = b0 << 16 | b1 << 8 | b2;
                s += chars.CharAt(n >> 18 & 63) + chars.CharAt(n >> 12 & 63);
                s += i + 1 < buf.Length ? chars.CharAt(n >> 6 & 63) : "=";
                s += i + 2 < buf.Length ? chars.CharAt(n & 63) : "=";
            }

            return s;
        }

        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\"\n  xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">\n  <keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\"\n    cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\"\n    hashAlgorithm=\"SHA512\"\n    saltValue=\"{b64(keySalt)}\"/>\n  <dataIntegrity encryptedHmacKey=\"{b64(encKeyValueHmac)}\"\n    encryptedHmacValue=\"{b64(encKeyValueHmac2)}\"/>\n  <keyEncryptors>\n    <keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">\n      <p:encryptedKey spinCount=\"{Str(spinCount)}\" saltSize=\"16\" blockSize=\"16\"\n        keyBits=\"256\" hashSize=\"64\"\n        cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\"\n        hashAlgorithm=\"SHA512\"\n        saltValue=\"{b64(passwordSalt)}\"\n        encryptedVerifierHashInput=\"{b64(encVerifierInput)}\"\n        encryptedVerifierHashValue=\"{b64(encVerifierHash)}\"\n        encryptedKeyValue=\"{b64(encKeyValue)}\"/>\n    </keyEncryptor>\n  </keyEncryptors>\n</encryption>";
    }

    // ── Parse EncryptionInfo XML ─────────────────────────────────────────────────
    internal static byte[] B64Decode(string s) => Convert.FromBase64String(s);
    internal static string GetAttr(string xml, string name)
    {
        var re = Rx($"{Str(name)}=\"([^\"]*)\"", "i");
        var m = xml.MatchGroups(re);
        return m != null ? m.At(1) : "";
    }
}

public record EncryptionParams
{
    public byte[] KeySalt { get; set; }
    public byte[] PasswordSalt { get; set; }
    public int SpinCount { get; set; }
    public int KeyBits { get; set; }
    public byte[] EncryptedVerifierInput { get; set; }
    public byte[] EncryptedVerifierHash { get; set; }
    public byte[] EncryptedKeyValue { get; set; }
    public byte[] EncryptedHmacKey { get; set; }
    public byte[] EncryptedHmacValue { get; set; }
}

public static partial class Encryption
{
    internal static EncryptionParams ParseEncryptionInfo(string xml)
    {
        return new EncryptionParams
        {
            KeySalt = B64Decode(GetAttr(xml.SplitParts("keyData").At(1) ?? xml, "saltValue")),
            PasswordSalt = B64Decode(GetAttr(xml.SplitParts("encryptedKey").At(1) ?? xml, "saltValue")),
            SpinCount = ParseInt(GetAttr(xml, "spinCount"), 10) != 0 ? ParseInt(GetAttr(xml, "spinCount"), 10) : 100000,
            KeyBits = ParseInt(GetAttr(xml.SplitParts("encryptedKey").At(1) ?? xml, "keyBits"), 10) != 0 ? ParseInt(GetAttr(xml.SplitParts("encryptedKey").At(1) ?? xml, "keyBits"), 10) : 256,
            EncryptedVerifierInput = B64Decode(GetAttr(xml, "encryptedVerifierHashInput")),
            EncryptedVerifierHash = B64Decode(GetAttr(xml, "encryptedVerifierHashValue")),
            EncryptedKeyValue = B64Decode(GetAttr(xml, "encryptedKeyValue")),
            EncryptedHmacKey = B64Decode(GetAttr(xml, "encryptedHmacKey")),
            EncryptedHmacValue = B64Decode(GetAttr(xml, "encryptedHmacValue"))
        };
    }
}

// ── Public API ───────────────────────────────────────────────────────────────
public record EncryptionOptions
{
    /* Number of hash iterations (default 100000) */
    public int? SpinCount { get; set; }
}

public static partial class Encryption
{
    // ── DataSpaces binary stream builders (MS-OFFCRYPTO §2.3.1) ──────────────────
    /* Build a length-prefixed UTF-16LE string (uint32 byte-count + string data + padding to 4 bytes) */
    internal static byte[] BuildPrefixedUtf16(string s)
    {
        var byteLen = s.Length * 2;
        var padLen = (4 - byteLen % 4) % 4;
        var buf = new byte[(4 + byteLen + padLen)];
        SetU32(buf, 0, byteLen);
        for (int i = 0; i < s.Length; i++)
            SetU16(buf, 4 + i * 2, (int)s[i]);
        return buf;
    }

    internal static byte[] BuildDataSpacesVersion()
    {
        var feature = "Microsoft.Container.DataSpaces";
        var strBytes = feature.Length * 2;
        var buf = new byte[(4 + strBytes + 12)];
        SetU32(buf, 0, strBytes);
        for (int i = 0; i < feature.Length; i++)
            SetU16(buf, 4 + i * 2, (int)feature[i]);
        var off = 4 + strBytes;
        SetU16(buf, off, 1);
        SetU16(buf, off + 2, 0);
        SetU16(buf, off + 4, 1);
        SetU16(buf, off + 6, 0);
        SetU16(buf, off + 8, 1);
        SetU16(buf, off + 10, 0);
        return buf;
    }

    internal static byte[] BuildDataSpaceMap()
    {
        var refName = BuildPrefixedUtf16("EncryptedPackage");
        var dsName = BuildPrefixedUtf16("StrongEncryptionDataSpace");
        var entryLen = 4 + 4 + refName.Length + dsName.Length;
        var buf = new byte[(8 + 4 + entryLen)];
        SetU32(buf, 0, 8);
        SetU32(buf, 4, 1);
        SetU32(buf, 8, entryLen);
        var off = 12;
        SetU32(buf, off, 1);
        off += 4;
        SetU32(buf, off, 0);
        off += 4;
        refName.CopyTo(buf, off);
        off += refName.Length;
        dsName.CopyTo(buf, off);
        return buf;
    }

    internal static byte[] BuildStrongEncryptionDataSpace()
    {
        var refName = BuildPrefixedUtf16("StrongEncryptionTransform");
        var buf = new byte[(8 + refName.Length)];
        SetU32(buf, 0, 8);
        SetU32(buf, 4, 1);
        refName.CopyTo(buf, 8);
        return buf;
    }

    internal static byte[] BuildPrimaryTransform()
    {
        var id = BuildPrefixedUtf16("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
        var name = BuildPrefixedUtf16("Microsoft.Container.EncryptionTransform");
        var contentLen = 4 + id.Length + name.Length + 12;
        var buf = new byte[(4 + contentLen)];
        SetU32(buf, 0, contentLen);
        var off = 4;
        SetU32(buf, off, 1);
        off += 4;
        id.CopyTo(buf, off);
        off += id.Length;
        name.CopyTo(buf, off);
        off += name.Length;
        // Versions: reader, updater, writer — each major.minor uint16 pairs
        SetU16(buf, off, 1);
        SetU16(buf, off + 2, 0);
        off += 4;
        SetU16(buf, off, 1);
        SetU16(buf, off + 2, 0);
        off += 4;
        SetU16(buf, off, 1);
        SetU16(buf, off + 2, 0);
        return buf;
    }

    /*
     * Build a CFB file with the DataSpaces structure required by MS-OFFCRYPTO.
     * Directory layout:
     *   Root → \x06DataSpaces (storage), EncryptionInfo (stream), EncryptedPackage (stream)
     *   \x06DataSpaces → Version, DataSpaceMap, DataSpaceInfo (storage), TransformInfo (storage)
     *   DataSpaceInfo → StrongEncryptionDataSpace
     *   TransformInfo → StrongEncryptionTransform (storage)
     *   StrongEncryptionTransform → \x06Primary
     */
    internal static byte[] BuildEncryptionCfb(byte[] encryptionInfo, byte[] encryptedPackage)
    {
        // Directory entries: [0]=Root, [1]=\x06DataSpaces, [2]=EncryptionInfo,
        // [3]=EncryptedPackage, [4]=Version, [5]=DataSpaceMap,
        // [6]=DataSpaceInfo, [7]=TransformInfo, [8]=StrongEncryptionDataSpace,
        // [9]=StrongEncryptionTransform, [10]=\x06Primary
        var versionData = BuildDataSpacesVersion();
        var dsmData = BuildDataSpaceMap();
        var sedsData = BuildStrongEncryptionDataSpace();
        var primaryData = BuildPrimaryTransform();
        List<DirEntry> dirs = new List<DirEntry>
        {
            new DirEntry
            {
                Name = "Root Entry",
                Type = 5,
                ChildId = 2,
                LeftId = -1,
                RightId = -1,
                Size = 0
            },
            new DirEntry
            {
                Name = "\u0006DataSpaces",
                Type = 1,
                ChildId = 5,
                LeftId = -1,
                RightId = -1,
                Size = 0
            },
            new DirEntry
            {
                Name = "EncryptionInfo",
                Type = 2,
                ChildId = -1,
                LeftId = 1,
                RightId = 3,
                Data = encryptionInfo,
                Size = encryptionInfo.Length
            },
            new DirEntry
            {
                Name = "EncryptedPackage",
                Type = 2,
                ChildId = -1,
                LeftId = -1,
                RightId = -1,
                Data = encryptedPackage,
                Size = encryptedPackage.Length
            },
            new DirEntry
            {
                Name = "Version",
                Type = 2,
                ChildId = -1,
                LeftId = -1,
                RightId = -1,
                Data = versionData,
                Size = versionData.Length
            },
            new DirEntry
            {
                Name = "DataSpaceMap",
                Type = 2,
                ChildId = -1,
                LeftId = 4,
                RightId = 6,
                Data = dsmData,
                Size = dsmData.Length
            },
            new DirEntry
            {
                Name = "DataSpaceInfo",
                Type = 1,
                ChildId = 8,
                LeftId = -1,
                RightId = 7,
                Size = 0
            },
            new DirEntry
            {
                Name = "TransformInfo",
                Type = 1,
                ChildId = 9,
                LeftId = -1,
                RightId = -1,
                Size = 0
            },
            new DirEntry
            {
                Name = "StrongEncryptionDataSpace",
                Type = 2,
                ChildId = -1,
                LeftId = -1,
                RightId = -1,
                Data = sedsData,
                Size = sedsData.Length
            },
            new DirEntry
            {
                Name = "StrongEncryptionTransform",
                Type = 1,
                ChildId = 10,
                LeftId = -1,
                RightId = -1,
                Size = 0
            },
            new DirEntry
            {
                Name = "\u0006Primary",
                Type = 2,
                ChildId = -1,
                LeftId = -1,
                RightId = -1,
                Data = primaryData,
                Size = primaryData.Length
            }
        };
        // Build mini-stream for small streams (< 4096 bytes), regular for large
        var miniData = new byte[0];
        var miniOffset = 0;
        List<StreamInfo> streamInfo = [];
        List<RegularBlockInfo> regularStreams = [];
        foreach (var d in dirs)
        {
            if (d.Data == null)
            {
                streamInfo.Add(new StreamInfo { InMini = false, MiniStart = 0, RegularStart = 0 });
                continue;
            }

            if (d.Data.Length < MINI_CUT)
            {
                var padLen = (int)Math.Ceiling((double)(d.Data.Length / (double)MINI_SZ)) * MINI_SZ;
                var newMini = new byte[(miniData.Length + padLen)];
                miniData.CopyTo(newMini, 0);
                d.Data.CopyTo(newMini, miniData.Length);
                streamInfo.Add(new StreamInfo { InMini = true, MiniStart = miniOffset / MINI_SZ, RegularStart = 0 });
                miniOffset += padLen;
                miniData = newMini;
            }
            else
            {
                streamInfo.Add(new StreamInfo { InMini = false, MiniStart = 0, RegularStart = 0 });
            }
        }

        var dirCount = dirs.Count;
        var dirSectors = (int)Math.Ceiling((double)(dirCount * DIR_SZ / (double)SECTOR_SZ));
        var miniStreamSectors = (int)Math.Ceiling((double)(miniData.Length / (double)SECTOR_SZ));
        var nextSector = 1 + dirSectors + miniStreamSectors;
        for (int i = 0; i < dirs.Count; i++)
        {
            if (dirs.At(i).Data != null && !streamInfo.At(i).InMini)
            {
                streamInfo.At(i).RegularStart = nextSector;
                regularStreams.Add(new RegularBlockInfo { Data = dirs.At(i).Data, StartSector = nextSector });
                nextSector += (int)Math.Ceiling((double)(dirs.At(i).Data.Length / (double)SECTOR_SZ));
            }
        }

        // Build FAT
        var totalSectors = nextSector + 1;
        var fatEntries = new int[Math.Max(totalSectors + 8, 128)];
        fatEntries.Filled(FREESECT);
        fatEntries[0] = FATSECT;
        for (int i = 1; i < 1 + dirSectors; i++)
            fatEntries[i] = i < dirSectors ? i + 1 : ENDOFCHAIN;
        for (int i = 1 + dirSectors; i < 1 + dirSectors + miniStreamSectors; i++)
            fatEntries[i] = i < dirSectors + miniStreamSectors ? i + 1 : ENDOFCHAIN;
        foreach (var rb in regularStreams)
        {
            var sects = (int)Math.Ceiling((double)(rb.Data.Length / (double)SECTOR_SZ));
            for (int j = 0; j < sects; j++)
                fatEntries[rb.StartSector + j] = j < sects - 1 ? rb.StartSector + j + 1 : ENDOFCHAIN;
        }

        // Mini-FAT
        var miniSectorCount = Math.Max((int)Math.Ceiling((double)(miniData.Length / (double)MINI_SZ)), 1);
        var miniFat = new int[Math.Max(miniSectorCount, 128)];
        miniFat.Filled(FREESECT);
        for (int i = 0; i < dirs.Count; i++)
        {
            if (dirs.At(i).Data != null && streamInfo.At(i).InMini)
            {
                var msects = (int)Math.Ceiling((double)(dirs.At(i).Data.Length / (double)MINI_SZ));
                var start = streamInfo.At(i).MiniStart;
                for (int j = 0; j < msects; j++)
                    miniFat[start + j] = j < msects - 1 ? start + j + 1 : ENDOFCHAIN;
            }
        }

        var miniFatSector = nextSector;
        fatEntries[miniFatSector] = ENDOFCHAIN;
        var fileSize = (1 + miniFatSector + 1) * SECTOR_SZ;
        var @out = new byte[fileSize];
        // Header
        CFB_SIG.CopyTo(@out, 0);
        SetU16(@out, 24, 62);
        SetU16(@out, 26, 3);
        SetU16(@out, 28, 65534);
        SetU16(@out, 30, 9);
        SetU16(@out, 32, 6);
        SetU32(@out, 44, 1);
        SetU32(@out, 48, 1);
        SetU32(@out, 56, MINI_CUT);
        SetU32(@out, 60, miniFatSector);
        SetU32(@out, 64, 1);
        SetU32(@out, 68, ENDOFCHAIN);
        SetU32(@out, 72, 0);
        for (int i = 0; i < 109; i++)
            SetU32(@out, 76 + i * 4, FREESECT);
        SetU32(@out, 76, 0);
        // FAT sector
        var fatOff = SECTOR_SZ;
        for (int i = 0; i < 128; i++)
            SetU32(@out, fatOff + i * 4, fatEntries[i]);
        // Directory sectors
        var dirOff = SECTOR_SZ * 2;
        for (int i = 0; i < dirs.Count; i++)
        {
            var d = dirs.At(i);
            var eOff = dirOff + i * DIR_SZ;
            var eName = EncUtf16(d.Name);
            eName.Bytes.CopyTo(@out, eOff);
            SetU16(@out, eOff + 64, eName.Size);
            @out[eOff + 66] = (byte)d.Type;
            @out[eOff + 67] = (byte)1;
            SetU32(@out, eOff + 68, d.LeftId >= 0 ? d.LeftId : FREESECT);
            SetU32(@out, eOff + 72, d.RightId >= 0 ? d.RightId : FREESECT);
            SetU32(@out, eOff + 76, d.ChildId >= 0 ? d.ChildId : FREESECT);
            if (d.Type == 5)
            {
                // Root: mini-stream start sector + size
                SetU32(@out, eOff + 116, miniStreamSectors > 0 ? 1 + dirSectors : ENDOFCHAIN);
                SetU32(@out, eOff + 120, miniData.Length);
            }
            else if (d.Data != null)
            {
                if (streamInfo.At(i).InMini)
                {
                    SetU32(@out, eOff + 116, streamInfo.At(i).MiniStart);
                }
                else
                {
                    SetU32(@out, eOff + 116, streamInfo.At(i).RegularStart);
                }

                SetU32(@out, eOff + 120, d.Data.Length);
            }
            else
            {
                SetU32(@out, eOff + 116, ENDOFCHAIN);
                SetU32(@out, eOff + 120, 0);
            }
        }

        // Mini-stream data
        var miniOff = SECTOR_SZ * (1 + 1 + dirSectors);
        miniData.CopyTo(@out, miniOff);
        // Regular streams
        foreach (var rb in regularStreams)
        {
            rb.Data.CopyTo(@out, SECTOR_SZ * (1 + rb.StartSector));
        }

        // Mini-FAT sector
        var mfOff = SECTOR_SZ * (1 + miniFatSector);
        for (int i = 0; i < 128; i++)
            SetU32(@out, mfOff + i * 4, miniFat[i]);
        return @out;
    }

    /*
     * Encrypt an XLSX/XLSM file with a password using OOXML Agile Encryption.
     * Returns a CFB binary container (.xlsx extension still works in Excel).
     *
     * @param xlsxData - The unencrypted XLSX file bytes
     * @param password - The password to encrypt with
     * @param options - Optional encryption parameters
     * @returns Encrypted file bytes (CFB container)
     */
    public static async Task<byte[]> EncryptWorkbook(byte[] xlsxData, string password, EncryptionOptions options = null)
    {
        var spinCount = options?.SpinCount ?? 100000;
        // Generate random salts
        var keySalt = RandomBytes(16);
        var passwordSalt = RandomBytes(16);
        var verifierInput = RandomBytes(16);
        // 1. Derive the encryption key from password
        var keyDerived = await DeriveKey(password, passwordSalt, spinCount, 256, BLOCK_KEY_ENCRYPTED_KEY);
        // Generate actual data encryption key
        var dataKey = RandomBytes(32);
        // 2. Encrypt the data key with the password-derived key
        // Per [MS-OFFCRYPTO] §2.3.6.2: IV for password key encryptor = raw passwordSalt
        var encKeyValue = await AesCbcEncrypt(keyDerived, passwordSalt, PadToBlockSize(dataKey, 16));
        // 3. Create and encrypt verifier (IV = raw passwordSalt for all password key encryptor ops)
        var verifierKey = await DeriveKey(password, passwordSalt, spinCount, 256, BLOCK_KEY_VERIFIER_INPUT);
        var encVerifierInput = await AesCbcEncrypt(verifierKey, passwordSalt, PadToBlockSize(verifierInput, 16));
        var verifierHash = await Sha512(verifierInput);
        var verifierHashKey = await DeriveKey(password, passwordSalt, spinCount, 256, BLOCK_KEY_VERIFIER_VALUE);
        var encVerifierHash = await AesCbcEncrypt(verifierHashKey, passwordSalt, PadToBlockSize(verifierHash, 16));
        // 4. Encrypt the package data
        // Per [MS-OFFCRYPTO] §2.3.6.1: EncryptedPackage = StreamSize(8) + EncryptedData
        // StreamSize is unencrypted; only the XLSX data is encrypted in 4096-byte segments
        var packageData = xlsxData;
        // Encrypt in 4096-byte segments
        var segmentSize = 4096;
        List<byte[]> encryptedSegments = new List<byte[]>
        {
        };
        for (int offset = 0; offset < packageData.Length; offset += segmentSize)
        {
            var segment = packageData.SliceRange(offset, Math.Min(offset + segmentSize, packageData.Length));
            var paddedSegment = PadToBlockSize(segment, 16);
            // IV for each segment: SHA-512(keySalt + segmentIndex(LE32)), truncated to 16 bytes
            var segIdx = offset / segmentSize;
            var segIdxBuf = new byte[4];
            segIdxBuf[0] = (byte)(segIdx & 255);
            segIdxBuf[1] = (byte)(segIdx >> 8 & 255);
            segIdxBuf[2] = (byte)(segIdx >> 16 & 255);
            segIdxBuf[3] = (byte)(segIdx >> 24 & 255);
            var segIvHash = await Sha512(Concat(keySalt, segIdxBuf));
            var segIv = segIvHash.SliceRange(0, 16);
            var encSegment = await AesCbcEncrypt(dataKey, segIv, paddedSegment);
            encryptedSegments.Add(encSegment);
        }

        var encryptedData = Concat(encryptedSegments.ToArray());
        // Prepend unencrypted StreamSize (8 bytes LE) per [MS-OFFCRYPTO]
        var streamSizeHeader = new byte[8];
        SetU32(streamSizeHeader, 0, xlsxData.Length);
        // High 32 bits at offset 4 stay 0 (files < 4GB)
        var encryptedPackage = Concat(streamSizeHeader, encryptedData);
        // 5. HMAC for data integrity (encrypted with dataKey, IVs derived from keySalt)
        var hmacKey = RandomBytes(64);
        var hmacKeyIv = (await Sha512(Concat(keySalt, BLOCK_KEY_DATA_INTEGRITY1))).SliceRange(0, 16);
        var encHmacKey = await AesCbcEncrypt(dataKey, hmacKeyIv, PadToBlockSize(hmacKey, 16));
        // HMAC over the full EncryptedPackage stream (StreamSize + encrypted data)
        var hmacValue = await HmacSha512(hmacKey, encryptedPackage);
        var hmacValueIv = (await Sha512(Concat(keySalt, BLOCK_KEY_DATA_INTEGRITY2))).SliceRange(0, 16);
        var encHmacValue = await AesCbcEncrypt(dataKey, hmacValueIv, PadToBlockSize(hmacValue, 16));
        // 6. Build EncryptionInfo stream
        var xmlStr = BuildEncryptionInfoXml(keySalt, encKeyValue, encVerifierInput, encVerifierHash, encHmacKey, encHmacValue, passwordSalt, spinCount);
        var xmlBytes = Encoding.UTF8.GetBytes(xmlStr);
        // EncryptionInfo header: version (4,4) + reserved (0x40) + XML length
        var infoHeader = new byte[8];
        SetU16(infoHeader, 0, 4);
        SetU16(infoHeader, 2, 4);
        SetU32(infoHeader, 4, 64);
        var encryptionInfo = Concat(infoHeader, xmlBytes);
        // 7. Build CFB container with DataSpaces
        return BuildEncryptionCfb(encryptionInfo, encryptedPackage);
    }

    /*
     * Decrypt a password-protected .xlsx file (OOXML Agile Encryption).
     *
     * @param encryptedData - The encrypted CFB file bytes
     * @param password - The password to decrypt with
     * @returns Decrypted XLSX file bytes
     * @throws Error if password is incorrect or file is not encrypted
     */
    public static async Task<byte[]> DecryptWorkbook(byte[] encryptedData, string password)
    {
        // 1. Read CFB container
        var streams = ReadCfb(encryptedData);
        var infoStream = streams.Find((s) => s.Name == "EncryptionInfo");
        var pkgStream = streams.Find((s) => s.Name == "EncryptedPackage");
        if (infoStream == null || pkgStream == null)
            throw new InvalidOperationException("Not an encrypted Office file");
        // 2. Parse EncryptionInfo
        // Skip 8-byte header (version + flags)
        var xmlBytes = infoStream.Data.SliceRange(8);
        var xmlStr = Encoding.UTF8.GetString(xmlBytes);
        var @params = ParseEncryptionInfo(xmlStr);
        // 3. Derive key and verify password
        // Per [MS-OFFCRYPTO] §2.3.6.2: IV for password key encryptor = raw passwordSalt
        var keyDerived = await DeriveKey(password, @params.PasswordSalt, @params.SpinCount, @params.KeyBits, BLOCK_KEY_ENCRYPTED_KEY);
        // Decrypt the actual data key
        byte[] dataKey = default;
        try
        {
            dataKey = await AesCbcDecrypt(keyDerived, @params.PasswordSalt, @params.EncryptedKeyValue);
            dataKey = dataKey.SliceRange(0, @params.KeyBits / 8);
        }
        catch
        {
            throw new InvalidOperationException("Incorrect password");
        }

        // Verify: decrypt verifier and check hash
        var verifierKey = await DeriveKey(password, @params.PasswordSalt, @params.SpinCount, @params.KeyBits, BLOCK_KEY_VERIFIER_INPUT);
        byte[] verifierInput = default;
        try
        {
            verifierInput = await AesCbcDecrypt(verifierKey, @params.PasswordSalt, @params.EncryptedVerifierInput);
            verifierInput = verifierInput.SliceRange(0, 16);
        }
        catch
        {
            throw new InvalidOperationException("Incorrect password");
        }

        var verifierHashKey = await DeriveKey(password, @params.PasswordSalt, @params.SpinCount, @params.KeyBits, BLOCK_KEY_VERIFIER_VALUE);
        try
        {
            var decVerifierHash = await AesCbcDecrypt(verifierHashKey, @params.PasswordSalt, @params.EncryptedVerifierHash);
            var expectedHash = await Sha512(verifierInput);
            // Compare first 64 bytes
            for (int i = 0; i < 64; i++)
            {
                if (decVerifierHash[i] != expectedHash[i])
                    throw new InvalidOperationException("Incorrect password");
            }
        }
        catch (Exception e)
        {
            if (Equals(e.Message, "Incorrect password"))
                throw;
            throw new InvalidOperationException("Incorrect password");
        }

        // 4. Decrypt the package (keySalt from keyData)
        var keySalt = @params.KeySalt;
        // Per [MS-OFFCRYPTO]: first 8 bytes are unencrypted StreamSize
        var streamSize = U32(pkgStream.Data, 0);
        var encryptedPackage = pkgStream.Data.SliceRange(8);
        var segmentSize = 4096;
        List<byte[]> decryptedSegments = new List<byte[]>
        {
        };
        for (int offset = 0; offset < encryptedPackage.Length; offset += segmentSize)
        {
            // Find segment end — encrypted segments are padded to 16-byte boundaries
            var segEnd = offset + segmentSize;
            // For the last segment, use remaining data
            if (segEnd > encryptedPackage.Length)
                segEnd = encryptedPackage.Length;
            // Round up to 16-byte boundary
            var encSegLen = (int)Math.Ceiling((double)((segEnd - offset) / (double)16)) * 16;
            var encSegment = encryptedPackage.SliceRange(offset, offset + encSegLen);
            var segIdx = offset / segmentSize;
            var segIdxBuf = new byte[4];
            segIdxBuf[0] = (byte)(segIdx & 255);
            segIdxBuf[1] = (byte)(segIdx >> 8 & 255);
            segIdxBuf[2] = (byte)(segIdx >> 16 & 255);
            segIdxBuf[3] = (byte)(segIdx >> 24 & 255);
            var segIvHash = await Sha512(Concat(keySalt, segIdxBuf));
            var segIv = segIvHash.SliceRange(0, 16);
            try
            {
                var decSegment = await AesCbcDecrypt(dataKey, segIv, encSegment);
                decryptedSegments.Add(decSegment);
            }
            catch
            {
                throw new InvalidOperationException("Decryption failed — data may be corrupted");
            }
        }

        var decryptedData = Concat(decryptedSegments.ToArray());
        // 5. Truncate to original stream size (removes padding from last segment)
        return decryptedData.SliceRange(0, streamSize);
    }

    /*
     * Check if a file is an encrypted Office document.
     */
    public static bool IsEncrypted(byte[] data)
    {
        // Check for CFB signature
        if (data.Length < 8)
            return false;
        for (int i = 0; i < 8; i++)
        {
            if (data[i] != CFB_SIG[i])
                return false;
        }

        // Quick check: try to find EncryptionInfo in the CFB
        try
        {
            var streams = ReadCfb(data);
            return streams.Any((s) => s.Name == "EncryptionInfo");
        }
        catch
        {
            return false;
        }
    }
}

public record EncUtf16Result
{
    public byte[] Bytes { get; set; }
    public int Size { get; set; }
}

public record MiniBlockInfo
{
    public int Offset { get; set; }
    public int Size { get; set; }
}

public record RegularBlockInfo
{
    public byte[] Data { get; set; }
    public int StartSector { get; set; }
}

public record DirEntryInfo
{
    public string Name { get; set; }
    public int Type { get; set; }
    public int Start { get; set; }
    public int Size { get; set; }
    public int Child { get; set; }
}
