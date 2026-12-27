// Corresponds to src/features/Signing.ts
using static ExcelForge.Conversions;
using static ExcelForge.Signing;

namespace ExcelForge;

public static partial class Signing
{
    /*
     * Digital Signature support for OOXML packages and VBA projects.
     *
     * - OOXML signatures: XML-DSig (ECMA-376 Part 2) stored in _xmlsignatures/
     * - VBA signatures: [MS-OVBA] §2.4.2 DigitalSignatureEx (V3, SHA-256)
     *
     * Uses Web Crypto API (SubtleCrypto) for all cryptographic operations.
     */
    // ── ASN.1 / DER helpers ────────────────────────────────────────────────────
    internal static byte[] DerLen(int len)
    {
        if (len < 128)
            return Bytes(new int[] { len });
        if (len < 256)
            return Bytes(new int[] { 129, len });
        if (len < 65536)
            return Bytes(new int[] { 130, len >> 8, len & 255 });
        return Bytes(new int[] { 131, len >> 16 & 255, len >> 8 & 255, len & 255 });
    }

    internal static byte[] DerTag(int tag, byte[] content)
    {
        var len = DerLen(content.Length);
        var @out = new byte[(1 + len.Length + content.Length)];
        @out[0] = (byte)tag;
        len.CopyTo(@out, 1);
        content.CopyTo(@out, 1 + len.Length);
        return @out;
    }

    internal static byte[] DerSeq(params byte[][] items)
    {
        var total = 0;
        foreach (var i in items)
        {
            total += i.Length;
        }

        var body = new byte[total];
        var off = 0;
        foreach (var i in items)
        {
            i.CopyTo(body, off);
            off += i.Length;
        }

        return DerTag(48, body);
    }

    internal static byte[] DerSet(params byte[][] items)
    {
        var total = 0;
        foreach (var i in items)
        {
            total += i.Length;
        }

        var body = new byte[total];
        var off = 0;
        foreach (var i in items)
        {
            i.CopyTo(body, off);
            off += i.Length;
        }

        return DerTag(49, body);
    }

    internal static byte[] DerOid(List<int> oid)
    {
        List<int> bytes = new List<int>
        {
            40 * oid.At(0) + oid.At(1)
        };
        for (int i = 2; i < oid.Count; i++)
        {
            var v = oid.At(i);
            if (v < 128)
            {
                bytes.Add(v);
            }
            else
            {
                List<int> parts = [];
                while (v > 0)
                {
                    parts.Unshift(v & 127);
                    v >>= 7;
                }

                for (int j = 0; j < parts.Count - 1; j++)
                    parts[j] |= 128;
                bytes.AddRange(parts.ToArray());
            }
        }

        return DerTag(6, Bytes(bytes));
    }

    internal static byte[] DerInt(int n)
    {
        if (n == 0)
            return DerTag(2, Bytes(new int[] { 0 }));
        List<int> bytes = [];
        var v = n;
        while (v > 0)
        {
            bytes.Unshift(v & 255);
            v >>= 8;
        }

        if ((bytes.At(0) & 128) != 0)
            bytes.Unshift(0);
        return DerTag(2, Bytes(bytes));
    }

    internal static byte[] DerOctetStr(byte[] data)
    {
        return DerTag(4, data);
    }

    internal static byte[] DerUtf8Str(string s)
    {
        return DerTag(12, Encoding.UTF8.GetBytes(s));
    }

    internal static byte[] DerExplicit(int tag, byte[] content)
    {
        return DerTag(160 | tag, content);
    }

    internal static byte[] DerBool(bool val)
    {
        return DerTag(1, Bytes(new int[] { val ? 255 : 0 }));
    }

    // ── OID constants ────────────────────────────────────────────────────────────
    internal static List<int> OID_SHA256 = new List<int>
    {
        2,
        16,
        840,
        1,
        101,
        3,
        4,
        2,
        1
    };
    internal static List<int> OID_RSA_ENCRYPTION = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        1,
        1
    };
    internal static List<int> OID_SHA256_WITH_RSA = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        1,
        11
    };
    internal static List<int> OID_SIGNED_DATA = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        7,
        2
    };
    internal static List<int> OID_DATA = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        7,
        1
    };
    internal static List<int> OID_CONTENT_TYPE = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        9,
        3
    };
    internal static List<int> OID_MESSAGE_DIGEST = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        9,
        4
    };
    internal static List<int> OID_SIGNING_TIME = new List<int>
    {
        1,
        2,
        840,
        113549,
        1,
        9,
        5
    };
    internal static List<int> OID_SPC_INDIRECT_DATA = new List<int>
    {
        1,
        3,
        6,
        1,
        4,
        1,
        311,
        2,
        1,
        4
    };
    // ── PEM parsing ──────────────────────────────────────────────────────────────
    internal static byte[] ParsePem(string pem)
    {
        var b64 = pem.ReplaceMatch(Rx("-----[A-Z\\s]+-----", "g"), "").ReplaceMatch(Rx("\\s+", "g"), "");
        var bin = Atob(b64);
        var bytes = new byte[bin.Length];
        for (int i = 0; i < bin.Length; i++)
            bytes[i] = (byte)((int)bin[i]);
        return bytes;
    }

    internal static string Base64Encode(byte[] data)
    {
        var s = "";
        for (int i = 0; i < data.Length; i++)
            s += CharString(data[i]);
        return Btoa(s);
    }

    internal static string ToHex(byte[] data)
    {
        return data.Select((b) => Radix(b, 16).PadLeft(2, "0"[0])).JoinText("");
    }

    // ── DER parsing helpers ──────────────────────────────────────────────────────
    internal static ReadDerTLVResult ReadDerTLV(byte[] data, int offset)
    {
        var tag = data[offset];
        var off = offset + 1;
        int len = data[off++];
        if ((len & 128) != 0)
        {
            var numBytes = len & 127;
            len = 0;
            for (int i = 0; i < numBytes; i++)
                len = len << 8 | data[off++];
        }

        return new ReadDerTLVResult
        {
            Tag = tag,
            Content = data.SliceRange(off, off + len),
            Next = off + len
        };
    }
}

public record CertInfo
{
    public byte[] Issuer { get; set; }
    public byte[] Serial { get; set; }
    public byte[] Raw { get; set; }
}

public static partial class Signing
{
    internal static CertInfo ExtractCertInfo(byte[] certDer)
    {
        // Certificate SEQUENCE → tbsCertificate SEQUENCE
        var cert = ReadDerTLV(certDer, 0);
        var tbs = ReadDerTLV(cert.Content, 0);
        var off = 0;
        // version [0] EXPLICIT
        var tlv = ReadDerTLV(tbs.Content, off);
        if (tlv.Tag == 160)
        {
            off = tlv.Next;
            tlv = ReadDerTLV(tbs.Content, off);
        }

        // serial INTEGER
        var serial = tbs.Content.SliceRange(off, tlv.Next);
        off = tlv.Next;
        // algorithm
        tlv = ReadDerTLV(tbs.Content, off);
        off = tlv.Next;
        // issuer SEQUENCE
        var issuer = tbs.Content.SliceRange(off);
        tlv = ReadDerTLV(tbs.Content, off);
        var issuerPart = tbs.Content.SliceRange(off, tlv.Next);
        return new CertInfo
        {
            Issuer = issuerPart,
            Serial = ReadDerTLV(tbs.Content, serial == tbs.Content.SliceRange(off) ? 0 : (ReadDerTLV(tbs.Content, 0).Tag == 160 ? ReadDerTLV(tbs.Content, 0).Next : 0)).Content,
            Raw = certDer
        };
    }

    // ── SubtleCrypto helpers ─────────────────────────────────────────────────────
    private static Task<byte[]> Sha256(byte[] data) => Task.FromResult(SHA256.HashData(data));
    private static Task<byte[]> ImportPrivateKey(byte[] pkcs8Der) => Task.FromResult(pkcs8Der);
    private static Task<byte[]> RsaSign(byte[] key, byte[] data)
    {
        using var rsa = RSA.Create();
        rsa.ImportPkcs8PrivateKey(key, out _);
        return Task.FromResult(rsa.SignData(data, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1));
    }

    // ── PKCS#7 / CMS SignedData builder ──────────────────────────────────────────
    internal static async Task<byte[]> BuildCmsSignature(List<int> contentOid, byte[] contentData, byte[] certDer, byte[] privateKey)
    {
        var digest = await Sha256(contentData);
        // Parse cert info for issuer + serial
        var certSeq = ReadDerTLV(certDer, 0);
        var tbsSeq = ReadDerTLV(certSeq.Content, 0);
        var off = 0;
        var tlv = ReadDerTLV(tbsSeq.Content, off);
        if (tlv.Tag == 160)
        {
            off = tlv.Next;
            tlv = ReadDerTLV(tbsSeq.Content, off);
        }

        var serialContent = tlv.Content;
        off = tlv.Next;
        // skip algorithm
        tlv = ReadDerTLV(tbsSeq.Content, off);
        off = tlv.Next;
        // issuer
        tlv = ReadDerTLV(tbsSeq.Content, off);
        var issuerBytes = tbsSeq.Content.SliceRange(off, tlv.Next);
        // Build authenticated attributes
        var now = DateTime.UtcNow;
        var utcTime = IsoDateString(now).ReplaceMatch(Rx("[-:T]", "g"), "").SliceRange(0, 14) + "Z";
        var utcTimeBytes = Encoding.UTF8.GetBytes(utcTime);
        var algId = DerSeq(DerOid(OID_SHA256), DerTag(5, new byte[0]));
        var authAttrs = new List<byte[]>
        {
            DerSeq(DerOid(OID_CONTENT_TYPE), DerSet(DerOid(contentOid))),
            DerSeq(DerOid(OID_SIGNING_TIME), DerSet(DerTag(23, utcTimeBytes))),
            DerSeq(DerOid(OID_MESSAGE_DIGEST), DerSet(DerOctetStr(digest)))
        };
        var authAttrsBody = new byte[0];
        foreach (var a in authAttrs)
        {
            var tmp = new byte[(authAttrsBody.Length + a.Length)];
            authAttrsBody.CopyTo(tmp, 0);
            a.CopyTo(tmp, authAttrsBody.Length);
            authAttrsBody = tmp;
        }

        var authAttrsSet = DerTag(49, authAttrsBody);
        // Sign the SET OF authenticated attributes (but change tag to 0x31 for DER encoding)
        var authAttrsDer = DerTag(160, authAttrsBody);
        // For signing, use SET (0x31) encoding
        var sigInput = authAttrsSet;
        var signature = await RsaSign(privateKey, sigInput);
        // Build SignerInfo
        var signerInfo = DerSeq(DerInt(1), DerSeq(issuerBytes, DerTag(2, serialContent)), algId, authAttrsDer, DerSeq(DerOid(OID_RSA_ENCRYPTION), DerTag(5, new byte[0])), DerOctetStr(signature));
        // Build SignedData
        var encapContentInfo = DerSeq(DerOid(contentOid), DerExplicit(0, DerOctetStr(contentData)));
        var signedData = DerSeq(DerInt(1), DerSet(algId), encapContentInfo, DerExplicit(0, certDer), DerSet(signerInfo));
        // ContentInfo wrapper
        return DerSeq(DerOid(OID_SIGNED_DATA), DerExplicit(0, signedData));
    }

    // ── Self-signed test certificate generator ──────────────────────────────────
    internal static List<int> OID_COMMON_NAME = new List<int>
    {
        2,
        5,
        4,
        3
    };
    internal static byte[] DerBitStr(byte[] data)
    {
        var inner = new byte[(1 + data.Length)];
        inner[0] = (byte)0;
        data.CopyTo(inner, 1);
        return DerTag(3, inner);
    }

    internal static byte[] DerBigInt(byte[] bytes)
    {
        // Ensure leading zero if high bit set (positive)
        if ((bytes[0] & 128) != 0)
        {
            var padded = new byte[(bytes.Length + 1)];
            bytes.CopyTo(padded, 1);
            return DerTag(2, padded);
        }

        return DerTag(2, bytes);
    }

    /*
     * Generate a self-signed X.509 certificate for testing.
     * Returns PEM-encoded certificate string.
     *
     * @param subject  Common Name for the cert (e.g. "ExcelForge Test")
     * @param privateKeyPem PEM-encoded PKCS#8 private key
     * @param publicKeySpkiDer DER-encoded SubjectPublicKeyInfo
     */
    public static async Task<string> GenerateTestCertificate(string subject, string privateKeyPem, byte[] publicKeySpkiDer)
    {
        var keyDer = ParsePem(privateKeyPem);
        var key = await ImportPrivateKey(keyDer);
        var algId = DerSeq(DerOid(OID_SHA256_WITH_RSA), DerTag(5, new byte[0]));
        var name = DerSeq(DerSet(DerSeq(DerOid(OID_COMMON_NAME), DerUtf8Str(subject))));
        // Validity: now to +10 years
        var now = DateTime.UtcNow;
        var later = MakeDate(now.ToLocalTime().Year + 10, now.ToLocalTime().Month - 1, now.ToLocalTime().Day);
        byte[] utcFmt(DateTime d)
        {
            var s = IsoDateString(d).ReplaceMatch(Rx("[-:T]", "g"), "").SliceRange(2, 14) + "Z";
            return DerTag(23, Encoding.UTF8.GetBytes(s));
        }

        var validity = DerSeq(utcFmt(now), utcFmt(later));
        // TBSCertificate
        var serial = DerTag(2, Bytes(new int[] { 1 }));
        var version = DerExplicit(0, DerInt(2));
        var tbs = DerSeq(version, serial, algId, name, validity, name, DerTag(48, publicKeySpkiDer));
        // Actually we need to wrap the raw SPKI properly. SPKI is already a SEQUENCE, use as-is.
        var tbs2 = DerSeq(version, serial, algId, name, validity, name, publicKeySpkiDer);
        // Sign the TBS
        var tbsDer = tbs2;
        var tbsHash = await Sha256(tbsDer);
        // DigestInfo for PKCS#1 v1.5: SEQUENCE { SEQUENCE { OID sha256, NULL }, OCTET STRING hash }
        // But RSASSA-PKCS1-v1_5 in WebCrypto does the DigestInfo wrapping internally, so we sign raw data
        var signature = await RsaSign(key, tbsDer);
        var sigBytes = Bytes(signature);
        // Certificate
        var cert = DerSeq(tbsDer, algId, DerBitStr(sigBytes));
        // Convert to PEM
        var b64 = Base64Encode(cert);
        var lines = b64.MatchGroups(Rx(".{1,64}", "g")).JoinText("\n");
        return $"-----BEGIN CERTIFICATE-----\n{Str(lines)}\n-----END CERTIFICATE-----";
    }
}

// ── Signing Options ──────────────────────────────────────────────────────────
public record SigningOptions
{
    /* PEM-encoded X.509 certificate */
    public string Certificate { get; set; }
    /* PEM-encoded PKCS#8 private key */
    public string PrivateKey { get; set; }
}

public static partial class Signing
{
    // ── OOXML Package Digital Signature ──────────────────────────────────────────
    /*
     * Add an XML-DSig digital signature to an OOXML package.
     * Returns entries to add to the ZIP: _xmlsignatures/sig1.xml, origin.sigs,
     * and relationships.
     */
    public static async Task<Dictionary<string, byte[]>> SignPackage(Dictionary<string, byte[]> partsToSign, SigningOptions options)
    {
        var certDer = ParsePem(options.Certificate);
        var keyDer = ParsePem(options.PrivateKey);
        var privateKey = await ImportPrivateKey(keyDer);
        var enc = Encoding.UTF8;
        var result = new Dictionary<string, byte[]>();
        // Compute digests of all parts
        List<string> refXmls = [];
        foreach (var item1 in partsToSign)
        {
            var (uri, data) = item1;
            var digest = await Sha256(data);
            var b64Digest = Base64Encode(digest);
            refXmls.Add($"<Reference URI=\"/{Str(uri)}?ContentType={GetContentType(uri)}\">\n  <DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\"/>\n  <DigestValue>{Str(b64Digest)}</DigestValue>\n</Reference>");
        }

        // Build SignedInfo
        var signedInfoXml = $"<SignedInfo xmlns=\"http://www.w3.org/2000/09/xmldsig#\">\n<CanonicalizationMethod Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\"/>\n<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\"/>\n{refXmls.JoinText("\n")}\n</SignedInfo>";
        // Sign the SignedInfo (rsaSign uses RSASSA-PKCS1-v1_5 which hashes internally)
        var signedInfoBytes = enc.GetBytes(signedInfoXml);
        var signature = await RsaSign(privateKey, signedInfoBytes);
        var b64Sig = Base64Encode(signature);
        var b64Cert = Base64Encode(certDer);
        // Build the full signature XML
        var sigXml = $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\" Id=\"idPackageSignature\">\n{Str(signedInfoXml)}\n<SignatureValue>{Str(b64Sig)}</SignatureValue>\n<KeyInfo>\n  <X509Data>\n    <X509Certificate>{Str(b64Cert)}</X509Certificate>\n  </X509Data>\n</KeyInfo>\n<Object>\n  <SignatureProperties>\n    <SignatureProperty Id=\"idSignatureTime\" Target=\"#idPackageSignature\">\n      <mdssi:SignatureTime xmlns:mdssi=\"http://schemas.openxmlformats.org/package/2006/digital-signature\">\n        <mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format>\n        <mdssi:Value>{IsoDateString(DateTime.UtcNow)}</mdssi:Value>\n      </mdssi:SignatureTime>\n    </SignatureProperty>\n  </SignatureProperties>\n</Object>\n</Signature>";
        result["_xmlsignatures/sig1.xml"] = enc.GetBytes(sigXml);
        result["_xmlsignatures/origin.sigs"] = new byte[0];
        result["_xmlsignatures/_rels/origin.sigs.rels"] = enc.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature\" Target=\"sig1.xml\"/>\n</Relationships>");
        // Update root _rels/.rels to include digital signature origin relationship
        var existingRels = partsToSign.GetValueOrDefault("_rels/.rels");
        if (existingRels != null)
        {
            var relsXml = Encoding.UTF8.GetString(existingRels);
            if (!relsXml.Contains("digital-signature/origin"))
            {
                relsXml = relsXml.ReplaceMatch("</Relationships>", "  <Relationship Id=\"rIdSig\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin\" Target=\"_xmlsignatures/origin.sigs\"/>\n</Relationships>");
                result["_rels/.rels"] = enc.GetBytes(relsXml);
            }
        }

        return result;
    }

    internal static string GetContentType(string uri)
    {
        if (uri.EndsWith(".xml"))
            return "application/xml";
        if (uri.EndsWith(".rels"))
            return "application/vnd.openxmlformats-package.relationships+xml";
        if (uri.EndsWith(".bin"))
            return "application/vnd.ms-office.vbaProject";
        return "application/octet-stream";
    }

    // ── VBA Code Signing ─────────────────────────────────────────────────────────
    /*
     * Sign a VBA project. Returns DigitalSignatureEx stream data
     * to embed in the VBA CFB container.
     *
     * Format: [MS-OVBA] §2.4.2 — SpcIndirectDataContent + PKCS#7 SignedData
     */
    public static async Task<byte[]> SignVbaProject(byte[] vbaProjectBin, SigningOptions options)
    {
        var certDer = ParsePem(options.Certificate);
        var keyDer = ParsePem(options.PrivateKey);
        var privateKey = await ImportPrivateKey(keyDer);
        // Hash the VBA project content (the dir stream + module sources)
        var projectHash = await Sha256(vbaProjectBin);
        // Build SpcIndirectDataContent
        var spcData = DerSeq(DerSeq(DerOid(OID_SPC_INDIRECT_DATA), DerSeq(DerOid(OID_SHA256), DerTag(5, new byte[0]))), DerSeq(DerSeq(DerOid(OID_SHA256), DerTag(5, new byte[0])), DerOctetStr(projectHash)));
        // Build CMS SignedData wrapping the SpcIndirectDataContent
        var cms = await BuildCmsSignature(OID_SPC_INDIRECT_DATA, spcData, certDer, privateKey);
        // DigitalSignatureEx format: version(4) + signatureSize(4) + signature
        var result = new byte[(8 + cms.Length)];
        System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(result, 3);
        System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(result.AsSpan(4), cms.Length);
        cms.CopyTo(result, 8);
        return result;
    }
}

// ── Convenience: sign both package and VBA ───────────────────────────────────
public record SignResult
{
    /* Entries to add to the XLSX ZIP for the package signature */
    public Dictionary<string, byte[]> PackageSignatureEntries { get; set; }
    /* DigitalSignatureEx stream bytes (if VBA project was provided) */
    public byte[] VbaSignature { get; set; }
}

public static partial class Signing
{
    /*
     * Sign an OOXML workbook package and optionally its VBA project.
     *
     * @param parts - Map of part names to part data from the XLSX ZIP
     * @param options - Signing certificate and private key (PEM)
     * @param vbaProjectBin - Optional VBA project binary to sign
     */
    public static async Task<SignResult> SignWorkbook(Dictionary<string, byte[]> parts, SigningOptions options, byte[] vbaProjectBin = null)
    {
        var packageSignatureEntries = await SignPackage(parts, options);
        byte[] vbaSignature = default;
        if (vbaProjectBin != null)
        {
            vbaSignature = await SignVbaProject(vbaProjectBin, options);
        }

        return new SignResult
        {
            PackageSignatureEntries = packageSignatureEntries,
            VbaSignature = vbaSignature
        };
    }
}

public record ReadDerTLVResult
{
    public int Tag { get; set; }
    public byte[] Content { get; set; }
    public int Next { get; set; }
}
