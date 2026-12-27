global using static TestHost;
global using System.Buffers.Binary;
global using System.Security.Cryptography;
global using System.Text;
using ExcelForge;
using System.Diagnostics;
using static ExcelForge.Conversions;

switch (args.FirstOrDefault())
{
    case "parity":
        await Parity.Run();
        break;
    case "features":
        await TestFeatures.RunTests();
        break;
    case "examples":
        await Examples.RunAll();
        break;
    case "roundtrip":
        await Roundtrip.RunTests();
        break;
    default:
        await FormulaCachedValues.Run();
        await HtmlExtended.Run();
        break;
}

internal static class TestHost
{
    internal static string ExecSync(string command, ExamplesItemInfo options) => ExecSync(command);
    internal static List<string> ReaddirSync(string path) => Directory.GetFiles(path).Select(Path.GetFileName).ToList();
    internal static void WriteFileSync(string path, byte[] data) => File.WriteAllBytes(path, data);
    internal static void WriteFileSync(string path, string data, string encoding = "utf-8") => File.WriteAllText(path, data);
    internal static byte[] Zlib(byte[] input)
    {
        using var output = new MemoryStream();
        using (var z = new System.IO.Compression.ZLibStream(output, System.IO.Compression.CompressionLevel.Optimal, true))
            z.Write(input);
        return output.ToArray();
    }

    internal static void Log(params object[] args)
    {
        var line = string.Join(" ", args.Select(Str));
        Console.WriteLine(line);
        if (line.Contains("✗") || line.Contains("❌")) Environment.ExitCode = 1;
    }
    internal static string Join(params string[] parts) => Path.Combine(parts);
    internal static double Now() => Stopwatch.GetTimestamp() * 1000d / Stopwatch.Frequency;
    internal static void Exit(int code) => Environment.ExitCode = code;
    internal static string ExecSync(string command, RoundtripItemInfo options = null)
    {
        if (!command.StartsWith("dotnet run "))
            throw new ArgumentException(command);
        using var proc = Process.Start(new ProcessStartInfo("dotnet", command[7..]) { RedirectStandardOutput = true, UseShellExecute = false });
        var response = proc.StandardOutput.ReadToEnd();
        proc.WaitForExit();
        if (proc.ExitCode != 0 && !response.TrimStart().StartsWith("["))
            throw new Exception(response);
        return response;
    }
}
