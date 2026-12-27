# ExcelForge for .NET 10

ExcelForge reads and writes XLSX and XLSM files. The C# library uses the .NET runtime and has no external package or Node.js dependency.

## Use the library

Reference `csharp/ExcelForge/ExcelForge.csproj` from your application, or build a local NuGet package from the repository root with `dotnet pack csharp/ExcelForge -c Release`.

```csharp
using ExcelForge;
using static ExcelForge.Builders;

var book = new Workbook();
book.Properties.Title = "Sales";
var sheet = book.AddSheet("Sales");
sheet.WriteRow(1, 1, ["Product", "Amount"]);
sheet.SetStyle(1, 1, Style().Bold().Bg(Colors.ExcelBlue).FontColor(Colors.White).Build());
sheet.SetValue(2, 1, "Apples").SetValue(2, 2, 12.75);
sheet.SetFormula(3, 2, "SUM(B2:B2)");
await book.WriteFile("sales.xlsx");

var copy = await Workbook.FromFile("sales.xlsx");
copy.GetSheet("Sales").SetValue(2, 2, 15).MarkDirty();
byte[] bytes = await copy.Build();
```

Rows and columns start at 1. Call `MarkDirty()` after editing a loaded sheet. The file APIs return tasks to match TypeScript promises. `FromBlob` accepts a stream and `Download` writes to the filesystem.

## Typed values and options

`SetValue`, `WriteRow`, `WriteColumn` and `WriteArray` accept `CellValue` entries. Strings, numbers, booleans, `DateTime` and `CellError` convert implicitly. Use `null` for an empty cell. Pattern matching distinguishes an empty cell from an empty string, zero or false.

```csharp
sheet.WriteRow(4, 1, ["Pears", 0, false, DateTime.UtcNow, CellError.NA, null]);
if (sheet.GetCell(4, 2).Value is CellValue.Number(var amount))
    Console.WriteLine(amount);

book.SetCustomProperty("Reviewed", new CustomPropValue.Boolean(true));
var rows = JsonModule.WorksheetToJson(sheet);
```

`WorksheetToJson` returns a `System.Text.Json.Nodes.JsonArray`. With headers enabled, each row is a JSON object. Set `Header = false` in `JsonExportOptions` to get an array of arrays.

## Comparing the ports

- Match `src/core/Workbook.ts` with `csharp/ExcelForge/Core/Workbook.cs`, and so on. Public method names use PascalCase. Module functions live in static classes, with the public exports also available through `ExcelForge.Index` and `IndexCore`.
- Use model classes such as `Chart` and `DataValidation` for option objects. String unions have constants such as `ChartType.Column`.
- C# records represent TypeScript options. `Conversions.cs` contains shared formatting, collection and regular expression helpers.
- The ZIP writer preserves entry order, timestamps in ZIP headers, CRC-32, LZ77 matching and Huffman coding. To compare files, supply identical data and compression levels. Set `book.outputTimestamp = new Date('2024-01-02T03:04:05Z')` in TypeScript and `book.OutputTimestamp = new DateTime(2024, 1, 2, 3, 4, 5, DateTimeKind.Utc)` in C#. Existing creation dates are preserved. Omitting the option uses the clock.
- For text exports, align time zones and locales. Random formulas, current time, signatures and encryption can change the bytes. The interoperability test compares decrypted payloads in both directions.

## Verify from the repository root

```sh
dotnet build csharp/ExcelForge.slnx
dotnet run --project csharp/Test
npm ci
npm run test:parity
```

The parity test runs both libraries and compares the complete output files under `output/parity/`. It covers a new workbook, a patched workbook, an existing Excel fixture, VBA, compression levels 0, 1, 6 and 9, typed cell values, custom properties, pivot tables, formulas, HTML, CSV, JSON, PDF and encryption interoperability. The test process uses UTC.

For the longer suites run `dotnet run --project csharp/Test -- roundtrip`, `-- features` or `-- examples`. These use the repository's OpenXML and EPPlus validators and write to `output/`. The TypeScript counterparts live in `src/test/`.
