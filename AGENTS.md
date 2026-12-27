# ExcelForge

- Implement features and bug fixes in both TypeScript (`src/`) and C# (`csharp/ExcelForge/`) in the same change.
- Keep corresponding files, classes, methods, member order and algorithm steps aligned. Use idiomatic C# casing and .NET APIs where the platforms differ.
- Extend tests in both languages and compare the actual output bytes for identical deterministic inputs, including ZIP compression. Never make cryptographic randomness deterministic.
- Keep C# strongly typed. Use concrete records, typed collections and domain types such as `CellValue` for TypeScript unions. Preserve the member order of each corresponding TypeScript file.
