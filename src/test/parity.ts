// Run through npm run test:parity. Compare complete files, including ZIP headers.
// @ts-ignore Node-only test harness
import { mkdir, readFile, writeFile } from 'node:fs/promises';
// @ts-ignore Node-only test harness
import { execFileSync } from 'node:child_process';
// @ts-ignore Node-only test harness
import { existsSync } from 'node:fs';
// @ts-ignore Node-only test harness
import { homedir } from 'node:os';
import { CellError, FormulaEngine, worksheetToJson, Workbook, VbaProject, style, Colors, worksheetToCsv, workbookToHtml, workbookToPdf, decryptWorkbook, encryptWorkbook } from '../index.js';
import { deflateRaw } from '../utils/zip.js';

// Date.toString() includes the local time zone name in HTML and PDF.
// @ts-ignore Node-only test harness
process.env.TZ = 'UTC';
const dir = 'output/parity';
await mkdir(dir, { recursive: true });
const timestamp = new Date('2024-01-02T03:04:05.000Z');
const wb = new Workbook();
wb.outputTimestamp = timestamp;
wb.properties.title = 'Umsatz & Kosten';
const ws = wb.addSheet('Sales');
ws.writeArray(1, 1, [['Produkt', 'Preis'], [' ÄÖÜ & <🍏> ', 12.75], ['B', 0], ['C', -42]]);
ws.setStyle(1, 1, style().bold().bg(Colors.ExcelBlue).fontColor(Colors.White).build());
ws.setColumnWidth(1, 24).freeze(1, 0).setFormula(5, 2, 'SUM(B2:B4)');
ws.addTable({ name: 'SalesData', ref: 'A1:B4', columns: [{ name: 'Produkt' }, { name: 'Preis' }] });
ws.addDataValidation('B2:B4', { type: 'decimal', operator: 'greaterThan', formula1: '0' });
ws.addChart({ type: 'column', title: 'Preise', series: [{ values: 'Sales!$B$2:$B$4', categories: 'Sales!$A$2:$A$4' }],
  from: { row: 1, col: 4 }, to: { row: 16, col: 12 } });
wb.addSheet('Details').writeRow(1, 1, [true, false, timestamp, 1e-7]).mergeByRef('A2:C2');

const files = new Map<string, Uint8Array>();
files.set('formula-roundtrip.xlsx', (await import('./formula_cached_values.js')).rebuilt);
const data = Uint8Array.from({ length: 140000 }, (_, i) => (i * 13 + (i >> 5)) & 255);
for (const level of [0, 1, 6, 9]) {
  wb.compressionLevel = level;
  files.set('level' + level + '.xlsx', await wb.build());
  files.set('deflate' + level + '.bin', deflateRaw(data, level));
}
const typed = new Workbook();
typed.outputTimestamp = timestamp;
typed.setCustomProperty('Checked', { type: 'bool', value: true });
typed.setCustomProperty('Published', { type: 'date', value: timestamp });
const values = typed.addSheet('Values');
values.writeArray(1, 1, [
  ['Amount', 'Label', 'Active', 'Date', 'Error', 'Calculated'],
  [12.5, 'Apples', true, timestamp, CellError.DIV0, null],
  [0, '', false, null, CellError.NA, null],
]);
values.setFormula(2, 6, 'IF(A2>5,"big","small")');
values.setFormula(3, 6, 'IF(A3>5,"big","small")');
new FormulaEngine().calculateSheet(values);
files.set('values.xlsx', await typed.build());
files.set('values.json', new TextEncoder().encode(JSON.stringify(worksheetToJson(values))));
values.addPivotTable({
  name: 'AmountByLabel', sourceSheet: 'Values', sourceRef: 'A1:B3', targetCell: 'H1',
  rowFields: ['Label'], colFields: [], dataFields: [{ field: 'Amount' }],
});
files.set('pivot.xlsx', await typed.build());
const macros = new Workbook();
macros.outputTimestamp = timestamp;
macros.addSheet('Test').setValue(1, 1, 'VBA');
macros.vbaProject = new VbaProject().addModule({ name: 'Module1', type: 'standard', code: 'Sub Demo()\nEnd Sub' });
files.set('macros.xlsm', await macros.build());
const fixture = await Workbook.fromFile('src/test/Book 2.xlsx');
fixture.outputTimestamp = timestamp;
fixture.getSheetByIndex(0)!.setValue(999, 1, 'changed').markDirty();
files.set('fixture.xlsx', await fixture.build());
const formulas = await Workbook.fromFile('src/test/Book 3.xlsx');
formulas.outputTimestamp = timestamp;
formulas.getSheetByIndex(0)!.markDirty();
files.set('formulas.xlsx', await formulas.build());
const copy = await Workbook.fromBytes(files.get('level6.xlsx')!);
copy.outputTimestamp = timestamp;
copy.getSheet('Sales')!.setValue(2, 2, 99).markDirty();
files.set('patched.xlsx', await copy.build());
files.set('sales.csv', new TextEncoder().encode(worksheetToCsv(ws)));
files.set('sales.html', new TextEncoder().encode(workbookToHtml(wb)));
files.set('sales.pdf', workbookToPdf(wb));
for (const [file, bytes] of files) await writeFile(dir + '/ts-' + file, bytes);
await writeFile(dir + '/ts-encrypted.xlsx', await encryptWorkbook(files.get('level6.xlsx')!, 'parity'));
const localSdk = homedir() + '/.dotnet/dotnet';
execFileSync(existsSync(localSdk) ? localSdk : 'dotnet', ['run', '--project', 'csharp/Test', '--', 'parity'], { stdio: 'inherit' });
files.set('decrypted.xlsx', files.get('level6.xlsx')!);
const mismatches: string[] = [];
for (const [file, expected] of files) {
  const actual = file === 'decrypted.xlsx'
    ? await decryptWorkbook(new Uint8Array(await readFile(dir + '/cs-encrypted.xlsx')), 'parity')
    : await readFile(dir + '/cs-' + file);
  if (actual.length !== expected.length || expected.some((b, i) => b !== actual[i])) mismatches.push(file);
}
if (mismatches.length) throw new Error('Byte differences in ' + mismatches.join(', '));
console.log(files.size + ' byte comparisons passed.');
