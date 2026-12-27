import { Workbook, CellError } from '../index.js';
import { buildZip } from '../utils/zip.js';

function check(condition: boolean, message: string): void {
  if (!condition) throw new Error(`Formula cached values: ${message}`);
}

// Use worksheet XML directly so the fixture does not depend on formula evaluation
// or on the writer's handling of cached results.
const parts: Record<string, string> = {
  'xl/workbook.xml': '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Cached" sheetId="1" r:id="rId1"/></sheets></workbook>',
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
  'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row r="2">
    <c r="E2"><f ca="1">RANDBETWEEN(250, 500)</f><v>422</v></c>
    <c r="F2"><f>1-1</f><v>0</v></c>
    <c r="G2" t="str"><f>"hello"</f><v>hello</v></c>
    <c r="H2" t="b"><f>1=1</f><v>1</v></c>
    <c r="I2" t="b"><f>1=2</f><v>0</v></c>
    <c r="J2" t="e"><f>1/0</f><v>#DIV/0!</v></c>
    <c r="K2"><f t="array" ref="K2:K3" aca="1">ROW(K2:K3)</f><v>2</v></c>
    <c r="L2"><f>SUM(A1:A2)</f></c>
    <c r="M2" t="str"><f>""</f><v/></c>
    <c r="N2"><v>123</v></c>
    <c r="O2"><f t="shared" ref="O2:O4" si="0">N2+1</f><v>124</v></c>
    <c r="P2" t="inlineStr"><is><t> A &amp; B </t></is></c>
    <c r="Q2" t="inlineStr"><is><r><rPr><b/></rPr><t>Hello</t></r><r><t xml:space="preserve"> </t></r><r><t>world</t></r></is></c>
    <c r="R2" t="str"><f>"&amp;"</f><v>&amp;</v></c>
  </row><row r="3"><c r="O3"><f t="shared" si="0"/><v>1</v></c></row>
  <row r="4"><c r="O4"><f t="shared" si="0"/><v/></c>  </row></sheetData></worksheet>`,
};
const encoder = new TextEncoder();
const bytes = buildZip(Object.entries(parts).map(([name, xml]) => ({
  name, data: encoder.encode(xml),
})));
const wb = await Workbook.fromBytes(bytes);
const ws = wb.getSheet('Cached')!;
const expected: Array<[number, string, unknown]> = [
  [5, 'RANDBETWEEN(250, 500)', 422],
  [6, '1-1', 0],
  [7, '"hello"', 'hello'],
  [8, '1=1', true],
  [9, '1=2', false],
  [12, 'SUM(A1:A2)', undefined],
  [13, '""', ''],
];
for (const [col, formula, value] of expected) {
  const cell = ws.getCell(2, col);
  check(cell.formula === formula, `column ${col} lost its formula`);
  check(cell.value === value, `column ${col}: expected ${String(value)}, got ${String(cell.value)}`);
}
const errorCell = ws.getCell(2, 10);
check(errorCell.formula === '1/0', 'error cell lost its formula');
check(errorCell.value instanceof CellError && errorCell.value.error === '#DIV/0!', 'cached error was not parsed');
const arrayCell = ws.getCell(2, 11);
check(arrayCell.arrayFormula === 'ROW(K2:K3)' && arrayCell.value === 2, 'array formula lost its cached value');
check(ws.getCell(2, 14).value === 123, 'ordinary numeric cell changed');
check(ws.getCell(2, 16).value === ' A & B ', 'inline string lost');
check(ws.getCell(2, 17).richText?.[0].font?.bold, 'formatted inline string lost');
wb.outputTimestamp = new Date('2024-01-02T03:04:05.000Z');
ws.setSharedFormula(5, 15, 'N5+2', 'O5:O6').markDirty();
export const rebuilt = await wb.build();
const saved = (await Workbook.fromBytes(rebuilt)).getSheet('Cached')!;
for (const [col, formula, value] of expected) {
  const cell = saved.getCell(2, col);
  check(cell.formula === formula && cell.value === value, `column ${col} changed after saving`);
}
check(saved.getCell(2, 5).calculateCell && saved.getCell(2, 11).alwaysCalculateArray, 'calculation flags lost');
check(saved.getCell(4, 15).value == null, 'empty numeric cache became text');
check((saved.getCell(2, 10).value as CellError)?.error === '#DIV/0!', 'cached error lost');
check(saved.getCell(2, 11).arrayFormulaRef === 'K2:K3' && saved.getCell(2, 11).value === 2, 'array changed');
check(saved.getCell(2, 15)._sharedRef === 'O2:O4' && saved.getCell(2, 15).formula === 'N2+1', 'shared master lost');
check(saved.getCell(3, 15)._sharedIdx === 0 && saved.getCell(3, 15).value === 1, 'shared result lost');
check(saved.getCell(4, 15)._sharedIdx === 0 && saved.getCell(5, 15)._sharedIdx === 1, 'shared indices changed');
check(saved.getCell(2, 16).value === ' A & B ' && saved.getCell(2, 17).value === 'Hello world'
  && saved.getCell(2, 17).richText?.[0].font?.bold, 'inline text changed');
check(saved.getCell(2, 18).value === '&', 'escaped result changed');
saved.setFormula(2, 11, '1+1');
check(saved.getCell(2, 11).value == null && !saved.getCell(2, 11).arrayFormulaRef, 'stale array result');
console.log('Formula cached value regression tests passed.');
