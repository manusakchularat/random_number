const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const ExcelJS = require('../vendor/exceljs.min.js');

const html = fs.readFileSync('random_number.html', 'utf8');
const start = html.indexOf('        function normalizeTableNumber(');
const end = html.indexOf('        function parseExcelInWorker(', start);
assert.ok(start !== -1 && end !== -1);
const { validateExcelArchive, parseExcel, getImportedDigitCount, formatTableNumber, findDisplayCollision } = vm.runInNewContext(
    `${html.slice(start, end)}; ({ validateExcelArchive, parseExcel, getImportedDigitCount, formatTableNumber, findDisplayCollision })`,
    { ExcelJS, DataView }
);

async function workbook(rows) {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('Tables');
    rows.forEach(value => sheet.addRow([value]));
    const bytes = await book.xlsx.writeBuffer();
    return Uint8Array.from(bytes).buffer;
}

test('imports numbers and text, omits the header, and removes duplicates', async () => {
    const buffer = await workbook(['เลขโต๊ะที่มีสิทธิ์ลุ้นรางวัล', 1, 'N 1', '001', 'N1']);
    validateExcelArchive(buffer);
    const result = await parseExcel(buffer);
    assert.deepEqual(Array.from(result.numbers), ['1', 'N1', '001']);
    assert.equal(result.duplicates, 1);
});

test('formats every table at the longest width and detects ambiguous displays', () => {
    const numbers = ['1', 'N1', '151'];
    const width = getImportedDigitCount(numbers);
    assert.equal(width, 3);
    assert.deepEqual(numbers.map(number => formatTableNumber(number, width)), ['001', 'N01', '151']);
    assert.equal(formatTableNumber('N 1', width), 'N01');
    assert.equal(formatTableNumber('VIP', 4), '0VIP');
    assert.equal(findDisplayCollision(numbers), null);
    assert.deepEqual(Array.from(findDisplayCollision(['1', '001', 'N1'])), ['1', '001', '001']);
    assert.deepEqual(Array.from(findDisplayCollision(['N1', 'N01'])), ['N1', 'N01', 'N01']);
});

test('rejects invalid archives, formulas, and oversized lists', async () => {
    assert.throws(() => validateExcelArchive(new ArrayBuffer(4)), /xlsx/);
    await assert.rejects(parseExcel(await workbook([{ formula: '1+1', result: 2 }])), /สูตร/);
    await assert.rejects(parseExcel(await workbook(Array.from({ length: 2001 }, (_, i) => i + 1))), /2,000/);
    await assert.rejects(parseExcel(await workbook([])), /ไม่พบเลขโต๊ะ/);
});
