const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// this file to contain integration tests created from github issues
const TEST_XLSX_FILE_NAME = './spec/out/wb.test.xlsx';

describe('github issues', () => {
  it('issue 234 - Broken XLSX because of "vertical tab" ascii character in a cell', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');

    // Start of Heading
    ws.getCell('A1').value = 'Hello, \x01World!';

    // Vertical Tab
    ws.getCell('A2').value = 'Hello, \x0bWorld!';

    return wb.xlsx
      .writeFile(TEST_XLSX_FILE_NAME)
      .then(() => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
      })
      .then(wb2 => {
        const ws2 = wb2.getWorksheet('Sheet1');
        // written as _x0001_ and _x000B_, so the file is valid and the text is kept
        expect(ws2.getCell('A1').value).to.equal('Hello, \x01World!');
        expect(ws2.getCell('A2').value).to.equal('Hello, \x0bWorld!');
      });
  });

  it('issue 234 - writes no raw control characters', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Sheet1').getCell('A1').value = 'Hello, \x01\x0bWorld!';

    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const xml = await zip.file('xl/sharedStrings.xml').async('string');
    expect(xml).to.contain('<t>Hello, _x0001__x000B_World!</t>');
  });
});
