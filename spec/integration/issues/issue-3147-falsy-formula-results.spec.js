const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

async function toCsv(workbook, options) {
  return (await workbook.csv.writeBuffer(options)).toString();
}

describe('github issues', () => {
  describe('issue 3147 - formula results 0, false and empty text', () => {
    let workbook;
    let worksheet;

    beforeEach(() => {
      workbook = new ExcelJS.Workbook();
      worksheet = workbook.addWorksheet('Results');
    });

    it('writes the results 0 and false to csv', async () => {
      worksheet.addRow([
        0,
        {formula: '1-1', result: 0},
        false,
        {formula: '1=2', result: false},
        1,
        {formula: '1+0', result: 1},
        true,
        {formula: '1=1', result: true},
      ]);

      expect(await toCsv(workbook)).to.equal('0,0,false,false,1,1,true,true');
    });

    it('writes an empty text to csv when a formula has no result', async () => {
      worksheet.addRow([
        'a',
        {formula: 'A1'},
        {formula: 'A1', result: null},
        {formula: 'A1', result: ''},
        'b',
      ]);

      expect(await toCsv(workbook)).to.equal('a,,,,b');
    });

    it('writes the results of shared formulas to csv', async () => {
      worksheet.addRow([
        {formula: '1-1', result: 0, shareType: 'shared', ref: 'A1:E1'},
        {sharedFormula: 'A1', result: 0},
        {sharedFormula: 'A1', result: false},
        {sharedFormula: 'A1'},
        {sharedFormula: 'A1', result: 5},
      ]);
      expect(await toCsv(workbook)).to.equal('0,0,false,,5');

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(await workbook.xlsx.writeBuffer());
      expect(await toCsv(loaded)).to.equal('0,0,false,,5');
    });

    it('repeats the result of a merged formula cell in csv', async () => {
      worksheet.getCell('A1').value = {formula: '1-1', result: 0};
      worksheet.mergeCells('A1:B1');

      expect(await toCsv(workbook)).to.equal('0,0');
    });

    it('gives the results to a custom csv map', async () => {
      worksheet.addRow([
        {formula: '1-1', result: 0},
        {formula: '1=2', result: false},
      ]);

      expect(await toCsv(workbook, {map: value => value.result})).to.equal(
        '0,false'
      );
    });

    it('writes an empty text to csv when the result is NaN', async () => {
      worksheet.addRow(['a', {formula: 'A1', result: NaN}, 'b']);

      expect(await toCsv(workbook)).to.equal('a,,b');
    });

    it('does not write NaN to a file when streamed rows are copied', async () => {
      // the streaming reader gives NaN for an error result
      worksheet.addRow([
        {formula: '1/0', result: {error: '#DIV/0!'}},
        {formula: '1-1', result: 0},
      ]);
      const source = Readable.from([await workbook.xlsx.writeBuffer()]);

      const copy = new ExcelJS.Workbook();
      const copySheet = copy.addWorksheet('Copy');
      for await (const sheetReader of new ExcelJS.stream.xlsx.WorkbookReader(
        source
      )) {
        for await (const row of sheetReader) {
          copySheet.addRow(row.values);
        }
      }

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(await copy.xlsx.writeBuffer());
      const sheet = loaded.getWorksheet('Copy');
      expect(sheet.getCell('A1').formula).to.equal('1/0');
      expect(sheet.getCell('A1').result).to.equal(undefined);
      expect(sheet.getCell('B1').result).to.equal(0);
    });

    it('keeps the results in a saved file when rows and values are copied', async () => {
      worksheet.addRow(['title']);
      worksheet.addRow([
        {formula: '1-1', result: 0},
        {formula: '1=2', result: false},
      ]);

      worksheet.spliceRows(1, 1);
      worksheet.duplicateRow(1, 1, true);
      worksheet.getCell('A3').value = worksheet.getCell('A1').value;
      worksheet.getCell('B3').value = worksheet.getCell('B1').value;

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(await workbook.xlsx.writeBuffer());
      const sheet = loaded.getWorksheet('Results');
      [1, 2, 3].forEach(rowNumber => {
        expect(sheet.getCell(rowNumber, 1).result).to.equal(0);
        expect(sheet.getCell(rowNumber, 2).result).to.equal(false);
      });
    });
  });
});
