const {rejects} = require('assert');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

async function load(buffer, options) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer, options);
  return wb.getWorksheet('Notes');
}

describe('Notes on empty cells', () => {
  it('keeps notes on missing cells alongside existing values across two round trips', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Notes');
    ws.getCell('B1').note = 'Empty';
    ws.getCell('C1').value = 0;
    ws.getCell('C1').note = 'Zero';
    ws.getCell('F1').note = {texts: [{text: 'One'}, {text: 'Two'}]};

    const first = await load(await wb.xlsx.writeBuffer());
    const second = await load(await first.workbook.xlsx.writeBuffer());
    [first, second].forEach(sheet => {
      expect(sheet.getCell('B1').note).to.equal('Empty');
      expect(sheet.getCell('B1').value).to.equal(null);
      expect(sheet.getCell('C1').value).to.equal(0);
      expect(sheet.getCell('C1').note).to.equal('Zero');
      expect(sheet.getCell('F1').note.texts).to.deep.equal([{text: 'One'}, {text: 'Two'}]);
    });
  });

  it('does not replace a value when the cell address is implicit', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Notes');
    ws.getCell('C1').value = 4;
    ws.getCell('D1').value = 5;
    ws.getCell('D1').note = 'Keep the value';
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    expect(xml).to.include('<c r="D1"');
    zip.file(path, xml.replace('<c r="D1"', '<c'));
    const sheet = await load(await zip.generateAsync({type: 'nodebuffer'}));
    expect(sheet.getCell('D1').value).to.equal(5);
    expect(sheet.getCell('D1').note).to.equal('Keep the value');
  });

  it('loads notes even when the row is absent, unless sheetData is ignored', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Notes').getCell('B5').note = 'No row';
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    zip.file(path, xml.replace(/<sheetData>.*?<\/sheetData>/, '<sheetData/>'));
    const buffer = await zip.generateAsync({type: 'nodebuffer'});
    const sheet = await load(buffer);
    expect(sheet.getCell('B5').note).to.equal('No row');
    expect(sheet.getCell('B5').value).to.equal(null);
    const ignored = await load(buffer, {ignoreNodes: ['sheetData']});
    expect(ignored.rowCount).to.equal(0);
  });

  it('respects row and column limits when restoring missing cells', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Notes');
    ws.getCell('A1').value = 'Present';
    ws.getCell('B1').note = 'Missing cell';
    ws.getCell('A2').note = 'Missing row';
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    zip.file(path, xml.replace(/<row r="2"[^>]*\/>/, ''));
    const buffer = await zip.generateAsync({type: 'nodebuffer'});
    await rejects(load(buffer, {maxCols: 1}), /Max column count \(1\) exceeded/);
    await rejects(load(buffer, {maxRows: 1}), /Max row count \(1\) exceeded/);
  });
});
