const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('Streaming worksheet notes', () => {
  it('writes notes on rows without values and skips ordinary empty rows', async () => {
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter();
    const ws = wb.addWorksheet('Notes');
    ws.getCell('B1').note = 'First note';
    ws.getCell('D1').note = 'Another note';
    expect(ws.getRow(1).hasValues).to.equal(false);
    ws.getRow(1).commit();
    ws.getCell('A2');
    ws.getCell('C3').note = 'Last note';
    ws.commit();
    await wb.commit();

    // Check the archive directly so this test does not depend on the note reader.
    const zip = await JSZip.loadAsync(wb.stream.read());
    const part = zip.file('xl/comments1.xml');
    expect(part, 'missing comments part').not.to.equal(null);
    const comments = await part.async('string');
    expect(comments).to.include('ref="B1"').and.to.include('First note');
    expect(comments).to.include('ref="D1"').and.to.include('Another note');
    expect(comments).to.include('ref="C3"').and.to.include('Last note');
    const sheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheet).to.include('<legacyDrawing');
    expect(sheet).not.to.include('<row r="2"');
  });
});
