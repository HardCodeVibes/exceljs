const {Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// See https://github.com/exceljs/exceljs/issues/3025
describe('WorkbookReader worksheet relationships', () => {
  it('preserves sheet metadata for relative and absolute targets', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Article').getCell('A1').value = 'First';
    wb.addWorksheet('Summary', {state: 'hidden'}).getCell('A1').value = 'Second';

    // Only the second target starts at the package root.
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const path = 'xl/_rels/workbook.xml.rels';
    const rels = await zip.file(path).async('string');
    const target = 'worksheets/sheet2.xml';
    expect(rels).to.include(`Target="${target}"`);
    zip.file(path, rels.replace(target, `/xl/${target}`));

    const buffer = await zip.generateAsync({type: 'nodebuffer'});
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]));
    const sheets = [];
    reader.on('worksheet', ({id, name, state}) => sheets.push({id, name, state}));
    await reader.read();

    expect(sheets).to.deep.equal([
      {id: 1, name: 'Article', state: 'visible'},
      {id: 2, name: 'Summary', state: 'hidden'},
    ]);
  });
});
