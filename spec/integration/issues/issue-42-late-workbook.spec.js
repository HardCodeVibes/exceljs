const {Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('WorkbookReader with a late xl/workbook.xml', () => {
  [
    {targets: 'relative', after: 2},
    {targets: 'absolute', after: 2},
    {targets: 'relative', after: 1},
    {targets: 'absolute', after: 1},
  ].forEach(({targets, after}) => {
    it(`reads ${targets} targets in order with workbook.xml after sheet ${after}`, async () => {
      const wb = new ExcelJS.Workbook();
      wb.properties.date1904 = true;
      const date = new Date('2025-01-01T12:00:00Z');
      wb.addWorksheet('Article').addRow(['First', date]);
      wb.addWorksheet('Summary', {state: 'hidden'}).addRow(['Second']);

      const source = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      const rels = 'xl/_rels/workbook.xml.rels';
      if (targets === 'absolute') {
        const xml = await source.file(rels).async('string');
        expect(xml).to.include('Target="worksheets/sheet1.xml"');
        source.file(rels, xml.replace(/Target="worksheets\//g, 'Target="/xl/worksheets/'));
      }

      // Make the relationships, shared strings and styles available before either sheet.
      const zip = new JSZip();
      const last = ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'];
      last.splice(after, 0, 'xl/workbook.xml');
      source.forEach((path, file) => {
        if (!file.dir && !last.includes(path)) zip.file(path, file.async('nodebuffer'));
      });
      last.forEach(path => zip.file(path, source.file(path).async('nodebuffer')));
      const buffer = await zip.generateAsync({type: 'nodebuffer'});
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {styles: 'cache'});
      const sheets = [];
      for await (const sheet of reader) {
        const rows = [];
        for await (const row of sheet) rows.push(row.values.slice(1));
        sheets.push({id: sheet.id, name: sheet.name, state: sheet.state, rows});
      }
      expect(sheets).to.deep.equal([
        {id: 1, name: 'Article', state: 'visible', rows: [['First', date]]},
        {id: 2, name: 'Summary', state: 'hidden', rows: [['Second']]},
      ]);
    });
  });
});
