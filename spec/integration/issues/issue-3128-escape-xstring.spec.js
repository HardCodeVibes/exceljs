const JSZip = require('jszip');
const {PassThrough} = require('readable-stream');

const ExcelJS = verquire('exceljs');

// see https://github.com/exceljs/exceljs/issues/3128
describe('github issues', () => {
  describe('issue 3128 - literal _xHHHH_ texts are changed', () => {
    const TEXTS = [
      '_x000D_',
      '_x0041_x0042_',
      '_x005F_x0041_',
      '_x00af_',
      'a_b',
      'a\r\nb\x01',
    ];

    const richText = text => ({richText: [{text}, {font: {bold: true}, text}]});

    async function createWorkbook() {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(TEXTS);
      ws.addRow(TEXTS.map(richText));
      ws.getCell('A1').note = TEXTS[0];
      return wb.xlsx.writeBuffer();
    }

    async function createStreamedWorkbook(useSharedStrings, rows) {
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const finished = new Promise((resolve, reject) => {
        stream.on('end', resolve);
        stream.on('error', reject);
      });

      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({
        stream,
        useSharedStrings,
      });
      const ws = wb.addWorksheet('Sheet1');
      rows.forEach(row => ws.addRow(row).commit());
      await wb.commit();
      await finished;

      return Buffer.concat(chunks);
    }

    // a file with <is><t>...</t></is>, which ExcelJS itself does not write
    async function createInlineWorkbook() {
      const zip = await JSZip.loadAsync(
        await createStreamedWorkbook(false, [['TEXT']])
      );
      const path = 'xl/worksheets/sheet1.xml';
      const xml = await zip.file(path).async('string');
      const inlineXml = xml.replace(
        't="str"><v>TEXT</v>',
        't="inlineStr"><is><t>_x005F_x000D_ _x0041_</t></is>'
      );
      expect(inlineXml).to.contain('inlineStr');
      zip.file(path, inlineXml);
      return zip.generateAsync({type: 'nodebuffer'});
    }

    function toText(value) {
      return value && value.richText
        ? value.richText.map(({text}) => text)
        : value;
    }

    async function load(buffer) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      return wb.worksheets[0];
    }

    async function loadRows(buffer) {
      const rows = [];
      (await load(buffer)).eachRow(row =>
        rows.push(row.values.slice(1).map(toText))
      );
      return rows;
    }

    async function streamRows(input) {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(input, {
        worksheets: 'emit',
        sharedStrings: 'cache',
      });
      const rows = [];
      for await (const ws of reader) {
        for await (const row of ws) {
          rows.push(row.values.slice(1).map(toText));
        }
      }
      return rows;
    }

    function toStream(buffer) {
      const stream = new PassThrough();
      stream.end(buffer);
      return stream;
    }

    const EXPECTED = [TEXTS, TEXTS.map(text => [text, text])];

    it('keeps texts, rich texts and notes when loading', async () => {
      const buffer = await createWorkbook();
      expect(await loadRows(buffer)).to.deep.equal(EXPECTED);
      const {note} = (await load(buffer)).getCell('A1');
      expect(note.texts ? note.texts[0].text : note).to.equal(TEXTS[0]);
    });

    it('keeps texts and rich texts when streaming', async () => {
      const buffer = await createWorkbook();
      expect(await streamRows(toStream(buffer))).to.deep.equal(EXPECTED);
    });

    [true, false].forEach(useSharedStrings => {
      it(`keeps texts of the WorkbookWriter, useSharedStrings: ${useSharedStrings}`, async () => {
        const buffer = await createStreamedWorkbook(useSharedStrings, [TEXTS]);
        expect(await loadRows(buffer)).to.deep.equal([TEXTS]);
        expect(await streamRows(toStream(buffer))).to.deep.equal([TEXTS]);
      });

      it(`keeps formula results and hyperlinks, useSharedStrings: ${useSharedStrings}`, async () => {
        const buffer = await createStreamedWorkbook(useSharedStrings, [
          TEXTS.map(result => ({formula: 'A1', result})),
          TEXTS.map(text => ({text, hyperlink: 'https://example.com'})),
        ]);
        const ws = await load(buffer);
        TEXTS.forEach((text, index) => {
          expect(ws.getCell(1, index + 1).result).to.equal(text);
          expect(ws.getCell(2, index + 1).text).to.equal(text);
        });
        const [results, links] = await streamRows(toStream(buffer));
        expect(results.map(({result}) => result)).to.deep.equal(TEXTS);
        expect(links).to.deep.equal(TEXTS);
      });
    });

    it('keeps table columns equal to their header cells', async () => {
      const names = ['_x0041_', 'a\nb'];
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet('Sheet1').addTable({
        name: 'Table1',
        ref: 'A1',
        columns: names.map(name => ({name})),
        rows: [[1, 2]],
      });

      const ws = await load(await wb.xlsx.writeBuffer());
      expect(
        ws.getTable('Table1').table.columns.map(({name}) => name)
      ).to.deep.equal(names);
      expect(ws.getRow(1).values.slice(1)).to.deep.equal(names);
    });

    it('decodes inline strings when loading', async () => {
      expect(await loadRows(await createInlineWorkbook())).to.deep.equal([
        ['_x000D_ A'],
      ]);
    });

    it('decodes inline strings when streaming', async () => {
      const buffer = await createInlineWorkbook();
      expect(await streamRows(toStream(buffer))).to.deep.equal([['_x000D_ A']]);
    });

    it('decodes emitted shared strings', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        './spec/integration/data/shared_string_with_escape.xlsx',
        {sharedStrings: 'emit', worksheets: 'ignore'}
      );
      const texts = [];
      for await (const {text} of reader.parse()) {
        texts.push(text);
      }
      expect(texts).to.deep.equal(['_x000D_']);
    });

    it('decodes shared strings of an existing file when streaming', async () => {
      const [row] = await streamRows(
        './spec/integration/data/shared_string_with_escape.xlsx'
      );
      expect(row[0]).to.equal('_x000D_');
    });
  });
});
