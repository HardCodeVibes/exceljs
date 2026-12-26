const {PassThrough} = require('readable-stream');
const JSZip = require('jszip');
const {SaxesParser} = require('saxes');

const ExcelJS = verquire('exceljs');

const IMAGE_FILENAME = `${__dirname}/../data/image.png`;

// see https://github.com/exceljs/exceljs/issues/3120
describe('github issues', () => {
  describe('issue 3120 - streamed worksheet elements are not in schema order', () => {
    async function createStreamedWorkbook(fillSheet) {
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const finished = new Promise((resolve, reject) => {
        stream.on('end', resolve);
        stream.on('error', reject);
      });

      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({
        stream,
        useStyles: true,
      });
      const ws = wb.addWorksheet('Sheet1');
      await fillSheet(ws, wb);
      ws.commit();
      await wb.commit();
      await finished;

      return Buffer.concat(chunks);
    }

    // names of the direct children of <worksheet>, in file order
    async function getWorksheetElements(buffer) {
      const zip = await JSZip.loadAsync(buffer);
      const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');

      const names = [];
      let depth = 0;
      const parser = new SaxesParser();
      parser.on('opentag', ({name}) => {
        if (depth === 1) {
          names.push(name);
        }
        depth++;
      });
      parser.on('closetag', () => {
        depth--;
      });
      parser.write(xml).close();
      return names;
    }

    function addLinkAndValidation(ws) {
      ws.getCell('A1').value = {text: 'link', hyperlink: 'https://example.com'};
      ws.dataValidations.add('B1:B1', {
        type: 'list',
        allowBlank: true,
        formulae: ['"A,B"'],
      });
    }

    it('writes hyperlinks after data validations', async () => {
      const buffer = await createStreamedWorkbook(addLinkAndValidation);

      expect(await getWorksheetElements(buffer)).to.deep.equal([
        'sheetFormatPr',
        'sheetData',
        'dataValidations',
        'hyperlinks',
        'pageMargins',
        'pageSetup',
      ]);
    });

    it('writes the sheet protection directly after the sheet data', async () => {
      const buffer = await createStreamedWorkbook(async ws => {
        ws.getCell('A1').value = 'header';
        ws.autoFilter = 'A1:B1';
        ws.mergeCells('C1:D1');
        await ws.protect('password', {spinCount: 1});
      });

      expect(await getWorksheetElements(buffer)).to.deep.equal([
        'sheetFormatPr',
        'sheetData',
        'sheetProtection',
        'autoFilter',
        'mergeCells',
        'pageMargins',
        'pageSetup',
      ]);
    });

    it('writes all elements in schema order and keeps their content', async () => {
      const buffer = await createStreamedWorkbook(async (ws, wb) => {
        addLinkAndValidation(ws);
        ws.getCell('B1').value = 'A';
        ws.getCell('B1').note = 'note';
        ws.getRow(1).addPageBreak();
        ws.autoFilter = 'A1:B1';
        ws.mergeCells('C1:D1');
        ws.addConditionalFormatting({
          ref: 'A1:B2',
          rules: [
            {
              type: 'expression',
              formulae: ['TRUE'],
              style: {font: {bold: true}},
            },
          ],
        });
        ws.headerFooter.oddHeader = 'header';
        ws.addBackgroundImage(
          wb.addImage({filename: IMAGE_FILENAME, extension: 'png'})
        );
        await ws.protect('password', {spinCount: 1});
      });

      expect(await getWorksheetElements(buffer)).to.deep.equal([
        'sheetFormatPr',
        'sheetData',
        'sheetProtection',
        'autoFilter',
        'mergeCells',
        'conditionalFormatting',
        'dataValidations',
        'hyperlinks',
        'pageMargins',
        'pageSetup',
        'headerFooter',
        'rowBreaks',
        'legacyDrawing',
        'picture',
      ]);

      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      const ws = wb.getWorksheet('Sheet1');
      expect(ws.getCell('A1').hyperlink).to.equal('https://example.com');
      expect(ws.getCell('B1').dataValidation.formulae).to.deep.equal(['"A,B"']);
      expect(ws.getCell('B1').note).to.equal('note');
      expect(ws.getBackgroundImageId()).to.not.be.undefined();
      expect(ws.sheetProtection.sheet).to.equal(true);
    });
  });
});
