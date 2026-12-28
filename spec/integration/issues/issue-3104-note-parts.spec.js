const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const COMMENTS = 'xl/comments1.xml';
const VML = 'xl/drawings/vmlDrawing1.vml';

// Makes a workbook with one note in A1. The change function can then change the files in the zip.
async function loadChanged(change) {
  const workbook = new ExcelJS.Workbook();
  const cell = workbook.addWorksheet('Sheet1').getCell('A1');
  cell.value = 'value';
  cell.note = {
    texts: [{text: 'my '}, {text: 'note'}],
    protection: {locked: 'False', lockText: 'False'},
  };
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  await change(zip);

  const copy = new ExcelJS.Workbook();
  await copy.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
  return copy;
}

async function replaceInFile(zip, name, oldText, newText) {
  const content = await zip.file(name).async('string');
  expect(content).to.include(oldText);
  zip.file(name, content.replace(oldText, newText));
}

async function moveFile(zip, from, to) {
  zip.file(to, await zip.file(from).async('string'));
  zip.remove(from);
}

const TEXT_RUNS = '<r><t xml:space="preserve">my </t></r><r><t>note</t></r>';

function getCell(workbook) {
  return workbook.getWorksheet('Sheet1').getCell('A1');
}

function expectFullNote(workbook) {
  const {value, note} = getCell(workbook);
  expect(value).to.equal('value');
  expect(note.texts).to.deep.equal([{text: 'my '}, {text: 'note'}]);
  expect(note.protection).to.deep.equal({locked: 'False', lockText: 'False'});
}

// see https://github.com/exceljs/exceljs/issues/3104
// and https://github.com/HardCodeVibes/exceljs/issues/17
describe('github issues', () => {
  describe('issue 3104 - comments and VML parts of a worksheet', () => {
    it('loads the workbook when the comments part is missing', async () => {
      const workbook = await loadChanged(zip => zip.remove(COMMENTS));
      expect(getCell(workbook).value).to.equal('value');
      expect(getCell(workbook).note).to.equal(undefined);
    });

    it('keeps the text of the note when the VML part is missing', async () => {
      const workbook = await loadChanged(zip => zip.remove(VML));
      expect(getCell(workbook).note.texts).to.deep.equal([
        {text: 'my '},
        {text: 'note'},
      ]);
    });

    it('loads the workbook when the comments part has no list', async () => {
      const workbook = await loadChanged(zip =>
        zip.file(
          COMMENTS,
          '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors/></comments>'
        )
      );
      expect(getCell(workbook).value).to.equal('value');
      expect(getCell(workbook).note).to.equal(undefined);
    });

    it('reads the note when the targets are absolute', async () => {
      const workbook = await loadChanged(async zip => {
        await replaceInFile(zip, RELS, '../comments1.xml', '/xl/comments1.xml');
        await replaceInFile(
          zip,
          RELS,
          '../drawings/vmlDrawing1.vml',
          '/xl/drawings/vmlDrawing1.vml'
        );
      });
      expectFullNote(workbook);
    });

    it('reads the note when the parts have other names', async () => {
      const workbook = await loadChanged(async zip => {
        await moveFile(zip, COMMENTS, 'xl/comments/comment1.xml');
        await moveFile(zip, VML, 'xl/drawings/commentsDrawing1.vml');
        await replaceInFile(
          zip,
          RELS,
          '../comments1.xml',
          '../comments/comment1.xml'
        );
        await replaceInFile(
          zip,
          RELS,
          '../drawings/vmlDrawing1.vml',
          './../drawings/commentsDrawing1.vml'
        );
      });
      expectFullNote(workbook);
    });

    it('reads and saves a plain text note with the file names of openpyxl', async () => {
      const workbook = await loadChanged(async zip => {
        await replaceInFile(zip, COMMENTS, TEXT_RUNS, '<t>A &amp; B</t>');
        await moveFile(zip, COMMENTS, 'xl/comments/comment1.xml');
        await moveFile(zip, VML, 'xl/drawings/commentsDrawing1.vml');
        await replaceInFile(
          zip,
          RELS,
          '../comments1.xml',
          '/xl/comments/comment1.xml'
        );
        await replaceInFile(
          zip,
          RELS,
          '../drawings/vmlDrawing1.vml',
          '/xl/drawings/commentsDrawing1.vml'
        );
      });
      // a note with only one text without a format is a string
      expect(getCell(workbook).note).to.equal('A & B');

      const saved = new ExcelJS.Workbook();
      await saved.xlsx.load(await workbook.xlsx.writeBuffer());
      expect(getCell(saved).note).to.equal('A & B');
    });

    it('loads the workbook when the relationships of the worksheet are empty', async () => {
      const workbook = await loadChanged(zip => zip.file(RELS, ''));
      expect(getCell(workbook).value).to.equal('value');
      expect(getCell(workbook).note).to.equal(undefined);
    });

    ['vmlDrawing1.vml', 'legacyDrawing1.vml'].forEach(name => {
      it(`does not read ${name} when the worksheet has no notes`, async () => {
        const workbook = await loadChanged(async zip => {
          zip.remove(COMMENTS);
          zip.remove(VML);
          // the open <br> is no valid XML, but some tools write it for buttons
          zip.file(`xl/drawings/${name}`, '<xml><div>a<br>b</div></xml>');
          await replaceInFile(zip, RELS, 'vmlDrawing1.vml', name);
        });
        expect(getCell(workbook).value).to.equal('value');
      });
    });

    it('does not add phonetic text to the note', async () => {
      const workbook = await loadChanged(zip =>
        replaceInFile(
          zip,
          COMMENTS,
          TEXT_RUNS,
          '<t>note</t><rPh sb="0" eb="1"><t>phonetic</t></rPh>'
        )
      );
      expect(getCell(workbook).note).to.equal('note');
    });
  });
});
