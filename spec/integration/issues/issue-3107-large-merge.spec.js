const {execFileSync} = require('child_process');
const path = require('path');

const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// each merge is small enough with a heap of 4 GB, but not all of them together
const FULL_COLUMNS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
  .split('')
  .map(column => `${column}1:${column}1048576`);

// creates a file with one sheet for each list of merged ranges
async function createFile(...sheets) {
  const wb = new ExcelJS.Workbook();
  sheets.forEach((refs, i) => {
    wb.addWorksheet(`Sheet${i + 1}`).getCell('A1').value = 'text';
  });

  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  for (let i = 0; i < sheets.length; i++) {
    const sheetPath = `xl/worksheets/sheet${i + 1}.xml`;
    // eslint-disable-next-line no-await-in-loop
    const xml = await zip.file(sheetPath).async('string');
    const merges = sheets[i].map(ref => `<mergeCell ref="${ref}"/>`).join('');
    zip.file(
      sheetPath,
      xml.replace(
        '</sheetData>',
        `</sheetData><mergeCells>${merges}</mergeCells>`
      )
    );
  }
  return zip.generateAsync({type: 'nodebuffer'});
}

async function loadError(buffer) {
  try {
    await new ExcelJS.Workbook().xlsx.load(buffer);
  } catch (error) {
    return error;
  }
  return undefined;
}

// Without the fix, these tests stop the process or need several GB of memory.
describe('github issues', () => {
  describe('issue 3107 - large merged ranges stop the process', () => {
    [
      ['a full sheet', [['A1:XFD1048576']]],
      ['rows outside of the Excel grid', [['B2:C4294967296']]],
      ['one full column far to the right', [['ALL1:ALL1048576']]],
      ['many merges in one sheet', [FULL_COLUMNS]],
      ['large merges in many sheets', new Array(12).fill(['A1:A900000'])],
    ].forEach(([name, sheets]) => {
      it(`gives a normal error for ${name}`, async () => {
        const error = await loadError(await createFile(...sheets));
        expect(error).to.be.an.instanceOf(Error);
        expect(error.message).to.match(/^Merged cells need too much memory/);
      });
    });

    it('loads a file without its merges if they are ignored', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await createFile(['A1:XFD1048576']), {
        ignoreNodes: ['mergeCells'],
      });
      expect(wb.worksheets[0].getCell('A1').value).to.equal('text');
      expect(wb.worksheets[0].hasMerges).to.equal(false);
    });

    it('still loads normal merges', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await createFile(['A1:C3', 'E1:E1000'], ['B2:D2']));
      expect(wb.worksheets[0].model.merges).to.deep.equal([
        'A1:C3',
        'E1:E1000',
      ]);
      expect(wb.worksheets[0].getCell('C3').master.address).to.equal('A1');
      expect(wb.worksheets[1].model.merges).to.deep.equal(['B2:D2']);
    });

    it('uses a lower limit if the heap is small', () => {
      const script = `
        const ExcelJS = require(process.argv[1]);
        const ws = new ExcelJS.Workbook().addWorksheet('Sheet1');
        ws.mergeCells('A1:C3');
        try {
          ws.mergeCells('E1:E1048576');
        } catch (error) {
          console.log(error.message);
        }
      `;
      const lib = path.resolve(__dirname, '../../../lib/exceljs.nodejs.js');
      const output = execFileSync(process.execPath, [
        '--max-old-space-size=512',
        '-e',
        script,
        lib,
      ]);
      expect(output.toString()).to.match(/^Merged cells need too much memory/);
    });

    it('gives a normal error for a call of mergeCells', () => {
      const ws = new ExcelJS.Workbook().addWorksheet('Sheet1');
      expect(() => ws.mergeCells('A1:XFD1048576')).to.throw(
        /^Merged cells need too much memory/
      );
      expect(() => ws.mergeCellsWithoutStyle('A1:XFD1048576')).to.throw(
        /^Merged cells need too much memory/
      );
      expect(ws.hasMerges).to.equal(false);
      expect(ws.rowCount).to.equal(0);
    });
  });
});
