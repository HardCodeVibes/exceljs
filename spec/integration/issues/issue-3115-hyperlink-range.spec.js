const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const SHEET_PATH = 'xl/worksheets/sheet1.xml';
const TARGET = 'https://example.com/shared';

// see https://github.com/exceljs/exceljs/issues/3115
// and https://github.com/HardCodeVibes/exceljs/issues/11
describe('github issues', () => {
  describe('issue 3115 - hyperlink that is shared by a range of cells', () => {
    // Excel writes one <hyperlink> for the whole range when a link is pasted
    // into multiple cells. ExcelJS never does, so the ref of A1 is changed here.
    async function loadWithRange(range, fillSheet, editXml = xml => xml) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.getCell('A1').value = {text: 'first', hyperlink: TARGET};
      fillSheet(ws);

      const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      const xml = await zip.file(SHEET_PATH).async('string');
      expect(xml).to.contain('<hyperlink ref="A1"');
      const rangeXml = xml.replace(
        '<hyperlink ref="A1"',
        `<hyperlink ref="${range}"`
      );
      zip.file(SHEET_PATH, editXml(rangeXml));

      return load(await zip.generateAsync({type: 'nodebuffer'}));
    }

    async function load(buffer) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      return wb;
    }

    async function saveAndLoad(wb) {
      return load(await wb.xlsx.writeBuffer());
    }

    it('reads the link for every text cell in the range', async () => {
      const wb = await loadWithRange('A1:B4', ws => {
        ws.getCell('B1').value = 'second';
        // there is no row 2 and no cell A3
        ws.getCell('B3').value = 'third';
        ws.getCell('A4').value = 'fourth';
        ws.getCell('C1').value = 'right of the range';
        ws.getCell('A5').value = 'below the range';
      });
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A1').value).to.deep.equal({
        text: 'first',
        hyperlink: TARGET,
      });
      expect(ws.getCell('B1').value).to.deep.equal({
        text: 'second',
        hyperlink: TARGET,
      });
      expect(ws.getCell('B3').value).to.deep.equal({
        text: 'third',
        hyperlink: TARGET,
      });
      expect(ws.getCell('A4').value).to.deep.equal({
        text: 'fourth',
        hyperlink: TARGET,
      });
      expect(ws.getCell('C1').value).to.equal('right of the range');
      expect(ws.getCell('A5').value).to.equal('below the range');
    });

    it('keeps the links after saving again', async () => {
      const wb = await saveAndLoad(
        await loadWithRange('A1:A2', ws => {
          ws.getCell('A2').value = 'second';
        })
      );
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A1').value).to.deep.equal({
        text: 'first',
        hyperlink: TARGET,
      });
      expect(ws.getCell('A2').value).to.deep.equal({
        text: 'second',
        hyperlink: TARGET,
      });
    });

    it('reads the link of merged cells', async () => {
      const wb = await loadWithRange('A1:C1', ws => {
        ws.mergeCells('A1:C1');
      });
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A1').value).to.deep.equal({
        text: 'first',
        hyperlink: TARGET,
      });
      expect(ws.getCell('C1').master).to.equal(ws.getCell('A1'));
    });

    it('reads multiple ranges that share rows', async () => {
      const wb = await loadWithRange(
        'C2:C3',
        ws => {
          for (let row = 1; row <= 4; row++) {
            ws.getCell(row, 2).value = 'b';
            ws.getCell(row, 3).value = 'c';
            if (row > 1) {
              ws.getCell(row, 1).value = 'a';
            }
          }
        },
        xml =>
          xml.replace(
            '</hyperlinks>',
            '<hyperlink ref="A1:A4" r:id="rId1"/><hyperlink ref="B3:B4" r:id="rId1"/></hyperlinks>'
          )
      );

      const linked = [];
      wb.getWorksheet('Sheet1').eachRow(row => {
        row.eachCell(cell => {
          if (cell.hyperlink === TARGET) {
            linked.push(cell.address);
          }
        });
      });
      expect(linked).to.deep.equal([
        'A1',
        'A2',
        'C2',
        'A3',
        'B3',
        'C3',
        'A4',
        'B4',
      ]);
    });

    it('reads a range over a whole column without creating rows', async () => {
      const wb = await loadWithRange('A1:A1048576', ws => {
        ws.getCell('A2').value = 'second';
      });
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A2').hyperlink).to.equal(TARGET);
      expect(ws.rowCount).to.equal(2);
    });

    it('does not replace the own link of a cell', async () => {
      const own = {text: 'own', hyperlink: 'https://example.com/own'};
      const wb = await loadWithRange('A1:A3', ws => {
        ws.getCell('A2').value = own;
        ws.getCell('A3').value = 'third';
      });
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A2').value).to.deep.equal(own);
      expect(ws.getCell('A3').hyperlink).to.equal(TARGET);
    });

    it('does not use the link of the range for a cell with an own internal link', async () => {
      const wb = await loadWithRange(
        'A1:A2',
        ws => {
          ws.getCell('A2').value = 'internal';
        },
        xml =>
          xml.replace(
            '</hyperlinks>',
            '<hyperlink ref="A2" location="Sheet1!B1"/></hyperlinks>'
          )
      );
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A1').hyperlink).to.equal(TARGET);
      expect(ws.getCell('A2').value).to.equal('internal');
    });

    it('loads cells without an address', async () => {
      const wb = await loadWithRange(
        'A1:B1',
        ws => {
          ws.getCell('B1').value = 'second';
        },
        xml => xml.replace('<c r="B1"', '<c')
      );

      expect(wb.getWorksheet('Sheet1').getCell('A1').hyperlink).to.equal(
        TARGET
      );
    });

    ['A1:XFE1', 'A:A'].forEach(range => {
      it(`ignores the invalid range ${range}`, async () => {
        const wb = await loadWithRange(range, () => {});

        expect(wb.getWorksheet('Sheet1').getCell('A1').value).to.equal('first');
      });
    });

    it('keeps rich text in the range', async () => {
      const richText = [{font: {bold: true}, text: 'bold'}, {text: ' normal'}];
      const wb = await loadWithRange('A1:A2', ws => {
        ws.getCell('A2').value = {richText};
      });

      expect(wb.getWorksheet('Sheet1').getCell('A2').value).to.deep.equal({
        richText,
      });
    });

    // a hyperlink value can only hold a text, so these cells must stay as they are
    it('keeps numbers, dates, booleans and formulas in the range', async () => {
      const date = new Date(Date.UTC(2026, 0, 2));
      const wb = await saveAndLoad(
        await loadWithRange('A1:A5', ws => {
          ws.getCell('A2').value = 42;
          ws.getCell('A3').value = date;
          ws.getCell('A4').value = true;
          ws.getCell('A5').value = {formula: 'A2+1', result: 43};
        })
      );
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A2').value).to.equal(42);
      expect(ws.getCell('A3').value).to.deep.equal(date);
      expect(ws.getCell('A4').value).to.equal(true);
      expect(ws.getCell('A5').value).to.deep.equal({
        formula: 'A2+1',
        result: 43,
      });
    });

    it('can save a shared formula that starts in the range', async () => {
      const wb = await saveAndLoad(
        await loadWithRange('A1:A2', ws => {
          ws.fillFormula('A2:A3', 'B2+1', [1, 2]);
        })
      );
      const ws = wb.getWorksheet('Sheet1');

      expect(ws.getCell('A2').formula).to.equal('B2+1');
      expect(ws.getCell('A3').formula).to.equal('B3+1');
    });

    it('keeps empty cells in the range empty', async () => {
      const wb = await loadWithRange('A1:A2', ws => {
        ws.getCell('A2').font = {bold: true};
      });
      const cell = wb.getWorksheet('Sheet1').getCell('A2');

      expect(cell.value).to.equal(null);
      expect(cell.font.bold).to.equal(true);
    });
  });
});
