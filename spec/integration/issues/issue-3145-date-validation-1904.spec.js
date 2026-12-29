const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const WORKBOOK_PART = 'xl/workbook.xml';
const SHEET_PART = 'xl/worksheets/sheet1.xml';

// see https://github.com/exceljs/exceljs/issues/3145
describe('github issues', () => {
  describe('issue 3145 - date validations ignore the 1904 date system', () => {
    const start = new Date('2025-01-01T00:00:00Z');
    const end = new Date('2025-01-02T12:00:00Z');

    function createWorkbook(date1904) {
      const wb = new ExcelJS.Workbook();
      wb.properties.date1904 = date1904;
      wb.addWorksheet('Dates').getCell('A1').value = start;
      return wb;
    }

    async function getSheetNumbers(buffer) {
      const zip = await JSZip.loadAsync(buffer);
      const xml = await zip.file(SHEET_PART).async('string');
      return {
        cell: xml.match(/<v>([^<]*)<\/v>/)[1],
        formulae: [...xml.matchAll(/<formula[12]>([^<]*)</g)].map(
          match => match[1]
        ),
      };
    }

    // The validation is raw XML, because a round trip can hide errors
    async function loadRawValidation(date1904, firstPart) {
      const zip = await JSZip.loadAsync(
        await createWorkbook(date1904).xlsx.writeBuffer()
      );
      const xml = await zip.file(SHEET_PART).async('string');
      const sheetXml = xml.replace(
        '</sheetData>',
        `</sheetData>
        <dataValidations count="1">
          <dataValidation type="date" operator="between" sqref="A1 C1 E1:F2">
            <formula1>44196</formula1><formula2>44197.5</formula2>
          </dataValidation>
        </dataValidations>`
      );

      const parts = Object.keys(zip.files).filter(
        name => !zip.files[name].dir && name !== firstPart
      );
      const newZip = new JSZip();
      [firstPart, ...parts].forEach(name => {
        newZip.file(
          name,
          name === SHEET_PART ? sheetXml : zip.file(name).async('nodebuffer')
        );
      });

      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await newZip.generateAsync({type: 'nodebuffer'}));
      return wb.getWorksheet('Dates');
    }

    [
      {date1904: true, cell: '44196', formulae: ['44196', '44197.5']},
      {date1904: false, cell: '45658', formulae: ['45658', '45659.5']},
    ].forEach(({date1904, cell, formulae}) => {
      it(`writes the same date numbers as in cells (date1904: ${date1904})`, async () => {
        const wb = createWorkbook(date1904);
        const a1 = wb.getWorksheet('Dates').getCell('A1');
        a1.dataValidation = {
          type: 'date',
          operator: 'between',
          formulae: [start, end],
        };

        expect(
          await getSheetNumbers(await wb.xlsx.writeBuffer())
        ).to.deep.equal({cell, formulae});
        // a second write gives the same result
        expect(
          await getSheetNumbers(await wb.xlsx.writeBuffer())
        ).to.deep.equal({cell, formulae});
        expect(a1.dataValidation.formulae).to.deep.equal([start, end]);
      });
    });

    [WORKBOOK_PART, SHEET_PART].forEach(firstPart => {
      it(`reads 1904 dates for all cells of a validation (first part: ${firstPart})`, async () => {
        const ws = await loadRawValidation(true, firstPart);

        expect(ws.getCell('A1').value).to.deep.equal(start);
        ['A1', 'C1', 'E1', 'F2'].forEach(address => {
          expect(ws.getCell(address).dataValidation.formulae).to.deep.equal([
            start,
            end,
          ]);
        });
      });
    });

    it('reads 1900 dates as before', async () => {
      const ws = await loadRawValidation(false, WORKBOOK_PART);

      expect(ws.getCell('C1').dataValidation.formulae).to.deep.equal([
        new Date('2020-12-31T00:00:00Z'),
        new Date('2021-01-01T12:00:00Z'),
      ]);
    });
  });
});
