const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

const TIME_ZONES = ['UTC', 'America/Chicago', 'Asia/Shanghai'];

async function readCsv(text, options) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = await workbook.csv.read(
    Readable.from([Buffer.from(text)]),
    options
  );
  return worksheet.getRow(1).values.slice(1);
}

describe('github issues', () => {
  describe('issue 3150 - csv dates with an offset', () => {
    const originalTimeZone = process.env.TZ;
    const date = new Date('2025-01-01T01:00:00Z');

    afterEach(() => {
      if (originalTimeZone === undefined) {
        delete process.env.TZ;
      } else {
        process.env.TZ = originalTimeZone;
      }
    });

    TIME_ZONES.forEach(timeZone => {
      describe(`reader in ${timeZone}`, () => {
        // Each test calls this itself, because some tests also write in another time zone
        const useReaderTimeZone = () => {
          process.env.TZ = timeZone;
        };

        TIME_ZONES.forEach(writerTimeZone => {
          [false, true].forEach(dateUTC => {
            it(`reads a date from a writer in ${writerTimeZone} with dateUTC: ${dateUTC}`, async () => {
              process.env.TZ = writerTimeZone;
              const workbook = new ExcelJS.Workbook();
              workbook.addWorksheet('Dates').addRow([date]);
              const csv = (
                await workbook.csv.writeBuffer({dateUTC})
              ).toString();

              useReaderTimeZone();
              expect(await readCsv(csv)).to.deep.equal([date]);
            });
          });
        });

        it('applies positive and negative offsets', async () => {
          useReaderTimeZone();
          expect(
            await readCsv('2025-01-01T06:30:00+05:30,2024-12-31T21:30:00-03:30')
          ).to.deep.equal([date, date]);
        });

        it('reads a time that the clock change skips in Chicago', async () => {
          useReaderTimeZone();
          expect(await readCsv('2025-03-09T02:30:00Z')).to.deep.equal([
            new Date(Date.UTC(2025, 2, 9, 2, 30)),
          ]);
        });

        it('uses the offset in custom date formats', async () => {
          useReaderTimeZone();
          expect(
            await readCsv(
              '2025-01-01T01:00:00.123Z,01.01.2025 02:00 +01:00,2025-01-01 02:00 +0100',
              {
                dateFormats: [
                  'YYYY-MM-DD[T]HH:mm:ss.SSSZ',
                  'DD.MM.YYYY HH:mm Z',
                  'YYYY-MM-DD HH:mm ZZ',
                ],
              }
            )
          ).to.deep.equal([new Date('2025-01-01T01:00:00.123Z'), date, date]);
        });

        it('keeps invalid dates, times and offsets as text', async () => {
          useReaderTimeZone();
          const values = [
            '2025-02-29T01:00:00Z',
            '2025-01-01T24:00:00Z',
            '2025-01-01T01:00:00+01:60',
            '2025-01-01T01:00:00+24:00',
            '2025-01-01T01:00:00+0000',
            '2025-01-01T01:00:00 Z',
          ];
          expect(await readCsv(values.join(','))).to.deep.equal(values);
        });

        it('reads a date without an offset as local time', async () => {
          useReaderTimeZone();
          expect(await readCsv('2025-01-01T01:00:00')).to.deep.equal([
            new Date(2025, 0, 1, 1),
          ]);
        });
      });
    });

    it('keeps the text when dateFormats has no format with an offset', async () => {
      const values = ['2025-01-01T01:00:00Z', '2025-01-01T01:00:00+00:00'];
      expect(
        await readCsv(values.join(','), {dateFormats: ['YYYY-MM-DD']})
      ).to.deep.equal(values);
    });
  });
});
