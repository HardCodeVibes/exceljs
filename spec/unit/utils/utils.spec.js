const utils = verquire('utils/utils');

describe('utils', () => {
  describe('xmlEncode', () => {
    it('encodes xml text', () => {
      expect(utils.xmlEncode('<')).to.equal('&lt;');
      expect(utils.xmlEncode('>')).to.equal('&gt;');
      expect(utils.xmlEncode('&')).to.equal('&amp;');
      expect(utils.xmlEncode('"')).to.equal('&quot;');
      expect(utils.xmlEncode('\'')).to.equal('&apos;');

      expect(
        utils.xmlEncode(
          'abc\x00\x01\x02\x03\x04\x05\x06\x07\x08\x0b\x0e\x0f\x10\x11\x12\x13\x14\x15\x16\x17\x18\x19\x1a\x1b\x1c\x1d\x1e\x1f\x20abc\x7f'
        )
      ).to.equal('abc abc');

      expect(
        utils.xmlEncode('<a href="www.whatever.com">Talk to the H&</a>')
      ).to.equal(
        '&lt;a href=&quot;www.whatever.com&quot;&gt;Talk to the H&amp;&lt;/a&gt;'
      );

      expect(utils.xmlEncode('new\x0aline')).to.equal('new\x0aline');
    });
  });
  describe('encodeXstring and decodeXstring', () => {
    // literal text => text in the xlsx file
    const pairs = {
      _x000D_: '_x005F_x000D_',
      _x0041_x0042_: '_x005F_x0041_x005F_x0042_',
      _x005F_x0041_: '_x005F_x005F_x005F_x0041_',
      _x00af_: '_x005F_x00af_',
      __x0041__: '__x005F_x0041__',
      a_x0041: 'a_x0041',
      _x41_: '_x41_',
      'a\rb': 'a_x000D_b',
      '\x01\x7f\u{ffff}': '_x0001__x007F__xFFFF_',
      // half of a surrogate pair, and a complete one
      '\u{d83d}a\u{1f600}': '_xD83D_a\u{1f600}',
      'a\t\nb': 'a\t\nb',
      // the code of the control character must not complete the literal text
      '_x0041\r': '_x005F_x0041_x000D_',
      '': '',
    };
    Object.keys(pairs).forEach(text => {
      it(`${JSON.stringify(text)} <=> ${JSON.stringify(pairs[text])}`, () => {
        expect(utils.encodeXstring(text)).to.equal(pairs[text]);
        expect(utils.decodeXstring(pairs[text])).to.equal(text);
      });
    });

    it('decodes escaped characters', () => {
      expect(utils.decodeXstring('a_x000D_b_x0041_')).to.equal('a\rbA');
    });

    it('decodes lowercase codes', () => {
      expect(utils.decodeXstring('a_x000a_b_x005f_x0041_')).to.equal(
        'a\nb_x0041_'
      );
    });

    it('encodes tabs and line breaks for attributes', () => {
      expect(utils.encodeXstringAttribute('a\t\nb_x0041_\r')).to.equal(
        'a_x0009__x000A_b_x005F_x0041__x000D_'
      );
      expect(utils.encodeXstringAttribute('_x0041\n')).to.equal(
        '_x005F_x0041_x000A_'
      );
    });
  });
  describe('isDateFmt', () => {
    ['yyyy-mm-dd'].forEach(fmt => {
      it(`'${fmt}' a date`, () => {
        expect(utils.isDateFmt(fmt)).to.be.true();
      });
    });

    ['', '[Green]#,##0 ;[Red](#,##0)'].forEach(fmt => {
      it(`'${fmt}' is not a date`, () => {
        expect(utils.isDateFmt(fmt)).to.be.false();
      });
    });
  });

  describe('dateToExcel', () => {
    it('should convert date to excel properly', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));

      const excelDate = utils.dateToExcel(myDate, false);

      expect(excelDate).to.equal(43084.70833333333);
    });
  });

  describe('excelToDate', () => {
    it('should round to the nearest millisecond when parsing excel date', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));
      const excelDate = utils.dateToExcel(myDate, false);

      const dateConverted = utils.excelToDate(excelDate, false);

      expect(dateConverted).to.deep.equal(myDate);
    });
    it('should not lost millisecond precision when parsing excel date', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));
      const excelDate = utils.dateToExcel(myDate, false);

      const dateConverted = utils.excelToDate(excelDate, false);

      expect(dateConverted).to.deep.equal(myDate);
    });
  });
});
