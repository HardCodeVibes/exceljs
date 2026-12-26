const testXformHelper = require('../test-xform-helper');

const TableColumnXform = verquire('xlsx/xform/table/table-column-xform');

const expectations = [
  {
    title: 'label',
    create() {
      return new TableColumnXform();
    },
    preparedModel: {id: 1, name: 'Foo', totalsRowLabel: 'Bar'},
    xml: '<tableColumn id="1" name="Foo" totalsRowLabel="Bar" />',
    parsedModel: {name: 'Foo', totalsRowLabel: 'Bar'},
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'function',
    create() {
      return new TableColumnXform();
    },
    preparedModel: {id: 1, name: 'Foo', totalsRowFunction: 'Baz'},
    xml: '<tableColumn id="1" name="Foo" totalsRowFunction="Baz" />',
    parsedModel: {name: 'Foo', totalsRowFunction: 'Baz'},
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'literal OOXML escapes and line breaks',
    create() {
      return new TableColumnXform();
    },
    preparedModel: {id: 1, name: '_x0041_\nb', totalsRowLabel: '_x0042_'},
    xml: '<tableColumn id="1" name="_x005F_x0041__x000A_b" totalsRowLabel="_x005F_x0042_" />',
    parsedModel: {name: '_x0041_\nb', totalsRowLabel: '_x0042_'},
    tests: ['render', 'renderIn', 'parse'],
  },
];

describe('TableColumnXform', () => {
  testXformHelper(expectations);
});
