const testXformHelper = require('../test-xform-helper');

const CellPositionXform = verquire('xlsx/xform/drawing/cell-position-xform');

const expectations = [
  {
    title: 'integers',
    create() {
      return new CellPositionXform({tag: 'xdr:from'});
    },
    preparedModel: {
      nativeRow: 5,
      nativeRowOff: 0,
      nativeCol: 7,
      nativeColOff: 0,
    },
    xml:
      '<xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
    parsedModel: {
      nativeRow: 5,
      nativeRowOff: 0,
      nativeCol: 7,
      nativeColOff: 0,
    },
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'halves',
    create() {
      return new CellPositionXform({tag: 'xdr:to'});
    },
    preparedModel: {
      nativeRow: 5,
      nativeRowOff: 90000,
      nativeCol: 7,
      nativeColOff: 320000,
    },
    xml:
      '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>320000</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>90000</xdr:rowOff></xdr:to>',
    parsedModel: {
      nativeRow: 5,
      nativeRowOff: 90000,
      nativeCol: 7,
      nativeColOff: 320000,
    },
    tests: ['render', 'renderIn', 'parse'],
  },
];

describe('CellPositionXform', () => {
  testXformHelper(expectations);
});

describe('CellPositionXform bounds', () => {
  const parse = (col, row) => {
    const xform = new CellPositionXform({tag: 'xdr:from'});
    const xml =
      `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff>` +
      `<xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`;
    const nodes = xml.match(/<[^>]+>|[^<]+/g);
    nodes.forEach(n => {
      if (n.startsWith('</')) xform.parseClose(n.slice(2, -1));
      else if (n.startsWith('<')) xform.parseOpen({name: n.slice(1, -1), attributes: {}});
      else xform.parseText(n);
    });
    return xform.model;
  };

  it('accepts the Excel maximum column and row', () => {
    const model = parse(16383, 1048575);
    expect(model.nativeCol).to.equal(16383);
    expect(model.nativeRow).to.equal(1048575);
  });

  it('rejects oversized, negative and non-numeric positions', () => {
    expect(() => parse(300000000, 0)).to.throw(/Invalid drawing anchor column/);
    expect(() => parse(16384, 0)).to.throw(/Invalid drawing anchor column/);
    expect(() => parse(0, 1048576)).to.throw(/Invalid drawing anchor row/);
    expect(() => parse(-1, 0)).to.throw(/Invalid drawing anchor column/);
    expect(() => parse('abc', 0)).to.throw(/Invalid drawing anchor column/);
  });
});
