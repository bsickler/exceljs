const testXformHelper = require('../test-xform-helper');

const ColXform = verquire('xlsx/xform/sheet/col-xform');

const expectations = [
  {
    title: 'Best Fit',
    create: () => new ColXform(),
    preparedModel: {min: 2, max: 2, width: 10.15625, bestFit: true},
    get parsedModel() {
      return this.preparedModel;
    },
    xml: '<col min="2" max="2" width="10.15625" bestFit="1" customWidth="1"/>',
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'Outline',
    create: () => new ColXform(),
    preparedModel: {
      min: 2,
      max: 2,
      width: 10.15625,
      bestFit: true,
      outlineLevel: 1,
      collapsed: true,
    },
    xml:
      '<col min="2" max="2" width="10.15625" bestFit="1" customWidth="1" outlineLevel="1" collapsed="1"/>',
    parsedModel: {
      min: 2,
      max: 2,
      width: 10.15625,
      bestFit: true,
      outlineLevel: 1,
      collapsed: true,
    },
    tests: ['render', 'renderIn', 'parse'],
  },
];

describe('ColXform', () => {
  testXformHelper(expectations);

  describe('column range limits', () => {
    const open = attributes => new ColXform().parseOpen({name: 'col', attributes});

    it('accepts the full Excel column range', () => {
      const xform = new ColXform();
      xform.parseOpen({name: 'col', attributes: {min: '1', max: '16384', width: '9'}});
      expect(xform.model.min).to.equal(1);
      expect(xform.model.max).to.equal(16384);
    });

    it('clamps an oversized max to 16384', () => {
      const xform = new ColXform();
      xform.parseOpen({name: 'col', attributes: {min: '1', max: '999999999'}});
      expect(xform.model.max).to.equal(16384);
    });

    it('rejects invalid ranges', () => {
      expect(() => open({min: '1', max: 'abc'})).to.throw(/Invalid column range/);
      expect(() => open({min: '0', max: '5'})).to.throw(/Invalid column range/);
      expect(() => open({min: '-3', max: '5'})).to.throw(/Invalid column range/);
      expect(() => open({min: '16385', max: '16385'})).to.throw(/Invalid column range/);
      expect(() => open({min: '999999999', max: '999999999'})).to.throw(/Invalid column range/);
      expect(() => open({min: '5', max: '2'})).to.throw(/Invalid column range/);
    });
  });
});
