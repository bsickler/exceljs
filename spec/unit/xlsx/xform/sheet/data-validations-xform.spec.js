const {PassThrough} = require('readable-stream');
const testXformHelper = require('../test-xform-helper');

const parseSax = verquire('utils/parse-sax');
const DataValidationsXform = verquire(
  'xlsx/xform/sheet/data-validations-xform'
);

const expectations = [
  {
    title: 'list type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      E1: {
        type: 'list',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['Ducks'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E1">
          <formula1>Ducks</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'whole type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'decimal type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'decimal',
        operator: 'notBetween',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="decimal" operator="notBetween" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'custom type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'custom',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['OR(C21=5,C21=7)'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="custom" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>OR(C21=5,C21=7)</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'parse open office',
    create: () => new DataValidationsXform(),
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="true" showInputMessage="false" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    parsedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: false,
        formulae: [5, 10],
      },
    },
    tests: ['parse'],
  },
  {
    title: 'optimised',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      A2: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B2: {type: 'whole', operator: 'between', formulae: [5, 10]},
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" sqref="A1:B2">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'parse'],
  },
];

describe('DataValidationsXform', () => {
  testXformHelper(expectations);

  describe('oversized sqref ranges', () => {
    const parseXml = async sqrefs => {
      const xml = `<dataValidations>${sqrefs
        .map(
          sqref =>
            `<dataValidation type="whole" sqref="${sqref}"><formula1>1</formula1></dataValidation>`
        )
        .join('')}</dataValidations>`;
      const stream = new PassThrough();
      stream.write(xml);
      stream.end();
      const xform = new DataValidationsXform();
      return xform.parse(parseSax(stream));
    };

    it('rejects a full-sheet range quickly', async () => {
      const start = Date.now();
      let error;
      try {
        await parseXml(['A1:XFD1048576']);
      } catch (e) {
        error = e;
      }
      expect(error).to.be.an('error');
      expect(error.message).to.contain('exceeds the limit');
      expect(Date.now() - start).to.be.below(2000);
    });

    it('rejects when many ranges exceed the total limit', async () => {
      let error;
      try {
        await parseXml(['A1:A1048576', 'B1:B1048576']);
      } catch (e) {
        error = e;
      }
      expect(error).to.be.an('error');
    });

    it('still loads a full column and normal ranges', async () => {
      const model = await parseXml(['A1:A1048576']);
      expect(Object.keys(model).length).to.equal(1048576);
      const small = await parseXml(['A1:C3 E5']);
      expect(Object.keys(small).length).to.equal(10);
    });
  });
});
