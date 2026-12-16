const {PassThrough} = require('readable-stream');

const parseSax = verquire('utils/parse-sax');
const WorksheetXform = verquire('xlsx/xform/sheet/worksheet-xform');

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';

const sheetXml = (ruleExtId, ruleRefId = '') => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_MAIN}" xmlns:x14="${NS_X14}" xmlns:xm="${NS_XM}">
  <sheetData/>
  <conditionalFormatting sqref="A1:A3">
    <cfRule type="dataBar" priority="1">
      <dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>
      ${ruleRefId}
    </cfRule>
  </conditionalFormatting>
  <extLst>
    <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
      <x14:conditionalFormattings>
        <x14:conditionalFormatting>
          <x14:cfRule type="dataBar" priority="1" id="${ruleExtId}">
            <x14:dataBar minLength="0" maxLength="100" gradient="0">
              <x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>
            </x14:dataBar>
          </x14:cfRule>
          <xm:sqref>A1:A3</xm:sqref>
        </x14:conditionalFormatting>
      </x14:conditionalFormattings>
    </ext>
  </extLst>
</worksheet>`;

const parse = xml => {
  const stream = new PassThrough();
  stream.write(xml);
  stream.end();
  return new WorksheetXform().parse(parseSax(stream));
};

describe('WorksheetXform conditional formatting x14 merge', () => {
  it('does not pollute Object.prototype via a __proto__ x14 rule id', async () => {
    try {
      const model = await parse(sheetXml('__proto__'));
      expect({}.type).to.equal(undefined);
      expect({}.priority).to.equal(undefined);
      expect({}.cfvo).to.equal(undefined);
      expect(Object.prototype).to.not.have.property('type');
      // the unmatched ext rule is kept alongside the existing cf
      expect(model.conditionalFormattings).to.have.length(1);
      expect(model.conditionalFormattings[0].rules).to.have.length(2);
    } finally {
      ['type', 'priority', 'cfvo', 'x14Id', 'dataBar'].forEach(k => {
        delete Object.prototype[k];
      });
    }
  });

  it('does not misbehave for constructor/prototype x14 rule ids', async () => {
    const model = await parse(sheetXml('constructor'));
    expect(model.conditionalFormattings[0].rules).to.have.length(2);
    expect(Object.prototype).to.not.have.property('type');
  });

  it('still merges an x14 rule with its matching rule', async () => {
    const id = '{11111111-2222-3333-4444-555555555555}';
    const ref =
      `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${NS_X14}">` +
      `<x14:id>${id}</x14:id></ext></extLst>`;
    const model = await parse(sheetXml(id, ref));
    expect(model.conditionalFormattings).to.have.length(1);
    const {rules} = model.conditionalFormattings[0];
    expect(rules).to.have.length(1);
    expect(rules[0].type).to.equal('dataBar');
    expect(rules[0].x14Id).to.equal(id);
    expect(rules[0].gradient).to.equal(false);
  });
});
