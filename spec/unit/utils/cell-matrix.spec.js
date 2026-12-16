const CellMatrix = verquire('utils/cell-matrix');

describe('CellMatrix', () => {
  it('getCell always returns a cell', () => {
    const cm = new CellMatrix();
    expect(cm.getCell('A1')).to.be.ok();
    expect(cm.getCell('$B$2')).to.be.ok();
    expect(cm.getCell('Sheet!$C$3')).to.be.ok();
  });
  it('findCell only returns known cells', () => {
    const cm = new CellMatrix();
    expect(cm.findCell('A1')).to.be.undefined();
    expect(cm.findCell('$B$2')).to.be.undefined();
    expect(cm.findCell('Sheet!$C$3')).to.be.undefined();
  });
  it('does not pollute Object.prototype for a __proto__ sheet name', () => {
    const cm = new CellMatrix();
    cm.addCell('__proto__!A1:B2');
    expect(Object.keys(Object.prototype)).to.deep.equal([]);
    expect({}[1]).to.be.undefined();
    expect(cm.findCell('__proto__!A1')).to.be.ok();
    ['constructor', 'prototype', 'toString'].forEach(name => {
      expect(cm.findCell(`${name}!A1`)).to.be.undefined();
      cm.addCell(`${name}!A1`);
      expect(cm.findCell(`${name}!A1`)).to.be.ok();
    });
    expect(Object.keys(Object.prototype)).to.deep.equal([]);
  });
});
