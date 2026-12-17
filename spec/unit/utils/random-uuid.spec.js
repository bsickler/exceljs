const crypto = require('crypto');

const randomUUID = verquire('utils/random-uuid');
const CfRuleExtXform = verquire('xlsx/xform/sheet/cf-ext/cf-rule-ext-xform');

const V4 = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

describe('randomUUID', () => {
  it('generates unique lowercase v4 uuids', () => {
    const ids = new Set();
    for (let i = 0; i < 100; i++) {
      const id = randomUUID();
      expect(id).to.match(V4);
      ids.add(id);
    }
    expect(ids.size).to.equal(100);
  });

  it('falls back to randomBytes when crypto.randomUUID is unavailable', () => {
    const original = crypto.randomUUID;
    crypto.randomUUID = undefined;
    try {
      expect(randomUUID()).to.match(V4);
    } finally {
      crypto.randomUUID = original;
    }
  });

  it('generates a braced uppercase id for x14 conditional formatting rules', () => {
    const model = {type: 'iconSet', iconSet: '3Triangles', custom: true};
    new CfRuleExtXform().prepare(model);
    expect(model.x14Id).to.match(
      /^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/
    );
  });
});
