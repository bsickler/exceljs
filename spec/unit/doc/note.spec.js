const Note = verquire('doc/note');

describe('Note', () => {
  afterEach(() => {
    delete Object.prototype.polluted;
  });

  it('merges a note config over the defaults', () => {
    const note = new Note({texts: [{text: 'hi'}], margins: {insetmode: 'auto'}});
    const {model} = note;
    expect(model.type).to.equal('note');
    expect(model.note.texts[0].text).to.equal('hi');
    expect(model.note.margins.insetmode).to.equal('auto');
    expect(model.note.margins.inset).to.deep.equal([0.13, 0.13, 0.25, 0.25]);
  });

  it('does not pollute Object.prototype with a __proto__ note', () => {
    const value = JSON.parse(
      '{"texts":[{"text":"a"}],"__proto__":{"polluted":1}}'
    );
    const {model} = new Note(value);
    expect({}.polluted).to.equal(undefined);
    expect(model.note.texts[0].text).to.equal('a');
  });
});
