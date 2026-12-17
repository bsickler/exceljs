const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

// fast-csv >= 5.0.9 caps the bytes buffered for one incomplete row (default 4 MiB).
describe('CSV parser maxBufferedBytes', () => {
  const FIVE_MIB = 5 * 1024 * 1024;
  const bigField = 'x'.repeat(FIVE_MIB);

  function read(text, options) {
    const wb = new ExcelJS.Workbook();
    const stream = new PassThrough();
    const reading = wb.csv.read(stream, options);
    stream.end(text);
    return reading;
  }

  it('reads a normal file', async () => {
    const ws = await read('a,b\n1,2\n');
    expect(ws.getRow(1).values.slice(1)).to.deep.equal(['a', 'b']);
    expect(ws.getRow(2).values.slice(1)).to.deep.equal([1, 2]);
  });

  it('rejects a field larger than 4 MiB by default', async () => {
    let error;
    try {
      await read(`a,"${bigField}"\n`);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.contain('maxBufferedBytes');
  });

  it('reads a field larger than 4 MiB when maxBufferedBytes is 0', async () => {
    const ws = await read(`a,"${bigField}"\n`, {parserOptions: {maxBufferedBytes: 0}});
    expect(ws.getRow(1).getCell(2).value).to.have.lengthOf(FIVE_MIB);
  });
});
