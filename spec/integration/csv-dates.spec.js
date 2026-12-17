const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

describe('CSV date handling', () => {
  const noQuotes = {quoteColumns: false, quoteHeaders: false};

  async function write(date, options) {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('sheet').addRow([date]);
    return (await wb.csv.writeBuffer(Object.assign({formatterOptions: noQuotes}, options))).toString().trim();
  }

  async function read(text, options) {
    const wb = new ExcelJS.Workbook();
    const stream = new PassThrough();
    const reading = wb.csv.read(stream, options);
    stream.end(text);
    const ws = await reading;
    return ws.getRow(1).values.slice(1);
  }

  describe('writing', () => {
    const date = new Date(Date.UTC(2020, 5, 7, 8, 9, 10, 11));

    it('writes UTC dates as ISO 8601 with a Z suffix', async () => {
      expect(await write(date, {dateUTC: true})).to.equal('2020-06-07T08:09:10Z');
    });

    it('writes local dates as ISO 8601 with the local offset', async () => {
      const out = await write(date);
      expect(out).to.match(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d[+-]\d\d:\d\d$/);
      expect(new Date(out).getTime()).to.equal(Math.floor(date.getTime() / 1000) * 1000);
    });

    it('applies a custom dateFormat in UTC', async () => {
      expect(await write(date, {dateFormat: 'DD/MM/YYYY HH:mm:ss.SSS', dateUTC: true})).to.equal(
        '07/06/2020 08:09:10.011'
      );
    });

    it('applies a custom dateFormat in local time', async () => {
      const local = new Date(2020, 5, 7, 8, 9, 10);
      expect(await write(local, {dateFormat: 'YYYY-MM-DD hh:mm A'})).to.equal('2020-06-07 08:09 AM');
    });
  });

  describe('reading', () => {
    it('parses the default formats', async () => {
      const values = await read('2020-06-07T08:09:10,06-07-2020,2020-06-07');
      expect(values[0].getTime()).to.equal(new Date(2020, 5, 7, 8, 9, 10).getTime());
      expect(values[1].getTime()).to.equal(new Date(2020, 5, 7).getTime());
      expect(values[2].getTime()).to.equal(new Date(2020, 5, 7).getTime());
    });

    it('parses a custom dateFormats list', async () => {
      const values = await read('31/12/2020 23:59:58', {dateFormats: ['DD/MM/YYYY HH:mm:ss']});
      expect(values[0].getTime()).to.equal(new Date(2020, 11, 31, 23, 59, 58).getTime());
    });

    it('leaves strings that do not strictly match as strings', async () => {
      const values = await read('2020-02-30,2020-6-7,hello,2020-06-07T08:09:10 extra', {});
      expect(values).to.deep.equal(['2020-02-30', '2020-6-7', 'hello', '2020-06-07T08:09:10 extra']);
    });

    it('still parses numbers, empty cells and special values first', async () => {
      const values = await read('42,,true,#N/A');
      expect(values).to.deep.equal([42, undefined, true, {error: '#N/A'}]);
    });

    it('round-trips a written date through a custom format', async () => {
      const original = new Date(2020, 5, 7, 8, 9, 10);
      const text = await write(original, {dateFormat: 'DD/MM/YYYY HH:mm:ss'});
      const values = await read(text, {dateFormats: ['DD/MM/YYYY HH:mm:ss']});
      expect(values[0].getTime()).to.equal(original.getTime());
    });
  });
});
