const fs = require('fs');
const tmp = require('tmp');
const JSZip = require('jszip');
const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

const toStream = buffer => {
  const s = new PassThrough();
  s.end(buffer);
  return s;
};

const ROWS = 200;

const buildWorkbookBuffer = async () => {
  const workbook = new ExcelJS.Workbook();
  for (let s = 1; s <= 3; s++) {
    const worksheet = workbook.addWorksheet(`Sheet${s}`);
    for (let r = 1; r <= ROWS; r++) {
      worksheet.addRow([`s${s}-r${r}`, r]);
    }
  }
  return Buffer.from(await workbook.xlsx.writeBuffer());
};

const tick = ms => new Promise(resolve => setTimeout(resolve, ms));

describe('github issues', () => {
  describe('streaming WorkbookReader skipping buffered worksheets', () => {
    let buffer;
    let created;
    let originalFile;
    let uncaught;
    let onUncaught;
    let existingListeners;

    before(async function() {
      this.timeout(30000);
      buffer = await buildWorkbookBuffer();
    });

    beforeEach(() => {
      created = [];
      originalFile = tmp.file;
      tmp.file = (options, cb) => {
        const done = cb || options;
        const opts = cb ? options : {};
        return originalFile.call(tmp, opts, (err, path, fd, cleanup) => {
          if (err) return done(err);
          created.push(path);
          return done(err, path, fd, cleanup);
        });
      };

      // an uncaught error would otherwise be handed to mocha and attributed to an arbitrary test
      uncaught = [];
      onUncaught = err => uncaught.push(err);
      existingListeners = process.listeners('uncaughtException');
      existingListeners.forEach(l => process.removeListener('uncaughtException', l));
      process.on('uncaughtException', onUncaught);
    });

    afterEach(() => {
      tmp.file = originalFile;
      process.removeListener('uncaughtException', onUncaught);
      existingListeners.forEach(l => process.on('uncaughtException', l));
    });

    const expectClean = async () => {
      // tmp removes files asynchronously, and a stray open error would surface shortly after
      for (let i = 0; i < 50 && created.some(p => fs.existsSync(p)); i++) {
        // eslint-disable-next-line no-await-in-loop
        await tick(20);
      }
      await tick(100);
      expect(uncaught.map(e => e.message)).to.deep.equal([]);
      expect(created.length).to.be.greaterThan(0);
      created.forEach(p => expect(fs.existsSync(p), p).to.equal(false));
    };

    const parser = () =>
      new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
        worksheets: 'emit',
        sharedStrings: 'cache',
      }).parse();

    // yields only the worksheet readers from the parser's event stream
    const worksheetsOf = async function*(events) {
      for await (const event of events) {
        if (event.eventType === 'worksheet') yield event.value;
      }
    };

    it('skips a buffered worksheet and reads the next one', async function() {
      this.timeout(10000);
      let index = 0;
      let name;
      const rows = [];
      for await (const worksheet of worksheetsOf(parser())) {
        index++;
        if (index === 1) {
          // skipped without iterating it
          continue;
        }
        if (index === 2) {
          ({name} = worksheet);
          for await (const row of worksheet) {
            rows.push(row.getCell(1).value);
          }
        }
        break;
      }
      expect(name).to.equal('Sheet2');
      expect(rows.length).to.equal(ROWS);
      expect(rows[0]).to.equal('s2-r1');
      expect(rows[ROWS - 1]).to.equal(`s2-r${ROWS}`);
      await expectClean();
    });

    it('stops part-way through a buffered worksheet and closes only the parser', async function() {
      this.timeout(10000);
      const events = parser();
      let worksheet;
      for (;;) {
        // eslint-disable-next-line no-await-in-loop
        const event = await events.next();
        if (event.value.eventType === 'worksheet') {
          worksheet = event.value.value;
          break;
        }
      }
      const rowIterator = worksheet[Symbol.asyncIterator]();
      const first = await rowIterator.next();
      expect(first.done).to.equal(false);
      // the row iterator is left suspended; only the parser is closed
      await events.return();
      await expectClean();
    });

    it('reads a worksheet that comes before workbook.xml (#962)', async function() {
      this.timeout(10000);
      const source = await JSZip.loadAsync(buffer);
      const first = [
        'xl/_rels/workbook.xml.rels',
        'xl/sharedStrings.xml',
        'xl/worksheets/sheet1.xml',
        'xl/workbook.xml',
      ];
      const reordered = new JSZip();
      for (const name of first) {
        // eslint-disable-next-line no-await-in-loop
        reordered.file(name, await source.file(name).async('nodebuffer'));
      }
      for (const name of Object.keys(source.files)) {
        if (!first.includes(name) && !source.files[name].dir) {
          // eslint-disable-next-line no-await-in-loop
          reordered.file(name, await source.file(name).async('nodebuffer'));
        }
      }
      const zipBuffer = await reordered.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});

      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(zipBuffer), {
        worksheets: 'emit',
        sharedStrings: 'cache',
      });
      const rows = [];
      for await (const worksheet of worksheetsOf(reader.parse())) {
        if (rows.length === 0) {
          for await (const row of worksheet) {
            rows.push(row.getCell(1).value);
          }
        }
        break;
      }
      expect(rows.length).to.equal(ROWS);
      expect(rows[0]).to.equal('s1-r1');
      expect(uncaught).to.deep.equal([]);
    });

    it('partially reads a buffered worksheet, then advances and reads the next fully', async function() {
      this.timeout(10000);
      let index = 0;
      let name;
      let partial = 0;
      const rows = [];
      for await (const worksheet of worksheetsOf(parser())) {
        index++;
        if (index === 1) {
          // eslint-disable-next-line no-unused-vars
          for await (const _ of worksheet) {
            partial++;
            if (partial === 3) break;
          }
          continue;
        }
        ({name} = worksheet);
        for await (const row of worksheet) {
          rows.push(row.getCell(1).value);
        }
        break;
      }
      expect(partial).to.equal(3);
      expect(name).to.equal('Sheet2');
      expect(rows.length).to.equal(ROWS);
      expect(rows[0]).to.equal('s2-r1');
      await expectClean();
    });
  });
});
