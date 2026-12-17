const fs = require('fs');
const tmp = require('tmp');
const archiver = require('archiver');
const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

const SHEET_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
  '<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>';

const WORKBOOK_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets>' +
  '<sheet name="One" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>' +
  '</sheets></workbook>';

const SHARED_STRINGS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>';

// builds a zip with the given entries, in order, so worksheets can precede shared strings
const buildZip = entries =>
  new Promise((resolve, reject) => {
    const archive = archiver('zip');
    const chunks = [];
    const out = new PassThrough();
    out.on('data', c => chunks.push(c));
    out.on('end', () => resolve(Buffer.concat(chunks)));
    archive.on('error', reject);
    archive.pipe(out);
    entries.forEach(([name, content]) => archive.append(content, {name}));
    archive.finalize();
  });

const toStream = buffer => {
  const s = new PassThrough();
  s.end(buffer);
  return s;
};

describe('github issues', () => {
  describe('streaming WorkbookReader temp file cleanup', () => {
    let created;
    let originalFile;

    beforeEach(() => {
      created = [];
      originalFile = tmp.file;
      tmp.file = (options, cb) => {
        const done = cb || options;
        const opts = cb ? options : {};
        return originalFile.call(tmp, opts, (err, path, fd, cleanup) => {
          if (err) return done(err);
          const record = {path, cleanupCalls: 0};
          created.push(record);
          return done(err, path, fd, () => {
            record.cleanupCalls++;
            cleanup();
          });
        });
      };
    });

    afterEach(() => {
      tmp.file = originalFile;
    });

    // tmp removes files asynchronously
    const waitForRemoval = async () => {
      for (let i = 0; i < 50 && created.some(({path}) => fs.existsSync(path)); i++) {
        // eslint-disable-next-line no-await-in-loop
        await new Promise(resolve => setTimeout(resolve, 20));
      }
    };

    const expectNoLeaks = async () => {
      await waitForRemoval();
      expect(created.length).to.be.greaterThan(0);
      created.forEach(({path, cleanupCalls}) => {
        expect(fs.existsSync(path), path).to.equal(false);
        expect(cleanupCalls).to.equal(1);
      });
    };

    it('removes temp files when parsing fails after worksheets were buffered', async () => {
      const zip = await buildZip([
        ['xl/worksheets/sheet1.xml', SHEET_XML],
        ['xl/worksheets/sheet2.xml', SHEET_XML],
        ['xl/workbook.xml', '<workbook><sheets></workbook>'],
      ]);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(zip), {});
      let error;
      try {
        // eslint-disable-next-line no-unused-vars, no-empty
        for await (const _ of reader) {
        }
      } catch (e) {
        error = e;
      }
      expect(error).to.be.an('error');
      await expectNoLeaks();
    });

    it('removes temp files when the consumer stops iterating early', async () => {
      const zip = await buildZip([
        ['xl/worksheets/sheet1.xml', SHEET_XML],
        ['xl/worksheets/sheet2.xml', SHEET_XML],
        ['xl/workbook.xml', WORKBOOK_XML],
        ['xl/sharedStrings.xml', SHARED_STRINGS_XML],
      ]);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(zip), {});
      // eslint-disable-next-line no-unused-vars
      for await (const _ of reader) {
        break;
      }
      await expectNoLeaks();
    });

    it('still reads buffered worksheets normally and cleans up once', async () => {
      const zip = await buildZip([
        ['xl/worksheets/sheet1.xml', SHEET_XML],
        ['xl/worksheets/sheet2.xml', SHEET_XML],
        ['xl/workbook.xml', WORKBOOK_XML],
        ['xl/sharedStrings.xml', SHARED_STRINGS_XML],
      ]);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(zip), {});
      let sheets = 0;
      for await (const worksheet of reader) {
        let rows = 0;
        // eslint-disable-next-line no-unused-vars, no-empty
        for await (const _ of worksheet) {
          rows++;
        }
        expect(rows).to.equal(1);
        sheets++;
      }
      expect(sheets).to.equal(2);
      await expectNoLeaks();
    });

    describe('truncated input', () => {
      const ROWS = 3000;
      const SHEETS = 3;
      let fullZip;

      before(async function() {
        this.timeout(30000);
        const workbook = new ExcelJS.Workbook();
        for (let s = 1; s <= SHEETS; s++) {
          const worksheet = workbook.addWorksheet(`Sheet${s}`);
          for (let r = 1; r <= ROWS; r++) {
            worksheet.addRow([r, `text ${s}-${r}-${Math.random()}`, Math.random()]);
          }
        }
        fullZip = Buffer.from(await workbook.xlsx.writeBuffer());
      });

      // reads every row of every worksheet; resolves with the outcome instead of throwing
      const readAll = async buffer => {
        const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {});
        let rows = 0;
        try {
          for await (const worksheet of reader) {
            // eslint-disable-next-line no-unused-vars
            for await (const _ of worksheet) {
              rows++;
            }
          }
        } catch (error) {
          return {error, rows};
        }
        return {rows};
      };

      it('rejects instead of hanging when the zip ends early, and cleans up', async function() {
        this.timeout(10000);
        const {error} = await readAll(fullZip.slice(0, Math.floor(fullZip.length * 0.6)));
        expect(error).to.be.an('error');
        expect(error.message).to.match(/truncated|incomplete|unexpected end/i);
        await expectNoLeaks();
      });

      [0.01, 0.1, 0.25, 0.5, 0.75, 0.9, 0.99].forEach(fraction => {
        it(`never hangs when cut at ${fraction * 100}% of the bytes`, async function() {
          this.timeout(10000);
          const {error} = await readAll(fullZip.slice(0, Math.floor(fullZip.length * fraction)));
          expect(error).to.be.an('error');
          // the cut may land before any worksheet was buffered, in which case there is nothing to clean up
          await waitForRemoval();
          created.forEach(({path, cleanupCalls}) => {
            expect(fs.existsSync(path), path).to.equal(false);
            expect(cleanupCalls).to.equal(1);
          });
        });
      });

      it('rejects when the cut falls inside a buffered worksheet and between entries', async function() {
        this.timeout(10000);
        const zip = await buildZip([
          ['xl/worksheets/sheet1.xml', SHEET_XML],
          ['xl/worksheets/sheet2.xml', SHEET_XML.repeat(200)],
          ['xl/workbook.xml', WORKBOOK_XML],
          ['xl/sharedStrings.xml', SHARED_STRINGS_XML],
        ]);
        const offsets = [];
        let at = zip.indexOf(Buffer.from('PK\x03\x04', 'latin1'));
        while (at !== -1) {
          offsets.push(at);
          at = zip.indexOf(Buffer.from('PK\x03\x04', 'latin1'), at + 1);
        }
        // exactly at an entry boundary, and part way into the second entry
        const cuts = [offsets[1], offsets[2], offsets[1] + 60, offsets[2] - 5];
        for (const cut of cuts) {
          created.length = 0;
          // eslint-disable-next-line no-await-in-loop
          const {error} = await readAll(zip.slice(0, cut));
          expect(error, `cut at ${cut}`).to.be.an('error');
          // eslint-disable-next-line no-await-in-loop
          await waitForRemoval();
          created.forEach(({path, cleanupCalls}) => {
            expect(fs.existsSync(path), path).to.equal(false);
            expect(cleanupCalls).to.equal(1);
          });
        }
      });

      it('still reads a complete workbook in full', async function() {
        this.timeout(20000);
        const {error, rows} = await readAll(fullZip);
        expect(error).to.equal(undefined);
        expect(rows).to.equal(ROWS * SHEETS);
        await expectNoLeaks();
      });
    });
  });
});
