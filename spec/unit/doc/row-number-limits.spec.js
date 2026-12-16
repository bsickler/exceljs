const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

const SHEET_PATH = 'xl/worksheets/sheet1.xml';

async function workbookWithRowNumber(rowNumber) {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('S').getRow(1).getCell(1).value = 'x';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const xml = await zip.file(SHEET_PATH).async('string');
  zip.file(SHEET_PATH, xml.replace('<row r="1"', `<row r="${rowNumber}"`));
  return zip.generateAsync({type: 'nodebuffer'});
}

describe('Row number limits', function() {
  // fail fast rather than hang if the guard is missing
  this.timeout(5000);

  describe('Worksheet.getRow', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');

    it('accepts the first and last Excel rows', () => {
      expect(ws.getRow(1).number).to.equal(1);
      expect(ws.getRow(1048576).number).to.equal(1048576);
    });

    [0, -1, NaN, 1.5, 1048577, 4000000000].forEach(n => {
      it(`rejects ${n}`, () => {
        expect(() => ws.getRow(n)).to.throw(/Invalid row number/);
      });
    });
  });

  describe('xlsx load', () => {
    it('loads a normal workbook', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await workbookWithRowNumber(1048576));
      expect(wb.getWorksheet('S').getRow(1048576).getCell(1).value).to.equal('x');
    });

    ['4000000000', '1048577', '0', '-5', 'abc'].forEach(n => {
      it(`rejects row number ${n}`, async () => {
        const buffer = await workbookWithRowNumber(n);
        let error;
        try {
          await new ExcelJS.Workbook().xlsx.load(buffer);
        } catch (e) {
          error = e;
        }
        expect(error, 'load should reject').to.be.an('error');
        expect(error.message).to.match(/Invalid row number/);
      });
    });
  });
});
