const JSZip = require('jszip');

const Excel = verquire('exceljs');

async function buildWorkbookWithSheetIds(ids) {
  const wb = new Excel.Workbook();
  ids.forEach((_, i) => {
    wb.addWorksheet(`sheet${i + 1}`).getCell('A1').value = i + 1;
  });
  const buffer = await wb.xlsx.writeBuffer();

  const zip = await JSZip.loadAsync(buffer);
  let xml = await zip.file('xl/workbook.xml').async('string');
  let index = 0;
  xml = xml.replace(/sheetId="[^"]*"/g, () => `sheetId="${ids[index++]}"`);
  zip.file('xl/workbook.xml', xml);
  return zip.generateAsync({type: 'nodebuffer'});
}

describe('sheetId validation (GHSA-qwf5-f797-39mm)', function() {
  this.timeout(5000);

  it('rejects an oversized sheetId instead of building a huge sparse array', async () => {
    const buffer = await buildWorkbookWithSheetIds([4294967294]);
    const wb = new Excel.Workbook();
    let error;
    try {
      await wb.xlsx.load(buffer);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.contain('Invalid sheetId');
  });

  ['0', '-1', 'abc', '1.5', ''].forEach(bad => {
    it(`rejects sheetId "${bad}"`, async () => {
      const buffer = await buildWorkbookWithSheetIds([bad]);
      const wb = new Excel.Workbook();
      let error;
      try {
        await wb.xlsx.load(buffer);
      } catch (e) {
        error = e;
      }
      expect(error).to.be.an('error');
      expect(error.message).to.contain('Invalid sheetId');
    });
  });

  it('still loads non-contiguous sheetIds, preserving them on round-trip', async () => {
    const buffer = await buildWorkbookWithSheetIds([1, 5, 65535]);
    const wb = new Excel.Workbook();
    await wb.xlsx.load(buffer);
    expect(wb.worksheets.map(ws => ws.id)).to.deep.equal([1, 5, 65535]);
    expect(wb.getWorksheet('sheet2').getCell('A1').value).to.equal(2);

    const wb2 = new Excel.Workbook();
    await wb2.xlsx.load(await wb.xlsx.writeBuffer());
    expect(wb2.worksheets.map(ws => ws.id)).to.deep.equal([1, 5, 65535]);
  });
});
