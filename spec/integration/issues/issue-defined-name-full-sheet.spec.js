const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('defined names with a full-sheet range', () => {
  it('fails load() with a clear error instead of exhausting memory', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const buffer = await wb.xlsx.writeBuffer();

    const zip = await JSZip.loadAsync(buffer);
    let xml = await zip.file('xl/workbook.xml').async('string');
    const definedName = '<definedName name="Big">S!$A$1:$XFD$1048576</definedName>';
    xml = xml.includes('</definedNames>')
      ? xml.replace('</definedNames>', `${definedName}</definedNames>`)
      : xml.replace('</sheets>', `</sheets><definedNames>${definedName}</definedNames>`);
    zip.file('xl/workbook.xml', xml);
    const crafted = await zip.generateAsync({type: 'nodebuffer'});

    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(crafted);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/exceeds the maximum/);
  }).timeout(10000);
});
