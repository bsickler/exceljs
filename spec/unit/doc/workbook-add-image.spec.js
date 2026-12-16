const fs = require('fs');
const os = require('os');
const path = require('path');

const ExcelJS = verquire('exceljs');

const PNG_BYTES = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64'
);

describe('Workbook addImage', () => {
  let root;
  let baseDir;
  let outsideDir;

  before(() => {
    root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'exceljs-img-')));
    baseDir = path.join(root, 'images');
    outsideDir = path.join(root, 'outside');
    fs.mkdirSync(baseDir);
    fs.mkdirSync(outsideDir);
    fs.writeFileSync(path.join(baseDir, 'ok.png'), PNG_BYTES);
    fs.writeFileSync(path.join(baseDir, 'secret.txt'), 'not an image');
    fs.mkdirSync(path.join(baseDir, 'subdir'));
    fs.writeFileSync(path.join(outsideDir, 'outside.png'), PNG_BYTES);
    fs.writeFileSync(path.join(outsideDir, 'secret.txt'), 'top secret');
    fs.symlinkSync(path.join(outsideDir, 'outside.png'), path.join(baseDir, 'link.png'));
  });

  after(() => {
    fs.rmSync(root, {recursive: true, force: true});
  });

  const newWorkbook = () => {
    const wb = new ExcelJS.Workbook();
    wb.imageBaseDir = baseDir;
    return wb;
  };

  it('rejects filename images when imageBaseDir is not set', () => {
    const wb = new ExcelJS.Workbook();
    expect(() => wb.addImage({filename: path.join(baseDir, 'ok.png'), extension: 'png'})).to.throw(
      /imageBaseDir/
    );
  });

  it('accepts an image inside imageBaseDir, absolute or relative', () => {
    const wb = newWorkbook();
    expect(wb.addImage({filename: path.join(baseDir, 'ok.png'), extension: 'png'})).to.equal(0);
    expect(wb.addImage({filename: 'ok.png', extension: 'png'})).to.equal(1);
  });

  it('rejects traversal and absolute paths outside imageBaseDir', () => {
    const wb = newWorkbook();
    expect(() => wb.addImage({filename: '../outside/outside.png', extension: 'png'})).to.throw(
      /outside of imageBaseDir/
    );
    expect(() =>
      wb.addImage({filename: path.join(outsideDir, 'outside.png'), extension: 'png'})
    ).to.throw(/outside of imageBaseDir/);
  });

  it('rejects symlinks that escape imageBaseDir', () => {
    expect(() =>
      newWorkbook().addImage({filename: path.join(baseDir, 'link.png'), extension: 'png'})
    ).to.throw(/outside of imageBaseDir/);
  });

  it('rejects non-image files and directories', () => {
    const wb = newWorkbook();
    expect(() => wb.addImage({filename: 'secret.txt', extension: 'png'})).to.throw(
      /not a supported image/
    );
    expect(() => wb.addImage({filename: 'subdir', extension: 'png'})).to.throw(/not a regular file/);
  });

  it('rejects missing files and non-string filenames', () => {
    const wb = newWorkbook();
    expect(() => wb.addImage({filename: 'missing.png', extension: 'png'})).to.throw(/not found/);
    expect(() => wb.addImage({filename: 42, extension: 'png'})).to.throw(/must be a string/);
  });

  it('rejects unsupported extensions', () => {
    const wb = newWorkbook();
    expect(() => wb.addImage({buffer: PNG_BYTES, extension: 'txt'})).to.throw(/extension/);
    expect(() => wb.addImage({buffer: PNG_BYTES})).to.throw(/extension/);
  });

  it('requires exactly one of buffer, base64 or filename', () => {
    const wb = newWorkbook();
    expect(() => wb.addImage({extension: 'png'})).to.throw(/exactly one/);
    expect(() =>
      wb.addImage({buffer: PNG_BYTES, base64: PNG_BYTES.toString('base64'), extension: 'png'})
    ).to.throw(/exactly one/);
  });

  it('keeps buffer and base64 images working without imageBaseDir', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    const id1 = wb.addImage({buffer: PNG_BYTES, extension: 'png'});
    const id2 = wb.addImage({base64: PNG_BYTES.toString('base64'), extension: 'PNG'});
    ws.addImage(id1, 'A1:B2');
    ws.addImage(id2, 'C1:D2');
    const out = await wb.xlsx.writeBuffer();
    expect(out.length).to.be.greaterThan(0);
  });
});
