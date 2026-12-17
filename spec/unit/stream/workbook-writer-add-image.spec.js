const fs = require('fs');
const os = require('os');
const path = require('path');

const ExcelJS = verquire('exceljs');

const {WorkbookWriter} = ExcelJS.stream.xlsx;

const PNG_BYTES = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64'
);

describe('stream WorkbookWriter addImage', () => {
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

  it('rejects filename when imageBaseDir is not set', () => {
    const wb = new WorkbookWriter();
    expect(() => wb.addImage({filename: path.join(baseDir, 'ok.png'), extension: 'png'})).to.throw(
      /imageBaseDir/
    );
  });

  it('accepts an image inside imageBaseDir', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(wb.addImage({filename: 'ok.png', extension: 'png'})).to.equal(0);
    expect(wb.addImage({filename: path.join(baseDir, 'ok.png'), extension: 'png'})).to.equal(1);
  });

  it('rejects paths outside imageBaseDir', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(() => wb.addImage({filename: '../outside/outside.png', extension: 'png'})).to.throw(
      /outside/
    );
    expect(() =>
      wb.addImage({
        filename: path.join(outsideDir, 'outside.png'),
        extension: 'png',
      })
    ).to.throw(/outside/);
  });

  it('rejects symlinks that escape imageBaseDir', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(() => wb.addImage({filename: 'link.png', extension: 'png'})).to.throw(/outside/);
  });

  it('rejects non-image content even with an image extension', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(() => wb.addImage({filename: 'secret.txt', extension: 'png'})).to.throw(
      /not a supported image/
    );
  });

  it('rejects missing files and directories', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(() => wb.addImage({filename: 'nope.png', extension: 'png'})).to.throw(/not found/);
    expect(() => wb.addImage({filename: 'subdir', extension: 'png'})).to.throw(/regular file/);
  });

  it('rejects unsupported or malicious extensions', () => {
    const wb = new WorkbookWriter({imageBaseDir: baseDir});
    expect(() => wb.addImage({buffer: PNG_BYTES, extension: 'txt'})).to.throw(/extension/);
    expect(() => wb.addImage({buffer: PNG_BYTES, extension: '../../evil'})).to.throw(/extension/);
    expect(() => wb.addImage({buffer: PNG_BYTES})).to.throw(/extension/);
  });

  it('still accepts buffer and base64 images without imageBaseDir', () => {
    const wb = new WorkbookWriter();
    expect(wb.addImage({buffer: PNG_BYTES, extension: 'png'})).to.equal(0);
    expect(
      wb.addImage({
        base64: `data:image/png;base64,${PNG_BYTES.toString('base64')}`,
        extension: 'png',
      })
    ).to.equal(1);
  });
});
