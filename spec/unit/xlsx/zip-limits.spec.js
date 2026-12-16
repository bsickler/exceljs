const JSZip = require('jszip');
const {PassThrough} = require('readable-stream');
const {ZipLimitError} = require('../../../lib/utils/zip-limits');

const ExcelJS = verquire('exceljs');

const MiB = 1024 * 1024;

async function makeBomb(entries, entrySize) {
  const zip = new JSZip();
  for (let i = 0; i < entries; i++) {
    zip.file(`xl/media/bomb${i}.bin`, Buffer.alloc(entrySize));
  }
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: {level: 1}});
}

async function makeWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Sheet1').addRow([1, 'two', 3]);
  return wb.xlsx.writeBuffer();
}

describe('XLSX zip limits', () => {
  it('loads a normal workbook under default limits', async () => {
    const buffer = await makeWorkbook();
    const wb = await new ExcelJS.Workbook().xlsx.load(buffer);
    expect(wb.getWorksheet('Sheet1').getRow(1).values.slice(1)).to.deep.equal([1, 'two', 3]);
  });

  it('rejects a high-ratio zip bomb with default limits', async function() {
    this.timeout(60000);
    const bomb = await makeBomb(1, 300 * MiB);
    expect(bomb.length).to.be.below(2 * MiB);
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(bomb);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/maximum uncompressed size/);
  });

  it('rejects when the total uncompressed size is exceeded', async () => {
    const bomb = await makeBomb(3, 2 * MiB);
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(bomb, {zipLimits: {maxTotalSize: 5 * MiB}});
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/uncompressed data|total uncompressed size/);
  });

  it('rejects when the entry count is exceeded', async () => {
    const bomb = await makeBomb(5, 10);
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(bomb, {zipLimits: {maxEntries: 4}});
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/entries/);
  });

  it('rejects when the compression ratio is exceeded', async () => {
    const bomb = await makeBomb(1, 4 * MiB);
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(bomb, {
        zipLimits: {maxCompressionRatio: 50, minRatioSize: 1 * MiB},
      });
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/compression ratio/);
  });

  it('rejects an oversized input buffer and stream', async () => {
    const buffer = await makeWorkbook();
    const options = {zipLimits: {maxInputSize: 100}};
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(buffer, options);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/maximum input size/);

    error = undefined;
    const stream = new PassThrough();
    stream.end(buffer);
    try {
      await new ExcelJS.Workbook().xlsx.read(stream, options);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
  });

  it('enforces limits while inflating when declared sizes are forged', async () => {
    const zip = new JSZip();
    zip.file('forged.bin', Buffer.alloc(3 * MiB));
    const bomb = await zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
    // forge the uncompressed size in the central directory and local header
    const forged = Buffer.from(bomb);
    let i = forged.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    forged.writeUInt32LE(100, i + 24);
    i = forged.indexOf(Buffer.from([0x50, 0x4b, 0x03, 0x04]));
    forged.writeUInt32LE(100, i + 22);
    let error;
    try {
      await new ExcelJS.Workbook().xlsx.load(forged, {zipLimits: {maxEntrySize: 1 * MiB}});
    } catch (e) {
      error = e;
    }
    expect(error).to.be.instanceOf(ZipLimitError);
    expect(error.message).to.match(/larger than its declared size/);
  });

  it('allows limits to be disabled', async () => {
    const bomb = await makeBomb(1, 2 * MiB);
    await new ExcelJS.Workbook().xlsx.load(bomb, {
      zipLimits: {maxEntrySize: null, maxTotalSize: null, maxCompressionRatio: null},
    });
  });
});
