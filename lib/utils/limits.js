// Safety limits applied when loading untrusted workbooks.
// Values may be overridden by the host application, e.g.
//   require('exceljs/lib/utils/limits').maxMergedCells = 5000000;
module.exports = {
  // Maximum total number of cells covered by merged ranges in one worksheet
  // when loading a workbook. Each merged cell is materialised in memory.
  maxMergedCells: 1000000,
};
