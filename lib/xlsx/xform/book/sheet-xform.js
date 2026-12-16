const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

// Worksheets are stored in an array indexed by sheetId, so an unbounded sheetId
// from an untrusted file would create a huge sparse array.
const MAX_SHEET_ID = 65535;

function parseSheetId(value) {
  const id = Number(value);
  if (!Number.isInteger(id) || id < 1 || id > MAX_SHEET_ID) {
    throw new Error(`Invalid sheetId "${value}": must be an integer between 1 and ${MAX_SHEET_ID}`);
  }
  return id;
}

class WorksheetXform extends BaseXform {
  render(xmlStream, model) {
    xmlStream.leafNode('sheet', {
      sheetId: model.id,
      name: model.name,
      state: model.state,
      'r:id': model.rId,
    });
  }

  parseOpen(node) {
    if (node.name === 'sheet') {
      this.model = {
        name: utils.xmlDecode(node.attributes.name),
        id: parseSheetId(node.attributes.sheetId),
        state: node.attributes.state,
        rId: node.attributes['r:id'],
      };
      return true;
    }
    return false;
  }

  parseText() {}

  parseClose() {
    return false;
  }
}

module.exports = WorksheetXform;
