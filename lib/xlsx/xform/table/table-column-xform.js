const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

function encode(text) {
  return text === undefined || text === null ? text : utils.encodeXstringAttribute(text.toString());
}

function decode(text) {
  return text === undefined ? text : utils.decodeXstring(text);
}

class TableColumnXform extends BaseXform {
  get tag() {
    return 'tableColumn';
  }

  prepare(model, options) {
    model.id = options.index + 1;
  }

  render(xmlStream, model) {
    xmlStream.leafNode(this.tag, {
      id: model.id.toString(),
      name: encode(model.name),
      totalsRowLabel: encode(model.totalsRowLabel),
      totalsRowFunction: model.totalsRowFunction,
      dxfId: model.dxfId,
    });
    return true;
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      const {attributes} = node;
      this.model = {
        name: decode(attributes.name),
        totalsRowLabel: decode(attributes.totalsRowLabel),
        totalsRowFunction: attributes.totalsRowFunction,
        dxfId: attributes.dxfId,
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

module.exports = TableColumnXform;
