const Range = require('../doc/range');

// Each merged cell becomes a Cell object, and each row keeps an array up to its last merged column.
// The sizes are measured with Node.js 24 on 64 bit. They only need to be roughly right.
const BYTES_PER_ROW = 370;
const BYTES_PER_COLUMN = 12;
const BYTES_PER_CELL = 300;
const MAX_COLUMNS = 1100; // V8 stores the row in another way if the first cell is further to the right

// Merges can use half of the heap, because the rest of the file needs memory too.
// Browsers and Node.js before 20.16 do not have getBuiltinModule, so they get a fixed limit.
// There is no require('v8') here, because tools such as webpack cannot resolve it for browsers.
const v8 = typeof process !== 'undefined' && process.getBuiltinModule && process.getBuiltinModule('v8');
const MAX_BYTES = v8 ? v8.getHeapStatistics().heap_size_limit / 2 : 2 * 1024 * 1024 * 1024;

// Throws an error if the merges together need so much memory that the process could crash.
// Nobody can catch such a crash, so call this before the cells are created.
function checkMergeSize(merges, maxBytes = MAX_BYTES) {
  let bytes = 0;
  merges.forEach(merge => {
    const range = new Range(merge);
    const rows = 1 + range.bottom - range.top;
    const columns = Math.min(range.right, MAX_COLUMNS);
    bytes += rows * BYTES_PER_ROW;
    bytes += rows * columns * BYTES_PER_COLUMN;
    bytes += range.count * BYTES_PER_CELL;
    if (bytes > maxBytes) {
      throw new Error(`Merged cells need too much memory. The limit is reached at ${range.range}`);
    }
  });
}

module.exports = {checkMergeSize};
