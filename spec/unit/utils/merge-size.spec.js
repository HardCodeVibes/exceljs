const {checkMergeSize} = verquire('utils/merge-size');

// a fixed limit, because the real one depends on the heap of the computer
const GB = 1024 * 1024 * 1024;
const LIMIT = 2 * GB;

describe('merge-size', () => {
  it('allows merges that fit into the memory', () => {
    [
      [],
      ['A1:C3'],
      ['A1:A1048576'],
      ['A1:D1048576'],
      ['Z1:Z1048576'],
      ['A1:XFD100'],
      new Array(100000).fill('A1:J1'),
    ].forEach(merges => {
      expect(() => checkMergeSize(merges, LIMIT)).to.not.throw();
    });
  });

  it('rejects one merge that is too large', () => {
    ['A1:XFD1048576', 'B2:C4294967296', 'ALL1:ALL1048576'].forEach(merge => {
      expect(() => checkMergeSize([merge], LIMIT)).to.throw(
        `Merged cells need too much memory. The limit is reached at ${merge}`
      );
    });
  });

  it('adds up the size of all merges', () => {
    const merges = ['A1:A900000', 'B1:B900000', 'C1:C900000', 'D1:D900000'];
    expect(() => checkMergeSize(merges.slice(0, 2), LIMIT)).to.not.throw();
    expect(() => checkMergeSize(merges, LIMIT)).to.throw(/too much memory/);
  });

  it('allows more with a higher limit', () => {
    expect(() => checkMergeSize(['A1:H1048576'], LIMIT)).to.throw(
      /too much memory/
    );
    expect(() => checkMergeSize(['A1:H1048576'], 4 * GB)).to.not.throw();
  });
});
