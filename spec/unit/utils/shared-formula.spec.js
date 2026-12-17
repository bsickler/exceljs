const {slideFormula} = verquire('utils/shared-formula');

describe('shared-formula', () => {
  describe('slideFormula', () => {
    const expectations = [
      {args: ['A1+1', 'A2', 'A3'], result: 'A2+1'},
      {args: ['A1+1', 'A2', 'B2'], result: 'B1+1'},
      {args: ['SUM(A1:A10)', 'A11', 'B11'], result: 'SUM(B1:B10)'},
      {args: ['$A$1+A1', 'A2', 'A3'], result: '$A$1+A2'},
      {args: ['$A$1+A1', 'A2', 'B2'], result: '$A$1+B1'},
      {args: ['$A1+A1', 'A2', 'A3'], result: '$A2+A2'},
      {args: ['$A1+A1', 'A2', 'B2'], result: '$A1+B1'},
      {args: ['A$1+A1', 'A2', 'A3'], result: 'A$1+A2'},
      {args: ['A$1+A1', 'A2', 'B2'], result: 'B$1+B1'},
    ];
    expectations.forEach(({args, result}) => {
      it(`${args[0]} from ${args[1]} to ${args[2]}`, () => {
        expect(slideFormula(...args)).to.equal(result);
      });
    });

    it('keeps sheet-qualified references intact', () => {
      expect(slideFormula('Sheet1!A1+my-sheet!$B2+A1', 'A1', 'B2')).to.equal('Sheet1!B2+my-sheet!$B3+B2');
    });

    it('processes pathological formulas in bounded time', function() {
      this.timeout(10000);
      const formula = `${'-'.repeat(60000)}!`;
      const start = Date.now();
      expect(slideFormula(formula, 'A1', 'B2')).to.equal(formula);
      expect(Date.now() - start).to.be.below(500);

      const mixed = `${'a-'.repeat(30000)}A1`;
      const start2 = Date.now();
      slideFormula(mixed, 'A1', 'B2');
      expect(Date.now() - start2).to.be.below(500);
    });
  });
});
