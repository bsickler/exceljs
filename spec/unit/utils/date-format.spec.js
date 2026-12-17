const {formatDate, parseDate} = verquire('utils/date-format');
const baseline = require('./data/date-format-baseline.json');

// The baseline records the output of the dayjs-based implementation that
// date-format.js replaced, for several time zones (including DST and half-hour zones).
describe('date-format', () => {
  describe('compatibility with the previous dayjs-based output', () => {
    const originalTZ = process.env.TZ;

    after(() => {
      if (originalTZ === undefined) {
        delete process.env.TZ;
      } else {
        process.env.TZ = originalTZ;
      }
    });

    Object.keys(baseline).forEach(tz => {
      describe(`TZ=${tz}`, () => {
        before(() => {
          process.env.TZ = tz;
        });

        it('formats dates identically', () => {
          baseline[tz].format.forEach(([ms, format, utc, expected]) => {
            expect(formatDate(new Date(ms), format || undefined, utc), `${ms} ${format} utc=${utc}`).to.equal(
              expected
            );
          });
        });

        it('parses strings identically (strict)', () => {
          baseline[tz].parse.forEach(([input, format, expected]) => {
            const date = parseDate(input, format);
            expect(date ? date.valueOf() : null, `"${input}" as ${format}`).to.equal(expected);
          });
        });
      });
    });
  });

  describe('formatDate', () => {
    const date = new Date(Date.UTC(2020, 0, 5, 15, 4, 9, 7));

    it('defaults to ISO 8601 with a Z suffix in UTC', () => {
      expect(formatDate(date, undefined, true)).to.equal('2020-01-05T15:04:09Z');
    });

    it('supports the documented tokens', () => {
      expect(formatDate(date, 'YYYY-YY M/MM D/DD H/HH h/hh m/mm s/ss SSS', true)).to.equal(
        '2020-20 1/01 5/05 15/15 3/03 4/04 9/09 007'
      );
      expect(formatDate(date, 'dddd ddd dd d MMMM MMM a A ZZ Z', true)).to.equal(
        'Sunday Sun Su 0 January Jan pm PM +0000 +00:00'
      );
    });

    it('escapes bracketed literals', () => {
      expect(formatDate(date, 'YYYY-MM-DD[T]HH:mm:ss[Z] [YYYY]', true)).to.equal('2020-01-05T15:04:09Z YYYY');
    });

    it('formats invalid dates like dayjs did', () => {
      expect(formatDate(new Date(NaN), 'YYYY', false)).to.equal('Invalid Date');
    });
  });

  describe('parseDate', () => {
    it('parses a matching string as local time', () => {
      const date = parseDate('15/01/2020 10:20:30', 'DD/MM/YYYY HH:mm:ss');
      expect(date.getTime()).to.equal(new Date(2020, 0, 15, 10, 20, 30).getTime());
    });

    describe('with an explicit offset', () => {
      const originalTZ = process.env.TZ;

      before(() => {
        process.env.TZ = 'Asia/Kolkata';
      });

      after(() => {
        if (originalTZ === undefined) {
          delete process.env.TZ;
        } else {
          process.env.TZ = originalTZ;
        }
      });

      it('applies the offset (and only matches when it round-trips in the local zone)', () => {
        const date = parseDate('2020-01-15 10:20:30 +0530', 'YYYY-MM-DD HH:mm:ss ZZ');
        expect(date.toISOString()).to.equal('2020-01-15T04:50:30.000Z');
        expect(parseDate('2020-01-15 10:20:30 -0500', 'YYYY-MM-DD HH:mm:ss ZZ')).to.equal(null);
      });
    });

    it('is strict: non-matching or non-normalised strings are not dates', () => {
      expect(parseDate('2021-02-29', 'YYYY-MM-DD')).to.equal(null);
      expect(parseDate('2020-1-5', 'YYYY-MM-DD')).to.equal(null);
      expect(parseDate('2020-01-15x', 'YYYY-MM-DD')).to.equal(null);
      expect(parseDate('hello', 'YYYY-MM-DD')).to.equal(null);
      expect(parseDate('2020-01-15', '')).to.equal(null);
    });

    it('never parses with tokens that cannot round-trip', () => {
      expect(parseDate('5th Jan 2020', 'Do MMM YYYY')).to.equal(null);
      expect(parseDate('10:20 AM 2020', 'LT YYYY')).to.equal(null);
    });
  });
});
