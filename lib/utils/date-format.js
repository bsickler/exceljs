/**
 * Minimal date formatting / strict parsing used by the CSV reader and writer.
 *
 * The behaviour is a deliberate port of what the CSV code previously got from
 * `dayjs` (with its `utc` and `customParseFormat` plugins, English locale), so
 * that existing format strings keep producing identical results.
 *
 * Format tokens (output):
 *   YYYY YY  M MM MMM MMMM  D DD  d dd ddd dddd  H HH  h hh  a A  m mm  s ss  SSS  Z ZZ  [literal]
 *
 * Parse tokens (input):
 *   YYYY YY  M MM MMM MMMM  D DD  H HH  h hh  a A  m mm  s ss  Z ZZ  [literal]
 *   and the separators - _ : / . , ( ) and whitespace.
 *   Further tokens known to dayjs (Y, Q, Do, S, SS, w, ww, L*, ...) never pass
 *   the strict round-trip check and therefore never produce a date, exactly as before.
 */

const INVALID_DATE_STRING = 'Invalid Date';
const DEFAULT_LOCAL_FORMAT = 'YYYY-MM-DDTHH:mm:ssZ';
const DEFAULT_UTC_FORMAT = 'YYYY-MM-DDTHH:mm:ss[Z]';

const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];
const MONTHS_SHORT = MONTHS.map(m => m.slice(0, 3));

const FORMAT_TOKENS = /\[([^\]]+)]|YYYY|YY|M{1,4}|D{1,2}|d{1,4}|H{1,2}|h{1,2}|a|A|m{1,2}|s{1,2}|Z{1,2}|SSS/g;

const PARSE_TOKENS = /(\[[^[]*\])|([-_:/.,()\s]+)|(A|a|Q|YYYY|YY?|ww?|MM?M?M?|Do|DD?|hh?|HH?|mm?|ss?|S{1,3}|z|ZZ?)/g;
const BRACKETED = /\[[^\]]+]/g;
const LOCALIZED_FORMAT_TOKENS = /LTS?|l|L/;

const pad = (value, length) => String(value).padStart(length, '0');

// Local-time offset in minutes east of UTC, rounded to 15 minutes
const localOffsetMinutes = date => -Math.round(date.getTimezoneOffset() / 15) * 15;

function zoneString(offsetMinutes) {
  const minutes = Math.abs(offsetMinutes);
  const sign = offsetMinutes >= 0 ? '+' : '-';
  return `${sign}${pad(Math.floor(minutes / 60), 2)}:${pad(minutes % 60, 2)}`;
}

/**
 * Formats a Date. With no format string, an ISO 8601 style string is produced
 * (`YYYY-MM-DDTHH:mm:ss+HH:mm` for local time, `YYYY-MM-DDTHH:mm:ssZ` for UTC).
 *
 * @param {Date} date
 * @param {string} [format]
 * @param {boolean} [utc] format using UTC rather than local time
 * @returns {string}
 */
function formatDate(date, format, utc) {
  if (Number.isNaN(date.getTime())) {
    return INVALID_DATE_STRING;
  }
  const str = format || (utc ? DEFAULT_UTC_FORMAT : DEFAULT_LOCAL_FORMAT);

  const year = utc ? date.getUTCFullYear() : date.getFullYear();
  const month = utc ? date.getUTCMonth() : date.getMonth();
  const day = utc ? date.getUTCDate() : date.getDate();
  const weekday = utc ? date.getUTCDay() : date.getDay();
  const hours = utc ? date.getUTCHours() : date.getHours();
  const minutes = utc ? date.getUTCMinutes() : date.getMinutes();
  const seconds = utc ? date.getUTCSeconds() : date.getSeconds();
  const millis = utc ? date.getUTCMilliseconds() : date.getMilliseconds();
  const zone = zoneString(utc ? 0 : localOffsetMinutes(date));
  const hours12 = hours % 12 || 12;

  const values = {
    YY: () => String(year).slice(-2),
    YYYY: () => pad(year, 4),
    M: () => String(month + 1),
    MM: () => pad(month + 1, 2),
    MMM: () => MONTHS_SHORT[month],
    MMMM: () => MONTHS[month],
    D: () => String(day),
    DD: () => pad(day, 2),
    d: () => String(weekday),
    dd: () => WEEKDAYS[weekday].slice(0, 2),
    ddd: () => WEEKDAYS[weekday].slice(0, 3),
    dddd: () => WEEKDAYS[weekday],
    H: () => String(hours),
    HH: () => pad(hours, 2),
    h: () => String(hours12),
    hh: () => pad(hours12, 2),
    a: () => (hours < 12 ? 'am' : 'pm'),
    A: () => (hours < 12 ? 'AM' : 'PM'),
    m: () => String(minutes),
    mm: () => pad(minutes, 2),
    s: () => String(seconds),
    ss: () => pad(seconds, 2),
    SSS: () => pad(millis, 3),
    Z: () => zone,
    ZZ: () => zone.replace(':', ''),
  };

  return str.replace(FORMAT_TOKENS, (match, literal) => literal || values[match]());
}

// ---------------------------------------------------------------------------
// Parsing

const DIGIT = /\d/;
const TWO_DIGITS = /\d\d/;
const ONE_OR_TWO_DIGITS = /\d\d?/;
const WORD = /\d*[^-_:/,()\s\d]+/;
const OFFSET = /[+-]\d\d:?(\d\d)?|Z/;

const numeric = key => (state, value) => {
  state[key] = +value;
};

function parseOffset(value) {
  if (!value || value === 'Z') {
    return 0;
  }
  const parts = value.match(/([+-]|\d\d)/g);
  const minutes = (60 * parts[1]) + (+parts[2] || 0);
  if (minutes === 0) {
    return 0;
  }
  return parts[0] === '+' ? -minutes : minutes;
}

function ordinalSuffix(n) {
  const suffixes = ['th', 'st', 'nd', 'rd'];
  const v = n % 100;
  return `${n}${suffixes[(v - 20) % 10] || suffixes[v] || suffixes[0]}`;
}

function parseZone(state, value) {
  state.zone = {offset: parseOffset(value)};
}

function parseMeridiem(isLowerCase) {
  return (state, value) => {
    state.afternoon = value === (isLowerCase ? 'pm' : 'PM');
  };
}

function parseMonthName(names) {
  return (state, value) => {
    const index = names.indexOf(value) + 1;
    if (index < 1) {
      throw new Error('Unknown month');
    }
    state.month = index % 12 || index;
  };
}

const twoDigitYear = value => +value + (value > 68 ? 1900 : 2000);

// token -> [regex locating the value, handler storing it]
const PARSERS = {
  A: [WORD, parseMeridiem(false)],
  a: [WORD, parseMeridiem(true)],
  Q: [DIGIT, (state, value) => (state.month = (3 * (value - 1)) + 1)],
  S: [DIGIT, (state, value) => (state.milliseconds = 100 * +value)],
  SS: [TWO_DIGITS, (state, value) => (state.milliseconds = 10 * +value)],
  SSS: [/\d{3}/, numeric('milliseconds')],
  s: [ONE_OR_TWO_DIGITS, numeric('seconds')],
  ss: [ONE_OR_TWO_DIGITS, numeric('seconds')],
  m: [ONE_OR_TWO_DIGITS, numeric('minutes')],
  mm: [ONE_OR_TWO_DIGITS, numeric('minutes')],
  H: [ONE_OR_TWO_DIGITS, numeric('hours')],
  h: [ONE_OR_TWO_DIGITS, numeric('hours')],
  HH: [ONE_OR_TWO_DIGITS, numeric('hours')],
  hh: [ONE_OR_TWO_DIGITS, numeric('hours')],
  D: [ONE_OR_TWO_DIGITS, numeric('day')],
  DD: [TWO_DIGITS, numeric('day')],
  Do: [
    WORD,
    (state, value) => {
      state.day = value.match(/\d+/)[0];
      for (let n = 1; n <= 31; n++) {
        if (ordinalSuffix(n) === value) {
          state.day = n;
        }
      }
    },
  ],
  // Week numbers need a dayjs plugin that was never loaded: a non-zero week is an error
  w: [
    ONE_OR_TWO_DIGITS,
    (state, value) => {
      state.week = +value;
    },
  ],
  ww: [
    TWO_DIGITS,
    (state, value) => {
      state.week = +value;
    },
  ],
  M: [ONE_OR_TWO_DIGITS, numeric('month')],
  MM: [TWO_DIGITS, numeric('month')],
  MMM: [WORD, parseMonthName(MONTHS_SHORT)],
  MMMM: [WORD, parseMonthName(MONTHS)],
  Y: [/[+-]?\d+/, numeric('year')],
  YY: [TWO_DIGITS, (state, value) => (state.year = twoDigitYear(value))],
  YYYY: [/\d{4}/, numeric('year')],
  Z: [OFFSET, parseZone],
  ZZ: [OFFSET, parseZone],
};

function compileParser(format) {
  const unbracketed = format.replace(BRACKETED, '');
  if (LOCALIZED_FORMAT_TOKENS.test(unbracketed)) {
    // Localized formats (L, LT, ...) are not supported and never matched
    return null;
  }
  const matched = format.match(PARSE_TOKENS);
  if (!matched) {
    return null;
  }
  const tokens = matched.map(token => {
    const parser = PARSERS[token];
    return parser ? {regex: parser[0], handler: parser[1]} : token.replace(/^\[|\]$/g, '');
  });

  return input => {
    const state = {};
    let remaining = input;
    let position = 0;
    tokens.forEach(token => {
      if (typeof token === 'string') {
        position += token.length;
        return;
      }
      const value = token.regex.exec(remaining.slice(position))[0];
      token.handler(state, value);
      remaining = remaining.replace(value, '');
    });
    if (state.afternoon !== undefined) {
      if (state.afternoon) {
        if (state.hours < 12) {
          state.hours += 12;
        }
      } else if (state.hours === 12) {
        state.hours = 0;
      }
      delete state.afternoon;
    }
    return state;
  };
}

function buildDate(state) {
  const now = new Date();
  const {year, month} = state;
  const day = state.day || (year || month ? 1 : now.getDate());
  const fullYear = year || now.getFullYear();
  let monthIndex = 0;
  if (!year || month) {
    monthIndex = month > 0 ? month - 1 : now.getMonth();
  }
  const hours = state.hours || 0;
  const minutes = state.minutes || 0;
  const seconds = state.seconds || 0;
  const millis = state.milliseconds || 0;

  if (state.zone) {
    return new Date(
      Date.UTC(fullYear, monthIndex, day, hours, minutes, seconds, millis + (60 * state.zone.offset * 1000))
    );
  }
  if (state.week) {
    // week-of-year needs a plugin that is not available
    throw new Error('Week numbers are not supported');
  }
  return new Date(fullYear, monthIndex, day, hours, minutes, seconds, millis);
}

/**
 * Strictly parses a string with the given format. The string only parses if
 * formatting the resulting date with the same format reproduces the input.
 * Values without an explicit zone (`Z`/`ZZ`) are interpreted as local time.
 *
 * @param {string} input
 * @param {string} format
 * @returns {Date|null} null when the input does not match the format
 */
function parseDate(input, format) {
  if (typeof input !== 'string' || typeof format !== 'string') {
    return null;
  }
  let date;
  try {
    const parser = compileParser(format);
    if (!parser) {
      return null;
    }
    date = buildDate(parser(input));
  } catch (e) {
    return null;
  }
  if (Number.isNaN(date.getTime()) || formatDate(date, format, false) !== input) {
    return null;
  }
  return date;
}

module.exports = {formatDate, parseDate};
