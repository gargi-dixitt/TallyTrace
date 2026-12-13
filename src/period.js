// Best-effort detection of the reporting period from a report's header rows.
// Used only to pre-fill editable labels — never to change any figure.

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_WORD = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';

const monthIdx = (s) => MONTHS.indexOf(String(s).slice(0, 3).toLowerCase());
const lastDay = (y, m) => new Date(y, m, 0).getDate(); // m is 1-based
const validDate = (d, m, y) => m >= 1 && m <= 12 && d >= 1 && d <= 31 && y >= 1990 && y <= 2100;

function headerText(rows, maxRows = 25) {
  return (rows || [])
    .slice(0, maxRows)
    .map((r) => (r || []).map((c) => String(c ?? '').trim()).filter(Boolean).join(' '))
    .join('\n');
}

/** Returns { kind: 'range'|'end', start?, end } with {y, m, d?}, or null when nothing confident is found. */
export function detectPeriod(rows) {
  const text = headerText(rows);

  const range = text.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\s*(?:to|till|upto|up\s*to|-|–)\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/i);
  if (range) {
    const [d1, m1, y1, d2, m2, y2] = range.slice(1).map(Number);
    if (validDate(d1, m1, y1) && validDate(d2, m2, y2)) {
      return { kind: 'range', start: { d: d1, m: m1, y: y1 }, end: { d: d2, m: m2, y: y2 } };
    }
  }

  const dated = text.match(/(?:as\s*on|up\s*to|upto|till|ending)\s*[:-]?\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/i);
  if (dated) {
    const [d, m, y] = dated.slice(1).map(Number);
    if (validDate(d, m, y)) return { kind: 'end', end: { d, m, y } };
  }

  const named = text.match(
    new RegExp(
      `(?:up\\s*to|upto|till|as\\s*on|ending|for\\s*the\\s*month\\s*of|month\\s*of|progressive[^\\n]{0,20}?)[^A-Za-z0-9\\n]{0,6}(?:\\d{1,2}(?:st|nd|rd|th)?[\\s\\-/]*)?${MONTH_WORD}\\.?[\\s,\\-/]*(\\d{4})`,
      'i'
    )
  );
  if (named) {
    const m = monthIdx(named[1]) + 1;
    const y = Number(named[2]);
    if (m >= 1 && validDate(1, m, y)) return { kind: 'end', end: { m, y } };
  }

  return null;
}

const dmy = ({ d, m, y }) => `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`;

export function periodLabel(p) {
  if (!p) return null;
  if (p.kind === 'end') return `up to ${MON[p.end.m - 1]} ${p.end.y}`;
  const { start, end } = p;
  if (start.m === end.m && start.y === end.y && start.d === 1 && end.d === lastDay(end.y, end.m)) {
    return `${MON[end.m - 1]} ${end.y}`;
  }
  if (start.d === 1 && end.d === lastDay(end.y, end.m)) {
    return start.y === end.y
      ? `${MON[start.m - 1]}–${MON[end.m - 1]} ${end.y}`
      : `${MON[start.m - 1]} ${start.y}–${MON[end.m - 1]} ${end.y}`;
  }
  return `${dmy(start)}–${dmy(end)}`;
}

export const endMonthKey = (p) => (p ? p.end.y * 12 + p.end.m : null);

/** "Nov 2026" when File 2's period ends exactly one month before File 1's; otherwise null. */
export function derivedMonthLabel(laterPeriod, earlierPeriod) {
  const a = endMonthKey(laterPeriod);
  const b = endMonthKey(earlierPeriod);
  if (a === null || b === null || a - b !== 1) return null;
  return `${MON[laterPeriod.end.m - 1]} ${laterPeriod.end.y}`;
}
