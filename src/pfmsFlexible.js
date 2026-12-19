import { detectPeriod } from './period';

// PFMS Classified Abstract reader that also copes with PDF→Excel conversions:
//  - data split across several sheets ("Table 1" … "Table N"), one per PDF page
//  - the Account Head column sitting at a different position on each sheet
//  - the grant banner repeated (or carried over) between pages
// Rules are unchanged from the Work Summary PFMS parser: Grant 038, major heads 2016/4016,
// 15-digit leaf codes, last two digits -> 4-digit object code, Charged + Voted.
// crosscheck.js (Work Summary) is NOT modified; this module is used by Three-File Comparison only.

const TARGET_GRANT = '038';

function parseAmount(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Number.isNaN(val) ? 0 : val;
  const raw = String(val).replace(/\s+/g, '');
  if (!raw || raw === '-' || /^nil$/i.test(raw)) return 0;
  const neg = /^\(.*\)$/.test(raw);
  const cleaned = raw.replace(/[,₹()]|Rs\.?/gi, '');
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    const n = parseFloat(cleaned);
    return neg ? -Math.abs(n) : n;
  }
  return 0;
}

const norm = (c) => String(c ?? '').replace(/\s+/g, ' ').trim();

function detectColumns(rows) {
  let headerIdx = -1;
  let charged = -1;
  let voted = -1;
  let acct = -1;
  let desc = -1;

  for (let r = 0; r < Math.min(25, rows.length); r++) {
    const low = (rows[r] || []).map((c) => norm(c).toLowerCase());
    const v = low.findIndex((c) => /voted/.test(c));
    const c = low.findIndex((x) => /charged/.test(x));
    if (v === -1 && c === -1) continue;

    headerIdx = r;
    voted = v;
    charged = c;
    for (let rr = Math.max(0, r - 1); rr <= Math.min(rows.length - 1, r + 2); rr++) {
      const cells = (rows[rr] || []).map((x) => norm(x).toLowerCase());
      if (acct === -1) acct = cells.findIndex((x) => /account\s*head|head\s*of\s*account|function\s*head/.test(x));
      if (desc === -1) desc = cells.findIndex((x) => /object\s*head|description|particulars/.test(x));
    }
    break;
  }
  if (headerIdx === -1) return null;

  // Safety net: the Account Head column is the one that actually holds the 15-digit codes.
  const counts = new Map();
  for (let r = headerIdx + 1; r < rows.length; r++) {
    (rows[r] || []).forEach((cell, i) => {
      if (/^\d{15}$/.test(norm(cell).replace(/[\s\-/\\]+/g, ''))) counts.set(i, (counts.get(i) || 0) + 1);
    });
  }
  if (acct === -1 || !counts.has(acct)) {
    const best = [...counts.entries()].sort((a, b) => b[1] - a[1])[0];
    if (best) acct = best[0];
  }
  if (acct === -1) return null;
  if (desc === -1) desc = Math.max(0, acct - 1);

  return { headerIdx, charged, voted, acct, desc };
}

function parseSheet(rows, ctx, opts = {}) {
  const items = [];
  const printedTotals = {};
  const mhTotals = {};
  let grant = ctx.grant;
  const found = detectColumns(rows);
  const cols = found || ctx.cols;
  if (!cols) return { items, printedTotals, mhTotals, ctx, skipped: true };

  const start = found ? found.headerIdx + 1 : 0;
  for (let r = start; r < rows.length; r++) {
    const row = rows[r] || [];

    for (let c = 0; c <= 2; c++) {
      const m = norm(row[c]).match(/-\s*(\d{3})\s*$/);
      if (m) {
        grant = m[1];
        // A banner row with no description / account head carries the grant's printed total.
        const hasAmounts = (cols.charged !== -1 && norm(row[cols.charged]) !== '') || (cols.voted !== -1 && norm(row[cols.voted]) !== '');
        if (!norm(row[cols.desc]) && !norm(row[cols.acct]) && hasAmounts) {
          const total =
            (cols.charged !== -1 ? parseAmount(row[cols.charged]) : 0) + (cols.voted !== -1 ? parseAmount(row[cols.voted]) : 0);
          if (printedTotals[m[1]] === undefined) printedTotals[m[1]] = total;
        }
        break;
      }
    }

    const acctRaw = norm(row[cols.acct]).replace(/[\s\-/\\]+/g, '');
    // Major-head subtotal rows ("2016", "4016") — used as an independent check on the parsed total.
    if (/^(2016|4016)$/.test(acctRaw) && mhTotals[acctRaw] === undefined) {
      mhTotals[acctRaw] =
        (cols.charged !== -1 ? parseAmount(row[cols.charged]) : 0) + (cols.voted !== -1 ? parseAmount(row[cols.voted]) : 0);
    }
    const inTarget = opts.ignoreGrant || grant === TARGET_GRANT || grant === null;
    const inMajorHead = acctRaw.startsWith('2016') || acctRaw.startsWith('4016');
    if (!(/^\d{15}$/.test(acctRaw) && inTarget && inMajorHead)) continue;

    const amount =
      (cols.charged !== -1 ? parseAmount(row[cols.charged]) : 0) + (cols.voted !== -1 ? parseAmount(row[cols.voted]) : 0);
    items.push({ code: `00${acctRaw.slice(-2)}`, head: norm(row[cols.desc]), amount });
  }

  return { items, printedTotals, mhTotals, ctx: { grant, cols }, skipped: false };
}

/**
 * @param workbook { sheetNames, sheetsMap } as returned by readComparisonWorkbook
 * @param sheet    'ALL' to read every sheet in order (grant context carries over), or one sheet name
 * @param options  { ignoreGrant } — PDF input has no reliable grant label position, so the major-head filter (2016/4016)
 *                 plus the total check below do the work instead (default: on for PDF workbooks)
 * @returns { items:[{code, head, pfmsExpenditure}], parsedTotal, printedTotals, expectedTotal, expectedSource, period, figuresIn }
 */
export function parsePfmsWorkbook(workbook, sheet = 'ALL', options = {}) {
  const ignoreGrant = options.ignoreGrant ?? workbook.source === 'pdf';
  const names = sheet === 'ALL' ? workbook.sheetNames : [sheet];
  const map = new Map();
  const printedTotals = {};
  const mhTotals = {};
  let ctx = { grant: null, cols: null };
  let period = null;
  let figuresIn = null;

  names.forEach((name) => {
    const rows = workbook.sheetsMap[name] || [];
    if (!period) period = detectPeriod(rows);
    if (!figuresIn) {
      const m = rows.slice(0, 15).map((r) => (r || []).map(norm).join(' ')).join('\n').match(/figures\s*in\s*:?\s*([A-Za-z]+)/i);
      if (m) figuresIn = m[1];
    }

    const res = parseSheet(rows, ctx, { ignoreGrant });
    ctx = res.ctx;
    for (const [mh, v] of Object.entries(res.mhTotals)) if (mhTotals[mh] === undefined) mhTotals[mh] = v;
    for (const [g, v] of Object.entries(res.printedTotals)) if (printedTotals[g] === undefined) printedTotals[g] = v;
    for (const it of res.items) {
      const existing = map.get(it.code);
      if (!existing) map.set(it.code, { code: it.code, head: it.head, pfmsExpenditure: it.amount });
      else {
        existing.pfmsExpenditure += it.amount;
        if (it.head && !existing.head.includes(it.head)) existing.head = `${existing.head} / ${it.head}`;
      }
    }
  });

  const items = Array.from(map.values());
  const parsedTotal = Math.round(items.reduce((s, i) => s + i.pfmsExpenditure, 0) * 100) / 100;
  let expectedTotal;
  let expectedSource = null;
  if (Object.keys(mhTotals).length > 0) {
    expectedTotal = Math.round(Object.values(mhTotals).reduce((a, b) => a + b, 0) * 100) / 100;
    expectedSource = 'major head totals (2016 + 4016)';
  } else if (printedTotals[TARGET_GRANT] !== undefined) {
    expectedTotal = printedTotals[TARGET_GRANT];
    expectedSource = 'Grant 038 total';
  }
  return { items, parsedTotal, printedTotals, expectedTotal, expectedSource, period, figuresIn };
}

/** True when the workbook looks like a PDF→Excel conversion (Table 1, Table 2, …) or a PDF read directly (Page 1, …). */
export const looksLikeConvertedPdf = (sheetNames) =>
  sheetNames.length >= 2 && sheetNames.filter((n) => /^(table|page)\s*\d+$/i.test(n.trim())).length >= 2;