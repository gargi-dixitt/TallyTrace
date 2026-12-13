// Feature 2 (Three-File Comparison) — pure calculation helpers.
// No React, no file reading. Reuses the existing parser/tables/crosscheck outputs.

const round2 = (n) => Math.round(n * 100) / 100;
const EPS = 0.01;

/**
 * File 1 (cumulative, e.g. Jan–Nov) minus File 2 (cumulative, e.g. Jan–Oct), per budget code.
 *
 * cumulativeRows / priorRows are the outputs of buildCodeSummaryTable() for each file
 * (one row per code, with totalNetExpenditure in the file's own report unit).
 * Each file is scaled to exact rupees with its OWN multiplier before subtracting.
 *
 * Every code present in either file is kept. Nothing is discarded.
 * `note` flags rows worth a human look:
 *   NEW_IN_FILE1   – code has spend in File 1 but is absent from File 2 (File 2 treated as 0)
 *   ONLY_IN_FILE2  – code has spend in File 2 but is absent from File 1 (suspicious for cumulative data)
 *   OK             – otherwise
 *
 * The returned rows also carry `totalNetExpenditure` (= difference, in exact rupees) so they can be
 * passed straight into the existing runStage2CrossCheck(rows, pfmsItems, 1).
 */
export function deriveMonthlyRows(cumulativeRows, priorRows, cumulativeMult = 1, priorMult = 1) {
  const cum = new Map(cumulativeRows.map((r) => [r.code, r]));
  const pri = new Map(priorRows.map((r) => [r.code, r]));
  const codes = Array.from(new Set([...cum.keys(), ...pri.keys()])).sort();

  return codes.map((code) => {
    const c = cum.get(code);
    const p = pri.get(code);
    const cumulative = c ? round2(c.totalNetExpenditure * cumulativeMult) : 0;
    const prior = p ? round2(p.totalNetExpenditure * priorMult) : 0;
    const difference = round2(cumulative - prior);

    let note = 'OK';
    if (!p && cumulative !== 0) note = 'NEW_IN_FILE1';
    else if (!c && prior !== 0) note = 'ONLY_IN_FILE2';

    return {
      code,
      head: (c && c.head) || (p && p.head) || `Code ${code}`,
      cumulative,
      prior,
      difference,
      totalNetExpenditure: difference,
      note,
    };
  });
}

/** Human-readable warnings about the derived sheet (unit mismatch, swapped files, odd codes). */
export function describeDerivation(derivedRows, cumulativeMult, priorMult) {
  const warnings = [];

  if (cumulativeMult !== priorMult) {
    warnings.push({
      level: 'warn',
      text: `File 1 and File 2 use different units (×${cumulativeMult.toLocaleString('en-IN')} vs ×${priorMult.toLocaleString('en-IN')}). Both are scaled to exact ₹ before subtracting — check each unit toggle is correct.`,
    });
  }

  const nonZero = derivedRows.filter((r) => Math.abs(r.difference) >= EPS);
  const negatives = nonZero.filter((r) => r.difference < 0).length;
  const total = round2(derivedRows.reduce((s, r) => s + r.difference, 0));
  if (nonZero.length >= 3 && (total < 0 || negatives > nonZero.length / 2)) {
    warnings.push({
      level: 'warn',
      text: 'Most differences are negative. File 1 should be the later cumulative report (e.g. Jan–Nov) and File 2 the earlier one (e.g. Jan–Oct) — the files may be swapped.',
    });
  }

  const onlyInFile2 = derivedRows.filter((r) => r.note === 'ONLY_IN_FILE2').length;
  if (onlyInFile2 > 0) {
    warnings.push({
      level: 'warn',
      text: `${onlyInFile2} code(s) have spend in File 2 but are missing from File 1. Cumulative totals should not disappear — check these rows.`,
    });
  }

  const newInFile1 = derivedRows.filter((r) => r.note === 'NEW_IN_FILE1').length;
  if (newInFile1 > 0) {
    warnings.push({
      level: 'info',
      text: `${newInFile1} code(s) are new in File 1 (not present in File 2). File 2 is treated as 0 for them.`,
    });
  }

  return warnings;
}

/**
 * Post-process the result of the existing runStage2CrossCheck:
 *  - a code that is exactly 0 on the derived side and absent from PFMS is "Nil in both",
 *    not "Missing" (nothing to reconcile). Genuinely missing codes keep their MISSING_* status.
 *  - attaches the derivation note so the table/export can show it.
 *  - counts rows per status.
 */
export function finalizeComparison(crossResult, derivedRows) {
  const noteByCode = new Map(derivedRows.map((r) => [r.code, r.note]));

  const rows = crossResult.rows.map((row) => {
    let status = row.status;
    if (status === 'MISSING_IN_PFMS' && Math.abs(row.bemsExpenditure) < EPS) status = 'NIL_IN_BOTH';
    return { ...row, status, note: noteByCode.get(row.code) || 'OK' };
  });

  const counts = { MATCH: 0, MISMATCH: 0, MISSING_IN_PFMS: 0, MISSING_IN_BEMS: 0, NIL_IN_BOTH: 0 };
  for (const r of rows) counts[r.status] = (counts[r.status] || 0) + 1;

  return { rows, totals: crossResult.totals, counts };
}

export const STATUS_LABELS = {
  MATCH: 'Match',
  MISMATCH: 'Mismatch',
  MISSING_IN_PFMS: 'Missing in PFMS',
  MISSING_IN_BEMS: 'Only in PFMS',
  NIL_IN_BOTH: 'Nil in both',
};

export const NOTE_LABELS = {
  NEW_IN_FILE1: 'New in File 1',
  ONLY_IN_FILE2: 'Only in File 2 – check',
};
