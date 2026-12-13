import * as XLSX from 'xlsx';
import { STATUS_LABELS, NOTE_LABELS } from './derive';

/**
 * One workbook for Feature 2:
 *   Sheet1_Derived     – File 1 vs File 2 per code, Difference = File 1 − File 2 (live formula)
 *   Final_Comparison   – derived month vs PFMS, Diff = derived − PFMS (live formula) + status
 * Final_Comparison is only added once a PFMS file has been compared.
 *
 * mode: 'sheet1' -> Sheet 1 only | 'final' -> Final_Comparison first, Sheet 1 kept as the 2nd tab | 'both' -> Sheet 1 then Final.
 */
export function exportThreeFileToExcel({ derivedRows, finalRows, labels, mode = 'both', fileName = 'TallyTrace_ThreeFile_Comparison.xlsx' }) {
  if (!derivedRows || derivedRows.length === 0) return;

  const workbook = XLSX.utils.book_new();
  const todayStr = new Date().toISOString().split('T')[0];

  // ---- Sheet 1 (derived month) ----
  const a1 = [
    [todayStr, '', '', '', '', ''],
    ['Head', 'Code', `${labels.file1} (Exact ₹)`, `${labels.file2} (Exact ₹)`, `${labels.derived} (File 1 − File 2)`, 'Note'],
  ];
  derivedRows.forEach((r, idx) => {
    const n = idx + 3;
    a1.push([
      r.head,
      r.code,
      r.cumulative,
      r.prior,
      { f: `C${n}-D${n}`, v: r.difference },
      NOTE_LABELS[r.note] || '',
    ]);
  });
  const last1 = derivedRows.length + 2;
  const tot1 = last1 + 1;
  const sum = (key) => Math.round(derivedRows.reduce((s, r) => s + r[key], 0) * 100) / 100;
  a1.push([
    'Total',
    '',
    { f: `SUM(C3:C${last1})`, v: sum('cumulative') },
    { f: `SUM(D3:D${last1})`, v: sum('prior') },
    { f: `C${tot1}-D${tot1}`, v: sum('difference') },
    '',
  ]);
  const ws1 = XLSX.utils.aoa_to_sheet(a1);
  ws1['!cols'] = [{ wch: 36 }, { wch: 10 }, { wch: 24 }, { wch: 24 }, { wch: 28 }, { wch: 24 }];

  // ---- Final comparison (derived vs PFMS) ----
  let finalSheet = null;
  if (finalRows && finalRows.length > 0) {
    const a2 = [
      [todayStr, '', '', '', '', ''],
      ['Head', 'Code', `${labels.derived} (BEMS derived)`, `PFMS ${labels.derived}`, 'Diff.', 'Status'],
    ];
    finalRows.forEach((r, idx) => {
      const n = idx + 3;
      a2.push([
        r.head,
        r.code,
        r.bemsExpenditure,
        r.pfmsExpenditure,
        { f: `C${n}-D${n}`, v: r.diff },
        STATUS_LABELS[r.status] || r.status,
      ]);
    });
    const last2 = finalRows.length + 2;
    const tot2 = last2 + 1;
    const sum2 = (key) => Math.round(finalRows.reduce((s, r) => s + r[key], 0) * 100) / 100;
    a2.push([
      'Total',
      '',
      { f: `SUM(C3:C${last2})`, v: sum2('bemsExpenditure') },
      { f: `SUM(D3:D${last2})`, v: sum2('pfmsExpenditure') },
      { f: `C${tot2}-D${tot2}`, v: sum2('diff') },
      '',
    ]);
    const ws2 = XLSX.utils.aoa_to_sheet(a2);
    ws2['!cols'] = [{ wch: 36 }, { wch: 10 }, { wch: 26 }, { wch: 26 }, { wch: 16 }, { wch: 18 }];
    finalSheet = ws2;
  }

  const addDerived = () => XLSX.utils.book_append_sheet(workbook, ws1, 'Sheet1_Derived');
  const addFinal = () => finalSheet && XLSX.utils.book_append_sheet(workbook, finalSheet, 'Final_Comparison');
  if (mode === 'sheet1') addDerived();
  else if (mode === 'final' && finalSheet) {
    addFinal();
    addDerived();
  } else {
    addDerived();
    addFinal();
  }

  XLSX.writeFile(workbook, fileName);
}
