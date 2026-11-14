import * as XLSX from 'xlsx';

export function exportStage1ToExcel(summaryRows, rawRows, fileName = 'TallyTrace_Stage1_Summary.xlsx') {
  if (!summaryRows || summaryRows.length === 0) return;

  const workbook = XLSX.utils.book_new();

  const formattedSummary = summaryRows.map((row) => ({
    'Priority': row.isPriority ? 'YES' : 'NO',
    'Budget Code': row.code,
    'Budget Head': row.head,
    'Major Heads (MH)': row.mhList,
    'Groups': row.groupList,
    'Entries Merged': row.occurrences,
    'Total Net Expenditure': row.totalNetExpenditure,
  }));

  const summarySheet = XLSX.utils.json_to_sheet(formattedSummary);
  XLSX.utils.book_append_sheet(workbook, summarySheet, 'Sum_By_Code');

  if (rawRows && rawRows.length > 0) {
    const formattedRaw = rawRows.map((r) => ({
      'MH': r.mh,
      'Group': r.group,
      'Budget Code': r.code,
      'Budget Head': r.head,
      'Net Expenditure': r.netExpenditure,
    }));
    const rawSheet = XLSX.utils.json_to_sheet(formattedRaw);
    XLSX.utils.book_append_sheet(workbook, rawSheet, 'Detailed_Extraction');
  }

  XLSX.writeFile(workbook, fileName);
}

export function exportStage2ToExcel(stage2Rows, fileName = 'TallyTrace_Final_Difference.xlsx') {
  if (!stage2Rows || stage2Rows.length === 0) return;

  const workbook = XLSX.utils.book_new();

  const todayStr = new Date().toISOString().split('T')[0];
  const aoa = [
    [todayStr, '', '', ''],
    ['Head', 'BEMS Progressive expenditure', 'PFMS Progressive Expenditure', 'Diff.'],
  ];

  stage2Rows.forEach((item, idx) => {
    const excelRowNum = idx + 3;
    aoa.push([
      item.head,
      item.bemsExpenditure,
      item.pfmsExpenditure,
      { f: `B${excelRowNum}-C${excelRowNum}`, v: item.diff },
    ]);
  });

  const lastDataRow = stage2Rows.length + 2;
  const totalRowNum = lastDataRow + 1;
  const totalBems = stage2Rows.reduce((s, r) => s + r.bemsExpenditure, 0);
  const totalPfms = stage2Rows.reduce((s, r) => s + r.pfmsExpenditure, 0);
  const totalDiff = stage2Rows.reduce((s, r) => s + r.diff, 0);

  aoa.push([
    'Total',
    { f: `SUM(B3:B${lastDataRow})`, v: totalBems },
    { f: `SUM(C3:C${lastDataRow})`, v: totalPfms },
    { f: `B${totalRowNum}-C${totalRowNum}`, v: totalDiff },
  ]);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 36 }, { wch: 28 }, { wch: 28 }, { wch: 16 }];

  XLSX.utils.book_append_sheet(workbook, ws, 'Reconciliation_Diff');
  XLSX.writeFile(workbook, fileName);
}