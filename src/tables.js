export function buildCodeSummaryTable(parsedRows, priorityCodes = []) {
  const prioritySet = new Set(priorityCodes.map((c) => String(c).trim().padStart(4, '0')));
  const summaryMap = new Map();

  for (const row of parsedRows) {
    const key = row.code;

    if (!summaryMap.has(key)) {
      summaryMap.set(key, {
        code: row.code,
        head: row.head,
        mhs: new Set([row.mh]),
        groups: new Set([row.group]),
        occurrences: 1,
        totalNetExpenditure: Number(row.netExpenditure.toFixed(3)),
        isPriority: prioritySet.has(row.code),
      });
    } else {
      const existing = summaryMap.get(key);
      existing.mhs.add(row.mh);
      existing.groups.add(row.group);
      existing.occurrences += 1;
      existing.totalNetExpenditure = Number(
        (existing.totalNetExpenditure + row.netExpenditure).toFixed(3)
      );
      if ((!existing.head || existing.head.startsWith('Code ')) && row.head) {
        existing.head = row.head;
      }
    }
  }

  const aggregated = Array.from(summaryMap.values()).map((item) => ({
    ...item,
    mhList: Array.from(item.mhs).join(', '),
    groupList: Array.from(item.groups).join(', '),
  }));

  return aggregated.sort((a, b) => {
    if (a.isPriority !== b.isPriority) return a.isPriority ? -1 : 1;
    return a.code.localeCompare(b.code);
  });
}

export function calculateGrandTotals(summaryRows) {
  let grandTotal = 0;
  let priorityTotal = 0;

  for (const row of summaryRows) {
    grandTotal += row.totalNetExpenditure;
    if (row.isPriority) {
      priorityTotal += row.totalNetExpenditure;
    }
  }

  return {
    grandTotal: Number(grandTotal.toFixed(3)),
    priorityTotal: Number(priorityTotal.toFixed(3)),
    uniqueCodesCount: summaryRows.length,
  };
}