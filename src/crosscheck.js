import * as XLSX from 'xlsx';

function parseNumericCell(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Number.isNaN(val) ? 0 : val;

  const str = String(val).replace(/\s+/g, '').trim();
  if (!str || str === '-' || /^nil$/i.test(str)) return 0;

  const cleaned = str.replace(/[,₹\s()]|Rs\.?/gi, '');
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    return parseFloat(cleaned);
  }
  return 0;
}

export async function readComparisonWorkbook(file) {
  const buffer = await file.arrayBuffer();
  const data = new Uint8Array(buffer);
  const workbook = XLSX.read(data, { type: 'array' });

  const sheetsMap = {};
  for (const name of workbook.SheetNames) {
    sheetsMap[name] = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
      header: 1,
      defval: '',
    });
  }

  return {
    sheetNames: workbook.SheetNames,
    sheetsMap,
  };
}

export function parseComparisonSheet(sheetRows) {
  if (!Array.isArray(sheetRows) || sheetRows.length === 0) return [];

  let headerRowIdx = -1;
  let descCol = 3;
  let acctCol = 4;
  let chargedCol = -1;
  let votedCol = -1;

  for (let r = 0; r < Math.min(20, sheetRows.length); r++) {
    const row = (sheetRows[r] || []).map((c) => String(c ?? '').trim().toLowerCase());
    
    const foundAcct = row.findIndex((c) => /account\s*head|head\s*of\s*account/i.test(c));
    const foundDesc = row.findIndex((c) => /object\s*head|description|particulars/i.test(c));
    const foundCharged = row.findIndex((c) => /charged/i.test(c));
    const foundVoted = row.findIndex((c) => /voted/i.test(c));

    if (foundAcct !== -1 || foundVoted !== -1) {
      headerRowIdx = r;
      if (foundDesc !== -1) descCol = foundDesc;
      if (foundAcct !== -1) acctCol = foundAcct;
      if (foundCharged !== -1) chargedCol = foundCharged;
      if (foundVoted !== -1) votedCol = foundVoted;
      break;
    }
  }

  const pfmsMap = new Map();
  let currentGrantCode = null;

  for (let r = headerRowIdx + 1; r < sheetRows.length; r++) {
    const row = sheetRows[r] || [];
    
    // 1. TRACK THE CURRENT GRANT: Look for "Indian Audit and Accounts Department - 038"
    for (let c = 0; c <= 2; c++) {
      const cellText = String(row[c] ?? '').trim();
      const grantMatch = cellText.match(/-\s*(\d{3})\s*$/);
      if (grantMatch) {
        currentGrantCode = grantMatch[1];
        break;
      }
    }

    const acctRaw = String(row[acctCol] ?? '').replace(/[\s\-\/\\]+/g, '').trim();

    // 2. DUAL-LAYER GATEKEEPER:
    // Ensure we are inside Grant 038 AND the code starts with 2016 or 4016
    const isTargetGrant = (currentGrantCode === '038' || currentGrantCode === null); // Allow null fallback if header was missing
    const isTargetMajorHead = acctRaw.startsWith('2016') || acctRaw.startsWith('4016');

    if (/^\d{15}$/.test(acctRaw) && isTargetGrant && isTargetMajorHead) {
      const objSuffix = acctRaw.slice(-2);
      const code = `00${objSuffix}`;
      const descName = String(row[descCol] ?? '').trim();

      const chargedAmt = chargedCol !== -1 ? parseNumericCell(row[chargedCol]) : 0;
      const votedAmt = votedCol !== -1 ? parseNumericCell(row[votedCol]) : 0;
      const totalAmt = chargedAmt + votedAmt;

      if (!pfmsMap.has(code)) {
        pfmsMap.set(code, {
          code,
          head: descName,
          pfmsExpenditure: totalAmt,
        });
      } else {
        const existing = pfmsMap.get(code);
        existing.pfmsExpenditure += totalAmt;
        if (!existing.head.includes(descName)) {
          existing.head = `${existing.head} / ${descName}`;
        }
      }
    }
  }

  return Array.from(pfmsMap.values());
}

export function runStage2CrossCheck(stage1SummaryRows, parsedPfmsItems, multiplier = 1000) {
  const finalStructuredList = [];
  const processedPfmsCodes = new Set();

  for (const bemsRow of stage1SummaryRows) {
    const bemsVal = Math.round(bemsRow.totalNetExpenditure * multiplier * 100) / 100;
    const pfmsMatch = parsedPfmsItems.find((p) => p.code === bemsRow.code);
    
    const pfmsVal = pfmsMatch ? Math.round(pfmsMatch.pfmsExpenditure * 100) / 100 : 0;
    const diff = Math.round((bemsVal - pfmsVal) * 100) / 100;

    let status = 'MATCH';
    if (!pfmsMatch) status = 'MISSING_IN_PFMS';
    else if (Math.abs(diff) >= 0.01) status = 'MISMATCH';

    if (pfmsMatch) processedPfmsCodes.add(pfmsMatch.code);

    const shortCode = bemsRow.code.slice(-2);

    finalStructuredList.push({
      head: `${bemsRow.head}-${shortCode}`,
      code: bemsRow.code,
      bemsExpenditure: bemsVal,
      pfmsExpenditure: pfmsVal,
      diff,
      status,
    });
  }

  for (const pfmsRow of parsedPfmsItems) {
    if (!processedPfmsCodes.has(pfmsRow.code) && pfmsRow.pfmsExpenditure !== 0) {
      const shortCode = pfmsRow.code.slice(-2);
      finalStructuredList.push({
        head: `${pfmsRow.head}-${shortCode}`,
        code: pfmsRow.code,
        bemsExpenditure: 0,
        pfmsExpenditure: pfmsRow.pfmsExpenditure,
        diff: -pfmsRow.pfmsExpenditure,
        status: 'MISSING_IN_BEMS',
      });
    }
  }

  const totals = finalStructuredList.reduce(
    (acc, row) => {
      acc.totalBems += row.bemsExpenditure;
      acc.totalPfms += row.pfmsExpenditure;
      acc.totalDiff += row.diff;
      return acc;
    },
    { totalBems: 0, totalPfms: 0, totalDiff: 0 }
  );

  return { rows: finalStructuredList, totals };
}