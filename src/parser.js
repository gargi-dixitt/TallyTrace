import * as XLSX from 'xlsx';

function parseNumericCell(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isNaN(val) ? null : val;

  const str = String(val).replace(/\s+/g, ' ').trim();
  if (!str || str === '-' || str === '--' || /^nil$/i.test(str)) return null;

  const isParenNegative = /^\([\d,.\s]+\)$/.test(str);
  const cleaned = str.replace(/[,₹\s()]|Rs\.?/gi, '');

  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    const num = parseFloat(cleaned);
    return isParenNegative ? -Math.abs(num) : num;
  }
  return null;
}

export async function readExcelFileToRows(file) {
  const buffer = await file.arrayBuffer();
  const data = new Uint8Array(buffer);
  const workbook = XLSX.read(data, { type: 'array' });

  let combinedRows = [];
  for (const sheetName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
    if (rows.length > 5) {
      combinedRows = combinedRows.concat(rows);
    }
  }
  return combinedRows;
}

export function detectReportMultiplier(sheetData) {
  const maxScan = Math.min(20, sheetData.length);
  for (let r = 0; r < maxScan; r++) {
    const rowText = (sheetData[r] || []).join(' ');
    if (/rupees\s+in\s+thousand/i.test(rowText)) {
      return 1000;
    }
  }
  return 1;
}

function detectExactColumns(sheetData) {
  let headerRowIndex = 0;
  let codeCol = null;
  let headCol = null;
  let expCol = null;

  for (let r = 0; r < Math.min(35, sheetData.length); r++) {
    const row = sheetData[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cellText = String(row[c] ?? '').replace(/\s+/g, ' ').trim();
      if (!cellText) continue;

      if (codeCol === null && /(?:standard\s+numeric\s+code|numeric\s+code|^code$)/i.test(cellText)) {
        codeCol = c;
      }
      if (headCol === null && /(?:head,\s*subhead|head\s+of\s+account|description)/i.test(cellText)) {
        headCol = c;
      }
      if (expCol === null && /(?:total\s+net\s+expenditure|net\s+expenditure|progressive\s+expenditure)/i.test(cellText)) {
        headerRowIndex = r;
        expCol = c;
      }
    }
  }

  return {
    headerRowIndex: expCol !== null ? headerRowIndex : 0,
    codeCol: codeCol !== null ? codeCol : 1,
    headCol: headCol !== null ? headCol : 2,
    expCol: expCol !== null ? expCol : 11,
  };
}

function extractBudgetCode(rawVal) {
  if (!rawVal) return null;
  const str = String(rawVal).replace(/^['"]+|['"]+$/g, '').trim();
  const match = str.match(/^(\d{1,4})(?:\.0+)?$/);
  if (!match) return null;

  const num = parseInt(match[1], 10);
  if (num >= 2020 && num <= 2035) return null; 
  return match[1].padStart(4, '0');

  
}

export function parseReport(sheetData) {
  if (!Array.isArray(sheetData) || sheetData.length === 0) return [];

  const { headerRowIndex, codeCol, headCol, expCol } = detectExactColumns(sheetData);
  const results = [];
  
  let currentMH = 'Unknown MH';
  let currentGroup = 'Unknown Group';

  const mhRegex = /\b(?:MH|Major\s*Head)\s*[:\-]?\s*(\d{4})\b/i;
  const groupRegex = /\bGroup\s*[:\-]?\s*([A-Z0-9]+)\b(?!\s*Total)/i;

  for (let r = headerRowIndex + 1; r < sheetData.length; r++) {
    const row = sheetData[r] || [];
    const rowBannerText = row.slice(0, 8).map(c => String(c ?? '').trim()).filter(Boolean).join(' ');

    if (!rowBannerText) continue;

    const mhMatch = rowBannerText.match(mhRegex);
    if (mhMatch) currentMH = mhMatch[1];

    const groupMatch = rowBannerText.match(groupRegex);
    if (groupMatch) currentGroup = `Group ${groupMatch[1].toUpperCase()}`;

    const code = extractBudgetCode(row[codeCol] ?? row[1] ?? row[0]);
    if (!code) continue;

    const headName = String(row[headCol] ?? row[2] ?? '').replace(/\s+/g, ' ').trim();
    if (/\btotal$/i.test(headName)) continue;

    let expenditure = parseNumericCell(row[expCol]) ?? parseNumericCell(row[expCol + 1]);

    // STRICT TOTAL LOGIC
    if (headName) {
      const targetTotalString = `${headName.toLowerCase()} total`; 
      const maxLookahead = Math.min(sheetData.length, r + 1 + 25);

      for (let lookRowIdx = r + 1; lookRowIdx < maxLookahead; lookRowIdx++) {
        const lookRow = sheetData[lookRowIdx] || [];
        
        const nextCode = extractBudgetCode(lookRow[codeCol] ?? lookRow[1] ?? lookRow[0]);
        if (nextCode) break;

        const lookHeadName = String(lookRow[headCol] ?? lookRow[2] ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
        
        if (lookHeadName === targetTotalString || lookHeadName.includes(targetTotalString)) {
          const totalExp = parseNumericCell(lookRow[expCol]) ?? parseNumericCell(lookRow[expCol + 1]);
          if (totalExp !== null) {
            expenditure = totalExp;
          }
          break;
        }
      }
    }

    results.push({
      mh: currentMH,
      group: currentGroup,
      code,
      head: headName || `Code ${code}`,
      netExpenditure: expenditure !== null ? Number(expenditure.toFixed(3)) : 0,
    });
  }

  return results;
}