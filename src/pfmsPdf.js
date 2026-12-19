// Reads the PFMS "RptSancDig Classified Abstract" straight from a PDF.
//
// pdf.js gives us positioned text fragments. We rebuild table lines from them and turn every page into
// the same small row layout the Excel reader already understands:
//     [ grant text | description | account head | charged | voted ]
// so parsePfmsWorkbook() in pfmsFlexible.js is reused unchanged (same Grant 038 / 2016 / 4016 rules).
//
// Only text-based PDFs work. A scanned image has no text to read.

const LINE_TOLERANCE = 2.5; // points: fragments this close vertically are the same line
const AMOUNT_RE = /^\(?-?[\d,]+(\.\d+)?\)?$|^-$/;
const clean15 = (s) => String(s).replace(/[\s\-/\\]+/g, '');
const isAccount = (s) => /^\d{15}$/.test(clean15(s));

function groupLines(items) {
  const frags = items
    .filter((i) => i.str && i.str.trim())
    .map((i) => ({ text: i.str.trim(), x: i.x, y: i.y, w: i.w || 0 }))
    .sort((a, b) => b.y - a.y || a.x - b.x);

  const lines = [];
  for (const f of frags) {
    const last = lines[lines.length - 1];
    if (last && Math.abs(last.y - f.y) <= LINE_TOLERANCE) last.tokens.push(f);
    else lines.push({ y: f.y, tokens: [f] });
  }
  lines.forEach((l) => l.tokens.sort((a, b) => a.x - b.x));
  return lines;
}

const lineText = (line) => line.tokens.map((t) => t.text).join(' ');

/** Which amount cell is Charged / Voted: by position from the right when 5 columns, else nearest the header. */
function pickChargedVoted(amounts, geom) {
  if (amounts.length === 5) return { charged: amounts[2].text, voted: amounts[3].text };
  if (geom && geom.chargedCx !== null && geom.votedCx !== null && amounts.length >= 2) {
    const nearest = (cx, skip) =>
      amounts.filter((a) => a !== skip).sort((a, b) => Math.abs(a.x + a.w / 2 - cx) - Math.abs(b.x + b.w / 2 - cx))[0];
    const c = nearest(geom.chargedCx);
    const v = nearest(geom.votedCx, c);
    if (c && v) return { charged: c.text, voted: v.text };
  }
  return null;
}

/**
 * Turns the text fragments of one page into rows. `ctx.geom` carries the column positions
 * from the previous page for pages that happen to have no header line.
 * items: [{ str, x, y, w }]
 */
export function pageItemsToRows(items, ctx = {}) {
  const lines = groupLines(items);
  const rows = [];
  const stats = { leafRows: 0, skippedLeafRows: 0 };

  const headerIdx = lines.findIndex((l) => /charged/i.test(lineText(l)) && /voted/i.test(lineText(l)));
  let geom = ctx.geom || { descX: null, chargedCx: null, votedCx: null };

  if (headerIdx !== -1) {
    const toks = lines[headerIdx].tokens;
    const centre = (re) => {
      const t = toks.find((x) => re.test(x.text));
      return t ? t.x + t.w / 2 : null;
    };
    const desc = toks.find((x) => /^description/i.test(x.text));
    geom = { descX: desc ? desc.x : geom.descX, chargedCx: centre(/charged/i), votedCx: centre(/voted/i) };
  }

  // Lines before the header are report title / period / "Figures In" — keep them as single-cell rows.
  const dataStart = headerIdx === -1 ? 0 : headerIdx + 1;
  if (headerIdx !== -1) {
    for (let i = 0; i < headerIdx; i++) rows.push([lineText(lines[i])]);
    rows.push(['Grant Name & Number', 'Description', 'Account Head', 'Charged', 'Voted']);
  }

  // Account Head codes are left-aligned, so the leftmost 15-digit code marks the column. Major-head subtotal rows
  // ("2016", "4016") sit in the same column and give the parser an independent total to check itself against.
  const leafXs = lines.slice(dataStart).flatMap((l) => l.tokens.filter((t) => isAccount(t.text)).map((t) => t.x));
  const acctX = leafXs.length ? Math.min(...leafXs) : ctx.acctX ?? null;

  const allX = items.map((i) => i.x).filter((x) => Number.isFinite(x));
  const minX = allX.length ? Math.min(...allX) : 0;
  const maxX = allX.length ? Math.max(...allX) : 600;
  const descX = geom.descX !== null ? geom.descX : minX + (maxX - minX) * 0.15;

  let leftBuf = '';
  let lastAmountOnly = null; // { li, charged, voted }

  for (let li = dataStart; li < lines.length; li++) {
    const toks = lines[li].tokens;
    const leftToks = toks.filter((t) => t.x < descX - 2);
    const leftText = leftToks.map((t) => t.text).join(' ');
    const accIdx = toks.findIndex((t) => t.x >= descX - 2 && isAccount(t.text));

    if (accIdx !== -1) {
      const acc = toks[accIdx];
      const descText = toks.slice(0, accIdx).filter((t) => t.x >= descX - 2).map((t) => t.text).join(' ');
      const amounts = toks.slice(accIdx + 1).filter((t) => AMOUNT_RE.test(t.text));
      const picked = pickChargedVoted(amounts, geom);
      if (picked) {
        rows.push(['', descText, clean15(acc.text), picked.charged, picked.voted]);
        stats.leafRows++;
      } else {
        stats.skippedLeafRows++;
      }
      leftBuf = '';
      continue;
    }

    if (acctX !== null) {
      const mhIdx = toks.findIndex((t) => t.x >= descX - 2 && /^(2016|4016)$/.test(clean15(t.text)) && Math.abs(t.x - acctX) <= 8);
      if (mhIdx !== -1) {
        const amounts = toks.slice(mhIdx + 1).filter((t) => AMOUNT_RE.test(t.text));
        const picked = pickChargedVoted(amounts, geom);
        if (picked) rows.push(['', '', clean15(toks[mhIdx].text), picked.charged, picked.voted]);
      }
    }

    // Not a leaf row. It may still be a grant banner (name can wrap over several lines).
    const rest = toks.filter((t) => t.x >= descX - 2);
    const restAmounts = rest.filter((t) => AMOUNT_RE.test(t.text));
    if (rest.length > 0 && restAmounts.length === rest.length && restAmounts.length >= 3) {
      const picked = pickChargedVoted(restAmounts, geom);
      if (picked) lastAmountOnly = { li, ...picked };
    }

    if (!leftText) {
      leftBuf = '';
      continue;
    }
    leftBuf = leftBuf ? `${leftBuf} ${leftText}` : leftText;
    if (/-\s*\d{3}\s*$/.test(leftBuf)) {
      const withTotal = lastAmountOnly && li - lastAmountOnly.li <= 3;
      rows.push([leftBuf, '', '', withTotal ? lastAmountOnly.charged : '', withTotal ? lastAmountOnly.voted : '']);
      leftBuf = '';
      lastAmountOnly = null;
    }
  }

  return { rows, geom, acctX, stats, headerFound: headerIdx !== -1 };
}

/**
 * file: a File/Blob with arrayBuffer(); pdfjsLib: the pdf.js module (defaults to the lazy loader).
 * Returns { sheetNames, sheetsMap, isPdf, source:'pdf', preview, textItemCount, stats } — the same shape as readComparisonWorkbook,
 * with one "sheet" per PDF page.
 */
export async function readPdfToWorkbook(file, pdfjsLib = null) {
  const pdfjs = pdfjsLib || (await (await import('./pdfjsLoader')).loadPdfjs());
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjs.getDocument({ data, isEvalSupported: false }).promise;

  const sheetNames = [];
  const sheetsMap = {};
  const preview = [];
  let textItemCount = 0;
  let ctx = {};
  const stats = { leafRows: 0, skippedLeafRows: 0, pagesWithHeader: 0 };

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const items = content.items
      .filter((it) => typeof it.str === 'string')
      .map((it) => ({ str: it.str, x: it.transform[4], y: it.transform[5], w: it.width }));
    textItemCount += items.filter((i) => i.str.trim()).length;

    const res = pageItemsToRows(items, ctx);
    ctx = { geom: res.geom, acctX: res.acctX };
    stats.leafRows += res.stats.leafRows;
    stats.skippedLeafRows += res.stats.skippedLeafRows;
    if (res.headerFound) stats.pagesWithHeader++;

    const name = `Page ${p}`;
    sheetNames.push(name);
    sheetsMap[name] = res.rows;
    if (preview.length < 14) {
      for (const l of groupLines(items).slice(0, 14 - preview.length)) preview.push(lineText(l));
    }
  }

  return { sheetNames, sheetsMap, isPdf: true, source: 'pdf', preview, textItemCount, stats };
}