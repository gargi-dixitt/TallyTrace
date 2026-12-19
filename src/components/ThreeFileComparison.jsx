import React, { useState, useMemo, useRef } from 'react';
import { readExcelFileToRows, parseReport, detectReportMultiplier } from '../parser';
import { buildCodeSummaryTable } from '../tables';
import { readComparisonWorkbook, runStage2CrossCheck } from '../crosscheck';
import { parsePfmsWorkbook, looksLikeConvertedPdf } from '../pfmsFlexible';
import { readPdfToWorkbook } from '../pfmsPdf';
import { detectPeriod, periodLabel, derivedMonthLabel, endMonthKey } from '../period';
import { deriveMonthlyRows, describeDerivation, finalizeComparison, STATUS_LABELS, NOTE_LABELS } from '../derive';
import { exportThreeFileToExcel } from '../exportFeature2';

const formatINR = (val, decimals = 0) =>
  new Intl.NumberFormat('en-IN', { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(val || 0);

const formatFileSize = (bytes) => {
  if (!bytes) return '0 KB';
  const kb = bytes / 1024;
  return kb < 1024 ? `${kb.toFixed(1)} KB` : `${(kb / 1024).toFixed(2)} MB`;
};

const STATUS_STYLES = {
  MATCH: 'bg-[#38865B]/10 text-[#38865B]',
  MISMATCH: 'bg-[#C65C65]/15 text-[#C65C65]',
  MISSING_IN_PFMS: 'bg-[#C65C65]/15 text-[#C65C65]',
  MISSING_IN_BEMS: 'bg-[#C65C65]/15 text-[#C65C65]',
  NIL_IN_BOTH: 'bg-[#F1EFFA] text-[#737486]',
};

const safeName = (text) => String(text).replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'Period';

const UploadIcon = () => (
  <svg className="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24">
    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="1.75" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
  </svg>
);

function StepBadge({ n }) {
  return (
    <span className="w-5 h-5 rounded-full bg-[#8E83C9] text-white inline-flex items-center justify-center text-[11px]">{n}</span>
  );
}

function UploadCard({ step, title, readyLabel, dropText, hint, slot, active, onFile, extra, footerLeft, accept = '.xls,.xlsx,.csv' }) {
  const inputRef = useRef(null);
  const [drag, setDrag] = useState(false);

  return (
    <div className={`p-6 sm:p-7 ${active ? 'bg-[#F1EFFA]/40' : 'bg-white'}`}>
      <input
        ref={inputRef}
        type="file"
        accept={accept}
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.[0]) onFile(e.target.files[0]);
          e.target.value = '';
        }}
      />
      <div className="flex items-center justify-between mb-4 gap-2">
        <span className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-[#8E83C9]">
          <StepBadge n={step} />
          {title}
        </span>
        {slot && (
          <span className="text-[11px] font-semibold text-[#38865B] bg-[#38865B]/10 px-2.5 py-0.5 rounded-full whitespace-nowrap">
            ✓ {readyLabel}
          </span>
        )}
      </div>

      {!slot ? (
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDrag(true);
          }}
          onDragLeave={() => setDrag(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDrag(false);
            if (e.dataTransfer.files?.[0]) onFile(e.dataTransfer.files[0]);
          }}
          onClick={() => inputRef.current?.click()}
          className={`cursor-pointer rounded-xl border-2 border-dashed p-6 text-center transition ${
            drag ? 'border-[#8E83C9] bg-[#F1EFFA]' : 'border-[#8E83C9]/45 bg-[#F8F7FC] hover:bg-[#F1EFFA]/60 hover:border-[#8E83C9]'
          }`}
        >
          <div className="w-11 h-11 rounded-xl bg-white border border-[#E7E4F0] flex items-center justify-center mx-auto mb-3 text-[#8E83C9] shadow-2xs">
            <UploadIcon />
          </div>
          <p className="text-sm font-semibold text-[#30313A]">{dropText}</p>
          <p className="text-xs text-[#737486] mt-1">
            or <span className="text-[#8E83C9] font-semibold underline">browse files</span>
          </p>
          <p className="text-[11px] text-[#737486] mt-3">{hint}</p>
        </div>
      ) : (
        <div className="rounded-xl bg-[#F8F7FC] border border-[#E7E4F0] p-4 space-y-3">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-lg bg-[#F1EFFA] text-[#8E83C9] flex items-center justify-center font-bold text-xs shrink-0">
              {slot.format}
            </div>
            <div className="min-w-0 flex-1">
              <p className="text-sm font-semibold text-[#30313A] truncate" title={slot.name}>
                {slot.name}
              </p>
              <p className="text-xs text-[#737486] mt-0.5">{slot.detail}</p>
            </div>
          </div>
          {extra}
          <div className="pt-2 border-t border-[#E7E4F0] flex items-center justify-between gap-2">
            <span className="text-[11px] text-[#737486]">{footerLeft}</span>
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="text-xs font-medium text-[#737486] hover:text-[#8E83C9] underline cursor-pointer"
            >
              Replace file
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

export default function ThreeFileComparison() {
  const [file1, setFile1] = useState(null); // { name, size, format, rawRows, multiplier }
  const [file2, setFile2] = useState(null);
  const [pfms, setPfms] = useState(null); // { name, size, format, workbook, sheet }
  const [overrides, setOverrides] = useState({}); // labels the user typed; they win over auto-detected ones
  const [busy, setBusy] = useState('');
  const [error, setError] = useState('');
  const [search, setSearch] = useState('');
  const [filter, setFilter] = useState('all');

  const checkExt = (file, allowPdf = false) => {
    const ext = file.name.split('.').pop()?.toLowerCase();
    const allowed = allowPdf ? ['xls', 'xlsx', 'csv', 'pdf'] : ['xls', 'xlsx', 'csv'];
    if (!allowed.includes(ext)) {
      setError(
        allowPdf
          ? 'Unsupported file format. Please upload the PFMS report as .pdf, .xls, .xlsx, or .csv.'
          : 'Unsupported file format. Please upload an .xls, .xlsx, or .csv workbook.'
      );
      return null;
    }
    return ext;
  };

  const loadBems = async (file, which) => {
    const ext = checkExt(file);
    if (!ext) return;
    setError('');
    setBusy(`Reading ${file.name}…`);
    try {
      const sheetRows = await readExcelFileToRows(file);
      const multiplier = detectReportMultiplier(sheetRows);
      const rawRows = parseReport(sheetRows);
      if (rawRows.length === 0) {
        setError(`Could not find valid 4-digit Object Head codes in ${file.name}. Please verify the file.`);
        return;
      }
      const period = detectPeriod(sheetRows);
      const slot = { name: file.name, size: formatFileSize(file.size), format: ext.toUpperCase(), rawRows, multiplier, period };
      (which === 1 ? setFile1 : setFile2)(slot);
    } catch {
      setError(`Unable to read ${file.name}. Make sure it is not password-protected or corrupted.`);
    } finally {
      setBusy('');
    }
  };

  const loadPfms = async (file) => {
    const ext = checkExt(file, true);
    if (!ext) return;
    setError('');
    setBusy(ext === 'pdf' ? `Reading text from ${file.name}…` : `Scanning Grant 038 (MH 2016 / 4016) leaf nodes in ${file.name}…`);
    try {
      let workbook;
      if (ext === 'pdf') {
        workbook = await readPdfToWorkbook(file);
        if (workbook.textItemCount === 0) {
          setError('This PDF has no selectable text — it looks like a scanned image. Download the report from PFMS again as a text PDF, or export it to Excel.');
          return;
        }
      } else {
        workbook = await readComparisonWorkbook(file);
      }
      setPfms({
        name: file.name,
        size: formatFileSize(file.size),
        format: ext.toUpperCase(),
        workbook,
        sheet: workbook.isPdf || looksLikeConvertedPdf(workbook.sheetNames) ? 'ALL' : workbook.sheetNames[workbook.sheetNames.length - 1],
      });
    } catch (err) {
      if (err && err.name === 'PasswordException') setError('This PDF is password-protected. Remove the password and upload it again.');
      else if (ext === 'pdf') setError('Unable to read this PDF. Make sure it is the PFMS Classified Abstract downloaded as a text PDF.');
      else setError('Unable to read the PFMS Classified Abstract file. Please verify the workbook format.');
    } finally {
      setBusy('');
    }
  };

  const toggleUnit = (which) => {
    const setter = which === 1 ? setFile1 : setFile2;
    setter((prev) => (prev ? { ...prev, multiplier: prev.multiplier === 1000 ? 1 : 1000 } : prev));
  };

  const reset = () => {
    setFile1(null);
    setFile2(null);
    setPfms(null);
    setError('');
    setSearch('');
    setFilter('all');
    setOverrides({});
  };

  // ---- calculations (all derived from state, nothing shared with Feature 1) ----
  const summary1 = useMemo(() => (file1 ? buildCodeSummaryTable(file1.rawRows, []) : []), [file1]);
  const summary2 = useMemo(() => (file2 ? buildCodeSummaryTable(file2.rawRows, []) : []), [file2]);

  const derivedRows = useMemo(
    () => (file1 && file2 ? deriveMonthlyRows(summary1, summary2, file1.multiplier, file2.multiplier) : []),
    [file1, file2, summary1, summary2]
  );
  const warnings = useMemo(
    () => (file1 && file2 ? describeDerivation(derivedRows, file1.multiplier, file2.multiplier) : []),
    [file1, file2, derivedRows]
  );

  const pfmsParsed = useMemo(() => (pfms ? parsePfmsWorkbook(pfms.workbook, pfms.sheet) : null), [pfms]);
  const pfmsItems = useMemo(() => (pfmsParsed ? pfmsParsed.items : []), [pfmsParsed]);
  const totalsMatch = !!pfmsParsed && pfmsParsed.expectedTotal !== undefined && Math.abs(pfmsParsed.parsedTotal - pfmsParsed.expectedTotal) < 0.5;
  const totalsMismatch = !!pfmsParsed && pfmsParsed.expectedTotal !== undefined && !totalsMatch;

  // ---- labels: typed by user > detected from the files > neutral default ----
  const autoLabels = {
    file1: file1?.period ? periodLabel(file1.period) : null,
    file2: file2?.period ? periodLabel(file2.period) : null,
    derived:
      derivedMonthLabel(file1?.period, file2?.period) ||
      (pfmsParsed?.period ? periodLabel(pfmsParsed.period) : null),
  };
  const defaultLabels = { file1: 'File 1', file2: 'File 2', derived: 'Derived period' };
  const labels = {
    file1: overrides.file1 ?? autoLabels.file1 ?? defaultLabels.file1,
    file2: overrides.file2 ?? autoLabels.file2 ?? defaultLabels.file2,
    derived: overrides.derived ?? autoLabels.derived ?? defaultLabels.derived,
  };
  const extraWarnings = [];
  if (file1 && file2 && file1.name === file2.name) {
    extraWarnings.push({ level: 'warn', text: 'File 1 and File 2 have the same name. Make sure you uploaded two different reports.' });
  }
  if (file1?.period && file2?.period && endMonthKey(file1.period) <= endMonthKey(file2.period)) {
    extraWarnings.push({
      level: 'warn',
      text: `File 1 (${periodLabel(file1.period)}) should cover a later period than File 2 (${periodLabel(file2.period)}). The files may be swapped.`,
    });
  }
  if (file1?.period && pfmsParsed?.period && endMonthKey(file1.period) !== endMonthKey(pfmsParsed.period)) {
    extraWarnings.push({
      level: 'warn',
      text: `The PFMS report covers ${periodLabel(pfmsParsed.period)}, but File 1 ends ${periodLabel({ kind: 'end', end: file1.period.end }).replace('up to ', '')}. Check you uploaded the matching month.`,
    });
  }
  if (pfmsParsed?.figuresIn && !/^actuals?$/i.test(pfmsParsed.figuresIn)) {
    extraWarnings.push({
      level: 'warn',
      text: `PFMS figures are labelled “${pfmsParsed.figuresIn}”, but TallyTrace reads them as exact ₹.`,
    });
  }
  if (pfms?.workbook?.isPdf && pfms.workbook.stats.skippedLeafRows > 0) {
    extraWarnings.push({
      level: 'warn',
      text: `${pfms.workbook.stats.skippedLeafRows} account row(s) in the PDF could not be read. Check the totals check under File 3 before relying on the diff.`,
    });
  }
  const allWarnings = [...extraWarnings, ...warnings];

  const final = useMemo(() => {
    if (!pfms || derivedRows.length === 0) return null;
    return finalizeComparison(runStage2CrossCheck(derivedRows, pfmsItems, 1), derivedRows);
  }, [pfms, pfmsItems, derivedRows]);

  const step = !file1 ? 1 : !file2 ? 2 : !pfms ? 3 : 4;

  const q = search.trim().toLowerCase();
  const derivedVisible = derivedRows.filter(
    (r) => !q || r.code.includes(q) || r.head.toLowerCase().includes(q)
  );
  const finalVisible = (final?.rows || []).filter((r) => {
    if (q && !(r.code.includes(q) || r.head.toLowerCase().includes(q))) return false;
    if (filter === 'attention') return ['MISMATCH', 'MISSING_IN_PFMS', 'MISSING_IN_BEMS'].includes(r.status);
    if (filter === 'match') return r.status === 'MATCH';
    if (filter === 'nil') return r.status === 'NIL_IN_BOTH';
    return true;
  });
  const attentionCount = final ? final.counts.MISMATCH + final.counts.MISSING_IN_PFMS + final.counts.MISSING_IN_BEMS : 0;

  const derivedTotals = {
    cumulative: derivedRows.reduce((s, r) => s + r.cumulative, 0),
    prior: derivedRows.reduce((s, r) => s + r.prior, 0),
    difference: derivedRows.reduce((s, r) => s + r.difference, 0),
  };

  const unitButton = (which, slot) => (
    <button
      type="button"
      onClick={() => toggleUnit(which)}
      className="px-2.5 py-1 rounded-lg bg-[#F1EFFA] text-[#8E83C9] text-[11px] font-semibold hover:bg-[#8E83C9] hover:text-white transition cursor-pointer"
      title="Click to switch unit scale"
    >
      Unit: {slot.multiplier === 1000 ? '×1,000 (Thousands)' : '×1 (Exact ₹)'}
    </button>
  );

  const stepLabels = [
    'Upload File 1 (BEMS)',
    'Upload File 2 (BEMS)',
    'Upload File 3 (PFMS)',
    'Review & Export',
  ];

  const chip = (key, text, count) => (
    <button
      key={key}
      type="button"
      onClick={() => setFilter(key)}
      className={`mt-0! px-3! py-1! rounded-full! text-xs! font-semibold! cursor-pointer ${
        filter === key ? 'bg-[#8E83C9]! text-white!' : 'bg-white! text-[#737486]! border! border-[#E7E4F0]!'
      }`}
    >
      {text} {count}
    </button>
  );

  return (
    <>
      <div className="text-center max-w-2xl mx-auto mb-8">
        <h1 className="text-3xl sm:text-4xl font-bold tracking-tight text-[#30313A]">
          {final ? 'Your three-file comparison is ready!' : 'Work out one period from two cumulative reports.'}
        </h1>
        <p className="mt-2.5 text-sm sm:text-base text-[#737486] leading-relaxed">
          Subtract the earlier cumulative BEMS report from the later one to get the period in between, then check it against the PFMS Classified Abstract.
        </p>
      </div>

      {/* Stepper */}
      <div className="max-w-3xl mx-auto mb-9">
        <div className="flex items-center justify-between">
          {stepLabels.map((label, idx) => {
            const n = idx + 1;
            const isDone = step > n;
            const isCurrent = step === n;
            return (
              <React.Fragment key={n}>
                <div className="flex items-center gap-2.5">
                  <div
                    className={`w-7 h-7 rounded-full flex items-center justify-center text-xs font-bold transition ${
                      isDone ? 'bg-[#38865B] text-white' : isCurrent ? 'bg-[#8E83C9] text-white ring-4 ring-[#F1EFFA]' : 'bg-white border border-[#E7E4F0] text-[#737486]'
                    }`}
                  >
                    {isDone ? '✓' : n}
                  </div>
                  <span className={`hidden sm:inline text-xs sm:text-sm font-medium ${isCurrent ? 'text-[#30313A] font-semibold' : isDone ? 'text-[#38865B]' : 'text-[#737486]'}`}>
                    {label}
                  </span>
                </div>
                {idx < stepLabels.length - 1 && (
                  <div className={`flex-1 h-0.5 mx-3 sm:mx-4 rounded ${step > n ? 'bg-[#8E83C9]' : 'bg-[#E7E4F0]'}`} />
                )}
              </React.Fragment>
            );
          })}
        </div>
      </div>

      {error && (
        <div className="max-w-4xl mx-auto mb-6 rounded-2xl bg-[#C65C65]/10 border border-[#C65C65]/30 px-5 py-4 flex items-center justify-between gap-4 text-sm text-[#C65C65]">
          <span>{error}</span>
          <button type="button" onClick={() => setError('')} className="text-xs font-semibold underline cursor-pointer">
            Dismiss
          </button>
        </div>
      )}

      {busy && (
        <div className="max-w-xl mx-auto mb-6 bg-white rounded-2xl border border-[#E7E4F0] p-5 text-center text-xs text-[#737486]">{busy}</div>
      )}

      {/* Period labels */}
      <div className="bg-white rounded-2xl border border-[#E7E4F0] px-6 py-4 mb-4 flex flex-wrap items-center gap-x-6 gap-y-3 text-xs text-[#737486]">
        <span className="font-semibold text-[#30313A]">Period labels <span className="font-normal">(auto-filled from the files when possible — edit anytime)</span></span>
        {[
          ['file1', 'File 1 (later report)'],
          ['file2', 'File 2 (earlier report)'],
          ['derived', 'Period being derived'],
        ].map(([key, text]) => (
          <label key={key} className="flex items-center gap-2">
            {text}
            <input
              value={labels[key]}
              onChange={(e) => setOverrides((prev) => ({ ...prev, [key]: e.target.value }))}
              className="w-28 rounded-lg border border-[#E7E4F0] bg-[#F8F7FC] px-2.5 py-1 text-xs text-[#30313A]"
            />
          </label>
        ))}
      </div>

      {/* Upload deck */}
      <div className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden mb-8">
        <div className="grid grid-cols-1 lg:grid-cols-3 divide-y lg:divide-y-0 lg:divide-x divide-[#E7E4F0]">
          <UploadCard
            step={1}
            title={`File 1 · BEMS · ${labels.file1}`}
            readyLabel="Validated"
            dropText="Drop the later cumulative BEMS file"
            hint="Supports .xls, .xlsx, .csv"
            active={step === 1}
            onFile={(f) => loadBems(f, 1)}
            slot={file1 && { ...file1, detail: `${file1.size} · ${summary1.length} unique codes (${file1.rawRows.length} lines)` }}
            extra={file1 && unitButton(1, file1)}
            footerLeft="Net/progressive expenditure"
          />
          <UploadCard
            step={2}
            title={`File 2 · BEMS · ${labels.file2}`}
            readyLabel="Validated"
            dropText="Drop the earlier cumulative BEMS file"
            hint="Supports .xls, .xlsx, .csv"
            active={step === 2}
            onFile={(f) => loadBems(f, 2)}
            slot={file2 && { ...file2, detail: `${file2.size} · ${summary2.length} unique codes (${file2.rawRows.length} lines)` }}
            extra={file2 && unitButton(2, file2)}
            footerLeft="Net/progressive expenditure"
          />
          <UploadCard
            step={3}
            title={`File 3 · PFMS · ${labels.derived}`}
            readyLabel="Grant 038 Ready"
            dropText="Drop the PFMS RptSancDig file (PDF or Excel)"
            hint="PDF, .xls or .xlsx · Filters Grant 038 (MH 2016 & 4016) automatically"
            accept=".xls,.xlsx,.csv,.pdf"
            active={step === 3}
            onFile={loadPfms}
            slot={pfms && { ...pfms, detail: `${pfms.size} · ${pfms.workbook.isPdf ? `${pfms.workbook.sheetNames.length} pages` : pfms.sheet === 'ALL' ? `All ${pfms.workbook.sheetNames.length} tables` : `Sheet: ${pfms.sheet}`} · ${pfmsItems.length} codes found${pfmsParsed?.period ? ` · ${periodLabel(pfmsParsed.period)}` : ''}` }}
            extra={
              pfms && (
                <div className="space-y-2">
                  {pfms.workbook.sheetNames.length > 1 && !pfms.workbook.isPdf && (
                    <div className="flex flex-wrap gap-1.5">
                      {['ALL', ...pfms.workbook.sheetNames].map((name) => (
                        <button
                          key={name}
                          type="button"
                          onClick={() => setPfms((prev) => ({ ...prev, sheet: name }))}
                          className={`mt-0! px-2.5! py-1! rounded-md! text-[11px]! font-medium! cursor-pointer ${
                            pfms.sheet === name ? 'bg-[#8E83C9]! text-white!' : 'bg-white! border! border-[#E7E4F0]! text-[#737486]!'
                          }`}
                        >
                          {name === 'ALL' ? 'All sheets' : name}
                        </button>
                      ))}
                    </div>
                  )}
                  {pfmsParsed && pfmsParsed.expectedTotal !== undefined && (
                    <p className={`text-[11px] rounded-md px-2 py-1 ${totalsMatch ? 'bg-[#38865B]/10 text-[#38865B]' : 'bg-[#C65C65]/10 text-[#C65C65]'}`}>
                      {totalsMatch
                        ? `✓ Parsed ₹ ${formatINR(pfmsParsed.parsedTotal)} = PFMS ${pfmsParsed.expectedSource}`
                        : `Parsed ₹ ${formatINR(pfmsParsed.parsedTotal)} but PFMS ${pfmsParsed.expectedSource} is ₹ ${formatINR(pfmsParsed.expectedTotal)} — ${pfms.workbook.isPdf ? 'the PDF may not have been read correctly' : 'check the sheet selection'}`}
                    </p>
                  )}
                  {pfms.workbook.isPdf && (
                    <details className="text-[11px] text-[#737486]" open={pfmsItems.length === 0 || totalsMismatch}>
                      <summary className="cursor-pointer font-medium">What the app read from the PDF</summary>
                      <p className="mt-1">
                        {pfms.workbook.stats.leafRows} account rows read
                        {pfms.workbook.stats.skippedLeafRows > 0 ? `, ${pfms.workbook.stats.skippedLeafRows} could not be read` : ''}.
                      </p>
                      <pre className="mt-1 max-h-32 overflow-auto rounded-md bg-white border border-[#E7E4F0] p-2 whitespace-pre-wrap">
                        {pfms.workbook.preview.join('\n')}
                      </pre>
                    </details>
                  )}
                </div>
              )
            }
            footerLeft="Same PFMS rules as Work Summary"
          />
        </div>
        <div className="border-t border-[#E7E4F0] px-6 py-3 flex items-center justify-between gap-3 text-xs text-[#737486]">
          <span>🔒 100% local browser processing. Nothing is uploaded to a server.</span>
          {(file1 || file2 || pfms) && (
            <button type="button" onClick={reset} className="mt-0! text-xs! font-medium! underline cursor-pointer">
              Start over
            </button>
          )}
        </div>
      </div>

      {pfms && pfmsItems.length === 0 && (
        <div className="mb-6 rounded-2xl bg-[#C65C65]/10 border border-[#C65C65]/30 px-5 py-4 text-sm text-[#C65C65]">
          {pfms.workbook.isPdf
            ? 'No Grant 038 (MH 2016 / 4016) account rows were found in this PDF. Open “What the app read from the PDF” below to see what was extracted.'
            : `No Grant 038 (MH 2016 / 4016) 15-digit rows were found in sheet “${pfms.sheet}”. Pick another sheet or check the file.`}
        </div>
      )}

      {allWarnings.length > 0 && (
        <div className="mb-6 space-y-2">
          {allWarnings.map((w, i) => (
            <div
              key={i}
              className={`rounded-xl px-4 py-3 text-xs border ${
                w.level === 'warn' ? 'bg-[#C65C65]/10 border-[#C65C65]/30 text-[#C65C65]' : 'bg-[#F1EFFA] border-[#E7E4F0] text-[#737486]'
              }`}
            >
              {w.text}
            </div>
          ))}
        </div>
      )}

      {/* Sheet 1 */}
      {derivedRows.length > 0 && (
        <section className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden mb-8">
          <div className="p-6 flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-lg font-bold text-[#30313A]">Sheet 1: {labels.derived} (File 1 − File 2)</h2>
              <p className="text-xs text-[#737486] mt-1">
                File 1 ({labels.file1}) minus File 2 ({labels.file2}), per budget code, in exact ₹. {derivedRows.length} codes.
              </p>
            </div>
            <div className="flex items-center gap-3">
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search code or head…"
                className="rounded-xl border border-[#E7E4F0] bg-[#F8F7FC] px-4 py-2 text-sm text-[#30313A]"
              />
              <button
                type="button"
                onClick={() => exportThreeFileToExcel({ derivedRows, labels, mode: 'sheet1', fileName: `TallyTrace_${safeName(labels.derived)}_Sheet1.xlsx` })}
                className="mt-0! cursor-pointer"
              >
                Export Sheet 1 (.XLSX)
              </button>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-sm">
              <thead>
                <tr className="border-b border-[#E7E4F0] text-[#737486] text-xs font-semibold uppercase tracking-wider bg-white">
                  <th className="py-3.5 px-6">Code</th>
                  <th className="py-3.5 px-4">Budget Head</th>
                  <th className="py-3.5 px-4 text-right">{labels.file1}</th>
                  <th className="py-3.5 px-4 text-right">{labels.file2}</th>
                  <th className="py-3.5 px-6 text-right">{labels.derived}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E7E4F0]/70">
                {derivedVisible.map((r, idx) => (
                  <tr key={r.code} className={idx % 2 === 1 ? 'bg-[#F8F7FC]/60' : 'bg-white'}>
                    <td className="py-3 px-6 font-mono font-semibold text-[#8E83C9]">{r.code}</td>
                    <td className="py-3 px-4 font-medium text-[#30313A]">
                      {r.head}
                      {NOTE_LABELS[r.note] && (
                        <span
                          className={`ml-2 px-2 py-0.5 rounded-full text-[10px] font-semibold ${
                            r.note === 'ONLY_IN_FILE2' ? 'bg-[#C65C65]/15 text-[#C65C65]' : 'bg-[#F1EFFA] text-[#8E83C9]'
                          }`}
                        >
                          {NOTE_LABELS[r.note]}
                        </span>
                      )}
                    </td>
                    <td className="py-3 px-4 text-right font-mono text-[#30313A]">₹ {formatINR(r.cumulative)}</td>
                    <td className="py-3 px-4 text-right font-mono text-[#30313A]">₹ {formatINR(r.prior)}</td>
                    <td className="py-3 px-6 text-right font-mono font-semibold text-[#30313A]">₹ {formatINR(r.difference)}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-[#E7E4F0] bg-[#F1EFFA]/60 font-bold text-[#30313A]">
                  <td className="py-4 px-6" colSpan={2}>Total</td>
                  <td className="py-4 px-4 text-right font-mono">₹ {formatINR(derivedTotals.cumulative)}</td>
                  <td className="py-4 px-4 text-right font-mono">₹ {formatINR(derivedTotals.prior)}</td>
                  <td className="py-4 px-6 text-right font-mono">₹ {formatINR(derivedTotals.difference)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      )}

      {/* Final comparison */}
      {final && (
        <section className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden mb-8">
          <div className="p-6">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-bold text-[#30313A]">Final comparison: {labels.derived} vs PFMS</h2>
                <p className="text-xs text-[#737486] mt-1">Diff = derived {labels.derived} − PFMS {labels.derived}, per code, in exact ₹.</p>
              </div>
              <button
                type="button"
                onClick={() =>
                  exportThreeFileToExcel({ derivedRows, finalRows: final.rows, labels, mode: 'final', fileName: `TallyTrace_${safeName(labels.derived)}_Final_Comparison.xlsx` })
                }
                className="mt-0! cursor-pointer"
              >
                Export Final Comparison (.XLSX)
              </button>
            </div>
            <div className="flex flex-wrap gap-2 mt-4">
              {chip('all', 'All', final.rows.length)}
              {chip('attention', 'Needs attention', attentionCount)}
              {chip('match', 'Match', final.counts.MATCH)}
              {chip('nil', 'Nil in both', final.counts.NIL_IN_BOTH)}
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-sm">
              <thead>
                <tr className="border-b border-[#E7E4F0] text-[#737486] text-xs font-semibold uppercase tracking-wider bg-white">
                  <th className="py-3.5 px-6">Head</th>
                  <th className="py-3.5 px-4 text-right">BEMS {labels.derived} (derived)</th>
                  <th className="py-3.5 px-4 text-right">PFMS {labels.derived}</th>
                  <th className="py-3.5 px-4 text-right">Diff.</th>
                  <th className="py-3.5 px-6">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E7E4F0]/70">
                {finalVisible.length === 0 && (
                  <tr>
                    <td colSpan={5} className="py-12 text-center text-sm text-[#737486]">No rows in this view.</td>
                  </tr>
                )}
                {finalVisible.map((r, idx) => {
                  const bad = ['MISMATCH', 'MISSING_IN_PFMS', 'MISSING_IN_BEMS'].includes(r.status);
                  return (
                    <tr key={`${r.code}-${idx}`} className={bad ? 'bg-[#C65C65]/[0.06]' : idx % 2 === 1 ? 'bg-[#F8F7FC]/60' : 'bg-white'}>
                      <td className="py-3.5 px-6">
                        <div className={`font-semibold ${bad ? 'text-[#C65C65]' : 'text-[#30313A]'}`}>{r.head}</div>
                        <div className="text-[11px] text-[#737486] font-mono">
                          Object Code: {r.code}
                          {NOTE_LABELS[r.note] ? ` · ${NOTE_LABELS[r.note]}` : ''}
                        </div>
                      </td>
                      <td className="py-3.5 px-4 text-right font-mono text-[#30313A]">{formatINR(r.bemsExpenditure)}</td>
                      <td className="py-3.5 px-4 text-right font-mono text-[#30313A]">{formatINR(r.pfmsExpenditure)}</td>
                      <td className={`py-3.5 px-4 text-right font-mono font-bold ${bad ? 'text-[#C65C65]' : 'text-[#38865B]'}`}>{formatINR(r.diff)}</td>
                      <td className="py-3.5 px-6">
                        <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold uppercase ${STATUS_STYLES[r.status]}`}>
                          {STATUS_LABELS[r.status]}
                        </span>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-[#E7E4F0] bg-[#F1EFFA]/60 font-bold text-[#30313A]">
                  <td className="py-4 px-6">Total</td>
                  <td className="py-4 px-4 text-right font-mono">{formatINR(final.totals.totalBems)}</td>
                  <td className="py-4 px-4 text-right font-mono">{formatINR(final.totals.totalPfms)}</td>
                  <td className="py-4 px-4 text-right font-mono">{formatINR(final.totals.totalDiff)}</td>
                  <td className="py-4 px-6" />
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      )}
    </>
  );
}