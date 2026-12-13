import React, { useState, useMemo, useRef } from 'react';
import ResultsTable from './components/ResultsTable';
import { DEFAULT_PRIORITY_CODES } from './config/priorityCodes';
import { readExcelFileToRows, parseReport, detectReportMultiplier } from './parser';
import { buildCodeSummaryTable, calculateGrandTotals } from './tables';
import { readComparisonWorkbook, parseComparisonSheet, runStage2CrossCheck } from './crosscheck';
import { exportStage1ToExcel, exportStage2ToExcel } from './exportXLS';
import ThreeFileComparison from './components/ThreeFileComparison';

export default function App() {
  // Which feature is on screen: 'summary' (Work Summary, original) or 'compare' (Three-File Comparison)
  const [mode, setMode] = useState('summary');

  // Stage 1 (BEMS) State
  const [bemsFile, setBemsFile] = useState(null);
  const [rawRows, setRawRows] = useState([]);
  const [reportMultiplier, setReportMultiplier] = useState(1000);
  const [priorityCodes, setPriorityCodes] = useState(DEFAULT_PRIORITY_CODES || ['0001', '0006', '0007', '0008', '0011', '0013']);
  const [showOnlyPriority, setShowOnlyPriority] = useState(false);
  const [priorityInputVal, setPriorityInputVal] = useState('');

  // Stage 2 (PFMS / RptSancDig) State
  const [pfmsFile, setPfmsFile] = useState(null);
  const [compWorkbook, setCompWorkbook] = useState(null);
  const [selectedCompSheet, setSelectedCompSheet] = useState('');

  // UI & Workflow State
  const [isProcessing, setIsProcessing] = useState(false);
  const [processingMessage, setProcessingMessage] = useState('');
  const [reconciliationReady, setReconciliationReady] = useState(false);
  const [dragActiveBems, setDragActiveBems] = useState(false);
  const [dragActivePfms, setDragActivePfms] = useState(false);
  const [error, setError] = useState('');

  const bemsInputRef = useRef(null);
  const pfmsInputRef = useRef(null);

  const formatFileSize = (bytes) => {
    if (!bytes) return '0 KB';
    const kb = bytes / 1024;
    return kb < 1024 ? `${kb.toFixed(1)} KB` : `${(kb / 1024).toFixed(2)} MB`;
  };

  const formatINR = (val, decimals = 0) =>
    new Intl.NumberFormat('en-IN', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    }).format(val || 0);

  // Process Stage 1 BEMS File
  const processBemsFile = async (file) => {
    if (!file) return;
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (!['xls', 'xlsx', 'csv'].includes(ext)) {
      setError('Unsupported file format. Please upload an .xls, .xlsx, or .csv workbook.');
      return;
    }

    setError('');
    setIsProcessing(true);
    setProcessingMessage(`Extracting 4-digit Object Heads & Strict Totals from ${file.name}...`);

    try {
      const sheetRows = await readExcelFileToRows(file);
      const detectedMult = detectReportMultiplier(sheetRows);
      setReportMultiplier(detectedMult);

      const parsed = parseReport(sheetRows);
      if (parsed.length === 0) {
        setError('Could not locate valid 4-digit Object Head codes in this workbook. Please verify the file.');
        setBemsFile(null);
        setRawRows([]);
      } else {
        setBemsFile({
          name: file.name,
          size: formatFileSize(file.size),
          format: ext.toUpperCase(),
        });
        setRawRows(parsed);
        // If PFMS was already uploaded, keep reconciliation live
      }
    } catch (err) {
      setError('Unable to read the BEMS workbook. Please make sure the file is not password-protected or corrupted.');
    } finally {
      setIsProcessing(false);
      setProcessingMessage('');
    }
  };

  // Process Stage 2 PFMS File
  const processPfmsFile = async (file) => {
    if (!file) return;
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (!['xls', 'xlsx', 'csv'].includes(ext)) {
      setError('Unsupported file format. Please upload an .xls, .xlsx, or .csv workbook.');
      return;
    }

    setError('');
    setIsProcessing(true);
    setProcessingMessage(`Scanning Grant 038 (MH 2016 / 4016) 15-digit leaf nodes in ${file.name}...`);

    try {
      const wbData = await readComparisonWorkbook(file);
      const defaultSheet = wbData.sheetNames[wbData.sheetNames.length - 1];
      setCompWorkbook(wbData);
      setSelectedCompSheet(defaultSheet);
      setPfmsFile({
        name: file.name,
        size: formatFileSize(file.size),
        format: ext.toUpperCase(),
      });
    } catch (err) {
      setError('Unable to read the PFMS Classified Abstract file. Please verify the workbook format.');
    } finally {
      setIsProcessing(false);
      setProcessingMessage('');
    }
  };

  const handleRunAudit = () => {
    if (!bemsFile || !pfmsFile) return;
    setIsProcessing(true);
    setProcessingMessage('Cross-checking BEMS Progressive Expenditure against PFMS Grant 038 leaf nodes...');
    setTimeout(() => {
      setIsProcessing(false);
      setProcessingMessage('');
      setReconciliationReady(true);
    }, 350);
  };

  const handleResetAll = () => {
    setBemsFile(null);
    setRawRows([]);
    setPfmsFile(null);
    setCompWorkbook(null);
    setSelectedCompSheet('');
    setReconciliationReady(false);
    setError('');
    if (bemsInputRef.current) bemsInputRef.current.value = '';
    if (pfmsInputRef.current) pfmsInputRef.current.value = '';
  };

  const handleAddPriority = (e) => {
    e.preventDefault();
    const cleaned = priorityInputVal.trim();
    if (!/^\d{1,4}$/.test(cleaned)) return;
    const padded = cleaned.padStart(4, '0');
    if (padded === '0070') return; // Deduct recoveries excluded
    if (!priorityCodes.includes(padded)) {
      setPriorityCodes((prev) => [...prev, padded]);
    }
    setPriorityInputVal('');
  };

  const handleRemovePriority = (code) => {
    setPriorityCodes((prev) => prev.filter((c) => c !== code));
  };

  // Stage 1 Memoized Calculations
  const allSummaryRows = useMemo(
    () => buildCodeSummaryTable(rawRows, priorityCodes),
    [rawRows, priorityCodes]
  );

  const displayedStage1Rows = useMemo(
    () => (showOnlyPriority ? allSummaryRows.filter((r) => r.isPriority) : allSummaryRows),
    [allSummaryRows, showOnlyPriority]
  );

  const stage1Totals = useMemo(
    () => calculateGrandTotals(allSummaryRows),
    [allSummaryRows]
  );

  // Stage 2 Memoized Cross-Check
  const stage2Result = useMemo(() => {
    if (!compWorkbook || !selectedCompSheet || allSummaryRows.length === 0) {
      return { rows: [], totals: { totalBems: 0, totalPfms: 0, totalDiff: 0 } };
    }
    const sheetRows = compWorkbook.sheetsMap[selectedCompSheet] || [];
    const parsedPfmsItems = parseComparisonSheet(sheetRows);
    return runStage2CrossCheck(allSummaryRows, parsedPfmsItems, reportMultiplier);
  }, [compWorkbook, selectedCompSheet, allSummaryRows, reportMultiplier]);

  const currentStepNumber = reconciliationReady ? 3 : bemsFile ? 2 : 1;

  return (
    <div
      className="min-h-screen bg-[#F8F7FC] text-[#30313A] flex flex-col justify-between"
      style={{ fontFamily: "'Inter', 'DM Sans', system-ui, sans-serif" }}
    >
      {/* Hidden File Inputs */}
      <input
        ref={bemsInputRef}
        type="file"
        accept=".xls,.xlsx,.csv"
        onChange={(e) => e.target.files?.[0] && processBemsFile(e.target.files[0])}
        className="hidden"
      />
      <input
        ref={pfmsInputRef}
        type="file"
        accept=".xls,.xlsx,.csv"
        onChange={(e) => e.target.files?.[0] && processPfmsFile(e.target.files[0])}
        className="hidden"
      />

      {/* Top Navigation Bar */}
      <header className="bg-white border-b border-[#E7E4F0] sticky top-0 z-20">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between">
          <div
            onClick={handleResetAll}
            className="flex items-center gap-3 cursor-pointer group"
          >
            <div className="w-9 h-9 rounded-xl bg-[#F1EFFA] border border-[#8E83C9]/30 flex items-center justify-center text-[#8E83C9] font-bold text-sm shadow-2xs group-hover:bg-[#8E83C9] group-hover:text-white transition">
              TT
            </div>
            <div>
              <span className="font-semibold text-base tracking-tight text-[#30313A] block leading-none">
                TallyTrace
              </span>
              <span className="text-[11px] text-[#737486] font-medium">
                Officer Audit & Reconciliation Utility
              </span>
            </div>
          </div>

          <nav className="hidden md:flex items-center gap-7 text-sm font-medium text-[#737486]">
            <button
              type="button"
              onClick={() => setReconciliationReady(false)}
              className={`cursor-pointer transition ${
                !reconciliationReady ? 'text-[#8E83C9] font-semibold' : 'hover:text-[#30313A]'
              }`}
            >
              Workspace
            </button>
            <a href="#workflow-steps" className="hover:text-[#30313A] transition">
              How it works
            </a>
            <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-[#F1EFFA] text-[#8E83C9] text-xs font-semibold">
              Grant 038 · MH 2016 / 4016
            </span>
          </nav>

          <div className="flex items-center gap-2.5">
            <div className="flex items-center gap-1.5 rounded-xl border border-[#E7E4F0] bg-[#F8F7FC] p-1">
              {[
                ['summary', 'Work Summary'],
                ['compare', 'Three-File Comparison'],
              ].map(([key, label]) => (
                <button
                  key={key}
                  type="button"
                  onClick={() => setMode(key)}
                  className={`mt-0! px-3! py-1.5! rounded-lg! text-xs! font-semibold! cursor-pointer transition ${
                    mode === key ? 'bg-[#8E83C9]! text-white!' : 'bg-transparent! text-[#737486]! hover:text-[#30313A]!'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
            {mode === 'summary' && bemsFile && (
              <button
                type="button"
                onClick={handleResetAll}
                className="px-3.5 py-2 rounded-xl border border-[#E7E4F0] bg-white text-xs font-medium text-[#737486] hover:text-[#30313A] hover:border-[#8E83C9] transition cursor-pointer"
              >
                New Workbook
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Content Container */}
      <main className={`max-w-6xl w-full mx-auto px-4 sm:px-6 pt-10 pb-20 flex-1 ${mode === 'summary' ? '' : 'hidden'}`}>
        {/* Hero Heading */}
        <div className="text-center max-w-2xl mx-auto mb-8">
          <h1 className="text-3xl sm:text-4xl font-bold tracking-tight text-[#30313A]">
            {reconciliationReady
              ? 'Your reconciliation report is ready!'
              : 'Make spreadsheet processing simpler.'}
          </h1>
          <p className="mt-2.5 text-sm sm:text-base text-[#737486] leading-relaxed">
            {reconciliationReady
              ? `Verified ${stage2Result.rows.length} budget heads between BEMS Progressive Expenditure and PFMS Classified Abstract.`
              : 'Upload your BEMS and PFMS Excel workbooks to sum 4-digit Object Heads, verify totals, and export your Difference sheet.'}
          </p>
        </div>

        {/* 3-Step Numbered Workflow Bar */}
        <div id="workflow-steps" className="max-w-2xl mx-auto mb-9">
          <div className="flex items-center justify-between">
            {[
              { step: 1, label: 'Upload BEMS (Stage 1)' },
              { step: 2, label: 'Upload PFMS (Stage 2)' },
              { step: 3, label: 'Review & Export Diff' },
            ].map((item, idx) => {
              const isDone = currentStepNumber > item.step;
              const isCurrent = currentStepNumber === item.step;
              return (
                <React.Fragment key={item.step}>
                  <div className="flex items-center gap-2.5">
                    <div
                      className={`w-7 h-7 rounded-full flex items-center justify-center text-xs font-bold transition ${
                        isDone
                          ? 'bg-[#38865B] text-white'
                          : isCurrent
                          ? 'bg-[#8E83C9] text-white ring-4 ring-[#F1EFFA]'
                          : 'bg-white border border-[#E7E4F0] text-[#737486]'
                      }`}
                    >
                      {isDone ? '✓' : item.step}
                    </div>
                    <span
                      className={`text-xs sm:text-sm font-medium ${
                        isCurrent
                          ? 'text-[#30313A] font-semibold'
                          : isDone
                          ? 'text-[#38865B]'
                          : 'text-[#737486]'
                      }`}
                    >
                      {item.label}
                    </span>
                  </div>
                  {idx < 2 && (
                    <div
                      className={`flex-1 h-0.5 mx-3 sm:mx-5 rounded ${
                        currentStepNumber > item.step ? 'bg-[#8E83C9]' : 'bg-[#E7E4F0]'
                      }`}
                    />
                  )}
                </React.Fragment>
              );
            })}
          </div>
        </div>

        {/* User-Friendly Error Banner */}
        {error && (
          <div className="max-w-4xl mx-auto mb-6 rounded-2xl bg-[#C65C65]/10 border border-[#C65C65]/30 px-5 py-4 flex items-center justify-between gap-4 text-sm text-[#C65C65]">
            <div className="flex items-center gap-3">
              <svg className="w-5 h-5 shrink-0" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M12 8v4m0 4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
              </svg>
              <span>{error}</span>
            </div>
            <button
              type="button"
              onClick={() => setError('')}
              className="text-xs font-semibold underline cursor-pointer"
            >
              Dismiss
            </button>
          </div>
        )}

        {/* Dedicated Processing Overlay Card */}
        {isProcessing && (
          <div className="max-w-xl mx-auto my-10 bg-white rounded-2xl border border-[#E7E4F0] p-8 text-center shadow-xs">
            <div className="w-12 h-12 rounded-2xl bg-[#F1EFFA] text-[#8E83C9] flex items-center justify-center mx-auto mb-4">
              <svg className="animate-spin h-6 w-6" fill="none" viewBox="0 0 24 24">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z" />
              </svg>
            </div>
            <h3 className="text-base font-semibold text-[#30313A]">Processing Workbook...</h3>
            <p className="text-xs text-[#737486] mt-1.5">{processingMessage}</p>
          </div>
        )}

        {/* ZAMZAR-STYLE 3-COLUMN CONVERSION DECK */}
        {!isProcessing && (
          <div className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden mb-10">
            <div className="grid grid-cols-1 lg:grid-cols-3 divide-y lg:divide-y-0 lg:divide-x divide-[#E7E4F0]">
              
              {/* COLUMN 1: Stage 1 BEMS Report Upload */}
              <div className={`p-6 sm:p-7 ${!bemsFile ? 'bg-[#F1EFFA]/40' : 'bg-white'}`}>
                <div className="flex items-center justify-between mb-4">
                  <span className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-[#8E83C9]">
                    <span className="w-5 h-5 rounded-full bg-[#8E83C9] text-white inline-flex items-center justify-center text-[11px]">
                      1
                    </span>
                    Stage 1 · BEMS Report
                  </span>
                  {bemsFile && (
                    <span className="text-[11px] font-semibold text-[#38865B] bg-[#38865B]/10 px-2.5 py-0.5 rounded-full">
                      ✓ Validated
                    </span>
                  )}
                </div>

                {!bemsFile ? (
                  <div
                    onDragOver={(e) => {
                      e.preventDefault();
                      setDragActiveBems(true);
                    }}
                    onDragLeave={() => setDragActiveBems(false)}
                    onDrop={(e) => {
                      e.preventDefault();
                      setDragActiveBems(false);
                      if (e.dataTransfer.files?.[0]) processBemsFile(e.dataTransfer.files[0]);
                    }}
                    onClick={() => bemsInputRef.current?.click()}
                    className={`cursor-pointer rounded-xl border-2 border-dashed p-6 text-center transition ${
                      dragActiveBems
                        ? 'border-[#8E83C9] bg-[#F1EFFA]'
                        : 'border-[#8E83C9]/45 bg-[#F8F7FC] hover:bg-[#F1EFFA]/60 hover:border-[#8E83C9]'
                    }`}
                  >
                    <div className="w-11 h-11 rounded-xl bg-white border border-[#E7E4F0] flex items-center justify-center mx-auto mb-3 text-[#8E83C9] shadow-2xs">
                      <svg className="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="1.75" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
                      </svg>
                    </div>
                    <p className="text-sm font-semibold text-[#30313A]">
                      Drop your BEMS Excel file here
                    </p>
                    <p className="text-xs text-[#737486] mt-1">
                      or <span className="text-[#8E83C9] font-semibold underline">browse files</span>
                    </p>
                    <p className="text-[11px] text-[#737486] mt-3">
                      Supports .xls, .xlsx, .csv (e.g. SI_Certification_Report)
                    </p>
                  </div>
                ) : (
                  <div className="rounded-xl bg-[#F8F7FC] border border-[#E7E4F0] p-4 space-y-3">
                    <div className="flex items-start gap-3">
                      <div className="w-10 h-10 rounded-lg bg-[#F1EFFA] text-[#8E83C9] flex items-center justify-center font-bold text-xs shrink-0">
                        {bemsFile.format}
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-semibold text-[#30313A] truncate" title={bemsFile.name}>
                          {bemsFile.name}
                        </p>
                        <p className="text-xs text-[#737486] mt-0.5">
                          {bemsFile.size} · {allSummaryRows.length} unique codes ({rawRows.length} lines)
                        </p>
                      </div>
                    </div>

                    <div className="pt-2 border-t border-[#E7E4F0] flex items-center justify-between gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          setReportMultiplier((prev) => (prev === 1000 ? 1 : 1000))
                        }
                        className="px-2.5 py-1 rounded-lg bg-[#F1EFFA] text-[#8E83C9] text-[11px] font-semibold hover:bg-[#8E83C9] hover:text-white transition cursor-pointer"
                        title="Click to switch unit scale"
                      >
                        Unit: {reportMultiplier === 1000 ? '×1,000 (Thousands)' : '×1 (Exact ₹)'}
                      </button>

                      <button
                        type="button"
                        onClick={() => bemsInputRef.current?.click()}
                        className="text-xs font-medium text-[#737486] hover:text-[#8E83C9] underline cursor-pointer"
                      >
                        Replace file
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* COLUMN 2: Stage 2 PFMS Classified Abstract Upload */}
              <div className={`p-6 sm:p-7 ${bemsFile && !pfmsFile ? 'bg-[#F1EFFA]/40' : 'bg-white'}`}>
                <div className="flex items-center justify-between mb-4">
                  <span className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-[#8E83C9]">
                    <span className="w-5 h-5 rounded-full bg-[#8E83C9] text-white inline-flex items-center justify-center text-[11px]">
                      2
                    </span>
                    Stage 2 · PFMS Abstract
                  </span>
                  {pfmsFile && (
                    <span className="text-[11px] font-semibold text-[#38865B] bg-[#38865B]/10 px-2.5 py-0.5 rounded-full">
                      ✓ Grant 038 Ready
                    </span>
                  )}
                </div>

                {!pfmsFile ? (
                  <div
                    onDragOver={(e) => {
                      e.preventDefault();
                      setDragActivePfms(true);
                    }}
                    onDragLeave={() => setDragActivePfms(false)}
                    onDrop={(e) => {
                      e.preventDefault();
                      setDragActivePfms(false);
                      if (e.dataTransfer.files?.[0]) processPfmsFile(e.dataTransfer.files[0]);
                    }}
                    onClick={() => pfmsInputRef.current?.click()}
                    className={`cursor-pointer rounded-xl border-2 border-dashed p-6 text-center transition ${
                      dragActivePfms
                        ? 'border-[#8E83C9] bg-[#F1EFFA]'
                        : 'border-[#8E83C9]/45 bg-[#F8F7FC] hover:bg-[#F1EFFA]/60 hover:border-[#8E83C9]'
                    }`}
                  >
                    <div className="w-11 h-11 rounded-xl bg-white border border-[#E7E4F0] flex items-center justify-center mx-auto mb-3 text-[#8E83C9] shadow-2xs">
                      <svg className="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="1.75" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
                      </svg>
                    </div>
                    <p className="text-sm font-semibold text-[#30313A]">
                      Drop PFMS / RptSancDig file here
                    </p>
                    <p className="text-xs text-[#737486] mt-1">
                      or <span className="text-[#8E83C9] font-semibold underline">browse files</span>
                    </p>
                    <p className="text-[11px] text-[#737486] mt-3">
                      Filters Grant 038 (MH 2016 & 4016) automatically
                    </p>
                  </div>
                ) : (
                  <div className="rounded-xl bg-[#F8F7FC] border border-[#E7E4F0] p-4 space-y-3">
                    <div className="flex items-start gap-3">
                      <div className="w-10 h-10 rounded-lg bg-[#F1EFFA] text-[#8E83C9] flex items-center justify-center font-bold text-xs shrink-0">
                        {pfmsFile.format}
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-semibold text-[#30313A] truncate" title={pfmsFile.name}>
                          {pfmsFile.name}
                        </p>
                        <p className="text-xs text-[#737486] mt-0.5">
                          {pfmsFile.size} · Sheet: {selectedCompSheet}
                        </p>
                      </div>
                    </div>

                    {compWorkbook && compWorkbook.sheetNames.length > 1 && (
                      <div className="flex flex-wrap gap-1.5 pt-1">
                        {compWorkbook.sheetNames.map((name) => (
                          <button
                            key={name}
                            type="button"
                            onClick={() => setSelectedCompSheet(name)}
                            className={`px-2.5 py-1 rounded-md text-[11px] font-medium cursor-pointer transition ${
                              selectedCompSheet === name
                                ? 'bg-[#8E83C9] text-white'
                                : 'bg-white border border-[#E7E4F0] text-[#737486]'
                            }`}
                          >
                            {name}
                          </button>
                        ))}
                      </div>
                    )}

                    <div className="pt-2 border-t border-[#E7E4F0] flex items-center justify-between">
                      <span className="text-[11px] text-[#737486]">
                        0070 Deduct Recoveries excluded
                      </span>
                      <button
                        type="button"
                        onClick={() => pfmsInputRef.current?.click()}
                        className="text-xs font-medium text-[#737486] hover:text-[#8E83C9] underline cursor-pointer"
                      >
                        Replace file
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* COLUMN 3: Operations & Start Processing */}
              <div className="p-6 sm:p-7 flex flex-col justify-between bg-white">
                <div>
                  <div className="flex items-center justify-between mb-4">
                    <span className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-[#8E83C9]">
                      <span className="w-5 h-5 rounded-full bg-[#8E83C9] text-white inline-flex items-center justify-center text-[11px]">
                        3
                      </span>
                      Active Audit Rules
                    </span>
                  </div>

                  {/* Active Task Checklist */}
                  <div className="space-y-2.5 text-xs">
                    <div className="flex items-start gap-2.5 p-2.5 rounded-xl bg-[#F8F7FC] border border-[#E7E4F0]">
                      <span className="text-[#8E83C9] font-bold mt-0.5">✓</span>
                      <div>
                        <p className="font-semibold text-[#30313A]">Group & Sum 4-Digit Heads</p>
                        <p className="text-[#737486] text-[11px]">
                          Strictly pulls from &lt;Head&gt; Total rows across Groups A, B, C & N.
                        </p>
                      </div>
                    </div>
                    <div className="flex items-start gap-2.5 p-2.5 rounded-xl bg-[#F8F7FC] border border-[#E7E4F0]">
                      <span className="text-[#8E83C9] font-bold mt-0.5">✓</span>
                      <div>
                        <p className="font-semibold text-[#30313A]">Grant 038 / MH 2016 & 4016 Lock</p>
                        <p className="text-[#737486] text-[11px]">
                          Matches 15-digit PFMS leaf nodes and ignores 0070 Deduct Recoveries.
                        </p>
                      </div>
                    </div>
                  </div>
                </div>

                <div className="mt-5 space-y-2.5">
                  <button
                    type="button"
                    disabled={!bemsFile || !pfmsFile}
                    onClick={handleRunAudit}
                    className="w-full py-3.5 px-5 rounded-xl bg-[#8E83C9] text-white text-sm font-semibold shadow-xs hover:bg-[#7B70B8] disabled:opacity-40 disabled:pointer-events-none transition cursor-pointer"
                  >
                    {reconciliationReady ? 'Refresh Reconciliation' : 'Start Reconciliation →'}
                  </button>

                  {bemsFile && (
                    <button
                      type="button"
                      onClick={() => exportStage1ToExcel(displayedStage1Rows, rawRows)}
                      className="w-full py-2.5 px-4 rounded-xl border border-[#E7E4F0] bg-[#F8F7FC] text-xs font-semibold text-[#30313A] hover:border-[#8E83C9] hover:bg-[#F1EFFA]/50 transition cursor-pointer"
                    >
                      Export Stage 1 BEMS Summary (.XLSX)
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Privacy & Local Processing Footer */}
            <div className="bg-[#F1EFFA]/60 border-t border-[#E7E4F0] px-6 py-3 flex flex-col sm:flex-row items-center justify-between gap-2 text-xs text-[#737486]">
              <span>
                🔒 <strong>100% Local Browser Processing:</strong> Your original Excel files remain untouched on your computer and are never uploaded to any external server.
              </span>
              <span className="font-mono text-[11px] text-[#30313A]">
                Formula Export: =B-C &amp; =SUM()
              </span>
            </div>
          </div>
        )}

        {/* STAGE 1 PREVIEW: Shown immediately when BEMS is uploaded (before Stage 2 is triggered) */}
        {bemsFile && !reconciliationReady && !isProcessing && (
          <div className="space-y-6">
            {/* Stage 1 KPI Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
                <p className="text-xs font-medium text-[#737486]">Grouped 4-Digit Object Heads</p>
                <p className="text-2xl font-bold text-[#30313A] mt-1 font-mono">
                  {stage1Totals.uniqueCodesCount}
                </p>
              </div>
              <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
                <p className="text-xs font-medium text-[#737486]">
                  BEMS Grand Total {reportMultiplier === 1000 ? '(in Thousands)' : ''}
                </p>
                <p className="text-2xl font-bold text-[#8E83C9] mt-1 font-mono">
                  ₹ {formatINR(stage1Totals.grandTotal, 3)}
                </p>
              </div>
              <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
                <p className="text-xs font-medium text-[#737486]">BEMS Scaled Total (Exact ₹)</p>
                <p className="text-2xl font-bold text-[#30313A] mt-1 font-mono">
                  ₹ {formatINR(stage1Totals.grandTotal * reportMultiplier, 0)}
                </p>
              </div>
            </div>

            {/* Priority Pinning Bar */}
            <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs font-semibold text-[#737486] mr-1">Pinned Priority Codes:</span>
                {priorityCodes.map((code) => (
                  <span
                    key={code}
                    className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-[#F1EFFA] text-[#30313A] text-xs font-mono font-semibold"
                  >
                    {code}
                    <button
                      type="button"
                      onClick={() => handleRemovePriority(code)}
                      className="text-[#737486] hover:text-[#C65C65] cursor-pointer"
                    >
                      ×
                    </button>
                  </span>
                ))}
              </div>

              <div className="flex items-center gap-2">
                <form onSubmit={handleAddPriority} className="flex items-center gap-2">
                  <input
                    type="text"
                    value={priorityInputVal}
                    onChange={(e) => setPriorityInputVal(e.target.value)}
                    placeholder="Pin code (e.g. 0014)"
                    maxLength={4}
                    className="w-36 px-3 py-1.5 rounded-xl border border-[#E7E4F0] text-xs bg-[#F8F7FC] focus:outline-none focus:border-[#8E83C9]"
                  />
                  <button
                    type="submit"
                    className="px-3 py-1.5 rounded-xl bg-[#F1EFFA] text-[#8E83C9] text-xs font-semibold hover:bg-[#8E83C9] hover:text-white transition cursor-pointer"
                  >
                    + Pin
                  </button>
                </form>

                <button
                  type="button"
                  onClick={() => setShowOnlyPriority((p) => !p)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition cursor-pointer ${
                    showOnlyPriority
                      ? 'bg-[#8E83C9] text-white border-[#8E83C9]'
                      : 'bg-white text-[#737486] border-[#E7E4F0]'
                  }`}
                >
                  {showOnlyPriority ? 'Showing Priority Only' : 'Show All Codes'}
                </button>
              </div>
            </div>

            {/* Stage 1 Table */}
            <ResultsTable
              mode="stage1"
              stage1Rows={displayedStage1Rows}
              rawRows={rawRows}
              reportMultiplier={reportMultiplier}
              onExportStage1={() => exportStage1ToExcel(displayedStage1Rows, rawRows)}
            />
          </div>
        )}

        {/* STAGE 2 & 3 COMPLETED RECONCILIATION WORKSPACE */}
        {reconciliationReady && !isProcessing && (
          <ResultsTable
            mode="stage2"
            stage2Result={stage2Result}
            stage1Rows={displayedStage1Rows}
            rawRows={rawRows}
            reportMultiplier={reportMultiplier}
            onExportStage2={() => exportStage2ToExcel(stage2Result.rows)}
            onExportStage1={() => exportStage1ToExcel(displayedStage1Rows, rawRows)}
            onProcessAnother={handleResetAll}
          />
        )}
      </main>

      {/* Feature 2 — kept mounted (hidden) so its uploads survive switching tabs */}
      <main className={`max-w-6xl w-full mx-auto px-4 sm:px-6 pt-10 pb-20 flex-1 ${mode === 'compare' ? '' : 'hidden'}`}>
        <ThreeFileComparison />
      </main>

      {/* Minimal Footer */}
      <footer className="border-t border-[#E7E4F0] bg-white py-4 px-6 text-center text-xs text-[#737486]">
        TallyTrace · Built for AG (Audit) BEMS &amp; PFMS Progressive Expenditure Reconciliation
      </footer>
    </div>
  );
}