import React, { useState, useMemo } from 'react';

export default function ResultsTable({
  mode = 'stage2',
  stage2Result = { rows: [], totals: { totalBems: 0, totalPfms: 0, totalDiff: 0 } },
  stage1Rows = [],
  rawRows = [],
  reportMultiplier = 1000,
  onExportStage2,
  onExportStage1,
  onProcessAnother,
}) {
  // Tabs for Stage 2 completed view:
  // 'all' (4-Col Difference Sheet) | 'unmatched' (Action Required) | 'organized' (Matched) | 'summary' (Stage 1 & Stats)
  const [activeTab, setActiveTab] = useState('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [expandedCode, setExpandedCode] = useState(null);

  const formatINR = (val, decimals = 0) =>
    new Intl.NumberFormat('en-IN', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    }).format(val || 0);

  // Stage 2 Filtered Lists
  const matchedRows = useMemo(
    () => stage2Result.rows.filter((r) => Math.abs(r.diff) < 0.01),
    [stage2Result]
  );

  const unmatchedRows = useMemo(
    () => stage2Result.rows.filter((r) => Math.abs(r.diff) >= 0.01),
    [stage2Result]
  );

  const visibleStage2Rows = useMemo(() => {
    let base = stage2Result.rows;
    if (activeTab === 'unmatched') base = unmatchedRows;
    if (activeTab === 'organized') base = matchedRows;

    if (!searchQuery.trim()) return base;
    const q = searchQuery.toLowerCase();
    return base.filter(
      (r) =>
        r.head.toLowerCase().includes(q) ||
        String(r.code).toLowerCase().includes(q)
    );
  }, [stage2Result, activeTab, unmatchedRows, matchedRows, searchQuery]);

  const visibleStage1Rows = useMemo(() => {
    if (!searchQuery.trim()) return stage1Rows;
    const q = searchQuery.toLowerCase();
    return stage1Rows.filter(
      (r) =>
        r.head.toLowerCase().includes(q) ||
        r.code.toLowerCase().includes(q) ||
        r.groupList.toLowerCase().includes(q)
    );
  }, [stage1Rows, searchQuery]);

  // MODE A: STAGE 1 TABLE (Before PFMS comparison is run)
  if (mode === 'stage1') {
    return (
      <div className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden">
        <div className="px-6 py-4 bg-[#F8F7FC] border-b border-[#E7E4F0] flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div>
            <h3 className="text-base font-bold text-[#30313A]">
              Stage 1: BEMS Grouped Object Head Totals
            </h3>
            <p className="text-xs text-[#737486]">
              Click any row to inspect the individual Group A / B / C / N breakdown.
            </p>
          </div>

          <div className="flex items-center gap-3">
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Search code or head..."
              className="px-3.5 py-2 rounded-xl border border-[#E7E4F0] bg-white text-xs text-[#30313A] focus:outline-none focus:border-[#8E83C9]"
            />
            <button
              type="button"
              onClick={onExportStage1}
              className="px-4 py-2 rounded-xl bg-[#8E83C9] text-white text-xs font-semibold hover:bg-[#7B70B8] transition cursor-pointer shrink-0"
            >
              Export Stage 1 (.XLSX)
            </button>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-sm">
            <thead>
              <tr className="border-b border-[#E7E4F0] text-[#737486] text-xs font-semibold uppercase tracking-wider bg-white">
                <th className="py-3.5 px-6">Code</th>
                <th className="py-3.5 px-4">Budget Head</th>
                <th className="py-3.5 px-4">MH / Groups Merged</th>
                <th className="py-3.5 px-4 text-right">BEMS (Report Unit)</th>
                <th className="py-3.5 px-6 text-right">Scaled (Exact ₹)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#E7E4F0]">
              {visibleStage1Rows.map((row) => {
                const isExpanded = expandedCode === row.code;
                const matchingRaw = rawRows.filter((r) => r.code === row.code);
                return (
                  <React.Fragment key={row.code}>
                    <tr
                      onClick={() => setExpandedCode(isExpanded ? null : row.code)}
                      className="hover:bg-[#F8F7FC] transition cursor-pointer"
                    >
                      <td className="py-3.5 px-6 font-mono font-semibold text-[#8E83C9]">
                        {row.code}
                      </td>
                      <td className="py-3.5 px-4 font-medium text-[#30313A]">
                        {row.head}
                        {row.isPriority && (
                          <span className="ml-2 px-2 py-0.5 rounded-full bg-[#F1EFFA] text-[#8E83C9] text-[10px] font-semibold">
                            Pinned
                          </span>
                        )}
                      </td>
                      <td className="py-3.5 px-4 text-xs text-[#737486]">
                        MH {row.mhList} · {row.groupList} ({row.occurrences})
                      </td>
                      <td className="py-3.5 px-4 text-right font-mono text-[#30313A]">
                        {formatINR(row.totalNetExpenditure, 3)}
                      </td>
                      <td className="py-3.5 px-6 text-right font-mono font-semibold text-[#30313A]">
                        ₹ {formatINR(row.totalNetExpenditure * reportMultiplier, 0)}
                      </td>
                    </tr>
                    {isExpanded && matchingRaw.length > 0 && (
                      <tr className="bg-[#F1EFFA]/45">
                        <td colSpan={5} className="px-8 py-3">
                          <div className="text-xs font-semibold text-[#8E83C9] mb-2">
                            Extracted Group Totals for {row.code} ({row.head}):
                          </div>
                          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                            {matchingRaw.map((item, i) => (
                              <div
                                key={i}
                                className="bg-white rounded-xl border border-[#E7E4F0] px-3.5 py-2 flex items-center justify-between text-xs"
                              >
                                <span className="font-medium text-[#30313A]">
                                  MH {item.mh} · {item.group}
                                </span>
                                <span className="font-mono font-semibold text-[#8E83C9]">
                                  {formatINR(item.netExpenditure, 3)}
                                </span>
                              </div>
                            ))}
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  // MODE B: STAGE 2 & 3 COMPLETED RECONCILIATION VIEW
  return (
    <div className="space-y-6">
      {/* Summary Banner Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-4 gap-4">
        <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
          <p className="text-xs font-medium text-[#737486]">Organized (Matched)</p>
          <p className="text-2xl font-bold text-[#38865B] mt-1 font-mono">
            {matchedRows.length}
          </p>
        </div>

        <div
          onClick={() => setActiveTab('unmatched')}
          className={`rounded-2xl border p-5 cursor-pointer transition ${
            unmatchedRows.length > 0
              ? 'bg-[#C65C65]/10 border-[#C65C65]/30'
              : 'bg-white border-[#E7E4F0]'
          }`}
        >
          <p className="text-xs font-medium text-[#737486]">
            Unmatched (Action Required)
          </p>
          <p
            className={`text-2xl font-bold mt-1 font-mono ${
              unmatchedRows.length > 0 ? 'text-[#C65C65]' : 'text-[#38865B]'
            }`}
          >
            {unmatchedRows.length}
          </p>
        </div>

        <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
          <p className="text-xs font-medium text-[#737486]">Total BEMS Expenditure</p>
          <p className="text-xl font-bold text-[#30313A] mt-1 font-mono">
            ₹ {formatINR(stage2Result.totals.totalBems, 0)}
          </p>
        </div>

        <div className="bg-white rounded-2xl border border-[#E7E4F0] p-5">
          <p className="text-xs font-medium text-[#737486]">Net Difference (BEMS - PFMS)</p>
          <p
            className={`text-xl font-bold mt-1 font-mono ${
              Math.abs(stage2Result.totals.totalDiff) >= 0.01
                ? 'text-[#C65C65]'
                : 'text-[#38865B]'
            }`}
          >
            ₹ {formatINR(stage2Result.totals.totalDiff, 0)}
          </p>
        </div>
      </div>

      {/* Main Tabbed Review Card */}
      <div className="bg-white rounded-2xl border border-[#E7E4F0] shadow-[0_6px_24px_rgba(48,49,58,0.04)] overflow-hidden">
        {/* Top Tab Bar + Primary Download Button */}
        <div className="px-6 pt-5 pb-4 bg-[#F8F7FC] border-b border-[#E7E4F0] flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setActiveTab('all')}
              className={`px-4 py-2 rounded-xl text-xs font-semibold transition cursor-pointer ${
                activeTab === 'all'
                  ? 'bg-[#8E83C9] text-white shadow-2xs'
                  : 'bg-white border border-[#E7E4F0] text-[#737486] hover:text-[#30313A]'
              }`}
            >
              Final Difference Sheet ({stage2Result.rows.length})
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('organized')}
              className={`px-4 py-2 rounded-xl text-xs font-semibold transition cursor-pointer ${
                activeTab === 'organized'
                  ? 'bg-[#8E83C9] text-white shadow-2xs'
                  : 'bg-white border border-[#E7E4F0] text-[#737486] hover:text-[#30313A]'
              }`}
            >
              Organized / Matched ({matchedRows.length})
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('unmatched')}
              className={`px-4 py-2 rounded-xl text-xs font-semibold transition cursor-pointer flex items-center gap-1.5 ${
                activeTab === 'unmatched'
                  ? 'bg-[#C65C65] text-white shadow-2xs'
                  : 'bg-white border border-[#E7E4F0] text-[#C65C65] hover:bg-[#C65C65]/10'
              }`}
            >
              <span>Unmatched / Discrepancies</span>
              <span
                className={`px-1.5 py-0.2 rounded-full text-[10px] font-bold ${
                  activeTab === 'unmatched'
                    ? 'bg-white text-[#C65C65]'
                    : 'bg-[#C65C65]/15 text-[#C65C65]'
                }`}
              >
                {unmatchedRows.length}
              </span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('summary')}
              className={`px-4 py-2 rounded-xl text-xs font-semibold transition cursor-pointer ${
                activeTab === 'summary'
                  ? 'bg-[#8E83C9] text-white shadow-2xs'
                  : 'bg-white border border-[#E7E4F0] text-[#737486] hover:text-[#30313A]'
              }`}
            >
              Summary &amp; Stage 1 Totals
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {activeTab !== 'summary' && (
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Filter heads..."
                className="px-3.5 py-2 rounded-xl border border-[#E7E4F0] bg-white text-xs text-[#30313A] focus:outline-none focus:border-[#8E83C9]"
              />
            )}

            <button
              type="button"
              onClick={onExportStage2}
              className="px-4 py-2.5 rounded-xl bg-[#8E83C9] text-white text-xs font-semibold shadow-xs hover:bg-[#7B70B8] transition cursor-pointer"
            >
              Download Organized Excel (.XLSX)
            </button>
          </div>
        </div>

        {/* TAB 1, 2, 3: 4-Column Reconciliation Table */}
        {activeTab !== 'summary' && (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-sm">
              <thead>
                <tr className="border-b border-[#E7E4F0] text-[#737486] text-xs font-semibold uppercase tracking-wider bg-white">
                  <th className="py-3.5 px-6">Head</th>
                  <th className="py-3.5 px-4 text-right">BEMS Progressive expenditure</th>
                  <th className="py-3.5 px-4 text-right">PFMS Progressive Expenditure</th>
                  <th className="py-3.5 px-6 text-right">Diff.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E7E4F0]">
                {visibleStage2Rows.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="py-12 text-center text-sm text-[#737486]">
                      {activeTab === 'unmatched'
                        ? 'All budget heads reconciled with zero difference!'
                        : 'No matching entries found.'}
                    </td>
                  </tr>
                ) : (
                  visibleStage2Rows.map((row, idx) => {
                    const hasDiff = Math.abs(row.diff) >= 0.01;
                    return (
                      <tr
                        key={`${row.head}-${idx}`}
                        className={`transition ${
                          hasDiff
                            ? 'bg-[#C65C65]/[0.06] hover:bg-[#C65C65]/[0.1]'
                            : idx % 2 === 1
                            ? 'bg-[#F8F7FC]/60 hover:bg-[#F1EFFA]/40'
                            : 'bg-white hover:bg-[#F1EFFA]/40'
                        }`}
                      >
                        <td className="py-3.5 px-6">
                          <div className="flex items-center gap-2">
                            <span
                              className={`font-semibold ${
                                hasDiff ? 'text-[#C65C65]' : 'text-[#30313A]'
                              }`}
                            >
                              {row.head}
                            </span>
                            {hasDiff && (
                              <span className="px-2 py-0.5 rounded-full bg-[#C65C65]/15 text-[#C65C65] text-[10px] font-bold uppercase">
                                Check
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] text-[#737486] font-mono">
                            Object Code: {row.code}
                          </div>
                        </td>
                        <td className="py-3.5 px-4 text-right font-mono text-[#30313A]">
                          {formatINR(row.bemsExpenditure, 0)}
                        </td>
                        <td className="py-3.5 px-4 text-right font-mono text-[#30313A]">
                          {formatINR(row.pfmsExpenditure, 0)}
                        </td>
                        <td
                          className={`py-3.5 px-6 text-right font-mono font-bold ${
                            hasDiff ? 'text-[#C65C65]' : 'text-[#38865B]'
                          }`}
                        >
                          {formatINR(row.diff, 0)}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-[#E7E4F0] bg-[#F1EFFA]/60 font-bold text-[#30313A]">
                  <td className="py-4 px-6">Total</td>
                  <td className="py-4 px-4 text-right font-mono">
                    {formatINR(stage2Result.totals.totalBems, 0)}
                  </td>
                  <td className="py-4 px-4 text-right font-mono">
                    {formatINR(stage2Result.totals.totalPfms, 0)}
                  </td>
                  <td
                    className={`py-4 px-6 text-right font-mono ${
                      Math.abs(stage2Result.totals.totalDiff) >= 0.01
                        ? 'text-[#C65C65]'
                        : 'text-[#38865B]'
                    }`}
                  >
                    {formatINR(stage2Result.totals.totalDiff, 0)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        {/* TAB 4: Summary & Stage 1 Breakdown */}
        {activeTab === 'summary' && (
          <div className="p-6 space-y-6">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 pb-4 border-b border-[#E7E4F0]">
              <div>
                <h4 className="text-sm font-bold text-[#30313A]">
                  Stage 1 BEMS Aggregation Summary
                </h4>
                <p className="text-xs text-[#737486]">
                  Complete list of 4-digit codes summed across Groups A, B, C, and N before Stage 2 comparison.
                </p>
              </div>
              <button
                type="button"
                onClick={onExportStage1}
                className="px-4 py-2 rounded-xl border border-[#8E83C9] text-[#8E83C9] text-xs font-semibold hover:bg-[#F1EFFA] transition cursor-pointer self-start"
              >
                Download Stage 1 Summary (.XLSX)
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-sm">
                <thead>
                  <tr className="border-b border-[#E7E4F0] text-[#737486] text-xs font-semibold uppercase">
                    <th className="py-3 px-4">Code</th>
                    <th className="py-3 px-4">Head Description</th>
                    <th className="py-3 px-4">MH / Groups</th>
                    <th className="py-3 px-4 text-right">BEMS (in Thousands)</th>
                    <th className="py-3 px-4 text-right">Scaled (Exact ₹)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E7E4F0]">
                  {stage1Rows.map((r) => (
                    <tr key={r.code} className="hover:bg-[#F8F7FC]">
                      <td className="py-3 px-4 font-mono font-semibold text-[#8E83C9]">
                        {r.code}
                      </td>
                      <td className="py-3 px-4 font-medium text-[#30313A]">{r.head}</td>
                      <td className="py-3 px-4 text-xs text-[#737486]">
                        MH {r.mhList} ({r.groupList})
                      </td>
                      <td className="py-3 px-4 text-right font-mono text-[#30313A]">
                        {formatINR(r.totalNetExpenditure, 3)}
                      </td>
                      <td className="py-3 px-4 text-right font-mono font-semibold text-[#30313A]">
                        ₹ {formatINR(r.totalNetExpenditure * reportMultiplier, 0)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Bottom Action Bar */}
        <div className="px-6 py-4 bg-[#F8F7FC] border-t border-[#E7E4F0] flex items-center justify-between">
          <span className="text-xs text-[#737486]">
            Grant 038 · Major Heads 2016 &amp; 4016 · Code 0070 Excluded
          </span>
          <button
            type="button"
            onClick={onProcessAnother}
            className="text-xs font-semibold text-[#8E83C9] hover:underline cursor-pointer"
          >
            Process Another Workbook →
          </button>
        </div>
      </div>
    </div>
  );
}