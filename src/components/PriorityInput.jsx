import React, { useState } from 'react';

export default function PriorityInput({
  priorityCodes,
  onAddCode,
  onRemoveCode,
  showOnlyPriority,
  onToggleFilter,
  onTriggerUpload,
  hasData,
  onExport,
}) {
  const [inputVal, setInputVal] = useState('');

  const handleSubmit = (e) => {
    e.preventDefault();
    const cleaned = inputVal.trim();
    if (!/^\d{1,4}$/.test(cleaned)) return;

    const normalized = cleaned.padStart(4, '0');
    onAddCode(normalized);
    setInputVal('');
  };

  return (
    <div className="pt-4 mt-4 border-t border-neutral-100 flex flex-wrap items-center justify-between gap-3">
      {/* Left Controls: + Upload Trigger & Priority Toggle Pill */}
      <div className="flex flex-wrap items-center gap-2.5">
        <button
          type="button"
          onClick={onTriggerUpload}
          title="Upload Excel Report"
          className="h-9 w-9 rounded-full border border-neutral-200/90 bg-white hover:bg-neutral-50 flex items-center justify-center text-neutral-600 transition shadow-xs cursor-pointer"
        >
          <span className="text-lg leading-none font-light">+</span>
        </button>

        {/* "Plan" style toggle pill from inspiration */}
        <button
          type="button"
          onClick={onToggleFilter}
          className={`h-9 px-3.5 rounded-full border text-xs font-medium inline-flex items-center gap-2 transition cursor-pointer ${
            showOnlyPriority
              ? 'border-orange-200 bg-orange-50/70 text-orange-600'
              : 'border-neutral-200/90 bg-white text-neutral-600 hover:bg-neutral-50'
          }`}
        >
          <span>Priority Only</span>
          <span
            className={`w-6 h-3.5 rounded-full p-0.5 transition-colors flex items-center ${
              showOnlyPriority ? 'bg-orange-500 justify-end' : 'bg-neutral-300 justify-start'
            }`}
          >
            <span className="w-2.5 h-2.5 rounded-full bg-white block" />
          </span>
        </button>

        {/* Inline 4-digit Code Input */}
        <form onSubmit={handleSubmit} className="inline-flex items-center">
          <div className="flex items-center h-9 rounded-full border border-neutral-200/90 bg-neutral-50/70 px-3 focus-within:border-neutral-400 focus-within:bg-white transition">
            <input
              type="text"
              maxLength={4}
              placeholder="Pin 4-digit code..."
              value={inputVal}
              onChange={(e) => setInputVal(e.target.value)}
              className="w-28 bg-transparent text-xs font-mono text-neutral-800 placeholder-neutral-400 focus:outline-none"
            />
            <button
              type="submit"
              className="text-xs font-semibold text-orange-500 hover:text-orange-600 pl-1 cursor-pointer"
            >
              Add
            </button>
          </div>
        </form>
      </div>

      {/* Right Action: Circular Up-Arrow Export Button (matching reference bottom-right button) */}
      <button
        type="button"
        onClick={onExport}
        disabled={!hasData}
        title="Export Stage 1 Summary (.XLSX)"
        className="h-10 w-10 rounded-full border border-neutral-200/90 bg-white hover:bg-neutral-900 hover:text-white hover:border-neutral-900 disabled:opacity-35 disabled:pointer-events-none flex items-center justify-center text-neutral-700 transition shadow-xs cursor-pointer"
      >
        <svg className="w-4 h-4" fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24">
          <path strokeLinecap="round" strokeLinejoin="round" d="M5 10l7-7m0 0l7 7m-7-7v18" />
        </svg>
      </button>
    </div>
  );
}