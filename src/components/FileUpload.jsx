import React, { useRef } from 'react';

export default function FileUpload({ fileName, recordCount, onFileSelect }) {
  const fileInputRef = useRef(null);

  const handleChange = (e) => {
    const file = e.target.files?.[0];
    if (file) {
      onFileSelect(file);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileSelect(file);
    }
  };

  return (
    <div
      onDragOver={(e) => e.preventDefault()}
      onDrop={handleDrop}
      onClick={() => fileInputRef.current?.click()}
      className="cursor-pointer group transition-all"
    >
      <input
        ref={fileInputRef}
        type="file"
        accept=".xls,.xlsx"
        onChange={handleChange}
        className="hidden"
      />

      {!fileName ? (
        <div className="py-4">
          <p className="text-lg sm:text-xl text-neutral-400 group-hover:text-neutral-600 transition font-normal">
            Drop your Government Fund Position Report (.xls / .xlsx) here, or click to browse...
          </p>
          <p className="text-xs text-neutral-400 mt-2">
            Supports FundAvailable_Report, SI_Certification_Report, merged columns & automatic 30-row subtotal lookup
          </p>
        </div>
      ) : (
        <div className="py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-50 border border-emerald-200/80 text-emerald-700 text-xs font-medium mb-1.5">
              <span className="h-1.5 w-1.5 rounded-full bg-emerald-500"></span>
              Report Parsed Successfully
            </div>
            <p className="text-lg font-medium text-neutral-900 tracking-tight">
              {fileName}
            </p>
          </div>
          <div className="text-left sm:text-right">
            <span className="text-sm font-medium text-neutral-600">
              {recordCount} line items extracted
            </span>
            <p className="text-xs text-orange-500 font-medium mt-0.5 group-hover:underline">
              Click to replace file
            </p>
          </div>
        </div>
      )}
    </div>
  );
}