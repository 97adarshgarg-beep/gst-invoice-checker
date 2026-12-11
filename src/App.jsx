import React, { useState, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  Upload,
  FileSpreadsheet,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  ShieldCheck,
  Search,
  Download,
  Lock,
  Unlock,
  Sparkles,
  ExternalLink,
  RotateCcw,
} from 'lucide-react';
import {
  validateBatch,
  getSampleInvoiceBatch,
  downloadSampleTemplate,
  downloadAuditPack,
  downloadFailCsv,
} from './utils/gstValidator';
import UnlockModal from './components/UnlockModal';

const UNLOCK_STORAGE_KEY = 'gst_batch_checker_unlocked';

export default function App() {
  const [rawRows, setRawRows] = useState([]);
  const [fileName, setFileName] = useState('');
  const [isDragging, setIsDragging] = useState(false);

  // Settings
  const [turnoverTier, setTurnoverTier] = useState('gt5cr'); // 'le5cr' | 'gt5cr'
  const [tolerance, setTolerance] = useState(1.0);
  const [filingPeriod, setFilingPeriod] = useState('');
  const [buyerTypeOverride, setBuyerTypeOverride] = useState('auto'); // 'auto' | 'force_b2b'

  // Filters
  const [verdictFilter, setVerdictFilter] = useState('ALL'); // 'ALL' | 'FAIL' | 'PASS'
  const [reasonFilter, setReasonFilter] = useState('');
  const [searchQuery, setSearchQuery] = useState('');

  // Monetization Gate
  const [isUnlocked, setIsUnlocked] = useState(() => {
    try {
      return Boolean(localStorage.getItem(UNLOCK_STORAGE_KEY));
    } catch {
      return false;
    }
  });
  const [isUnlockModalOpen, setIsUnlockModalOpen] = useState(false);

  const fileInputRef = useRef(null);

  const handleFile = async (file) => {
    if (!file) return;
    setFileName(file.name);
    const data = await file.arrayBuffer();
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheet = workbook.SheetNames[0];
    const sheet = workbook.Sheets[firstSheet];
    const json = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    setRawRows(json.slice(0, 10000));
    setVerdictFilter('ALL');
    setReasonFilter('');
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) handleFile(file);
  };

  const handleLoadSample = () => {
    setFileName('sample_invoice_batch_with_errors.xlsx');
    setRawRows(getSampleInvoiceBatch());
    setVerdictFilter('ALL');
    setReasonFilter('');
  };

  const handleUnlock = (code) => {
    try {
      localStorage.setItem(UNLOCK_STORAGE_KEY, code);
    } catch {
      // ignore storage errors
    }
    setIsUnlocked(true);
  };

  const validation = useMemo(() => {
    if (rawRows.length === 0) return null;
    return validateBatch(rawRows, {
      turnoverTier,
      tolerance,
      filingPeriod,
      buyerTypeOverride,
    });
  }, [rawRows, turnoverTier, tolerance, filingPeriod, buyerTypeOverride]);

  const filteredResults = useMemo(() => {
    if (!validation) return [];
    return validation.results.filter((r) => {
      if (verdictFilter === 'FAIL' && r.verdict !== 'FAIL') return false;
      if (verdictFilter === 'PASS' && r.verdict !== 'PASS') return false;
      if (reasonFilter && !r.reasonCodes.includes(reasonFilter)) return false;
      if (searchQuery.trim()) {
        const q = searchQuery.trim().toLowerCase();
        const matchInv = r.invoice_no.toLowerCase().includes(q);
        const matchGstin = r.buyer_gstin.toLowerCase().includes(q);
        if (!matchInv && !matchGstin) return false;
      }
      return true;
    });
  }, [validation, verdictFilter, reasonFilter, searchQuery]);

  const formatINR = (num) =>
    new Intl.NumberFormat('en-IN', {
      style: 'currency',
      currency: 'INR',
      maximumFractionDigits: 2,
    }).format(num || 0);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Top Header */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/90 backdrop-blur-md">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-3 px-4 py-3.5 sm:px-6">
          <div className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-indigo-600 text-white shadow-sm">
              <ShieldCheck className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-base sm:text-lg font-bold tracking-tight text-slate-900">
                GST Invoice Batch Checker{' '}
                <span className="ml-1 inline-flex items-center rounded-full bg-emerald-50 px-2 py-0.5 text-xs font-medium text-emerald-700 border border-emerald-200">
                  Zero Server Upload
                </span>
              </h1>
              <p className="text-xs text-slate-500">
                100% browser-side validation • GST 2.0 & Notification 78/2020 compliant
              </p>
            </div>
          </div>

          <a
            href="https://gstr-2b-matcher.vercel.app"
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 hover:text-indigo-600 transition"
          >
            <span>Need GSTR-2B vs Books matching? Try GSTR-2B Matcher →</span>
            <ExternalLink className="h-3.5 w-3.5" />
          </a>
        </div>
      </header>

      <main className="mx-auto w-full max-w-7xl flex-1 space-y-6 px-4 py-6 sm:px-6">
        {/* Step 1: Upload & Settings Bar */}
        <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
          <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
            <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-500">
              Step 1 — Upload & Settings
            </h2>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={downloadSampleTemplate}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition"
              >
                <Download className="h-3.5 w-3.5" />
                Download Sample Template (.xlsx)
              </button>
              <button
                type="button"
                onClick={handleLoadSample}
                className="inline-flex items-center gap-1.5 rounded-lg bg-amber-50 border border-amber-200 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 transition"
              >
                <Sparkles className="h-3.5 w-3.5 text-amber-600" />
                Load Sample Invoice Batch (With Intentional Errors)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
            {/* Dropzone */}
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`lg:col-span-5 flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-6 text-center transition ${
                isDragging
                  ? 'border-indigo-500 bg-indigo-50/60'
                  : 'border-slate-300 bg-slate-50/70 hover:border-indigo-400 hover:bg-slate-50'
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => handleFile(e.target.files?.[0])}
              />
              <Upload className="h-8 w-8 text-indigo-600 mb-2" />
              {fileName ? (
                <div>
                  <p className="text-sm font-semibold text-slate-900 flex items-center justify-center gap-1.5">
                    <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                    {fileName}
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    {rawRows.length} rows loaded • Click or drop to replace
                  </p>
                </div>
              ) : (
                <div>
                  <p className="text-sm font-semibold text-slate-800">
                    Drop your .xlsx, .xls, or .csv file here
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    Up to 10,000 rows • Processed locally in your browser
                  </p>
                </div>
              )}
            </div>

            {/* Settings Controls */}
            <div className="lg:col-span-7 grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Previous FY Turnover (HSN Rule)
                </label>
                <select
                  value={turnoverTier}
                  onChange={(e) => setTurnoverTier(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                >
                  <option value="le5cr">≤ ₹5 Cr (≥4-digit HSN for B2B)</option>
                  <option value="gt5cr">&gt; ₹5 Cr (≥6-digit HSN for B2B &amp; B2C)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Tax Tolerance (INR)
                </label>
                <input
                  type="number"
                  step="0.01"
                  min="0"
                  value={tolerance}
                  onChange={(e) => setTolerance(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Filing Period (YYYY-MM)
                </label>
                <input
                  type="text"
                  placeholder="e.g. 2026-10"
                  value={filingPeriod}
                  onChange={(e) => setFilingPeriod(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Buyer Type Override (Blank GSTIN)
                </label>
                <select
                  value={buyerTypeOverride}
                  onChange={(e) => setBuyerTypeOverride(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                >
                  <option value="auto">Auto (B2C when blank)</option>
                  <option value="force_b2b">Force B2B</option>
                </select>
              </div>
            </div>
          </div>
        </section>

        {/* Step 2: Instant Summary Cards */}
        {validation && (
          <section className="space-y-4">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                <p className="text-xs font-medium text-slate-500">Total Lines Checked</p>
                <p className="mt-1 text-2xl font-bold text-slate-900">
                  {validation.summary.totalLines}
                </p>
              </div>
              <div className="rounded-2xl border border-emerald-200 bg-emerald-50/50 p-4 shadow-xs">
                <p className="text-xs font-medium text-emerald-700">Passed Lines</p>
                <p className="mt-1 text-2xl font-bold text-emerald-700">
                  {validation.summary.passedLines}
                </p>
              </div>
              <div className="rounded-2xl border border-rose-200 bg-rose-50/50 p-4 shadow-xs">
                <p className="text-xs font-medium text-rose-700">Failed Lines</p>
                <p className="mt-1 text-2xl font-bold text-rose-700">
                  {validation.summary.failedLines}
                </p>
              </div>
              <div className="rounded-2xl border border-amber-200 bg-amber-50/50 p-4 shadow-xs">
                <p className="text-xs font-medium text-amber-800">Total Tax at Risk</p>
                <p className="mt-1 text-2xl font-bold text-amber-800">
                  {formatINR(validation.summary.totalTaxAtRisk)}
                </p>
              </div>
            </div>

            {/* Reason Code Pills */}
            {Object.keys(validation.reasonCounts).length > 0 && (
              <div className="flex flex-wrap items-center gap-2 rounded-xl border border-slate-200 bg-white p-3.5 shadow-xs">
                <span className="text-xs font-semibold text-slate-500 mr-1">
                  Filter by Reason:
                </span>
                {Object.entries(validation.reasonCounts).map(([code, count]) => {
                  const active = reasonFilter === code;
                  const isWarn = code === 'LEGACY_RATE' || code === 'GAP_VERIFY';
                  return (
                    <button
                      key={code}
                      onClick={() => setReasonFilter(active ? '' : code)}
                      className={`inline-flex items-center gap-1.5 rounded-full px-3 py-1 text-xs font-semibold transition ${
                        active
                          ? 'bg-indigo-600 text-white shadow-xs'
                          : isWarn
                          ? 'bg-amber-50 text-amber-800 border border-amber-200 hover:bg-amber-100'
                          : 'bg-rose-50 text-rose-700 border border-rose-200 hover:bg-rose-100'
                      }`}
                    >
                      <span>{code}</span>
                      <span className="rounded-full bg-white/80 px-1.5 py-0.2 text-[11px] text-slate-800">
                        {count}
                      </span>
                    </button>
                  );
                })}
                {reasonFilter && (
                  <button
                    onClick={() => setReasonFilter('')}
                    className="inline-flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-slate-800 ml-auto"
                  >
                    <RotateCcw className="h-3 w-3" />
                    Clear
                  </button>
                )}
              </div>
            )}

            {/* Sequence Gap Warning Banner */}
            {validation.sequenceGaps.length > 0 && (
              <div className="flex items-start gap-3 rounded-xl border border-amber-200 bg-amber-50 p-3.5 text-xs text-amber-900">
                <AlertTriangle className="h-4 w-4 text-amber-600 shrink-0 mt-0.5" />
                <div>
                  <span className="font-semibold">GAP_VERIFY Warning:</span> Missing sequential invoice numbers detected:{' '}
                  {validation.sequenceGaps
                    .map((g) => `${g.missing.join(', ')}${g.totalMissing > 20 ? ' ...' : ''}`)
                    .join(' | ')}
                </div>
              </div>
            )}
          </section>
        )}

        {/* Step 3: Results Table */}
        {validation && (
          <section className="rounded-2xl border border-slate-200 bg-white shadow-xs overflow-hidden">
            {/* Table Toolbar */}
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 p-4">
              <div className="flex flex-wrap items-center gap-2">
                {['ALL', 'FAIL', 'PASS'].map((tab) => (
                  <button
                    key={tab}
                    onClick={() => setVerdictFilter(tab)}
                    className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                      verdictFilter === tab
                        ? 'bg-slate-900 text-white'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    {tab === 'ALL' ? 'All' : tab === 'FAIL' ? 'Fail Only' : 'Pass Only'}
                  </button>
                ))}

                <div className="relative ml-1">
                  <Search className="absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                  <input
                    type="text"
                    placeholder="Search invoice_no or buyer_gstin..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="rounded-lg border border-slate-300 pl-8 pr-3 py-1.5 text-xs focus:border-indigo-500 focus:outline-none w-60"
                  />
                </div>
              </div>

              {/* Download / Unlock Actions */}
              <div className="flex flex-wrap items-center gap-2">
                {isUnlocked ? (
                  <>
                    <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2.5 py-1 text-xs font-medium text-emerald-700 border border-emerald-200">
                      <Unlock className="h-3.5 w-3.5" />
                      Pro Unlocked
                    </span>
                    <button
                      onClick={() => downloadAuditPack(validation)}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700 transition shadow-xs"
                    >
                      <Download className="h-3.5 w-3.5" />
                      Download Audit Pack (.xlsx)
                    </button>
                    <button
                      onClick={() => downloadFailCsv(validation)}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition"
                    >
                      <Download className="h-3.5 w-3.5" />
                      Fail CSV
                    </button>
                  </>
                ) : (
                  <button
                    onClick={() => setIsUnlockModalOpen(true)}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-4 py-2 text-xs font-semibold text-white hover:bg-indigo-700 transition shadow-sm"
                  >
                    <Lock className="h-3.5 w-3.5" />
                    Unlock &amp; Download Audit Pack (.xlsx + Fail CSV) — ₹499
                  </button>
                )}
              </div>
            </div>

            {/* Table */}
            <div className="overflow-x-auto relative">
              <table className="w-full text-left text-xs">
                <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                  <tr>
                    <th className="px-3 py-2.5 font-semibold">Row #</th>
                    <th className="px-3 py-2.5 font-semibold">Invoice No</th>
                    <th className="px-3 py-2.5 font-semibold">Date</th>
                    <th className="px-3 py-2.5 font-semibold">Seller / Buyer GSTIN</th>
                    <th className="px-3 py-2.5 font-semibold">POS</th>
                    <th className="px-3 py-2.5 font-semibold">HSN/SAC</th>
                    <th className="px-3 py-2.5 font-semibold text-right">Taxable</th>
                    <th className="px-3 py-2.5 font-semibold text-right">Rate %</th>
                    <th className="px-3 py-2.5 font-semibold">Charged (C/S/I)</th>
                    <th className="px-3 py-2.5 font-semibold">Verdict</th>
                    <th className="px-3 py-2.5 font-semibold">Reason Codes</th>
                    <th className="px-3 py-2.5 font-semibold">Suggested Split (C/S/I/Tot)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredResults.map((r, idx) => {
                    const isBlurred = !isUnlocked && idx >= 10;
                    return (
                      <tr
                        key={r._rowNum}
                        className={`hover:bg-slate-50/80 ${
                          isBlurred ? 'blur-xs select-none pointer-events-none opacity-60' : ''
                        }`}
                      >
                        <td className="px-3 py-2.5 text-slate-500">{r._rowNum}</td>
                        <td className="px-3 py-2.5 font-medium text-slate-900 whitespace-nowrap">
                          {r.invoice_no || '—'}
                        </td>
                        <td className="px-3 py-2.5 text-slate-600 whitespace-nowrap">
                          {r.invoice_date || '—'}
                        </td>
                        <td className="px-3 py-2.5 font-mono text-[11px]">
                          <div className="text-slate-800">{r.seller_gstin || '—'}</div>
                          <div className="text-slate-500">{r.buyer_gstin || 'B2C (Blank)'}</div>
                        </td>
                        <td className="px-3 py-2.5 text-slate-700">{r.place_of_supply || '—'}</td>
                        <td className="px-3 py-2.5 font-mono text-slate-700">{r.hsn_sac || '—'}</td>
                        <td className="px-3 py-2.5 text-right font-medium text-slate-900">
                          {r.taxable_value.toLocaleString('en-IN')}
                        </td>
                        <td className="px-3 py-2.5 text-right text-slate-700">{r.gst_rate_pct}%</td>
                        <td className="px-3 py-2.5 font-mono text-[11px] text-slate-700 whitespace-nowrap">
                          {r.cgst_amt} / {r.sgst_amt} / {r.igst_amt}
                        </td>
                        <td className="px-3 py-2.5">
                          {r.verdict === 'PASS' && (
                            <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700">
                              <CheckCircle2 className="h-3 w-3" /> PASS
                            </span>
                          )}
                          {r.verdict === 'FAIL' && (
                            <span className="inline-flex items-center gap-1 rounded-full bg-rose-50 px-2 py-0.5 text-[11px] font-semibold text-rose-700">
                              <XCircle className="h-3 w-3" /> FAIL
                            </span>
                          )}
                          {r.verdict === 'WARN' && (
                            <span className="inline-flex items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
                              <AlertTriangle className="h-3 w-3" /> WARN
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2.5">
                          <div className="flex flex-wrap gap-1">
                            {r.reasonCodes.length === 0 ? (
                              <span className="text-slate-400">—</span>
                            ) : (
                              r.reasonCodes.map((code) => (
                                <span
                                  key={code}
                                  className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                                    code === 'LEGACY_RATE'
                                      ? 'bg-amber-100 text-amber-800'
                                      : 'bg-rose-100 text-rose-700'
                                  }`}
                                >
                                  {code}
                                </span>
                              ))
                            )}
                          </div>
                        </td>
                        <td className="px-3 py-2.5 font-mono text-[11px] text-indigo-700 whitespace-nowrap">
                          {r.suggested_cgst} / {r.suggested_sgst} / {r.suggested_igst} /{' '}
                          <strong>{r.suggested_total}</strong>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>

              {/* Unlock Banner for rows > 10 */}
              {!isUnlocked && filteredResults.length > 10 && (
                <div className="border-t border-indigo-100 bg-indigo-50/90 p-5 text-center">
                  <p className="text-sm font-semibold text-slate-900">
                    Showing first 10 of {filteredResults.length} rows (Free Preview)
                  </p>
                  <p className="text-xs text-slate-600 mt-1 mb-3">
                    Unlock all {filteredResults.length} rows + 4-sheet Excel Audit Pack &amp; Fail CSV for ₹499.
                  </p>
                  <button
                    onClick={() => setIsUnlockModalOpen(true)}
                    className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-5 py-2.5 text-xs font-semibold text-white hover:bg-indigo-700 transition shadow-sm"
                  >
                    <Lock className="h-3.5 w-3.5" />
                    Unlock Full Results &amp; Downloads — ₹499
                  </button>
                </div>
              )}
            </div>
          </section>
        )}
      </main>

      <UnlockModal
        isOpen={isUnlockModalOpen}
        onClose={() => setIsUnlockModalOpen(false)}
        onUnlock={handleUnlock}
      />
    </div>
  );
}
