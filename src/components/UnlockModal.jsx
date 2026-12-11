import React, { useState } from 'react';
import { X, Lock, ExternalLink, CheckCircle2 } from 'lucide-react';

export default function UnlockModal({ isOpen, onClose, onUnlock }) {
  const [code, setCode] = useState('');
  const [error, setError] = useState('');

  if (!isOpen) return null;

  const handleSubmit = (e) => {
    e.preventDefault();
    const trimmed = code.trim();
    if (/^pay_[A-Za-z0-9]{10,}$/.test(trimmed)) {
      setError('');
      onUnlock(trimmed);
      onClose();
    } else {
      setError('Enter a valid Razorpay Payment ID starting with pay_ (at least 14 characters).');
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-xs p-4">
      <div className="relative w-full max-w-md rounded-2xl bg-white p-6 shadow-2xl border border-slate-200">
        <button
          onClick={onClose}
          className="absolute right-4 top-4 rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600"
          aria-label="Close modal"
        >
          <X className="h-5 w-5" />
        </button>

        <div className="flex items-center gap-3 mb-4">
          <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-50 text-indigo-600">
            <Lock className="h-5 w-5" />
          </div>
          <div>
            <h3 className="text-lg font-semibold text-slate-900">
              Unlock Full Audit Pack — ₹499
            </h3>
            <p className="text-xs text-slate-500">
              One-time unlock • 100% browser-side • Instant download
            </p>
          </div>
        </div>

        <ul className="space-y-2 mb-5 text-sm text-slate-600 bg-slate-50 p-3.5 rounded-xl border border-slate-100">
          <li className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
            <span>View all rows beyond the free 10-row preview</span>
          </li>
          <li className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
            <span>Download 4-sheet Excel Audit Pack (Summary, Pass, Fail, Invoice_summary)</span>
          </li>
          <li className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
            <span>Download Failures-only CSV with suggested tax splits</span>
          </li>
        </ul>

        <a
          href="https://rzp.io/rzp/qSaAFCU"
          target="_blank"
          rel="noopener noreferrer"
          className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-3 text-sm font-semibold text-white shadow-sm hover:bg-indigo-700 transition mb-5"
        >
          <span>Pay ₹499 via Razorpay</span>
          <ExternalLink className="h-4 w-4" />
        </a>

        <form onSubmit={handleSubmit} className="space-y-3 border-t border-slate-200 pt-4">
          <label className="block text-xs font-medium text-slate-700">
            Already Paid? Enter Razorpay Payment ID (<code className="text-indigo-600">pay_...</code>)
          </label>
          <div className="flex gap-2">
            <input
              type="text"
              value={code}
              onChange={(e) => setCode(e.target.value)}
              placeholder="pay_..."
              className="flex-1 rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none focus:ring-2 focus:ring-indigo-500/20"
            />
            <button
              type="submit"
              className="rounded-lg bg-slate-900 px-4 py-2 text-sm font-medium text-white hover:bg-slate-800 transition"
            >
              Unlock
            </button>
          </div>
          {error && <p className="text-xs text-rose-600">{error}</p>}
          <p className="text-[11px] text-slate-500">
            After payment on Razorpay, copy your Payment ID (starts with pay_) from the receipt screen and paste it above.
          </p>
        </form>
      </div>
    </div>
  );
}
