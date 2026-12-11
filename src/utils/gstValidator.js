import * as XLSX from 'xlsx';

// Canonical fields
export const CANONICAL_FIELDS = [
  'invoice_no',
  'invoice_date',
  'seller_gstin',
  'seller_state_code',
  'buyer_gstin',
  'buyer_state_code',
  'place_of_supply',
  'doc_type',
  'hsn_sac',
  'description',
  'qty',
  'unit',
  'rate_per_unit',
  'taxable_value',
  'gst_rate_pct',
  'cgst_amt',
  'sgst_amt',
  'igst_amt',
  'total_amt',
  'rcm_flag',
  'exempt_flag',
];

const HEADER_ALIASES = {
  invoice_no: ['invoice_no', 'invoiceno', 'inv_no', 'invno', 'invoice_number', 'bill_no', 'doc_no'],
  invoice_date: ['invoice_date', 'invoicedate', 'inv_date', 'invdate', 'date', 'bill_date', 'doc_date'],
  seller_gstin: ['seller_gstin', 'sellergstin', 'supplier_gstin', 'suppliergstin', 'from_gstin', 'gstin_seller'],
  seller_state_code: ['seller_state_code', 'sellerstatecode', 'supplier_state_code', 'seller_state', 'from_state'],
  buyer_gstin: ['buyer_gstin', 'buyergstin', 'recipient_gstin', 'customer_gstin', 'to_gstin', 'party_gstin'],
  buyer_state_code: ['buyer_state_code', 'buyerstatecode', 'recipient_state_code', 'buyer_state', 'to_state'],
  place_of_supply: ['place_of_supply', 'placeofsupply', 'pos', 'supply_state', 'pos_code'],
  doc_type: ['doc_type', 'doctype', 'document_type', 'type', 'inv_type'],
  hsn_sac: ['hsn_sac', 'hsnsac', 'hsn', 'sac', 'hsn_code', 'sac_code'],
  description: ['description', 'desc', 'item_description', 'particulars', 'item_name', 'goods_services'],
  qty: ['qty', 'quantity', 'qnty', 'units'],
  unit: ['unit', 'uom', 'uqc'],
  rate_per_unit: ['rate_per_unit', 'rateperunit', 'unit_price', 'price', 'rate'],
  taxable_value: ['taxable_value', 'taxablevalue', 'taxable_amt', 'taxable_amount', 'assessable_value', 'net_amount'],
  gst_rate_pct: ['gst_rate_pct', 'gstratepct', 'gst_rate', 'tax_rate', 'rate_pct', 'gst_pct'],
  cgst_amt: ['cgst_amt', 'cgstamt', 'cgst', 'cgst_amount'],
  sgst_amt: ['sgst_amt', 'sgstamt', 'sgst', 'sgst_amount', 'utgst_amt', 'utgst'],
  igst_amt: ['igst_amt', 'igstamt', 'igst', 'igst_amount'],
  total_amt: ['total_amt', 'totalamt', 'total', 'total_amount', 'invoice_total', 'grand_total', 'gross_total'],
  rcm_flag: ['rcm_flag', 'rcmflag', 'rcm', 'reverse_charge'],
  exempt_flag: ['exempt_flag', 'exemptflag', 'exempt', 'nil_rated', 'is_exempt'],
};

const GSTIN_REGEX = /^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$/;
const GST_2_0_RATES = new Set([0, 0.1, 0.25, 0.5, 1, 1.5, 3, 5, 18, 40]);
const LEGACY_RATES = new Set([12, 28]);

function normalizeKey(raw) {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/[\s\-./]+/g, '_')
    .replace(/[^a-z0-9_]/g, '');
}

export function mapHeaders(rawHeaders) {
  const mapping = {};
  for (const h of rawHeaders) {
    const norm = normalizeKey(h);
    const noUnderscore = norm.replace(/_/g, '');
    let matched = null;
    for (const [canonical, aliases] of Object.entries(HEADER_ALIASES)) {
      if (aliases.includes(norm) || aliases.includes(noUnderscore)) {
        matched = canonical;
        break;
      }
    }
    if (matched) {
      mapping[h] = matched;
    }
  }
  return mapping;
}

function toNum(val, fallback = 0) {
  if (val === null || val === undefined || val === '') return fallback;
  const cleaned = String(val).replace(/[₹,\s]/g, '');
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : fallback;
}

function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function padStateCode(val) {
  const s = String(val || '').trim();
  if (!s) return '';
  const digits = s.replace(/\D/g, '');
  if (!digits) return '';
  return digits.length === 1 ? '0' + digits : digits.slice(0, 2);
}

function isValidStateCode(code) {
  if (!code || !/^\d{2}$/.test(code)) return false;
  const n = parseInt(code, 10);
  return n >= 1 && n <= 38;
}

function isValidGstin(gstin) {
  if (!gstin) return false;
  if (!GSTIN_REGEX.test(gstin)) return false;
  return isValidStateCode(gstin.slice(0, 2));
}

export function validateBatch(rawRows, settings) {
  const {
    turnoverTier = 'gt5cr', // 'le5cr' | 'gt5cr'
    tolerance = 1.0,
    filingPeriod = '',
    buyerTypeOverride = 'auto', // 'auto' | 'force_b2b'
  } = settings;

  const tol = Math.max(0, Number(tolerance) || 0);
  const headers = rawRows.length > 0 ? Object.keys(rawRows[0]) : [];
  const headerMap = mapHeaders(headers);

  // Normalize rows
  const normalizedRows = rawRows.slice(0, 10000).map((raw, idx) => {
    const row = { _rowNum: idx + 1 };
    for (const field of CANONICAL_FIELDS) {
      row[field] = '';
    }
    for (const [origKey, val] of Object.entries(raw)) {
      const canonical = headerMap[origKey];
      if (canonical) {
        row[canonical] = val;
      }
    }

    row.invoice_no = String(row.invoice_no || '').trim();
    row.invoice_date = String(row.invoice_date || '').trim();
    row.seller_gstin = String(row.seller_gstin || '').trim().toUpperCase();
    row.buyer_gstin = String(row.buyer_gstin || '').trim().toUpperCase();
    row.seller_state_code =
      padStateCode(row.seller_state_code) ||
      (row.seller_gstin.length >= 2 ? row.seller_gstin.slice(0, 2) : '');
    row.buyer_state_code =
      padStateCode(row.buyer_state_code) ||
      (row.buyer_gstin.length >= 2 ? row.buyer_gstin.slice(0, 2) : '');
    row.place_of_supply = padStateCode(row.place_of_supply) || row.buyer_state_code || row.seller_state_code;
    row.doc_type = String(row.doc_type || 'TAX').trim().toUpperCase() || 'TAX';
    row.hsn_sac = String(row.hsn_sac || '').replace(/\s+/g, '').replace(/\D/g, '');
    row.description = String(row.description || '').trim();
    row.qty = row.qty === '' || row.qty === undefined ? 1 : toNum(row.qty, 1);
    row.unit = String(row.unit || '').trim();
    row.rate_per_unit = toNum(row.rate_per_unit, 0);
    row.taxable_value = toNum(row.taxable_value, 0);
    row.gst_rate_pct = toNum(row.gst_rate_pct, 0);
    row.cgst_amt = toNum(row.cgst_amt, 0);
    row.sgst_amt = toNum(row.sgst_amt, 0);
    row.igst_amt = toNum(row.igst_amt, 0);
    row.total_amt = toNum(row.total_amt, 0);
    row.rcm_flag = String(row.rcm_flag || 'N').trim().toUpperCase().startsWith('Y') ? 'Y' : 'N';
    row.exempt_flag = String(row.exempt_flag || 'N').trim().toUpperCase().startsWith('Y') ? 'Y' : 'N';

    return row;
  });

  // Pre-pass for duplicates & sequence gaps
  const exactInvDateMap = new Map(); // seller_gstin|invoice_no|invoice_date -> count
  const invDatesMap = new Map(); // seller_gstin|invoice_no -> Set of dates
  const seqBySellerPrefix = new Map(); // seller_gstin|prefix -> Set of numbers

  for (const r of normalizedRows) {
    if (!r.invoice_no) continue;
    const exactKey = `${r.seller_gstin}|${r.invoice_no}|${r.invoice_date}`;
    exactInvDateMap.set(exactKey, (exactInvDateMap.get(exactKey) || 0) + 1);

    const invKey = `${r.seller_gstin}|${r.invoice_no}`;
    if (!invDatesMap.has(invKey)) invDatesMap.set(invKey, new Set());
    invDatesMap.get(invKey).add(r.invoice_date);

    // Extract trailing digits for sequence gap check
    const m = r.invoice_no.match(/^(.*?)(\d+)$/);
    if (m) {
      const prefixKey = `${r.seller_gstin}|${m[1]}`;
      if (!seqBySellerPrefix.has(prefixKey)) seqBySellerPrefix.set(prefixKey, new Set());
      seqBySellerPrefix.get(prefixKey).add(parseInt(m[2], 10));
    }
  }

  // Compute sequence gaps
  const sequenceGaps = [];
  for (const [prefixKey, numSet] of seqBySellerPrefix.entries()) {
    if (numSet.size < 2) continue;
    const sorted = Array.from(numSet).sort((a, b) => a - b);
    const min = sorted[0];
    const max = sorted[sorted.length - 1];
    // Cap gap scan to reasonable range (e.g. max - min <= 5000)
    if (max - min <= 5000) {
      const [seller, prefix] = prefixKey.split('|');
      const missing = [];
      for (let n = min; n <= max; n++) {
        if (!numSet.has(n)) missing.push(`${prefix}${n}`);
      }
      if (missing.length > 0) {
        sequenceGaps.push({ seller, prefix, missing: missing.slice(0, 20), totalMissing: missing.length });
      }
    }
  }

  // Validate each row
  const results = normalizedRows.map((r) => {
    const errors = [];
    const warnings = [];

    // 1. GSTIN check
    if (r.seller_gstin && !isValidGstin(r.seller_gstin)) {
      errors.push('BAD_GSTIN');
    } else if (!r.seller_gstin) {
      errors.push('BAD_GSTIN');
    }

    const isB2B = buyerTypeOverride === 'force_b2b' || Boolean(r.buyer_gstin);
    if (r.buyer_gstin && !isValidGstin(r.buyer_gstin)) {
      if (!errors.includes('BAD_GSTIN')) errors.push('BAD_GSTIN');
    }

    // 2. HSN/SAC check
    const hsn = r.hsn_sac;
    if (!hsn) {
      errors.push('BAD_HSN');
    } else {
      const isSac = hsn.startsWith('99');
      if (isSac) {
        if (hsn.length !== 6) {
          errors.push('BAD_HSN');
        }
      } else {
        const chapter = parseInt(hsn.slice(0, 2), 10);
        if (hsn.length < 2 || chapter < 1 || chapter > 98) {
          errors.push('BAD_HSN');
        } else {
          // Notification 78/2020 digit length
          if (turnoverTier === 'le5cr') {
            if (isB2B && hsn.length < 4) {
              errors.push('HSN_DIGITS_SHORT');
            }
          } else {
            // > 5 Cr requires >= 6 digits for both B2B & B2C
            if (hsn.length < 6) {
              errors.push('HSN_DIGITS_SHORT');
            }
          }
        }
      }
    }

    // 3. Duplicate invoice check
    if (r.invoice_no) {
      const exactKey = `${r.seller_gstin}|${r.invoice_no}|${r.invoice_date}`;
      const invKey = `${r.seller_gstin}|${r.invoice_no}`;
      if ((exactInvDateMap.get(exactKey) || 0) > 1 || (invDatesMap.get(invKey)?.size || 0) > 1) {
        errors.push('DUPLICATE_INVOICE_NO');
      }
    }

    // 4. GST 2.0 Rate Allowlist
    const rate = r.gst_rate_pct;
    if (r.exempt_flag === 'Y') {
      if (rate !== 0) {
        errors.push('BAD_RATE');
      }
    } else if (LEGACY_RATES.has(rate)) {
      warnings.push('LEGACY_RATE');
    } else if (!GST_2_0_RATES.has(rate)) {
      errors.push('BAD_RATE');
    }

    // 5. Tax Arithmetic
    const isBosOrRcm = r.doc_type === 'BOS' || r.rcm_flag === 'Y';
    const expectedTax = isBosOrRcm ? 0 : round2((r.taxable_value * rate) / 100);
    const actualTax = round2(r.cgst_amt + r.sgst_amt + r.igst_amt);

    if (r.doc_type === 'BOS' && actualTax > tol) {
      errors.push('BOS_WITH_TAX');
    }
    if (r.rcm_flag === 'Y' && actualTax > tol) {
      errors.push('RCM_TAX_CHARGED');
    }

    if (!isBosOrRcm && Math.abs(actualTax - expectedTax) > tol) {
      errors.push('TAX_MISMATCH');
    }

    // 6. Intra vs Inter-State Split
    const isIntra =
      r.place_of_supply &&
      r.seller_state_code &&
      r.place_of_supply === r.seller_state_code;

    let suggested_cgst = 0;
    let suggested_sgst = 0;
    let suggested_igst = 0;

    if (!isBosOrRcm) {
      if (isIntra) {
        suggested_cgst = round2(expectedTax / 2);
        suggested_sgst = round2(expectedTax / 2);
        suggested_igst = 0;
        if (
          r.igst_amt > tol ||
          Math.abs(r.cgst_amt - r.sgst_amt) > tol ||
          Math.abs(r.cgst_amt + r.sgst_amt - expectedTax) > tol
        ) {
          errors.push('WRONG_SPLIT');
        }
      } else {
        suggested_cgst = 0;
        suggested_sgst = 0;
        suggested_igst = expectedTax;
        if (
          r.cgst_amt > tol ||
          r.sgst_amt > tol ||
          Math.abs(r.igst_amt - expectedTax) > tol
        ) {
          errors.push('WRONG_SPLIT');
        }
      }
    }

    const suggested_total = round2(r.taxable_value + suggested_cgst + suggested_sgst + suggested_igst);

    // 8. Total Check
    const expectedTotal = round2(r.taxable_value + r.cgst_amt + r.sgst_amt + r.igst_amt);
    if (Math.abs(r.total_amt - expectedTotal) > tol) {
      errors.push('TOTAL_MISMATCH');
    }

    const allCodes = [...errors, ...warnings];
    const verdict = errors.length > 0 ? 'FAIL' : warnings.length > 0 ? 'WARN' : 'PASS';
    const taxAtRisk = verdict === 'FAIL' ? round2(Math.max(Math.abs(actualTax - expectedTax), actualTax)) : 0;

    return {
      ...r,
      errors,
      warnings,
      reasonCodes: allCodes,
      verdict,
      expectedTax,
      actualTax,
      taxAtRisk,
      suggested_cgst,
      suggested_sgst,
      suggested_igst,
      suggested_total,
      supplyType: isIntra ? 'Intra-State' : 'Inter-State',
    };
  });

  // 9. Invoice-Level Rollup
  const invoiceMap = new Map();
  for (const r of results) {
    const key = `${r.seller_gstin}|${r.invoice_no || 'ROW_' + r._rowNum}`;
    if (!invoiceMap.has(key)) {
      invoiceMap.set(key, {
        invoice_no: r.invoice_no,
        invoice_date: r.invoice_date,
        seller_gstin: r.seller_gstin,
        buyer_gstin: r.buyer_gstin,
        line_count: 0,
        taxable_value: 0,
        cgst_amt: 0,
        sgst_amt: 0,
        igst_amt: 0,
        total_amt: 0,
        suggested_total: 0,
        fail_lines: 0,
        warn_lines: 0,
      });
    }
    const inv = invoiceMap.get(key);
    inv.line_count += 1;
    inv.taxable_value = round2(inv.taxable_value + r.taxable_value);
    inv.cgst_amt = round2(inv.cgst_amt + r.cgst_amt);
    inv.sgst_amt = round2(inv.sgst_amt + r.sgst_amt);
    inv.igst_amt = round2(inv.igst_amt + r.igst_amt);
    inv.total_amt = round2(inv.total_amt + r.total_amt);
    inv.suggested_total = round2(inv.suggested_total + r.suggested_total);
    if (r.verdict === 'FAIL') inv.fail_lines += 1;
    if (r.verdict === 'WARN') inv.warn_lines += 1;
  }

  const invoiceSummary = Array.from(invoiceMap.values()).map((inv) => ({
    ...inv,
    invoice_verdict: inv.fail_lines > 0 ? 'FAIL' : inv.warn_lines > 0 ? 'WARN' : 'PASS',
  }));

  // Reason code counts
  const reasonCounts = {};
  for (const r of results) {
    for (const code of r.reasonCodes) {
      reasonCounts[code] = (reasonCounts[code] || 0) + 1;
    }
  }
  if (sequenceGaps.length > 0) {
    reasonCounts['GAP_VERIFY'] = sequenceGaps.reduce((acc, g) => acc + g.totalMissing, 0);
  }

  const totalLines = results.length;
  const passedLines = results.filter((r) => r.verdict === 'PASS').length;
  const warnLines = results.filter((r) => r.verdict === 'WARN').length;
  const failedLines = results.filter((r) => r.verdict === 'FAIL').length;
  const totalTaxAtRisk = round2(results.reduce((acc, r) => acc + r.taxAtRisk, 0));

  return {
    results,
    invoiceSummary,
    sequenceGaps,
    reasonCounts,
    summary: {
      totalLines,
      passedLines,
      warnLines,
      failedLines,
      totalTaxAtRisk,
      filingPeriod,
    },
  };
}

export function getSampleInvoiceBatch() {
  return [
    {
      invoice_no: 'INV-2026-001',
      invoice_date: '2026-10-05',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '847130',
      description: 'Laptops & Accessories',
      qty: 2,
      unit: 'NOS',
      rate_per_unit: 50000,
      taxable_value: 100000,
      gst_rate_pct: 18,
      cgst_amt: 9000,
      sgst_amt: 9000,
      igst_amt: 0,
      total_amt: 118000,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-002',
      invoice_date: '2026-10-06',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '29AABCT1332L1Z5',
      buyer_state_code: '29',
      place_of_supply: '29',
      doc_type: 'TAX',
      hsn_sac: '998314',
      description: 'IT Consulting Services',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 50000,
      taxable_value: 50000,
      gst_rate_pct: 18,
      cgst_amt: 4500,
      sgst_amt: 4500,
      igst_amt: 0, // WRONG_SPLIT: Inter-state charged CGST+SGST instead of IGST
      total_amt: 59000,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-003',
      invoice_date: '2026-10-07',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27INVALIDGSTIN1', // BAD_GSTIN
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '3004', // HSN_DIGITS_SHORT if >5Cr
      description: 'Pharmaceutical Supplies',
      qty: 10,
      unit: 'BOX',
      rate_per_unit: 1000,
      taxable_value: 10000,
      gst_rate_pct: 5,
      cgst_amt: 250,
      sgst_amt: 250,
      igst_amt: 0,
      total_amt: 10500,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-005', // GAP_VERIFY (004 missing)
      invoice_date: '2026-10-08',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '07AAACA4321B1Z9',
      buyer_state_code: '07',
      place_of_supply: '07',
      doc_type: 'TAX',
      hsn_sac: '851712',
      description: 'Telecom Equipment',
      qty: 5,
      unit: 'NOS',
      rate_per_unit: 20000,
      taxable_value: 100000,
      gst_rate_pct: 12, // LEGACY_RATE warning
      cgst_amt: 0,
      sgst_amt: 0,
      igst_amt: 12000,
      total_amt: 112000,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-006',
      invoice_date: '2026-10-09',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'BOS', // BOS_WITH_TAX
      hsn_sac: '100199',
      description: 'Exempted Agricultural Produce',
      qty: 100,
      unit: 'KGS',
      rate_per_unit: 50,
      taxable_value: 5000,
      gst_rate_pct: 0,
      cgst_amt: 125,
      sgst_amt: 125,
      igst_amt: 0,
      total_amt: 5250,
      rcm_flag: 'N',
      exempt_flag: 'Y',
    },
    {
      invoice_no: 'INV-2026-007',
      invoice_date: '2026-10-10',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '730890',
      description: 'Steel Fabrication',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 40000,
      taxable_value: 40000,
      gst_rate_pct: 18,
      cgst_amt: 3000, // TAX_MISMATCH (should be 3600 each)
      sgst_amt: 3000,
      igst_amt: 0,
      total_amt: 46000,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-008',
      invoice_date: '2026-10-11',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '29AABCT1332L1Z5',
      buyer_state_code: '29',
      place_of_supply: '29',
      doc_type: 'TAX',
      hsn_sac: '998313',
      description: 'Software Maintenance',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 25000,
      taxable_value: 25000,
      gst_rate_pct: 18,
      cgst_amt: 0,
      sgst_amt: 0,
      igst_amt: 4500,
      total_amt: 29500,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-008', // DUPLICATE_INVOICE_NO
      invoice_date: '2026-10-11',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '29AABCT1332L1Z5',
      buyer_state_code: '29',
      place_of_supply: '29',
      doc_type: 'TAX',
      hsn_sac: '998313',
      description: 'Software Maintenance (Duplicate)',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 25000,
      taxable_value: 25000,
      gst_rate_pct: 18,
      cgst_amt: 0,
      sgst_amt: 0,
      igst_amt: 4500,
      total_amt: 29500,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-009',
      invoice_date: '2026-10-12',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '996511',
      description: 'GTA Freight (RCM)',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 15000,
      taxable_value: 15000,
      gst_rate_pct: 5,
      cgst_amt: 375,
      sgst_amt: 375, // RCM_TAX_CHARGED
      igst_amt: 0,
      total_amt: 15750,
      rcm_flag: 'Y',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-010',
      invoice_date: '2026-10-13',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '847130',
      description: 'Retail B2C Sale',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 30000,
      taxable_value: 30000,
      gst_rate_pct: 18,
      cgst_amt: 2700,
      sgst_amt: 2700,
      igst_amt: 0,
      total_amt: 35400,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-011',
      invoice_date: '2026-10-14',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '847130',
      description: 'Hardware Peripheral',
      qty: 2,
      unit: 'NOS',
      rate_per_unit: 5000,
      taxable_value: 10000,
      gst_rate_pct: 14, // BAD_RATE
      cgst_amt: 700,
      sgst_amt: 700,
      igst_amt: 0,
      total_amt: 11400,
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
    {
      invoice_no: 'INV-2026-012',
      invoice_date: '2026-10-15',
      seller_gstin: '27AABCU9603R1ZM',
      seller_state_code: '27',
      buyer_gstin: '27AADCB2230M1Z2',
      buyer_state_code: '27',
      place_of_supply: '27',
      doc_type: 'TAX',
      hsn_sac: '847130',
      description: 'Monitor 27-inch',
      qty: 1,
      unit: 'NOS',
      rate_per_unit: 20000,
      taxable_value: 20000,
      gst_rate_pct: 18,
      cgst_amt: 1800,
      sgst_amt: 1800,
      igst_amt: 0,
      total_amt: 24000, // TOTAL_MISMATCH (should be 23600)
      rcm_flag: 'N',
      exempt_flag: 'N',
    },
  ];
}

export function downloadSampleTemplate() {
  const sample = getSampleInvoiceBatch().slice(0, 3);
  const ws = XLSX.utils.json_to_sheet(sample);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Invoices_Template');
  XLSX.writeFile(wb, 'gst_invoice_template.xlsx');
}

export function downloadAuditPack(validationOutput) {
  const { results, invoiceSummary, reasonCounts, summary } = validationOutput;

  const summaryRows = [
    { Metric: 'Total Lines Checked', Value: summary.totalLines },
    { Metric: 'Passed Lines', Value: summary.passedLines },
    { Metric: 'Warning Lines', Value: summary.warnLines },
    { Metric: 'Failed Lines', Value: summary.failedLines },
    { Metric: 'Total Tax at Risk (INR)', Value: summary.totalTaxAtRisk },
    { Metric: 'Filing Period', Value: summary.filingPeriod || 'All' },
    ...Object.entries(reasonCounts).map(([code, count]) => ({
      Metric: `Reason: ${code}`,
      Value: count,
    })),
  ];

  const formatRow = (r) => ({
    Row: r._rowNum,
    Invoice_No: r.invoice_no,
    Invoice_Date: r.invoice_date,
    Seller_GSTIN: r.seller_gstin,
    Buyer_GSTIN: r.buyer_gstin,
    POS: r.place_of_supply,
    Doc_Type: r.doc_type,
    HSN_SAC: r.hsn_sac,
    Taxable_Value: r.taxable_value,
    GST_Rate_Pct: r.gst_rate_pct,
    CGST: r.cgst_amt,
    SGST: r.sgst_amt,
    IGST: r.igst_amt,
    Total: r.total_amt,
    Verdict: r.verdict,
    Reason_Codes: r.reasonCodes.join(', '),
    suggested_cgst: r.suggested_cgst,
    suggested_sgst: r.suggested_sgst,
    suggested_igst: r.suggested_igst,
    suggested_total: r.suggested_total,
  });

  const passRows = results.filter((r) => r.verdict === 'PASS' || r.verdict === 'WARN').map(formatRow);
  const failRows = results.filter((r) => r.verdict === 'FAIL').map(formatRow);

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'Summary');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(passRows.length ? passRows : [{ Info: 'No passed rows' }]), 'Pass');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(failRows.length ? failRows : [{ Info: 'No failed rows' }]), 'Fail');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(invoiceSummary), 'Invoice_summary');
  XLSX.writeFile(wb, 'gst_invoice_audit_pack.xlsx');
}

export function downloadFailCsv(validationOutput) {
  const failRows = validationOutput.results
    .filter((r) => r.verdict === 'FAIL')
    .map((r) => ({
      Row: r._rowNum,
      Invoice_No: r.invoice_no,
      Invoice_Date: r.invoice_date,
      Seller_GSTIN: r.seller_gstin,
      Buyer_GSTIN: r.buyer_gstin,
      POS: r.place_of_supply,
      HSN_SAC: r.hsn_sac,
      Taxable_Value: r.taxable_value,
      GST_Rate_Pct: r.gst_rate_pct,
      CGST: r.cgst_amt,
      SGST: r.sgst_amt,
      IGST: r.igst_amt,
      Total: r.total_amt,
      Reason_Codes: r.reasonCodes.join('; '),
      suggested_cgst: r.suggested_cgst,
      suggested_sgst: r.suggested_sgst,
      suggested_igst: r.suggested_igst,
      suggested_total: r.suggested_total,
    }));

  const ws = XLSX.utils.json_to_sheet(failRows.length ? failRows : [{ Info: 'No failed rows' }]);
  const csv = XLSX.utils.sheet_to_csv(ws);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'gst_invoice_check_failures.csv';
  a.click();
  URL.revokeObjectURL(url);
}
