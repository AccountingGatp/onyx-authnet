/*
===============================================================================
 ONYX AUTHORIZE.NET DEPOSIT BUILDER  (runs in the browser; also loads in Node)
   Output is identical in layout to the FC "Sales_Authnet" sheet.
   Woo + QBO + Authorize.Net  ->  QBO deposit-import "output sheet"
===============================================================================

 Same logic as the CLI reference (authnet_deposit.js), but reads the three
 uploaded files from in-memory buffers and returns the finished workbook as a
 Buffer. Nothing is read from or written to the filesystem.

 Output sheets:
   Sales_Authnet : Saasant deposit-import lines (14 cols, live formulas K & N)
   Difference    : QBO vs Woo, order totals that DON'T match
   Matched       : QBO vs Woo, order totals that DO match
   NotFound      : QBO rows with no Woo order
   Checks        : reconciliation totals + exceptions to review

 COLUMN LOGIC
   Line Amount            = QBO "Amount" (col H), as-is
   File Amount            = Authorize.Net "Settlement Amount" (signed for refunds)
   Discount               = Line Amount - File Amount            (=F-J)
   Order Total Tax Amount = Woo "Order Total Tax Amount"
   QBSalesTax             = QBO "Sales tax" (col G)
   TaxDiff                = Order Total Tax Amount - QBSalesTax   (=L-M)

 RULES
   * Only Auth.Net rows that actually settled are deposited:
       OLD portal (FC):   sales   -> "Settled Successfully"
                          refunds -> "Credited" / "Refund Settled Successfully"
       NEW portal (Onyx): sales   -> "Charge"
                          refunds -> "Refund" / "Credit" / "Credited"
     Declines / errors / held / voided / authorized-pending are dropped
     ("Decline" in the new portal).
   * Order ID = Auth.Net "Invoice Number", matched to QBO order no. (text after
     '#'), leading zeros ignored.
   * Refund / Credit -> negative RefundReceipt lines (TaxDiff forced to 0).
   * A settled txn with no QBO receipt is left OUT and listed on Checks (red).
   * Deposit To Account comes from the selected account profile (ACCOUNTS):
       fc   -> "First Citizen Clearing Account"
       onyx -> "Onyx Clearing Account"
     Deposit No = "AN"+MMDD.
===============================================================================
*/

(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('xlsx'));
  else root.AuthNet = factory(root.XLSX);
})(typeof self !== 'undefined' ? self : this, function (XLSX) {
'use strict';
const IS_NODE = typeof Buffer !== 'undefined' && typeof window === 'undefined';

// Account profiles. Only the deposit-to (clearing) account differs between
// FC and Onyx; everything else in the output stays identical.
const ACCOUNTS = {
  fc:   { label: 'First Citizen (FC)', clearing: 'First Citizen Clearing Account' },
  onyx: { label: 'Onyx',               clearing: 'Onyx Clearing Account' },
};
const DEFAULT_ACCOUNT = 'onyx';
const PREFIX = 'AN';

// ----------------------------- helpers --------------------------------------
const num = (v) => { const n = parseFloat(String(v ?? '').replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; };
const r2 = (v) => Math.round((v + Number.EPSILON) * 100) / 100;
const normOrd = (v) => { let s = String(v ?? '').trim(); s = s.replace(/^0+(?=\d)/, ''); return s; };
const lc = (v) => String(v ?? '').trim().toLowerCase();

// Read the first sheet of a buffer as an array-of-arrays (rows of cells).
function readAoA(buffer) {
  const wb = XLSX.read(buffer instanceof ArrayBuffer ? new Uint8Array(buffer) : buffer,
    { type: IS_NODE ? 'buffer' : 'array', cellDates: false, raw: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: false });
}

// Find the header row (0-based) that contains a token, scanning the first rows.
function findHeaderRow(rows, mustContain, maxScan = 8) {
  const t = mustContain.toLowerCase();
  for (let r = 0; r < Math.min(maxScan, rows.length); r++) {
    const joined = rows[r].map((c) => String(c).toLowerCase());
    if (joined.some((c) => c.includes(t)) &&
        joined.slice(0, 4).some((c) => c.includes('date'))) return r;
  }
  return 0;
}

// Column index whose header equals `nameContains` (exact, case-insensitive) if
// possible, otherwise the first header that contains it. Exact-first avoids
// "Sales tax" matching "Total before sales tax".
function col(headerRow, nameContains) {
  const t = nameContains.toLowerCase();
  const norm = headerRow.map((h) => String(h).trim().toLowerCase());
  let i = norm.findIndex((h) => h === t);
  if (i < 0) i = norm.findIndex((h) => h.includes(t));
  if (i < 0) throw new Error(`Column not found: "${nameContains}" (headers: ${headerRow.join(' | ')})`);
  return i;
}

function parseAuthDate(s) {
  // "02-Jul-2026 06:20:14 PM PDT" -> Date
  const m = String(s).match(/(\d{1,2})-([A-Za-z]{3})-(\d{4})/);
  if (!m) return null;
  const mon = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']
    .indexOf(m[2].toLowerCase());
  if (mon < 0) return null;
  return new Date(+m[3], mon, +m[1]);
}
const mmddyyyy = (d) => `${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}/${d.getFullYear()}`;
const mmdd = (d) => `${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
const MONTH_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

// ----------------------------- loaders --------------------------------------
function loadWoo(buffer) {
  const rows = readAoA(buffer);
  const h = rows[0];
  const cOrd = col(h, 'Order Number'), cTot = col(h, 'Order Total Amount'), cTax = col(h, 'Order Total Tax Amount');
  const cSt = h.findIndex((x) => lc(x) === 'order status');
  const tot = new Map(), tax = new Map(), status = new Map();
  for (let r = 1; r < rows.length; r++) {
    const o = normOrd(rows[r][cOrd]); if (!o) continue;
    if (!tot.has(o)) {
      tot.set(o, num(rows[r][cTot])); tax.set(o, num(rows[r][cTax]));
      if (cSt >= 0) status.set(o, String(rows[r][cSt] ?? '').trim());
    }
  }
  return { tot, tax, status };
}

function loadQBO(buffer) {
  const rows = readAoA(buffer);
  const hr = findHeaderRow(rows, 'Amount');
  const h = rows[hr];
  const c = {
    date: col(h, 'Date'), type: col(h, 'Type'), no: col(h, 'No'), cust: col(h, 'Customer'),
    memo: col(h, 'Memo'), tbt: col(h, 'Total before'), tax: col(h, 'Sales tax'),
    amt: col(h, 'Amount'), stat: col(h, 'Status'),
  };
  const sr = new Map(), rf = new Map(), all = [];
  for (let r = hr + 1; r < rows.length; r++) {
    const noVal = String(rows[r][c.no] ?? '');
    if (!noVal.includes('#')) continue;
    const o = normOrd(noVal.slice(noVal.indexOf('#') + 1));
    const rec = {
      ord: o, date: rows[r][c.date], type: rows[r][c.type], no: noVal,
      cust: rows[r][c.cust], memo: rows[r][c.memo], stat: rows[r][c.stat],
      tax: num(rows[r][c.tax]), amt: num(rows[r][c.amt]),
    };
    all.push(rec);
    const t = lc(rec.type);
    if (t === 'sales receipt' && !sr.has(o)) sr.set(o, rec);
    else if (t === 'refund' && !rf.has(o)) rf.set(o, rec);
  }
  return { sr, rf, all };
}

function loadAuth(buffer) {
  const rows = readAoA(buffer);
  const h = rows[0];
  const c = {
    status: col(h, 'Transaction Status'), type: col(h, 'Transaction Type'),
    inv: col(h, 'Invoice Number'), amt: col(h, 'Settlement Amount'),
    date: col(h, 'Settlement Date'), fn: col(h, 'Customer First Name'),
    ln: col(h, 'Customer Last Name'), email: col(h, 'Email'),
  };
  // A row counts only if it actually settled.
  //   Old MCB portal: sales "Settled Successfully"; refunds "Credited" /
  //                   "Refund Settled Successfully".
  //   New portal:     sales "Charge"; refunds "Refund" / "Credit".
  // Everything else (Declined / Decline, General Error, Held, Voided,
  // Authorized-pending...) never reaches the bank and is dropped.
  const SETTLED = new Set(['settled successfully', 'refund settled successfully',
    'credited', 'charge', 'charged', 'refund', 'refunded', 'credit']);
  const out = [], seen = new Set(), dropped = {}, droppedRows = [];
  for (let r = 1; r < rows.length; r++) {
    const status = lc(rows[r][c.status]).replace(/\s+/g, ' ');
    if (!SETTLED.has(status)) {
      dropped[status || '(blank)'] = (dropped[status || '(blank)'] || 0) + 1;
      droppedRows.push({ ord: normOrd(rows[r][c.inv]), status: String(rows[r][c.status]).trim(), amount: num(rows[r][c.amt]) });
      continue;
    }
    const t = lc(rows[r][c.type]);
    const isRefund = t.includes('refund') || t.includes('credit') ||
      status.includes('credit') || status.includes('refund');
    const ord = normOrd(rows[r][c.inv]);
    const key = ord + '|' + (isRefund ? 'R' : 'S');
    if (seen.has(key)) continue; seen.add(key);                        // dedupe retries
    out.push({
      ord, isRefund, amount: num(rows[r][c.amt]),
      first: rows[r][c.fn], last: rows[r][c.ln], email: rows[r][c.email],
      settleRaw: rows[r][c.date],
    });
  }
  out.dropped = dropped;
  out.droppedRows = droppedRows;
  return out;
}

// ----------------------------- core build -----------------------------------
function build(woo, qbo, auth, depDate, clearing) {
  const depNo = PREFIX + mmdd(depDate);
  const dstr = mmddyyyy(depDate);
  const lines = [], missing = [];

  for (const t of auth) {
    const src = t.isRefund ? qbo.rf : qbo.sr;
    const q = src.get(t.ord);
    if (!q) { missing.push(t); continue; }
    const sign = t.isRefund ? -1 : 1;
    const fileAmt = r2(sign * t.amount);
    const ott = r2(sign * (woo.tax.get(t.ord) ?? 0));   // Woo tax
    const qbtax = r2(q.tax);                            // QBO col G
    const lineAmt = r2(q.amt);                          // QBO col H, as-is
    lines.push({
      depNo, clearing, date: dstr, cust: q.cust,
      linkType: t.isRefund ? 'RefundReceipt' : 'SalesReceipt',
      lineAmt, currency: 'USD', linkNo: q.no, dattt: dstr,
      fileAmt, ott, qbtax, isRefund: t.isRefund,
      ord: t.ord, wooTotal: woo.tot.get(t.ord), wooStatus: woo.status.get(t.ord) || '',
    });
  }

  return { depNo, dstr, lines, missing };
}

// ----------------------------- workbook out ---------------------------------
const MONEY = '#,##0.00;\\(#,##0.00\\);"-"';   // same format string as the FC output

function buildWorkbookObject(res) {
  const wb = XLSX.utils.book_new();

  // ---- Sales_Authnet (the only sheet; live TaxDiff formula in M) ----
  const hdr = ['Deposit No', 'Deposit To Account', 'Date', 'Received From', 'Linked Transaction Type',
    'Line Amount', 'Currency Code', 'Linked Transaction Number', 'dattt', 'File Amount',
    'Discount', 'Order Total Tax Amount', 'QBSalesTax', 'TaxDiff'];
  const ws = XLSX.utils.aoa_to_sheet([hdr]);
  res.lines.forEach((L, i) => {
    const R = i + 2;                 // 1-based Excel row
    const row = {
      A: L.depNo, B: L.clearing, C: L.date, D: L.cust, E: L.linkType,
      F: L.lineAmt, G: L.currency, H: L.linkNo, I: L.dattt, J: L.fileAmt,
      K: { t: 'n', f: `F${R}-J${R}`, v: r2(L.lineAmt - L.fileAmt) },   // Discount = Line - File
      L: L.ott, M: L.qbtax,
      N: L.isRefund ? { t: 'n', v: 0 } : { t: 'n', f: `L${R}-M${R}`, v: r2(L.ott - L.qbtax) },  // TaxDiff = OTT - QBSalesTax
    };
    for (const [colL, val] of Object.entries(row)) {
      const ref = colL + R;
      ws[ref] = (val && typeof val === 'object' && ('f' in val || 'v' in val)) ? val
        : { t: typeof val === 'number' ? 'n' : 's', v: val };
      if (['F', 'J', 'K', 'L', 'M', 'N'].includes(colL)) ws[ref].z = MONEY;
    }
  });
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: res.lines.length, c: 13 } });
  ws['!cols'] = [10, 26, 11, 42, 22, 12, 8, 24, 11, 12, 10, 16, 12, 10].map((w) => ({ wch: w }));
  ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: res.lines.length, c: 13 } }) };
  XLSX.utils.book_append_sheet(wb, ws, 'Sales_Authnet');

  return wb;
}

// ----------------------------- public API -----------------------------------
// Accepts the three uploaded buffers (+ optional deposit date "MM/DD/YYYY",
// account key "fc" | "onyx", optional clearing-account override),
// returns { buffer, filename, summary }. Nothing touches disk.
function buildWorkbook({ wooBuffer, qboBuffer, authnetBuffer, date, account, clearing }) {
  const acctKey = ACCOUNTS[lc(account)] ? lc(account) : DEFAULT_ACCOUNT;
  const clearingAcct = String(clearing || '').trim() || ACCOUNTS[acctKey].clearing;
  const woo = loadWoo(wooBuffer);
  const qbo = loadQBO(qboBuffer);
  const auth = loadAuth(authnetBuffer);
  if (!auth.length) {
    throw new Error('No settled transactions found in the Authorize.Net file. Statuses seen: ' +
      Object.entries(auth.dropped).map(([k, v]) => `${k} (${v})`).join(', '));
  }

  let depDate;
  if (date) {
    const p = String(date).split('/');
    depDate = new Date(+p[2], +p[0] - 1, +p[1]);
  } else {
    for (const t of auth) { const d = parseAuthDate(t.settleRaw); if (d) { depDate = d; break; } }
    if (!depDate) depDate = new Date();
  }

  const res = build(woo, qbo, auth, depDate, clearingAcct);
  const wb = buildWorkbookObject(res);
  const buffer = XLSX.write(wb, { type: IS_NODE ? 'buffer' : 'array', bookType: 'xlsx' });

  const filename = `AuthorizeNet_${String(depDate.getDate()).padStart(2, '0')}_` +
    `${MONTH_ABBR[depDate.getMonth()]}_output.xlsx`;

  const totalFile = r2(res.lines.reduce((s, l) => s + l.fileAmt, 0));
  const totalLine = r2(res.lines.reduce((s, l) => s + l.lineAmt, 0));

  return {
    buffer,
    filename,
    summary: {
      account: acctKey,
      clearingAccount: clearingAcct,
      depositNo: res.depNo,
      depositDate: res.dstr,
      lines: res.lines.length,
      totalFile,
      totalLine,
      refundLines: res.lines.filter((l) => l.isRefund).length,
      taxDiffLines: res.lines.filter((l) => !l.isRefund && r2(l.ott - l.qbtax) !== 0).length,
      noReceipt: res.missing.length,
      noReceiptOrders: res.missing.map((m) => m.ord),
      droppedStatuses: auth.dropped,
      droppedRows: auth.droppedRows,
    },
    lines: res.lines,
    missing: res.missing,
  };
}

return { buildWorkbook, ACCOUNTS };
});
