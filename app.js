/* UI glue for the Onyx AuthNet Deposit Builder. All work happens in authnet-core.js. */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const files = { woo: null, qbo: null, authnet: null };
  const ACCOUNT = 'onyx';
  const btn = $('build');
  $('clearing').value = window.AuthNet.ACCOUNTS[ACCOUNT].clearing;

  document.querySelectorAll('.drop').forEach((el) => {
    const slot = el.dataset.slot, input = el.querySelector('input');
    const set = (f) => {
      if (!f) return;
      files[slot] = f;
      el.classList.add('done');
      el.querySelector('.fname').textContent = f.name;
      btn.disabled = !(files.woo && files.qbo && files.authnet);
    };
    input.addEventListener('change', () => set(input.files[0]));
    el.addEventListener('dragover', (e) => { e.preventDefault(); el.classList.add('over'); });
    el.addEventListener('dragleave', () => el.classList.remove('over'));
    el.addEventListener('drop', (e) => { e.preventDefault(); el.classList.remove('over'); set(e.dataTransfer.files[0]); });
  });

  const money = (v) => Number(v).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  btn.addEventListener('click', async () => {
    $('error').hidden = true; $('result').hidden = true;
    btn.disabled = true; btn.textContent = 'Building…';
    try {
      const [wooBuffer, qboBuffer, authnetBuffer] = await Promise.all(
        [files.woo, files.qbo, files.authnet].map((f) => f.arrayBuffer()));
      let date;
      if ($('date').value) { const [y, m, d] = $('date').value.split('-'); date = `${m}/${d}/${y}`; }
      const out = window.AuthNet.buildWorkbook({
        wooBuffer, qboBuffer, authnetBuffer, date,
        account: ACCOUNT,
      });
      download(out.buffer, out.filename);
      render(out);
    } catch (e) {
      $('error').textContent = e.message || String(e);
      $('error').hidden = false;
    } finally {
      btn.disabled = false; btn.textContent = 'Build & download workbook';
    }
  });

  function download(buf, name) {
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  function render({ filename, summary: s, lines }) {
    const r2 = (v) => Math.round(v * 100) / 100;
    const $$ = (v) => '$' + money(Math.abs(v));
    const gap = r2(s.totalLine - s.totalFile);

    // ---- per-line review notes (plain English) ----
    const BAD_WOO = ['cancelled', 'canceled', 'refunded', 'failed', 'pending payment', 'on-hold', 'trash'];
    const notes = [];
    for (const L of lines) {
      const disc = r2(L.lineAmt - L.fileAmt);
      const td = L.isRefund ? 0 : r2(L.ott - L.qbtax);
      const ws = (L.wooStatus || '').toLowerCase();
      if (BAD_WOO.includes(ws)) {
        notes.push({ lvl: 'red', ord: L.ord, text: `Charged ${$$(L.fileAmt)} in Authorize.Net, but the Woo order status is <b>${esc(L.wooStatus)}</b>. Check whether this needs a refund, or whether the order should be marked completed.` });
      }
      if (disc !== 0 && td !== 0 && r2(disc + td) === 0) {
        notes.push({ lvl: 'amber', ord: L.ord, text: `Authorize.Net charged ${$$(L.fileAmt)} (same as the Woo total). QBO has ${$$(disc)} ${disc > 0 ? 'more' : 'less'} sales tax than Woo (QBO ${$$(L.qbtax)} vs Woo ${$$(L.ott)}). <b>Fix the sales tax on the QBO receipt.</b>` });
      } else if (disc !== 0) {
        notes.push({ lvl: 'amber', ord: L.ord, text: `QBO amount ${$$(L.lineAmt)} is ${$$(disc)} ${disc > 0 ? 'higher' : 'lower'} than the ${$$(L.fileAmt)} charged in Authorize.Net${td ? `; tax also differs by ${$$(td)}` : ''}. <b>Check the QBO receipt.</b>` });
      } else if (td !== 0) {
        notes.push({ lvl: 'amber', ord: L.ord, text: `Amounts match, but tax differs: Woo ${$$(L.ott)} vs QBO ${$$(L.qbtax)}. <b>Check the tax split on the QBO receipt.</b>` });
      }
    }
    const flagged = new Set(notes.map((n) => n.ord));

    // ---- headline banner ----
    let banner;
    if (!notes.length && !s.noReceipt) {
      banner = `<div class="banner ok"><b>All ${s.lines} lines match.</b> Authorize.Net and QBO agree; the deposit total is ${$$(s.totalFile)}.</div>`;
    } else {
      const parts = [];
      if (gap) parts.push(`QBO is ${$$(gap)} ${gap > 0 ? 'higher' : 'lower'} than what Authorize.Net actually charged (${$$(s.totalLine)} vs ${$$(s.totalFile)})`);
      if (s.noReceipt) parts.push(`${s.noReceipt} charged order(s) have no QBO receipt and were left out`);
      banner = `<div class="banner review"><b>${flagged.size || s.noReceipt} order(s) need review.</b> ${parts.join('. ')}${parts.length ? '.' : ''} The other ${s.lines - flagged.size} lines match exactly.</div>`;
    }

    $('resTitle').innerHTML = `Deposit ${esc(s.depositNo)} <span class="muted">(${esc(s.depositDate)}) · ${esc(filename)}</span>`;
    const stats = [
      ['Deposit To', s.clearingAccount, 'wide'], ['Lines in deposit', s.lines],
      ['Charged in Authorize.Net', '$' + money(s.totalFile)], ['Recorded in QBO', '$' + money(s.totalLine)],
      ['QBO − Authorize.Net', (gap ? (gap > 0 ? '+' : '−') : '') + '$' + money(Math.abs(gap)), gap ? 'warnv' : ''],
      ['Refund lines', s.refundLines], ['Orders to review', flagged.size, flagged.size ? 'warnv' : ''],
      ['Charged, no QBO receipt', s.noReceipt, s.noReceipt ? 'warnv' : ''],
    ];
    $('stats').innerHTML = banner + stats.map(([k, v, cls]) =>
      `<div class="stat ${cls === 'wide' ? 'wide' : ''}"><div class="k">${k}</div><div class="v ${cls === 'warnv' ? 'warnv' : ''}">${esc(v)}</div></div>`).join('');

    // ---- review list + info ----
    const w = [];
    if (notes.length) {
      w.push('<h3>Orders to review</h3><ul class="review">' + notes.map((n) =>
        `<li class="${n.lvl}"><span class="ord">#${esc(n.ord)}</span><span>${n.text}</span></li>`).join('') + '</ul>');
    }
    if (s.noReceipt) {
      w.push(`<div class="warn"><b>Left out of the deposit:</b> orders ${s.noReceiptOrders.map((o) => '#' + esc(o)).join(', ')} were charged in Authorize.Net but have no QBO receipt. Create the receipt in QBO, export again, and rebuild.</div>`);
    }
    const included = new Set(lines.map((L) => L.ord));
    const skipped = (s.droppedRows || []).map((d) => {
      const retried = included.has(d.ord) ? ' — the customer retried and the successful charge is included' : '';
      return `#${esc(d.ord)} (${esc(d.status)}, ${$$(d.amount)}${retried})`;
    });
    if (skipped.length) {
      w.push(`<div class="info"><b>Not included (payment not collected):</b> ${skipped.join('; ')}. No action needed.</div>`);
    }
    $('warnings').innerHTML = w.join('');

    // ---- table ----
    const cols = ['Received From', 'Type', 'Linked Txn', 'Line Amount (QBO)', 'File Amount (Auth.Net)', 'Discount', 'Woo Tax', 'QBO Tax', 'TaxDiff'];
    const body = lines.map((L) => {
      const disc = r2(L.lineAmt - L.fileAmt);
      const td = L.isRefund ? 0 : r2(L.ott - L.qbtax);
      return `<tr class="${flagged.has(L.ord) ? 'diff' : ''}"><td>${esc(L.cust)}</td><td>${L.linkType}</td><td>${esc(L.linkNo)}</td>` +
        [L.lineAmt, L.fileAmt, disc, L.ott, L.qbtax, td].map((v) => `<td class="num">${money(v)}</td>`).join('') + '</tr>';
    }).join('');
    $('preview').innerHTML = `<thead><tr>${cols.map((c) => `<th>${c}</th>`).join('')}</tr></thead><tbody>${body}</tbody>`;
    $('legend').innerHTML = '<b>Discount</b> = Line Amount (QBO) − File Amount (Authorize.Net). ' +
      '<b>TaxDiff</b> = Woo tax − QBO tax. A non-zero value means QBO doesn\'t match what was charged. ' +
      'Highlighted rows are listed under "Orders to review".';
    $('result').hidden = false;
  }
})();
