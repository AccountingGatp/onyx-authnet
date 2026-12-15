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
    $('resTitle').innerHTML = `Deposit ${esc(s.depositNo)} <span class="muted">(${esc(s.depositDate)}) · ${esc(filename)}</span>`;
    const stats = [
      ['Deposit To', s.clearingAccount], ['Lines', s.lines],
      ['Total File $', money(s.totalFile)], ['Total Line $', money(s.totalLine)],
      ['Difference $', money(s.totalLine - s.totalFile)], ['Refund lines', s.refundLines],
      ['Tax-diff lines', s.taxDiffLines], ['No QBO receipt', s.noReceipt],
    ];
    $('stats').innerHTML = stats.map(([k, v]) => `<div class="stat"><div class="k">${k}</div><div class="v">${esc(v)}</div></div>`).join('');

    const w = [];
    if (s.noReceipt) w.push(`Settled in the portal but no QBO receipt (left out of the deposit): orders ${s.noReceiptOrders.map(esc).join(', ')}`);
    const dropped = Object.entries(s.droppedStatuses || {}).map(([k, v]) => `${esc(k)} × ${v}`).join(', ');
    if (dropped) w.push(`Portal rows skipped as not settled: ${dropped}`);
    $('warnings').innerHTML = w.map((t) => `<div class="warn">${t}</div>`).join('');

    const cols = ['Received From', 'Type', 'Linked Txn', 'Line Amount', 'File Amount', 'Discount', 'Woo Tax', 'QBO Tax', 'TaxDiff'];
    const body = lines.map((L) => {
      const disc = Math.round((L.lineAmt - L.fileAmt) * 100) / 100;
      const td = L.isRefund ? 0 : Math.round((L.ott - L.qbtax) * 100) / 100;
      return `<tr class="${disc || td ? 'diff' : ''}"><td>${esc(L.cust)}</td><td>${L.linkType}</td><td>${esc(L.linkNo)}</td>` +
        [L.lineAmt, L.fileAmt, disc, L.ott, L.qbtax, td].map((v) => `<td class="num">${money(v)}</td>`).join('') + '</tr>';
    }).join('');
    $('preview').innerHTML = `<thead><tr>${cols.map((c) => `<th>${c}</th>`).join('')}</tr></thead><tbody>${body}</tbody>`;
    $('result').hidden = false;
  }
})();
