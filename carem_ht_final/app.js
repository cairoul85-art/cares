const API_URL = 'https://script.google.com/macros/s/AKfycbyvt3Tlp8Ji1e68y0SWJwehPJhJDMONRGRPYs_RhiG1NilFfjqc0hah5CpYsRHF3R0kyA/exec';
const state = { htCode: localStorage.getItem('carem_ht_code') || '', customer: null };
const $ = id => document.getElementById(id);

function toast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.remove('hidden');
  setTimeout(() => t.classList.add('hidden'), 3200);
}

function fmtMoney(n) {
  const x = Number(n || 0);
  return 'RM ' + x.toLocaleString('en-MY', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function fmtPct(n) { return (Number(n || 0) * 100).toFixed(2) + '%'; }
function todayIso() {
  const d = new Date();
  d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0,10);
}

function jsonp(action, params = {}) {
  return new Promise((resolve, reject) => {
    const cb = 'carem_cb_' + Date.now() + '_' + Math.round(Math.random() * 100000);
    const url = new URL(API_URL);
    url.searchParams.set('action', action);
    url.searchParams.set('callback', cb);
    Object.entries(params).forEach(([k, v]) => {
      if (v !== undefined && v !== null) url.searchParams.set(k, typeof v === 'object' ? JSON.stringify(v) : String(v));
    });
    const script = document.createElement('script');
    window[cb] = data => {
      delete window[cb]; script.remove();
      if (data && data.ok === false) reject(new Error(data.message || 'Request failed'));
      else resolve(data);
    };
    script.onerror = () => { delete window[cb]; script.remove(); reject(new Error('Cannot connect to CARE.M backend.')); };
    script.src = url.toString();
    document.body.appendChild(script);
  });
}

function initTabs() {
  document.querySelectorAll('.tab').forEach(btn => btn.addEventListener('click', () => {
    document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    $(btn.dataset.tab).classList.add('active');
  }));
}

function paymentStatusClass(status) {
  if (status === 'Fully Paid') return 'ok';
  if (status === 'Partial Paid') return 'due';
  if (status === 'No Paid') return 'overdue';
  return '';
}

function renderCustomer(c) {
  const card = $('customerCard');
  const status = c.paymentStatus || '-';
  const rawBalance = Number(c.rawBalance || 0);
  const canFollowUp = rawBalance > 0 && status !== 'Fully Paid';
  card.classList.remove('hidden');
  card.innerHTML = `
    <h2>${c.customerName || '-'}</h2>
    <p class="muted">Order No: <b>${c.orderNo}</b> · HT: <b>${c.htCode || '-'}</b> ${c.htName ? '(' + c.htName + ')' : ''}</p>
    ${c.warning ? `<div class="notice">${c.warning}</div>` : ''}
    <div class="customer-grid">
      <div class="stat"><b>Contact</b><span>${c.contactNumber || '-'}</span></div>
      <div class="stat"><b>Product</b><span>${c.product || '-'}</span></div>
      <div class="stat"><b>Raw Target</b><span>${fmtMoney(c.rawTarget)}</span></div>
      <div class="stat"><b>Raw Collection</b><span>${fmtMoney(c.rawCollection)}</span></div>
      <div class="stat"><b>Raw Balance</b><span>${fmtMoney(c.rawBalance)}</span></div>
      <div class="stat"><b>Payment Status</b><span><span class="badge ${paymentStatusClass(status)}">${status}</span></span></div>
      <div class="stat"><b>Current Aging</b><span>${c.currentAging ?? '-'}</span></div>
      <div class="stat"><b>Latest Follow-Up</b><span>${(c.latest && c.latest.paymentCommitment) || '-'}</span></div>
    </div>
    ${!canFollowUp ? `<div class="notice">No Outstanding — Follow-up not required.</div>` : ''}`;

  if (canFollowUp) $('followUpForm').classList.remove('hidden');
  else $('followUpForm').classList.add('hidden');
}

async function findCustomer(orderNoOverride) {
  const orderNo = (orderNoOverride || $('orderNo').value).trim();
  if (!state.htCode) return toast('Masukkan HT Code dan Load My Summary dulu');
  if (!orderNo) return toast('Masukkan Order Number dulu');
  try {
    const res = await jsonp('getCustomer', { orderNo, htCode: state.htCode });
    state.customer = res.customer;
    renderCustomer(res.customer);
    $('historyOrderNo').value = orderNo;
    toast('Customer loaded');
  } catch (err) { toast(err.message); }
}

function updateFieldVisibility() {
  const c = $('commitment').value;
  $('paidAmountWrap').classList.toggle('hidden', !['Partial Pay', 'Partial Pay + Promise To Pay'].includes(c));
  $('promiseAmountWrap').classList.toggle('hidden', !['Promise To Pay', 'Partial Pay + Promise To Pay'].includes(c));
  $('promiseDateWrap').classList.toggle('hidden', !['Promise To Pay', 'Partial Pay + Promise To Pay'].includes(c));
  if (c === 'Fully Paid') $('ruleNotice').textContent = 'Fully Paid: amount auto kira daripada raw balance. Masuk Forecast sahaja sehingga verified dalam raw data.';
  else if (c.includes('Promise')) $('ruleNotice').textContent = 'Promise Amount tidak masuk Forecast RC. Ia hanya untuk tracking dan next follow-up.';
  else $('ruleNotice').textContent = 'Actual RC ikut raw data sahaja. Forecast hanya kira payment yang sudah dibayar tapi belum verified.';
}

function needsNextFollowUp(commitment) {
  return ['Partial Pay', 'Promise To Pay', 'Partial Pay + Promise To Pay', 'Unable To Pay', 'Refuse To Pay', 'Need Follow-Up', 'Need Manager Assist'].includes(commitment);
}

async function saveFollowUp(e) {
  e.preventDefault();
  if (!state.customer) return toast('Cari customer dulu');
  const commitment = $('commitment').value;
  if (needsNextFollowUp(commitment) && !$('nextFollowUpDate').value) return toast('Next Follow-Up Date wajib untuk customer yang belum settle');
  if (['Partial Pay', 'Partial Pay + Promise To Pay'].includes(commitment) && !Number($('forecastPaidAmount').value || 0)) return toast('Masukkan Forecast Paid Amount untuk Partial Pay');
  const payload = {
    orderNo: state.customer.orderNo,
    currentHtCode: state.customer.htCode || state.htCode,
    followUpByHtCode: state.htCode || state.customer.htCode,
    method: $('method').value,
    contactStatus: $('contactStatus').value,
    paymentCommitment: commitment,
    forecastPaidAmount: $('forecastPaidAmount').value,
    promiseAmount: $('promiseAmount').value,
    promisePaymentDate: $('promisePaymentDate').value,
    nextFollowUpDate: $('nextFollowUpDate').value,
    remarks: $('remarks').value
  };
  try {
    const res = await jsonp('saveFollowUp', { payload });
    toast(res.message || 'Follow-up saved');
    await findCustomer(state.customer.orderNo);
    await loadSummary(false);
    $('followUpForm').reset();
    updateFieldVisibility();
  } catch (err) { toast(err.message); }
}

function dueBadge(status) {
  if (status === 'Overdue') return '<span class="badge overdue">Overdue</span>';
  if (status === 'Due Today') return '<span class="badge due">Due Today</span>';
  return '<span class="badge">Upcoming</span>';
}

async function loadToday() {
  if (!state.htCode) return toast('Masukkan HT Code dulu');
  try {
    const res = await jsonp('listCustomers', { htCode: state.htCode, due: 'today', limit: 150 });
    const list = $('todayList');
    if (!res.customers.length) { list.innerHTML = '<div class="card">No due follow-up found.</div>'; return; }
    list.innerHTML = res.customers.map(c => `
      <div class="item" onclick="document.querySelector('[data-tab=search]').click(); document.getElementById('orderNo').value='${c.orderNo}'; findCustomer('${c.orderNo}')">
        <strong>${c.customerName || '-'}</strong><br/>
        <span class="muted">${c.orderNo} · ${c.contactNumber || '-'} · ${fmtMoney(c.rawBalance)} balance</span><br/>
        ${dueBadge(c.dueStatus)} <span class="badge">${c.latest?.paymentCommitment || '-'}</span>
        <p class="muted">Next follow-up: ${c.latest?.nextFollowUpDate || '-'}</p>
      </div>`).join('');
  } catch (err) { toast(err.message); }
}

async function loadSummary(showToast = true) {
  state.htCode = $('htCode').value.trim().toUpperCase();
  if (!state.htCode) return toast('Masukkan HT Code dulu');
  localStorage.setItem('carem_ht_code', state.htCode);
  $('htCode').value = state.htCode;
  try {
    const res = await jsonp('summary', { htCode: state.htCode });
    const s = res.summary;
    $('summaryCards').innerHTML = `
      <div class="kpi"><div class="label">HT Code</div><div class="value">${s.htCode || state.htCode}</div><div class="hint">${s.htName || ''}</div></div>
      <div class="kpi"><div class="label">Total Customers</div><div class="value">${s.totalCustomers || 0}</div></div>
      <div class="kpi"><div class="label">Total Target</div><div class="value">${fmtMoney(s.rawTarget)}</div></div>
      <div class="kpi"><div class="label">Actual Collection</div><div class="value">${fmtMoney(s.rawCollection)}</div></div>
      <div class="kpi"><div class="label">Raw Balance</div><div class="value">${fmtMoney(s.rawBalance)}</div></div>
      <div class="kpi"><div class="label">Actual RC</div><div class="value">${fmtPct(s.actualRc)}</div></div>
      <div class="kpi"><div class="label">Pending Forecast</div><div class="value">${fmtMoney(s.pendingForecast)}</div></div>
      <div class="kpi"><div class="label">Forecast Collection</div><div class="value">${fmtMoney(s.forecastCollection)}</div></div>
      <div class="kpi"><div class="label">Forecast RC</div><div class="value">${fmtPct(s.forecastRc)}</div></div>
      <div class="kpi"><div class="label">No Paid</div><div class="value">${s.noPaidCustomers || 0}</div></div>
      <div class="kpi"><div class="label">Partial Paid</div><div class="value">${s.partialPaidCustomers || 0}</div></div>
      <div class="kpi"><div class="label">Fully Paid</div><div class="value">${s.fullyPaidCustomers || 0}</div></div>
      <div class="kpi"><div class="label">Gap to 85% Actual</div><div class="value">${fmtMoney(s.gapTo85Actual)}</div></div>
      <div class="kpi"><div class="label">Gap to 85% Forecast</div><div class="value">${fmtMoney(s.gapTo85Forecast)}</div></div>`;
    if (showToast) toast('HT summary loaded');
  } catch (err) { toast(err.message); }
}

async function loadHistory() {
  const orderNo = $('historyOrderNo').value.trim();
  if (!orderNo) return toast('Masukkan Order Number');
  try {
    const res = await jsonp('getHistory', { orderNo });
    const list = $('historyList');
    if (!res.history.length) { list.innerHTML = '<div class="card">No history yet.</div>'; return; }
    list.innerHTML = res.history.map(h => `
      <div class="item">
        <strong>${h.timestamp || '-'}</strong><br/>
        <span class="badge">${h.followUpByHtCode || '-'}</span><span class="badge">${h.method || '-'}</span><span class="badge">${h.contactStatus || '-'}</span><span class="badge ok">${h.paymentCommitment || '-'}</span>
        <p>Paid Forecast: <b>${fmtMoney(h.paidPendingForecast)}</b> · Promise: <b>${fmtMoney(h.promiseAmount)}</b></p>
        <p class="muted">Promise Date: ${h.promisePaymentDate || '-'} · Next Follow-Up: ${h.nextFollowUpDate || '-'}</p>
        <p>${h.remarks || ''}</p>
      </div>`).join('');
  } catch (err) { toast(err.message); }
}

function initInstall() {
  let deferredPrompt;
  const btn = $('installBtn');
  window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); deferredPrompt = e; btn.classList.remove('hidden'); });
  btn.addEventListener('click', async () => { if (!deferredPrompt) return; deferredPrompt.prompt(); await deferredPrompt.userChoice; deferredPrompt = null; btn.classList.add('hidden'); });
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('/service-worker.js').catch(() => {});
}

function init() {
  initTabs(); initInstall(); updateFieldVisibility();
  $('htCode').value = state.htCode;
  $('loadHtBtn').addEventListener('click', () => loadSummary(true));
  $('findBtn').addEventListener('click', () => findCustomer());
  $('commitment').addEventListener('change', updateFieldVisibility);
  $('followUpForm').addEventListener('submit', saveFollowUp);
  $('loadTodayBtn').addEventListener('click', loadToday);
  $('loadHistoryBtn').addEventListener('click', loadHistory);
  $('nextFollowUpDate').min = todayIso();
  if (state.htCode) loadSummary(false);
}
init();
