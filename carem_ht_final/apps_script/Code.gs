/************************************************************
 CARE.M CRM API - APPS SCRIPT BACKEND
 Customer Relationship, Engagement & Management
 Version: v1.1 - HT Summary + Customer Payment Status Fix

 LOCKED RULES:
 - Raw data source: RAW_RC_CURRENT_MONTH
 - Follow-up history: FOLLOW_UP_HISTORY, retain 12 months
 - Order Number = unique key
 - Customer card status:
    Collection = 0                 => No Paid
    Collection > 0 and < Target     => Partial Paid
    Collection >= Target            => Fully Paid
 - Customer card must NOT use Actual RC as individual KPI.
 - Actual RC / Forecast RC are HT-level summaries only.
 - Actual RC = total raw collection / total raw target by HT.
 - Forecast RC = total raw collection + paid pending verification by HT.
 - Promise To Pay does NOT count into Forecast.
 - If Raw Balance = 0, follow-up is not required and save is blocked.
************************************************************/

const CAREM = {
  RAW_SHEET: 'RAW_RC_CURRENT_MONTH',
  ALT_RAW_SHEET: 'RAW_RC_CUSTOMER',
  HISTORY_SHEET: 'FOLLOW_UP_HISTORY',
  RETENTION_MONTHS: 12,
  TARGET_RC: 0.85,
  MAX_LIST: 300,
};

const HISTORY_HEADERS = [
  'Timestamp',
  'Month',
  'Order Number',
  'Customer Name',
  'Contact Number',
  'HT Code',
  'HT Name',
  'HTM / Group',
  'Current HT Code',
  'Follow-Up Method',
  'Contact Status',
  'Payment Commitment',
  'Raw Target',
  'Raw Collection',
  'Raw Balance',
  'Actual RC %',
  'Forecast Paid Amount',
  'Promise Amount',
  'Promise Payment Date',
  'Next Follow-Up Date',
  'Remarks'
];

function doGet(e) {
  const p = e.parameter || {};
  const action = p.action || 'ping';
  const callback = p.callback || '';
  let result;

  try {
    if (action === 'ping') result = { ok: true, message: 'CARE.M API online' };
    else if (action === 'getCustomer') result = getCustomer_(p.orderNo, p.htCode);
    else if (action === 'listCustomers') result = listCustomers_(p.htCode, p.q, p.due, Number(p.limit || 100));
    else if (action === 'getHistory') result = getHistory_(p.orderNo);
    else if (action === 'summary') result = getSummary_(p.htCode);
    else if (action === 'saveFollowUp') result = saveFollowUp_(parsePayload_(p.payload));
    else if (action === 'cleanupHistory') result = cleanupHistory_();
    else result = { ok: false, message: 'Unknown action: ' + action };
  } catch (err) {
    result = { ok: false, message: err.message || String(err), stack: err.stack || '' };
  }

  return output_(result, callback);
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) {}

  let result;
  try {
    const action = body.action || 'saveFollowUp';
    if (action === 'saveFollowUp') result = saveFollowUp_(body.payload || body);
    else result = { ok: false, message: 'Unknown POST action: ' + action };
  } catch (err) {
    result = { ok: false, message: err.message || String(err) };
  }

  return output_(result, '');
}

function output_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function parsePayload_(payload) {
  if (!payload) return {};
  if (typeof payload === 'string') {
    try { return JSON.parse(payload); } catch (err) { return {}; }
  }
  return payload;
}

function normalize_(s) {
  return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function idx_(map, aliases) {
  for (const a of aliases) {
    const k = normalize_(a);
    if (map[k] !== undefined) return map[k];
  }
  return -1;
}

function val_(row, i) {
  return i >= 0 ? row[i] : '';
}

function s_(v) {
  return String(v == null ? '' : v).trim();
}

function n_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const x = Number(String(v || '0').replace(/,/g, '').replace(/[RM\s]/gi, ''));
  return isNaN(x) ? 0 : x;
}

function orderKey_(v) {
  return s_(v).replace(/\.0$/, '');
}

function monthKey_(d) {
  return Utilities.formatDate(d || new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
}

function dateOnly_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return s_(v);
}

function getRawSheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(CAREM.RAW_SHEET) || ss.getSheetByName(CAREM.ALT_RAW_SHEET) || null;
}

function getRows_(sheet) {
  if (!sheet || sheet.getLastRow() < 1) return { headers: [], rows: [], map: {} };
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => s_(h));
  const map = {};
  headers.forEach((h, i) => { if (h) map[normalize_(h)] = i; });
  return { headers, rows: values.slice(1), map };
}

function ensureHistorySheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CAREM.HISTORY_SHEET);
  if (!sh) sh = ss.insertSheet(CAREM.HISTORY_SHEET);

  const currentHeaders = sh.getLastRow() >= 1
    ? sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), HISTORY_HEADERS.length)).getValues()[0].map(h => s_(h))
    : [];
  const missingOrWrong = HISTORY_HEADERS.some((h, i) => currentHeaders[i] !== h);

  if (sh.getLastRow() < 1 || missingOrWrong) {
    sh.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function paymentStatus_(rawTarget, rawCollection) {
  rawTarget = n_(rawTarget);
  rawCollection = n_(rawCollection);
  if (rawTarget <= 0) return 'No Target';
  if (rawCollection <= 0) return 'No Paid';
  if (rawCollection >= rawTarget) return 'Fully Paid';
  return 'Partial Paid';
}

function rawObjectFromRow_(row, map) {
  const iOrder = idx_(map, ['Order No', 'Order Number', 'OrderNumber']);
  const iHt = idx_(map, ['HT Code', 'HTCODE']);
  const iHtName = idx_(map, ['HT Name', 'Member Name', 'Name']);
  const iHtm = idx_(map, ['HTM Code', 'HTM / Group', 'HTM Group', 'Group']);
  const iCust = idx_(map, ['Customer Name', 'Cust Name']);
  const iMobile = idx_(map, ['Tel(Mobile)', 'Tel Mobile', 'Mobile', 'Contact Number']);
  const iHome = idx_(map, ['Tel(Home)', 'Tel Home']);
  const iOffice = idx_(map, ['Tel(Office)', 'Tel Office']);
  const iJompay = idx_(map, ['Jompay No', 'JomPAY No']);
  const iProduct = idx_(map, ['Product Cat', 'Product', 'Product Category']);
  const iTarget = idx_(map, ['Target', 'Total Outstanding', 'Raw Target']);
  const iCollection = idx_(map, ['Collection', 'Raw Collection']);
  const iPrev = idx_(map, ['Prev Mth', 'Previous Month']);
  const iOpening = idx_(map, ['Opening Aging']);
  const iCurrent = idx_(map, ['Current Aging']);

  const rawTarget = n_(val_(row, iTarget));
  const rawCollection = n_(val_(row, iCollection));
  const rawBalance = Math.max(rawTarget - rawCollection, 0);
  const actualRc = rawTarget ? rawCollection / rawTarget : 0;
  const status = paymentStatus_(rawTarget, rawCollection);

  return {
    orderNo: orderKey_(val_(row, iOrder)),
    htCode: s_(val_(row, iHt)).toUpperCase(),
    htName: s_(val_(row, iHtName)),
    htmGroup: s_(val_(row, iHtm)),
    customerName: s_(val_(row, iCust)),
    contactNumber: s_(val_(row, iMobile)),
    telHome: s_(val_(row, iHome)),
    telOffice: s_(val_(row, iOffice)),
    jompayNo: s_(val_(row, iJompay)),
    product: s_(val_(row, iProduct)),
    prevMth: s_(val_(row, iPrev)),
    openingAging: s_(val_(row, iOpening)),
    currentAging: s_(val_(row, iCurrent)),
    rawTarget,
    rawCollection,
    rawBalance,
    actualRc,
    paymentStatus: status,
    noOutstanding: rawBalance <= 0 || rawCollection >= rawTarget,
    followUpRequired: rawBalance > 0 && rawCollection < rawTarget,
  };
}

function getRawIndex_() {
  const sh = getRawSheet_();
  if (!sh) throw new Error('Raw sheet not found. Rename raw sheet to RAW_RC_CURRENT_MONTH.');

  const data = getRows_(sh);
  const iOrder = idx_(data.map, ['Order No', 'Order Number', 'OrderNumber']);
  if (iOrder < 0) throw new Error('Order No column not found in RAW_RC_CURRENT_MONTH.');

  const index = {};
  const list = [];
  data.rows.forEach(row => {
    const obj = rawObjectFromRow_(row, data.map);
    if (obj.orderNo) {
      index[obj.orderNo] = obj;
      list.push(obj);
    }
  });
  return { index, list };
}

function historyRows_() {
  const sh = ensureHistorySheet_();
  const data = getRows_(sh);
  return { sheet: sh, headers: data.headers, rows: data.rows, map: data.map };
}

function historyObjectFromRow_(row, map) {
  return {
    timestamp: dateOnly_(val_(row, idx_(map, ['Timestamp']))),
    month: s_(val_(row, idx_(map, ['Month']))),
    orderNo: orderKey_(val_(row, idx_(map, ['Order Number', 'Order No']))),
    customerName: s_(val_(row, idx_(map, ['Customer Name']))),
    contactNumber: s_(val_(row, idx_(map, ['Contact Number']))),
    htCode: s_(val_(row, idx_(map, ['HT Code', 'Current HT Code']))).toUpperCase(),
    htName: s_(val_(row, idx_(map, ['HT Name']))),
    htmGroup: s_(val_(row, idx_(map, ['HTM / Group', 'HTM Group']))),
    currentHtCode: s_(val_(row, idx_(map, ['Current HT Code']))).toUpperCase(),
    followUpByHtCode: s_(val_(row, idx_(map, ['Current HT Code', 'Follow-Up By HT Code', 'HT Code']))).toUpperCase(),
    method: s_(val_(row, idx_(map, ['Follow-Up Method']))),
    contactStatus: s_(val_(row, idx_(map, ['Contact Status']))),
    paymentCommitment: s_(val_(row, idx_(map, ['Payment Commitment']))),
    rawTarget: n_(val_(row, idx_(map, ['Raw Target']))),
    rawCollection: n_(val_(row, idx_(map, ['Raw Collection']))),
    rawBalance: n_(val_(row, idx_(map, ['Raw Balance']))),
    actualRc: n_(val_(row, idx_(map, ['Actual RC %']))),
    paidPendingForecast: n_(val_(row, idx_(map, ['Forecast Paid Amount', 'Paid Pending Forecast Amount']))),
    promiseAmount: n_(val_(row, idx_(map, ['Promise Amount']))),
    promisePaymentDate: dateOnly_(val_(row, idx_(map, ['Promise Payment Date']))),
    nextFollowUpDate: dateOnly_(val_(row, idx_(map, ['Next Follow-Up Date']))),
    remarks: s_(val_(row, idx_(map, ['Remarks']))),
  };
}

function latestHistoryByOrder_() {
  const h = historyRows_();
  const latest = {};
  h.rows.forEach(row => {
    const obj = historyObjectFromRow_(row, h.map);
    if (obj.orderNo) latest[obj.orderNo] = obj;
  });
  return latest;
}

function getCustomer_(orderNo, htCode) {
  orderNo = orderKey_(orderNo);
  if (!orderNo) throw new Error('Order Number required.');

  const raw = getRawIndex_().index[orderNo];
  if (!raw) throw new Error('Order Number not found in current raw data: ' + orderNo);

  const selectedHt = s_(htCode).toUpperCase();
  if (selectedHt && raw.htCode && raw.htCode !== selectedHt) {
    raw.warning = 'Order belongs to ' + raw.htCode + ', not selected HT ' + selectedHt;
  }

  const hist = getHistory_(orderNo).history;
  const latest = hist.length ? hist[0] : null;
  return { ok: true, customer: Object.assign({}, raw, { latest, historyCount: hist.length }) };
}

function getHistory_(orderNo) {
  orderNo = orderKey_(orderNo);
  if (!orderNo) throw new Error('Order Number required.');

  const h = historyRows_();
  const out = [];
  h.rows.forEach(row => {
    const obj = historyObjectFromRow_(row, h.map);
    if (obj.orderNo === orderNo) out.push(obj);
  });
  out.reverse();
  return { ok: true, history: out };
}

function saveFollowUp_(payload) {
  const now = new Date();
  const orderNo = orderKey_(payload.orderNo);
  if (!orderNo) throw new Error('Order Number required.');

  const raw = getRawIndex_().index[orderNo];
  if (!raw) throw new Error('Order Number not found in current raw data: ' + orderNo);

  if (raw.noOutstanding || raw.rawBalance <= 0) {
    throw new Error('No outstanding. This customer is fully paid and no RC follow-up is required.');
  }

  const method = s_(payload.method);
  const contactStatus = s_(payload.contactStatus);
  const commitment = s_(payload.paymentCommitment);
  if (!method) throw new Error('Follow-Up Method required.');
  if (!contactStatus) throw new Error('Contact Status required.');
  if (!commitment) throw new Error('Payment Commitment required.');

  let paidPending = 0;
  const promiseAmount = n_(payload.promiseAmount);

  if (commitment === 'Fully Paid') {
    paidPending = raw.rawBalance;
  } else if (commitment === 'Partial Pay' || commitment === 'Partial Pay + Promise To Pay') {
    paidPending = Math.min(n_(payload.forecastPaidAmount), raw.rawBalance);
    if (!paidPending || paidPending <= 0) throw new Error('Forecast Paid Amount required for Partial Pay.');
  } else {
    paidPending = 0;
  }

  if ((commitment === 'Promise To Pay' || commitment === 'Partial Pay + Promise To Pay') && !promiseAmount) {
    throw new Error('Promise Amount required for Promise To Pay.');
  }

  const remainingAfterPaid = Math.max(raw.rawBalance - paidPending, 0);
  const needsNext = remainingAfterPaid > 0 || [
    'Promise To Pay',
    'Partial Pay',
    'Partial Pay + Promise To Pay',
    'Unable To Pay',
    'Refuse To Pay',
    'Need Follow-Up',
    'Need Manager Assist'
  ].indexOf(commitment) >= 0;

  if (needsNext && !s_(payload.nextFollowUpDate)) {
    throw new Error('Next Follow-Up Date required because balance/action is not fully settled.');
  }

  const sh = ensureHistorySheet_();
  const row = [
    now,
    monthKey_(now),
    orderNo,
    raw.customerName,
    raw.contactNumber,
    raw.htCode,
    raw.htName,
    raw.htmGroup,
    s_(payload.followUpByHtCode || payload.currentHtCode || raw.htCode).toUpperCase(),
    method,
    contactStatus,
    commitment,
    raw.rawTarget,
    raw.rawCollection,
    raw.rawBalance,
    raw.actualRc,
    paidPending,
    promiseAmount,
    s_(payload.promisePaymentDate),
    s_(payload.nextFollowUpDate),
    s_(payload.remarks)
  ];

  sh.appendRow(row);

  return {
    ok: true,
    message: 'Follow-up saved',
    paidPendingForecast: paidPending,
    promiseAmount,
    remainingBalanceAfterForecast: remainingAfterPaid
  };
}

function listCustomers_(htCode, q, due, limit) {
  htCode = s_(htCode).toUpperCase();
  q = s_(q).toLowerCase();
  limit = Math.min(limit || 100, CAREM.MAX_LIST);

  const rawList = getRawIndex_().list;
  const latest = latestHistoryByOrder_();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const out = [];

  rawList.forEach(c => {
    if (htCode && c.htCode !== htCode) return;
    if (q && !(c.orderNo.toLowerCase().includes(q) || c.customerName.toLowerCase().includes(q) || c.contactNumber.toLowerCase().includes(q))) return;

    const h = latest[c.orderNo] || null;
    let dueStatus = '';
    if (h && h.nextFollowUpDate) {
      if (h.nextFollowUpDate < today) dueStatus = 'Overdue';
      else if (h.nextFollowUpDate === today) dueStatus = 'Due Today';
      else dueStatus = 'Upcoming';
    }

    if (due === 'today' && !(dueStatus === 'Due Today' || dueStatus === 'Overdue')) return;

    out.push(Object.assign({}, c, { latest: h, dueStatus }));
  });

  out.sort((a, b) => {
    const ad = (a.latest && a.latest.nextFollowUpDate) || '9999-12-31';
    const bd = (b.latest && b.latest.nextFollowUpDate) || '9999-12-31';
    return ad.localeCompare(bd);
  });

  return { ok: true, customers: out.slice(0, limit) };
}

function getSummary_(htCode) {
  htCode = s_(htCode).toUpperCase();
  if (!htCode) throw new Error('HT Code required for HT summary.');

  const rawList = getRawIndex_().list;
  const latest = latestHistoryByOrder_();

  let rawTarget = 0;
  let rawCollection = 0;
  let rawBalance = 0;
  let pendingForecast = 0;
  let totalCustomers = 0;
  let fullyPaidCustomers = 0;
  let partialPaidCustomers = 0;
  let noPaidCustomers = 0;
  let outstandingCustomers = 0;
  let pendingVerificationCustomers = 0;
  let htName = '';
  let htmGroup = '';

  rawList.forEach(c => {
    if (c.htCode !== htCode) return;

    totalCustomers++;
    if (!htName && c.htName) htName = c.htName;
    if (!htmGroup && c.htmGroup) htmGroup = c.htmGroup;

    rawTarget += c.rawTarget;
    rawCollection += c.rawCollection;
    rawBalance += c.rawBalance;

    if (c.paymentStatus === 'Fully Paid') fullyPaidCustomers++;
    else if (c.paymentStatus === 'Partial Paid') partialPaidCustomers++;
    else if (c.paymentStatus === 'No Paid') noPaidCustomers++;

    if (c.rawBalance > 0) outstandingCustomers++;

    const h = latest[c.orderNo];
    if (h && h.paidPendingForecast > 0) {
      const add = Math.min(h.paidPendingForecast, c.rawBalance);
      if (add > 0) {
        pendingForecast += add;
        pendingVerificationCustomers++;
      }
    }
  });

  const forecastCollection = rawCollection + pendingForecast;
  const actualRc = rawTarget ? rawCollection / rawTarget : 0;
  const forecastRc = rawTarget ? forecastCollection / rawTarget : 0;
  const target85 = rawTarget * CAREM.TARGET_RC;

  return {
    ok: true,
    summary: {
      htCode,
      htName,
      htmGroup,
      totalCustomers,
      rawTarget,
      rawCollection,
      rawBalance,
      actualRc,
      pendingForecast,
      forecastCollection,
      forecastRc,
      gapTo85Actual: Math.max(target85 - rawCollection, 0),
      gapTo85Forecast: Math.max(target85 - forecastCollection, 0),
      fullyPaidCustomers,
      partialPaidCustomers,
      noPaidCustomers,
      outstandingCustomers,
      followUpRequired: outstandingCustomers,
      pendingVerificationCustomers
    }
  };
}

function cleanupHistory_() {
  const sh = ensureHistorySheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { ok: true, deleted: 0 };

  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const cutoff = new Date();
  cutoff.setMonth(cutoff.getMonth() - CAREM.RETENTION_MONTHS);

  const keep = [headers];
  let deleted = 0;

  for (let i = 1; i < values.length; i++) {
    const ts = values[i][0];
    if (Object.prototype.toString.call(ts) === '[object Date]' && ts < cutoff) deleted++;
    else keep.push(values[i]);
  }

  sh.clearContents();
  sh.getRange(1, 1, keep.length, keep[0].length).setValues(keep);
  sh.setFrozenRows(1);

  return { ok: true, deleted, retainedMonths: CAREM.RETENTION_MONTHS };
}
