/**
 * 輕記帳 Expense PWA — Google Apps Script 後端 (Code.gs)
 *
 * 試算表結構（首次執行會自動建立或補齊缺少的欄位標題，不影響既有資料）：
 * 1. Records (21 欄，既有前 20 欄維持不變，最右側補齊 client_id 去重欄)：
 *    id, date, type, category, amount, note, created_at,
 *    payment_method, account, installment_group_id, installment_info,
 *    tx_kind, transfer_to, subcategory, rule_id, first_installment_date,
 *    reconciled, reconciled_at, period_label, deferred_billing_cycle,
 *    client_id
 * 2. Accounts (11 欄，既有欄位維持不變，最右側自動補齊 include_in_total、account_note)：
 *    account_name, type (bank / cash / card), initial_balance,
 *    bank_name, credit_limit, statement_day, payment_day,
 *    opening_adjustment, sort_order,
 *    include_in_total（TRUE/FALSE，空白＝尚未設定，視為計入）、account_note（帳戶註記，最多 40 字）
 * 3. ReconcileState (13 欄，首次執行自動建立)：
 *    state_key, account_id, account_type, account_name, period_key,
 *    actual_amount, paid_flag, paid_at, paid_amount, payment_tx_id,
 *    paid_from_account, cleared_at, updated_at
 * 4. RecurringRules (16 欄，首次執行自動建立)：
 *    rule_id, enabled, frequency, interval, first_run_date, next_date,
 *    type, category, subcategory, amount, payment_method, account,
 *    installments, note, created_at, updated_at
 *
 * 使用方式：
 * 1. 修改下方 API_TOKEN（或在「專案設定 → 指令碼屬性」新增 SECRET_TOKEN 或 API_TOKEN）。
 * 2. 若為獨立指令碼（非從試算表內建立），請填入 SPREADSHEET_ID。
 * 3. 點選「部署 → 管理部署作業 → 編輯 → 版本選建立新版本 → 部署」。
 */

const API_TOKEN = 'CHANGE_ME_TO_YOUR_TOKEN';
const SPREADSHEET_ID = ''; // 綁定試算表可留空；獨立指令碼請填試算表 ID
const RECORDS_SHEET_NAME = 'Records';
const ACCOUNTS_SHEET_NAME = 'Accounts';
const RECONCILE_STATE_SHEET_NAME = 'ReconcileState';
const RECURRING_RULES_SHEET_NAME = 'RecurringRules';

const RECORD_HEADERS = [
  'id',
  'date',
  'type',
  'category',
  'amount',
  'note',
  'created_at',
  'payment_method',
  'account',
  'installment_group_id',
  'installment_info',
  'tx_kind',
  'transfer_to',
  'subcategory',
  'rule_id',
  'first_installment_date',
  'reconciled',
  'reconciled_at',
  'period_label',
  'deferred_billing_cycle',
  'client_id'
];

const ACCOUNT_HEADERS = [
  'account_name',
  'type',
  'initial_balance',
  'bank_name',
  'credit_limit',
  'statement_day',
  'payment_day',
  'opening_adjustment',
  'sort_order',
  'include_in_total',
  'account_note'
];

const RECONCILE_STATE_HEADERS = [
  'state_key',
  'account_id',
  'account_type',
  'account_name',
  'period_key',
  'actual_amount',
  'paid_flag',
  'paid_at',
  'paid_amount',
  'payment_tx_id',
  'paid_from_account',
  'cleared_at',
  'updated_at'
];

const RECURRING_RULE_HEADERS = [
  'rule_id',
  'enabled',
  'frequency',
  'interval',
  'first_run_date',
  'next_date',
  'type',
  'category',
  'subcategory',
  'amount',
  'payment_method',
  'account',
  'installments',
  'note',
  'created_at',
  'updated_at'
];

const RECURRING_RULE_HEADER_ALIASES = {
  rule_id: ['rule_id', 'id'],
  enabled: ['enabled', 'active', 'is_active'],
  frequency: ['frequency', 'freq'],
  interval: ['interval'],
  first_run_date: ['first_run_date', 'start_date', 'first_date'],
  next_date: ['next_date', 'next_run_date'],
  type: ['type'],
  category: ['category'],
  subcategory: ['subcategory', 'sub_category'],
  amount: ['amount'],
  payment_method: ['payment_method'],
  account: ['account'],
  installments: ['installments', 'installment_count'],
  note: ['note'],
  created_at: ['created_at'],
  updated_at: ['updated_at']
};

function getExpectedToken_() {
  const props = PropertiesService.getScriptProperties();
  const propToken = props.getProperty('SECRET_TOKEN') || props.getProperty('API_TOKEN');
  return (propToken && propToken.trim()) ? propToken.trim() : API_TOKEN;
}

function isValidToken_(token) {
  const expected = getExpectedToken_();
  return Boolean(expected) && String(token || '').trim() === expected;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet_() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('找不到試算表：請確認指令碼已綁定試算表，或在 Code.gs 填入 SPREADSHEET_ID');
  }
  return ss;
}

function ensureSheetHeaders_(sheet, expectedHeaders, aliasMap) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return;
  }
  const readWidth = Math.max(sheet.getLastColumn(), expectedHeaders.length);
  const existing = sheet.getRange(1, 1, 1, readWidth).getValues()[0];
  const merged = existing.slice();
  const normalizedSet = {};
  merged.forEach(function (cell) {
    const key = String(cell || '').trim().toLowerCase();
    if (key) normalizedSet[key] = true;
  });

  let changed = false;
  expectedHeaders.forEach(function (h, idx) {
    const candidates = (aliasMap && aliasMap[h]) ? aliasMap[h] : [h];
    const alreadyExists = candidates.some(function (cand) {
      return Boolean(normalizedSet[String(cand).toLowerCase()]);
    });
    if (alreadyExists) return;

    if (idx < merged.length && String(merged[idx] || '').trim() === '') {
      merged[idx] = h;
    } else {
      merged.push(h);
    }
    normalizedSet[h.toLowerCase()] = true;
    changed = true;
  });

  if (changed) {
    sheet.getRange(1, 1, 1, merged.length).setValues([merged]);
  }
}

function ensureSheets_() {
  const ss = getSpreadsheet_();

  let recordsSheet = ss.getSheetByName(RECORDS_SHEET_NAME);
  if (!recordsSheet) {
    recordsSheet = ss.insertSheet(RECORDS_SHEET_NAME);
  }
  ensureSheetHeaders_(recordsSheet, RECORD_HEADERS);

  let accountsSheet = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!accountsSheet) {
    accountsSheet = ss.insertSheet(ACCOUNTS_SHEET_NAME);
  }
  ensureSheetHeaders_(accountsSheet, ACCOUNT_HEADERS, {
    payment_day: ['payment_day', 'payment_due_day']
  });

  let reconcileStateSheet = ss.getSheetByName(RECONCILE_STATE_SHEET_NAME);
  if (!reconcileStateSheet) {
    reconcileStateSheet = ss.insertSheet(RECONCILE_STATE_SHEET_NAME);
  }
  ensureSheetHeaders_(reconcileStateSheet, RECONCILE_STATE_HEADERS);

  let recurringRulesSheet = ss.getSheetByName(RECURRING_RULES_SHEET_NAME);
  if (!recurringRulesSheet) {
    recurringRulesSheet = ss.insertSheet(RECURRING_RULES_SHEET_NAME);
  }
  ensureSheetHeaders_(recurringRulesSheet, RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);

  return {
    recordsSheet: recordsSheet,
    accountsSheet: accountsSheet,
    reconcileStateSheet: reconcileStateSheet,
    recurringRulesSheet: recurringRulesSheet
  };
}

function parseBoolCell_(val) {
  if (val === true) return true;
  if (val === false || val === null || val === undefined) return false;
  const s = String(val).trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes' || s === 'y';
}

function ensureSheetHeadersFromValues_(sheet, existingHeaderRow, expectedHeaders, aliasMap) {
  if (!existingHeaderRow || existingHeaderRow.length === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return expectedHeaders.slice();
  }
  const merged = existingHeaderRow.slice();
  while (merged.length < expectedHeaders.length) {
    merged.push('');
  }
  const normalizedSet = {};
  merged.forEach(function (cell) {
    const key = String(cell || '').trim().toLowerCase();
    if (key) normalizedSet[key] = true;
  });

  let changed = false;
  expectedHeaders.forEach(function (h, idx) {
    const candidates = (aliasMap && aliasMap[h]) ? aliasMap[h] : [h];
    const alreadyExists = candidates.some(function (cand) {
      return Boolean(normalizedSet[String(cand).toLowerCase()]);
    });
    if (alreadyExists) return;

    if (idx < merged.length && String(merged[idx] || '').trim() === '') {
      merged[idx] = h;
    } else {
      merged.push(h);
    }
    normalizedSet[h.toLowerCase()] = true;
    changed = true;
  });

  if (changed) {
    sheet.getRange(1, 1, 1, merged.length).setValues([merged]);
  }
  return merged;
}

function getOrCreateSheets_() {
  const ss = getSpreadsheet_();

  let recordsSheet = ss.getSheetByName(RECORDS_SHEET_NAME);
  if (!recordsSheet) {
    recordsSheet = ss.insertSheet(RECORDS_SHEET_NAME);
  }

  let accountsSheet = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!accountsSheet) {
    accountsSheet = ss.insertSheet(ACCOUNTS_SHEET_NAME);
  }

  let reconcileStateSheet = ss.getSheetByName(RECONCILE_STATE_SHEET_NAME);
  if (!reconcileStateSheet) {
    reconcileStateSheet = ss.insertSheet(RECONCILE_STATE_SHEET_NAME);
  }

  let recurringRulesSheet = ss.getSheetByName(RECURRING_RULES_SHEET_NAME);
  if (!recurringRulesSheet) {
    recurringRulesSheet = ss.insertSheet(RECURRING_RULES_SHEET_NAME);
  }

  return {
    recordsSheet: recordsSheet,
    accountsSheet: accountsSheet,
    reconcileStateSheet: reconcileStateSheet,
    recurringRulesSheet: recurringRulesSheet
  };
}

function findRecordByClientId_(recordsSheet, recMap, clientId) {
  const target = String(clientId || '').trim();
  if (!target) return null;
  const lastRow = recordsSheet.getLastRow();
  if (lastRow < 2) return null;
  const clientCol = recMap.client_id + 1;
  if (recordsSheet.getLastColumn() < clientCol) return null;

  const colValues = recordsSheet.getRange(2, clientCol, lastRow - 1, 1).getValues();
  for (let i = colValues.length - 1; i >= 0; i--) {
    if (String(colValues[i][0] || '').trim() === target) {
      const rowNum = i + 2;
      const existingId = String(recordsSheet.getRange(rowNum, recMap.id + 1).getValue() || '').trim();
      return { rowNum: rowNum, id: existingId };
    }
  }
  return null;
}

function readReconcileStatesFromValues_(values) {
  if (!values || values.length < 2) return [];
  const map = getHeaderMap_(values[0] || [], RECONCILE_STATE_HEADERS);
  const result = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const accountId = String(row[map.account_id] || '').trim();
    const periodKey = String(row[map.period_key] || '').trim();
    const stateKey = String(row[map.state_key] || '').trim() ||
      (accountId && periodKey ? (accountId + '::' + periodKey) : '');
    if (!stateKey) continue;

    const rawActual = row[map.actual_amount];
    const actualAmount = (rawActual === '' || rawActual === null || rawActual === undefined)
      ? ''
      : String(rawActual).trim();

    const rawPaidAmt = row[map.paid_amount];
    const paidAmount = (rawPaidAmt === '' || rawPaidAmt === null || rawPaidAmt === undefined || isNaN(Number(rawPaidAmt)))
      ? ''
      : round2_(Number(rawPaidAmt));

    const clearedAt = row[map.cleared_at] instanceof Date
      ? row[map.cleared_at].toISOString()
      : String(row[map.cleared_at] || '').trim();

    const updatedAt = row[map.updated_at] instanceof Date
      ? row[map.updated_at].toISOString()
      : String(row[map.updated_at] || '').trim();

    result.push({
      state_key: stateKey,
      account_id: accountId,
      account_type: String(row[map.account_type] || '').trim(),
      account_name: String(row[map.account_name] || '').trim(),
      period_key: periodKey,
      actual_amount: actualAmount,
      paid_flag: parseBoolCell_(row[map.paid_flag]),
      paid_at: formatDateCell_(row[map.paid_at]),
      paid_amount: paidAmount,
      payment_tx_id: String(row[map.payment_tx_id] || '').trim(),
      paid_from_account: String(row[map.paid_from_account] || '').trim(),
      cleared_at: clearedAt,
      updated_at: updatedAt
    });
  }
  return result;
}

function readReconcileStates_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  return readReconcileStatesFromValues_(sheet.getDataRange().getValues());
}

function getHeaderMap_(headerRow, defaultHeaders, aliasMap) {
  const map = {};
  const normalized = (headerRow || []).map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  defaultHeaders.forEach(function (name, idx) {
    const candidates = (aliasMap && aliasMap[name]) ? aliasMap[name] : [name];
    let found = -1;
    for (let c = 0; c < candidates.length; c++) {
      const pos = normalized.indexOf(String(candidates[c]).toLowerCase());
      if (pos !== -1) {
        found = pos;
        break;
      }
    }
    map[name] = found !== -1 ? found : idx;
  });
  return map;
}

// include_in_total：空白 → null（尚未設定，前端沿用本機設定）；FALSE/0/否/N → false；其餘 → true
function parseIncludeInTotal_(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (val === false || val === 0) return false;
  if (val === true || val === 1) return true;
  const s = String(val).trim().toLowerCase();
  if (s === '') return null;
  if (s === 'false' || s === '0' || s === 'no' || s === 'n' || s === '否' || s === '不計入') return false;
  return true;
}

function normalizeAccountNote_(val) {
  if (val === null || val === undefined) return '';
  return String(val).trim().slice(0, 40);
}

function getMaxColWidth_(headerMap, minLength) {
  let maxCol = minLength;
  Object.keys(headerMap).forEach(function (k) {
    if (headerMap[k] + 1 > maxCol) {
      maxCol = headerMap[k] + 1;
    }
  });
  return maxCol;
}

function formatDateCell_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  if (/^\d{4}\/\d{1,2}\/\d{1,2}$/.test(str)) {
    const parts = str.split('/').map(Number);
    return (
      parts[0] + '-' +
      String(parts[1]).padStart(2, '0') + '-' +
      String(parts[2]).padStart(2, '0')
    );
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return str.slice(0, 10);
}

function isCardPaymentMethod_(val) {
  const s = String(val || '').trim().toLowerCase();
  return s === 'card' || s === 'credit_card' || s === 'credit' || s === '信用卡';
}

function normalizePaymentMethod_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'transfer' || s === '轉帳') return 'transfer';
  if (isCardPaymentMethod_(s)) return 'card';
  return 'cash';
}

function normalizeAccountType_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'cash' || s === '現金') return 'cash';
  if (s === 'card' || s === 'credit_card' || s === '信用卡') return 'card';
  return 'bank';
}

function normalizeAccountNameKey_(val) {
  return String(val || '').trim().toLowerCase();
}

function normalizeRecordType_(typeVal, txKindVal) {
  const kind = String(txKindVal || '').trim().toLowerCase();
  const t = String(typeVal || '').trim().toLowerCase();
  if (kind === 'transfer' || t === 'transfer' || t === '轉帳') return 'transfer';
  if (t === 'income' || t === 'in' || t === '收入') return 'income';
  return 'expense';
}

function round2_(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function normalizeDayOfMonth_(val) {
  if (val === '' || val === null || val === undefined) return '';
  const n = Math.floor(Number(val));
  if (!isFinite(n) || n < 1 || n > 31) return '';
  return n;
}

function resolveAccountPaymentDayCol_(headerRow, accMap) {
  const normalized = (headerRow || []).map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  const idxPaymentDay = normalized.indexOf('payment_day');
  if (idxPaymentDay !== -1) return idxPaymentDay;
  const idxPaymentDueDay = normalized.indexOf('payment_due_day');
  if (idxPaymentDueDay !== -1) return idxPaymentDueDay;
  return accMap.payment_day;
}

/**
 * 安全加月數並處理月底日期溢位
 * 例：2026-01-31 + 1 個月 => 2026-02-28；+ 2 個月 => 2026-03-31
 */
function addMonthsSafe_(dateStr, monthsToAdd) {
  const parts = String(dateStr).split('-').map(Number);
  const year = parts[0];
  const month = parts[1];
  const day = parts[2];

  const totalMonths = year * 12 + (month - 1) + monthsToAdd;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonthIdx = ((totalMonths % 12) + 12) % 12;
  const maxDay = new Date(targetYear, targetMonthIdx + 1, 0).getDate();
  const targetDay = Math.min(day, maxDay);

  return (
    targetYear + '-' +
    String(targetMonthIdx + 1).padStart(2, '0') + '-' +
    String(targetDay).padStart(2, '0')
  );
}

function normalizeFrequency_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'daily' || s === 'day' || s === '每日') return 'daily';
  if (s === 'weekly' || s === 'week' || s === '每週' || s === '每周') return 'weekly';
  if (s === 'yearly' || s === 'year' || s === '每年') return 'yearly';
  return 'monthly';
}

function addDaysSafe_(dateStr, daysToAdd) {
  const parts = String(dateStr).split('-').map(Number);
  const d = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + (Number(daysToAdd) || 0)));
  return (
    d.getUTCFullYear() + '-' +
    String(d.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(d.getUTCDate()).padStart(2, '0')
  );
}

function advanceRecurringDate_(dateStr, frequency, interval) {
  const step = Math.max(Math.floor(Number(interval) || 1), 1);
  const freq = normalizeFrequency_(frequency);
  if (freq === 'daily') return addDaysSafe_(dateStr, step);
  if (freq === 'weekly') return addDaysSafe_(dateStr, step * 7);
  if (freq === 'yearly') return addMonthsSafe_(dateStr, step * 12);
  return addMonthsSafe_(dateStr, step);
}

function normalizeRuleInstallments_(frequency, type, paymentMethod, rawInstallments) {
  const n = Math.max(Math.floor(Number(rawInstallments) || 1), 1);
  if (frequency === 'yearly' && type === 'expense' && paymentMethod === 'card' && n > 1) {
    return Math.min(n, 60);
  }
  return 1;
}

function readRecurringRulesFromValues_(values) {
  if (!values || values.length < 2) return [];
  const map = getHeaderMap_(values[0] || [], RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);
  const result = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const ruleId = String(row[map.rule_id] || '').trim();
    if (!ruleId) continue;

    const rawEnabled = row[map.enabled];
    const enabled = (rawEnabled === '' || rawEnabled === null || rawEnabled === undefined)
      ? true
      : parseBoolCell_(rawEnabled);
    const frequency = normalizeFrequency_(row[map.frequency]);
    const interval = Math.max(Math.floor(Number(row[map.interval]) || 1), 1);
    const firstRunDate = formatDateCell_(row[map.first_run_date]);
    const nextDate = formatDateCell_(row[map.next_date]) || firstRunDate;
    const type = normalizeRecordType_(row[map.type], 'normal') === 'income' ? 'income' : 'expense';
    const category = String(row[map.category] || '其他').trim() || '其他';
    const subcategory = String(row[map.subcategory] || '').trim();
    const amount = Math.abs(Number(row[map.amount]) || 0);
    const paymentMethod = isCardPaymentMethod_(row[map.payment_method]) ? 'card' : 'cash';
    const account = String(row[map.account] || '').trim();
    const installments = normalizeRuleInstallments_(frequency, type, paymentMethod, row[map.installments]);
    const note = String(row[map.note] || '').trim();
    const createdAt = row[map.created_at] instanceof Date
      ? row[map.created_at].toISOString()
      : String(row[map.created_at] || '').trim();
    const updatedAt = row[map.updated_at] instanceof Date
      ? row[map.updated_at].toISOString()
      : String(row[map.updated_at] || '').trim();

    result.push({
      id: ruleId,
      rule_id: ruleId,
      enabled: enabled,
      active: enabled,
      frequency: frequency,
      interval: interval,
      first_run_date: firstRunDate,
      next_date: nextDate,
      next_run_date: nextDate,
      type: type,
      category: category,
      subcategory: subcategory,
      amount: amount,
      payment_method: paymentMethod,
      account: account,
      installments: installments,
      note: note,
      created_at: createdAt,
      updated_at: updatedAt
    });
  }
  return result;
}

function readRecurringRules_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  return readRecurringRulesFromValues_(sheet.getDataRange().getValues());
}

function buildRecurringOccurrenceRows_(recMap, rowWidth, rule, runDate, nowIso) {
  const installments = normalizeRuleInstallments_(
    rule.frequency,
    rule.type,
    rule.payment_method,
    rule.installments
  );
  const rowsToWrite = [];
  const createdIds = [];
  let groupId = '';

  if (installments > 1) {
    groupId = 'inst_' + Utilities.getUuid().slice(0, 8);
    const baseAmount = Math.floor(rule.amount / installments);
    const remainder = round2_(rule.amount - baseAmount * installments);

    for (let i = 0; i < installments; i++) {
      const recId = Utilities.getUuid();
      const instDate = addMonthsSafe_(runDate, i);
      const instAmount = (i === 0) ? round2_(baseAmount + remainder) : baseAmount;
      const instInfo = (i + 1) + '/' + installments;

      const row = new Array(rowWidth).fill('');
      row[recMap.id] = recId;
      row[recMap.date] = instDate;
      row[recMap.type] = rule.type;
      row[recMap.category] = rule.category;
      row[recMap.amount] = instAmount;
      row[recMap.note] = rule.note || '';
      row[recMap.created_at] = nowIso;
      row[recMap.payment_method] = 'card';
      row[recMap.account] = rule.account || '';
      row[recMap.installment_group_id] = groupId;
      row[recMap.installment_info] = instInfo;
      row[recMap.tx_kind] = 'installment';
      row[recMap.transfer_to] = '';
      row[recMap.subcategory] = rule.subcategory || '';
      row[recMap.rule_id] = rule.rule_id || '';
      row[recMap.first_installment_date] = runDate;

      rowsToWrite.push(row);
      createdIds.push(recId);
    }
  } else {
    const recId = Utilities.getUuid();
    const row = new Array(rowWidth).fill('');
    row[recMap.id] = recId;
    row[recMap.date] = runDate;
    row[recMap.type] = rule.type;
    row[recMap.category] = rule.category;
    row[recMap.amount] = rule.amount;
    row[recMap.note] = rule.note || '';
    row[recMap.created_at] = nowIso;
    row[recMap.payment_method] = rule.payment_method;
    row[recMap.account] = rule.account || '';
    row[recMap.installment_group_id] = '';
    row[recMap.installment_info] = '';
    row[recMap.tx_kind] = 'recurring';
    row[recMap.transfer_to] = '';
    row[recMap.subcategory] = rule.subcategory || '';
    row[recMap.rule_id] = rule.rule_id || '';
    row[recMap.first_installment_date] = '';

    rowsToWrite.push(row);
    createdIds.push(recId);
  }

  return {
    rows: rowsToWrite,
    ids: createdIds,
    installment_group_id: groupId
  };
}

function writeRecurringOccurrenceToRecords_(recordsSheet, rule, runDate) {
  const nowIso = new Date().toISOString();
  const headerWidth = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
  const recHeaderRow = recordsSheet.getRange(1, 1, 1, headerWidth).getValues()[0];
  const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);
  const rowWidth = getMaxColWidth_(recMap, Math.max(recHeaderRow.length, RECORD_HEADERS.length));

  const built = buildRecurringOccurrenceRows_(recMap, rowWidth, rule, runDate, nowIso);
  const startRow = recordsSheet.getLastRow() + 1;
  recordsSheet.getRange(startRow, recMap.date + 1, built.rows.length, 1).setNumberFormat('@');
  recordsSheet.getRange(startRow, recMap.installment_info + 1, built.rows.length, 1).setNumberFormat('@');
  recordsSheet.getRange(startRow, recMap.first_installment_date + 1, built.rows.length, 1).setNumberFormat('@');
  recordsSheet.getRange(startRow, 1, built.rows.length, rowWidth).setValues(built.rows);

  return {
    count: built.rows.length,
    ids: built.ids,
    installment_group_id: built.installment_group_id
  };
}

function buildExistingRecurringKeySet_(recordsSheet) {
  const keySet = {};
  if (!recordsSheet || recordsSheet.getLastRow() < 2) {
    return keySet;
  }
  const recValues = recordsSheet.getDataRange().getValues();
  if (recValues.length < 2) {
    return keySet;
  }
  const recMap = getHeaderMap_(recValues[0], RECORD_HEADERS);
  for (let i = 1; i < recValues.length; i++) {
    const row = recValues[i];
    const rId = String(row[recMap.rule_id] || '').trim();
    if (!rId) continue;
    const firstInstDate = formatDateCell_(row[recMap.first_installment_date]);
    const recDate = formatDateCell_(row[recMap.date]);
    if (firstInstDate) {
      keySet[rId + '::inst::' + firstInstDate] = true;
    }
    if (recDate) {
      keySet[rId + '::rec::' + recDate] = true;
    }
  }
  return keySet;
}

function getRecurringDedupKey_(ruleObj, runDate) {
  const rId = String((ruleObj && ruleObj.rule_id) || '').trim();
  const d = formatDateCell_(runDate);
  if (!rId || !d) return '';
  const instCount = normalizeRuleInstallments_(
    ruleObj.frequency,
    ruleObj.type,
    ruleObj.payment_method,
    ruleObj.installments
  );
  return instCount > 1
    ? (rId + '::inst::' + d)
    : (rId + '::rec::' + d);
}

function processDueRecurringRules_(recurringRulesSheet, recordsSheet, todayStr, preloadedValues) {
  if (!recurringRulesSheet) {
    return { rules: [], autoGenerated: 0 };
  }

  // 快速檢查是否有任何到期規則；無到期規則時免搶鎖直接回傳（重用已讀記憶體陣列）
  const initialRules = preloadedValues
    ? readRecurringRulesFromValues_(preloadedValues)
    : readRecurringRules_(recurringRulesSheet);
  const hasDue = initialRules.some(function (r) {
    return r.enabled && r.amount > 0 && /^\d{4}-\d{2}-\d{2}$/.test(r.next_date) && r.next_date <= todayStr;
  });
  if (!hasDue) {
    return { rules: initialRules, autoGenerated: 0 };
  }

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) {
      return { rules: initialRules, autoGenerated: 0 };
    }

    const values = recurringRulesSheet.getDataRange().getValues();
    if (values.length < 2) {
      return { rules: [], autoGenerated: 0 };
    }
    const map = getHeaderMap_(values[0] || [], RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);
    ensureSheetHeaders_(recordsSheet, RECORD_HEADERS);
    const recHeaderWidth = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
    const recHeaderRow = recordsSheet.getLastRow() > 0
      ? recordsSheet.getRange(1, 1, 1, recHeaderWidth).getValues()[0]
      : RECORD_HEADERS.slice();
    const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);
    const recRowWidth = getMaxColWidth_(recMap, Math.max(recHeaderRow.length, RECORD_HEADERS.length));
    const existingRecurringKeys = buildExistingRecurringKeySet_(recordsSheet);

    const nowIso = new Date().toISOString();
    const allGeneratedRows = [];
    const ruleRowWidth = getMaxColWidth_(map, Math.max((values[0] || []).length, RECURRING_RULE_HEADERS.length));
    let mutated = false;
    const MAX_AUTO_RUNS_PER_RULE = 36;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const ruleId = String(row[map.rule_id] || '').trim();
      if (!ruleId) continue;

      const rawEnabled = row[map.enabled];
      const enabled = (rawEnabled === '' || rawEnabled === null || rawEnabled === undefined)
        ? true
        : parseBoolCell_(rawEnabled);
      if (!enabled) continue;

      const frequency = normalizeFrequency_(row[map.frequency]);
      const interval = Math.max(Math.floor(Number(row[map.interval]) || 1), 1);
      const firstRunDate = formatDateCell_(row[map.first_run_date]);
      let curNextDate = formatDateCell_(row[map.next_date]) || firstRunDate;
      const type = normalizeRecordType_(row[map.type], 'normal') === 'income' ? 'income' : 'expense';
      const category = String(row[map.category] || '其他').trim() || '其他';
      const subcategory = String(row[map.subcategory] || '').trim();
      const amount = Math.abs(Number(row[map.amount]) || 0);
      const paymentMethod = isCardPaymentMethod_(row[map.payment_method]) ? 'card' : 'cash';
      const account = String(row[map.account] || '').trim();
      const installments = normalizeRuleInstallments_(frequency, type, paymentMethod, row[map.installments]);
      const note = String(row[map.note] || '').trim();

      if (!amount || !/^\d{4}-\d{2}-\d{2}$/.test(curNextDate) || curNextDate > todayStr) {
        continue;
      }

      const ruleObj = {
        rule_id: ruleId,
        frequency: frequency,
        interval: interval,
        type: type,
        category: category,
        subcategory: subcategory,
        amount: amount,
        payment_method: paymentMethod,
        account: account,
        installments: installments,
        note: note
      };

      const originalNextDate = formatDateCell_(row[map.next_date]);
      let runs = 0;
      while (curNextDate && curNextDate <= todayStr && runs < MAX_AUTO_RUNS_PER_RULE) {
        const dedupKey = getRecurringDedupKey_(ruleObj, curNextDate);
        if (!dedupKey || !existingRecurringKeys[dedupKey]) {
          const built = buildRecurringOccurrenceRows_(recMap, recRowWidth, ruleObj, curNextDate, nowIso);
          for (let b = 0; b < built.rows.length; b++) {
            allGeneratedRows.push(built.rows[b]);
          }
          if (dedupKey) {
            existingRecurringKeys[dedupKey] = true;
          }
        }
        const nextCandidate = advanceRecurringDate_(curNextDate, frequency, interval);
        if (!nextCandidate || nextCandidate <= curNextDate) break;
        curNextDate = nextCandidate;
        runs++;
      }

      if (runs > 0) {
        while (row.length < ruleRowWidth) row.push('');
        row[map.next_date] = curNextDate;
        if (!firstRunDate) {
          row[map.first_run_date] = originalNextDate;
        }
        row[map.updated_at] = nowIso;
        mutated = true;
      }
    }

    if (allGeneratedRows.length > 0) {
      const startRow = recordsSheet.getLastRow() + 1;
      recordsSheet.getRange(startRow, recMap.date + 1, allGeneratedRows.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.installment_info + 1, allGeneratedRows.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.first_installment_date + 1, allGeneratedRows.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, 1, allGeneratedRows.length, recRowWidth).setValues(allGeneratedRows);
    }

    if (mutated) {
      const bodyRows = values.slice(1).map(function (r) {
        const copy = r.slice(0, ruleRowWidth);
        while (copy.length < ruleRowWidth) copy.push('');
        return copy;
      });
      recurringRulesSheet.getRange(2, map.next_date + 1, bodyRows.length, 1).setNumberFormat('@');
      recurringRulesSheet.getRange(2, map.first_run_date + 1, bodyRows.length, 1).setNumberFormat('@');
      recurringRulesSheet.getRange(2, 1, bodyRows.length, ruleRowWidth).setValues(bodyRows);
    }

    if (allGeneratedRows.length > 0 || mutated) {
      SpreadsheetApp.flush();
    }

    return {
      rules: readRecurringRulesFromValues_(values),
      autoGenerated: allGeneratedRows.length
    };
  } finally {
    if (locked) {
      lock.releaseLock();
    }
  }
}

/**
 * GET: ?token=...&month=YYYY-MM
 * 回傳：
 * - records: 當月所有紀錄（含支出、收入、轉帳）
 * - accounts: 各帳戶即時餘額（initial_balance + 收入 - 支出 + 轉入 - 轉出）與銀行額度設定
 * - credit_banks: 依 bank_name 分組的信用卡共用額度總覽（共用額度、已用額度、剩餘額度與底下卡片）
 * - installment_groups: 當月明細有引用到的分期群組完整期數資料
 * - reconcile_states: 跨裝置對帳實際金額與已繳費狀態
 * - recurring_rules: 週期性支付規則清單
 * - auto_generated: 本次載入自動補登的到期週期性紀錄筆數
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!isValidToken_(params.token)) {
      return jsonResponse_({ ok: false, error: 'Token 驗證失敗' });
    }

    const tz = Session.getScriptTimeZone();
    const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const requestedMonth = String(params.month || '').trim() ||
      Utilities.formatDate(new Date(), tz, 'yyyy-MM');

    const sheets = getOrCreateSheets_();
    const recordsSheet = sheets.recordsSheet;
    const accountsSheet = sheets.accountsSheet;
    const reconcileStateSheet = sheets.reconcileStateSheet;
    const recurringRulesSheet = sheets.recurringRulesSheet;

    // 若僅查詢 ReconcileState（?token=...&action=getReconcileState）
    if (String(params.action || '').trim() === 'getReconcileState') {
      const recStateVals = reconcileStateSheet.getLastRow() > 0
        ? reconcileStateSheet.getDataRange().getValues()
        : [];
      ensureSheetHeadersFromValues_(reconcileStateSheet, recStateVals[0], RECONCILE_STATE_HEADERS);
      return jsonResponse_({
        ok: true,
        reconcile_states: readReconcileStatesFromValues_(recStateVals)
      });
    }

    // 0. 一次讀入 RecurringRules，於記憶體檢查標題與到期規則；若帶 skip_recurring=1（如對帳多月併發載入）則只讀規則不重複觸發補登
    const skipRecurring = parseBoolCell_(params.skip_recurring);
    const recurringRawValues = recurringRulesSheet.getLastRow() > 0
      ? recurringRulesSheet.getDataRange().getValues()
      : [];
    ensureSheetHeadersFromValues_(recurringRulesSheet, recurringRawValues[0], RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);
    const recurringRes = skipRecurring
      ? { rules: readRecurringRulesFromValues_(recurringRawValues), autoGenerated: 0 }
      : processDueRecurringRules_(recurringRulesSheet, recordsSheet, todayStr, recurringRawValues);

    // 1. 一次讀入 Accounts（以利識別信用卡帳戶與所屬 bank_name）
    const accValues = accountsSheet.getLastRow() > 0
      ? accountsSheet.getDataRange().getValues()
      : [];
    const accHeaderRow = ensureSheetHeadersFromValues_(accountsSheet, accValues[0], ACCOUNT_HEADERS, {
      payment_day: ['payment_day', 'payment_due_day']
    });
    const accMap = getHeaderMap_(accHeaderRow, ACCOUNT_HEADERS);
    const paymentDayCol = resolveAccountPaymentDayCol_(accHeaderRow, accMap);
    const rawAccounts = [];
    const cardBankByNormName = {};   // { [normName]: bankName }
    const hasLiquidByNormName = {};  // { [normName]: true }

    for (let i = 1; i < accValues.length; i++) {
      const row = accValues[i];
      const name = String(row[accMap.account_name] || '').trim();
      if (!name) continue;

      const type = normalizeAccountType_(row[accMap.type]);
      const normName = normalizeAccountNameKey_(name);
      const initialBalance = Number(row[accMap.initial_balance]) || 0;
      const bankName = String(row[accMap.bank_name] || '').trim();
      const creditLimit = Math.max(Number(row[accMap.credit_limit]) || 0, 0);
      const statementDay = type === 'card' ? normalizeDayOfMonth_(row[accMap.statement_day]) : '';
      const paymentDay = type === 'card' ? normalizeDayOfMonth_(row[paymentDayCol]) : '';
      const rawOpeningAdj = row[accMap.opening_adjustment];
      const openingAdjustment = type === 'card'
        ? ((rawOpeningAdj !== '' && rawOpeningAdj !== null && rawOpeningAdj !== undefined && isFinite(Number(rawOpeningAdj)))
          ? round2_(Number(rawOpeningAdj))
          : round2_(initialBalance))
        : 0;
      const rawSortOrder = row[accMap.sort_order];
      const sortOrder = (rawSortOrder !== '' && rawSortOrder !== null && rawSortOrder !== undefined && isFinite(Number(rawSortOrder)))
        ? Number(rawSortOrder)
        : null;
      const includeInTotal = parseIncludeInTotal_(row[accMap.include_in_total]);
      const accountNote = normalizeAccountNote_(row[accMap.account_note]);

      rawAccounts.push({
        account_name: name,
        type: type,
        initial_balance: initialBalance,
        opening_adjustment: openingAdjustment,
        bank_name: bankName,
        credit_limit: creditLimit,
        statement_day: statementDay,
        payment_day: paymentDay,
        sort_order: sortOrder,
        include_in_total: includeInTotal,
        account_note: accountNote,
        _rowIndex: i
      });

      if (type === 'card') {
        cardBankByNormName[normName] = bankName || name;
      } else {
        hasLiquidByNormName[normName] = true;
      }
    }

    // 2. 一次讀入全部 Records（依帳戶類型隔離累計帳戶餘額、信用卡已用額度、分期群組）
    const recValues = recordsSheet.getLastRow() > 0
      ? recordsSheet.getDataRange().getValues()
      : [];
    const recHeaderRow = ensureSheetHeadersFromValues_(recordsSheet, recValues[0], RECORD_HEADERS);
    const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);

    const monthRecords = [];
    const accountStats = {};        // { ['liquid::' | 'card::' + normName]: { income, expense, transfer_in, transfer_out } }
    const cardUsedByNormName = {};  // { [normName]: number }
    const allInstGroups = {};       // { [groupId]: [{ id, date, amount, installment_info }] }
    const referencedGroupIds = {};

    function ensureStat_(bucket, normName) {
      const key = bucket + '::' + normName;
      if (!accountStats[key]) {
        accountStats[key] = { income: 0, expense: 0, transfer_in: 0, transfer_out: 0 };
      }
      return accountStats[key];
    }

    for (let i = 1; i < recValues.length; i++) {
      const row = recValues[i];
      const id = String(row[recMap.id] || '').trim();
      const dateStr = formatDateCell_(row[recMap.date]);
      if (!id && !dateStr) continue;

      const txKindRaw = String(row[recMap.tx_kind] || '').trim();
      const recType = normalizeRecordType_(row[recMap.type], txKindRaw);
      const txKind = recType === 'transfer' ? 'transfer' : (txKindRaw || 'normal');
      const category = String(row[recMap.category] || (recType === 'transfer' ? '轉帳' : '其他')).trim();
      const amount = Math.abs(Number(row[recMap.amount]) || 0);
      const note = String(row[recMap.note] || '').trim();
      const createdAt = row[recMap.created_at] instanceof Date
        ? row[recMap.created_at].toISOString()
        : String(row[recMap.created_at] || '').trim();
      const rawPayMethod = row[recMap.payment_method];
      const paymentMethod = recType === 'transfer' ? 'transfer' : normalizePaymentMethod_(rawPayMethod);
      const account = String(row[recMap.account] || '').trim();
      const transferTo = String(row[recMap.transfer_to] || '').trim();
      const instGroupId = String(row[recMap.installment_group_id] || '').trim();
      const instInfo = String(row[recMap.installment_info] || '').trim();
      const subcategory = String(row[recMap.subcategory] || '').trim();
      const ruleId = String(row[recMap.rule_id] || '').trim();
      const firstInstallmentDate = formatDateCell_(row[recMap.first_installment_date]);
      const reconciled = parseBoolCell_(row[recMap.reconciled]);
      const reconciledAt = row[recMap.reconciled_at] instanceof Date
        ? row[recMap.reconciled_at].toISOString()
        : String(row[recMap.reconciled_at] || '').trim();
      const periodLabel = String(row[recMap.period_label] || '').trim();
      const deferredBillingCycle = String(row[recMap.deferred_billing_cycle] || '').trim();
      const clientId = String(row[recMap.client_id] || '').trim();

      // 累計帳戶收支與互轉（嚴格隔離銀行／現金 liquid 與信用卡 card，避免同名銀行與信用卡混算）
      const acctNorm = normalizeAccountNameKey_(account);
      const transferToNorm = normalizeAccountNameKey_(transferTo);

      if (recType === 'transfer') {
        const isCardPayNote = /繳卡費|信用卡繳費|卡費/.test(note);
        if (acctNorm) {
          const outBucket = hasLiquidByNormName[acctNorm]
            ? 'liquid'
            : (cardBankByNormName[acctNorm] ? 'card' : 'liquid');
          ensureStat_(outBucket, acctNorm).transfer_out += amount;
        }
        if (transferToNorm) {
          const toHasLiquid = Boolean(hasLiquidByNormName[transferToNorm]);
          const toHasCard = Boolean(cardBankByNormName[transferToNorm]);
          let inBucket = 'liquid';
          if (toHasCard && !toHasLiquid) {
            inBucket = 'card';
          } else if (toHasCard && toHasLiquid) {
            // 同名銀行與信用卡共存：同名轉帳或備註為繳卡費歸入信用卡轉入，其餘歸入銀行轉入
            inBucket = (acctNorm === transferToNorm || isCardPayNote) ? 'card' : 'liquid';
          }
          ensureStat_(inBucket, transferToNorm).transfer_in += amount;
        }
      } else if (recType === 'income') {
        if (acctNorm) {
          const isCardIncome = isCardPaymentMethod_(rawPayMethod) ||
            (Boolean(cardBankByNormName[acctNorm]) && !hasLiquidByNormName[acctNorm]);
          ensureStat_(isCardIncome ? 'card' : 'liquid', acctNorm).income += amount;
        }
      } else {
        if (acctNorm) {
          const isCardExpense = isCardPaymentMethod_(rawPayMethod) ||
            (Boolean(cardBankByNormName[acctNorm]) && !hasLiquidByNormName[acctNorm]);
          if (isCardExpense) {
            ensureStat_('card', acctNorm).expense += amount;
            cardUsedByNormName[acctNorm] = (cardUsedByNormName[acctNorm] || 0) + amount;
          } else {
            ensureStat_('liquid', acctNorm).expense += amount;
          }
        }
      }

      // 收集分期群組
      if (instGroupId) {
        if (!allInstGroups[instGroupId]) {
          allInstGroups[instGroupId] = [];
        }
        allInstGroups[instGroupId].push({
          id: id,
          date: dateStr,
          amount: amount,
          installment_info: instInfo
        });
      }

      // 篩選指定月份明細
      if (dateStr.slice(0, 7) === requestedMonth) {
        if (instGroupId) {
          referencedGroupIds[instGroupId] = true;
        }
        monthRecords.push({
          id: id,
          date: dateStr,
          type: recType,
          tx_kind: txKind,
          category: category,
          subcategory: subcategory,
          amount: amount,
          note: note,
          created_at: createdAt,
          payment_method: paymentMethod,
          account: account,
          transfer_to: transferTo,
          installment_group_id: instGroupId,
          installment_info: instInfo,
          rule_id: ruleId,
          first_installment_date: firstInstallmentDate,
          reconciled: reconciled,
          reconciled_at: reconciledAt,
          period_label: periodLabel,
          deferred_billing_cycle: deferredBillingCycle,
          client_id: clientId
        });
      }
    }

    // 3. 整理當月明細引用的分期群組
    const installmentGroups = {};
    Object.keys(referencedGroupIds).forEach(function (groupId) {
      const items = allInstGroups[groupId] || [];
      items.sort(function (a, b) { return a.date.localeCompare(b.date); });
      installmentGroups[groupId] = items;
    });

    // 4. 組裝 Accounts（支援 sort_order 排序與信用卡獨立額度＋期初差額調整）
    rawAccounts.sort(function (a, b) {
      const aHas = a.sort_order !== null && a.sort_order !== undefined;
      const bHas = b.sort_order !== null && b.sort_order !== undefined;
      if (aHas && bHas && a.sort_order !== b.sort_order) return a.sort_order - b.sort_order;
      if (aHas !== bHas) return aHas ? -1 : 1;
      return a._rowIndex - b._rowIndex;
    });

    const bankGroupMap = {}; // { [bankName]: { bank_name, credit_limit, used_credit, cards: [] } }
    const accounts = rawAccounts.map(function (acc) {
      const normName = normalizeAccountNameKey_(acc.account_name);
      const statBucket = acc.type === 'card' ? 'card' : 'liquid';
      const stats = accountStats[statBucket + '::' + normName] || {
        income: 0,
        expense: 0,
        transfer_in: 0,
        transfer_out: 0
      };
      const balance = round2_(
        acc.initial_balance + stats.income - stats.expense + stats.transfer_in - stats.transfer_out
      );
      const cardUsed = acc.type === 'card' ? round2_(cardUsedByNormName[normName] || 0) : 0;
      const cardOpeningAdj = acc.type === 'card' ? round2_(acc.opening_adjustment || 0) : 0;

      if (acc.type === 'card') {
        const groupBank = acc.bank_name || acc.account_name;
        if (!bankGroupMap[groupBank]) {
          bankGroupMap[groupBank] = {
            bank_name: groupBank,
            credit_limit: 0,
            used_credit: 0,
            remaining_credit: 0,
            cards: []
          };
        }
        const grp = bankGroupMap[groupBank];
        if (acc.credit_limit > grp.credit_limit) {
          grp.credit_limit = acc.credit_limit;
        }
        grp.used_credit = round2_(grp.used_credit + cardUsed + cardOpeningAdj);
        grp.cards.push({
          account_name: acc.account_name,
          credit_limit: acc.credit_limit,
          used_credit: cardUsed,
          opening_adjustment: cardOpeningAdj,
          statement_day: acc.statement_day,
          payment_day: acc.payment_day,
          payment_due_day: acc.payment_day,
          sort_order: acc.sort_order
        });
      }

      return {
        account_name: acc.account_name,
        type: acc.type,
        initial_balance: acc.initial_balance,
        opening_adjustment: cardOpeningAdj,
        bank_name: acc.bank_name,
        credit_limit: acc.credit_limit,
        statement_day: acc.statement_day,
        payment_day: acc.payment_day,
        payment_due_day: acc.payment_day,
        sort_order: acc.sort_order,
        include_in_total: acc.include_in_total,
        account_note: acc.account_note,
        total_income: round2_(stats.income),
        total_expense: round2_(stats.expense),
        transfer_in: round2_(stats.transfer_in),
        transfer_out: round2_(stats.transfer_out),
        balance: balance,
        used_credit: cardUsed
      };
    });

    const creditBanks = Object.keys(bankGroupMap).map(function (bankKey) {
      const grp = bankGroupMap[bankKey];
      grp.remaining_credit = round2_(grp.credit_limit - grp.used_credit);
      return grp;
    });

    const recStateValues = reconcileStateSheet.getLastRow() > 0
      ? reconcileStateSheet.getDataRange().getValues()
      : [];
    ensureSheetHeadersFromValues_(reconcileStateSheet, recStateValues[0], RECONCILE_STATE_HEADERS);
    const reconcileStates = readReconcileStatesFromValues_(recStateValues);

    return jsonResponse_({
      ok: true,
      month: requestedMonth,
      server_time: new Date().toISOString(),
      records: monthRecords,
      accounts: accounts,
      credit_banks: creditBanks,
      installment_groups: installmentGroups,
      reconcile_states: reconcileStates,
      recurring_rules: recurringRes.rules,
      auto_generated: recurringRes.autoGenerated
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * POST (text/plain JSON):
 * - action: "add"                 新增收入／支出（信用卡分期期數 > 1 自動拆月為 N 筆）
 * - action: "transfer"            銀行／現金帳戶互轉（不計入收支與支出圓餅圖）
 * - action: "update"              編輯單筆紀錄（支援帳單遞延 deferred_billing_cycle 與分期剩餘期數平分 redistribute_remaining）
 * - action: "delete"              刪除單筆或整組分期紀錄
 * - action: "saveAccount"         新增或更新 Accounts（支援各卡獨立 credit_limit、opening_adjustment、結帳日／繳款日與 sort_order）
 * - action: "reorderAccounts"     依 account_name + type 批次更新 Accounts.sort_order
 * - action: "deleteAccount"       依 account_name + type 精準刪除帳戶
 * - action: "reconcile"           批次標記 Records 已對帳／取消對帳（寫入 reconciled、reconciled_at、period_label）
 * - action: "saveReconcileState"  跨裝置儲存對帳實際金額與已繳費狀態（含 payment_tx_id）
 * - action: "unmarkReconcilePaid" 取消已繳費標記，並依 payment_tx_id 精準刪除對應繳費紀錄
 * - action: "saveRule"            新增／編輯／啟停週期性支付規則（支援首期即生效與年付信用卡分期）
 * - action: "deleteRule"          依 rule_id 刪除週期性支付規則
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(15000);
    if (!locked) {
      return jsonResponse_({
        ok: false,
        error: 'busy',
        message: '伺服器忙碌中，請稍後再試'
      });
    }

    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    let body;
    try {
      body = JSON.parse(rawBody);
    } catch (parseErr) {
      return jsonResponse_({ ok: false, error: '無效的 JSON 請求內容' });
    }

    if (!isValidToken_(body.token)) {
      return jsonResponse_({ ok: false, error: 'Token 驗證失敗' });
    }

    const action = String(body.action || '').trim();
    const sheets = ensureSheets_();
    const recordsSheet = sheets.recordsSheet;
    const accountsSheet = sheets.accountsSheet;
    const reconcileStateSheet = sheets.reconcileStateSheet;
    const recurringRulesSheet = sheets.recurringRulesSheet;

    // =====================================================
    // 1. action === "add"（收入／支出，含信用卡分期自動拆月）
    // =====================================================
    if (action === 'add') {
      const date = formatDateCell_(body.date);
      const type = normalizeRecordType_(body.type, 'normal');
      const category = String(body.category || '').trim();
      const subcategory = String(body.subcategory || '').trim();
      const totalAmount = Number(body.amount);
      const note = String(body.note || '').trim();
      const paymentMethod = normalizePaymentMethod_(body.payment_method);
      const account = String(body.account || '').trim();
      const clientId = String(body.client_id || '').trim();

      if (type === 'transfer') {
        return jsonResponse_({ ok: false, action: 'add', error: '轉帳請使用 action: "transfer"' });
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !category || !isFinite(totalAmount) || totalAmount <= 0) {
        return jsonResponse_({ ok: false, action: 'add', error: '欄位格式不正確（date / category / amount）' });
      }

      const rawInst = Math.floor(Number(body.installments)) || 1;
      const installments = (paymentMethod === 'card' && rawInst > 1)
        ? Math.min(rawInst, 60)
        : 1;

      const nowIso = new Date().toISOString();
      const headerWidth = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
      const recHeaderRow = recordsSheet.getRange(1, 1, 1, headerWidth).getValues()[0];
      const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);
      const rowWidth = getMaxColWidth_(recMap, Math.max(recHeaderRow.length, RECORD_HEADERS.length));

      // client_id 冪等去重：若已寫入過相同 client_id，直接回傳成功且不重複新增
      if (clientId) {
        const dup = findRecordByClientId_(recordsSheet, recMap, clientId);
        if (dup) {
          return jsonResponse_({
            ok: true,
            duplicate: true,
            action: 'add',
            id: dup.id,
            client_id: clientId,
            message: 'already recorded'
          });
        }
      }

      const rowsToWrite = [];
      const createdIds = [];
      let groupId = '';

      if (installments > 1) {
        groupId = 'inst_' + Utilities.getUuid().slice(0, 8);
        const baseAmount = Math.floor(totalAmount / installments);
        const remainder = round2_(totalAmount - baseAmount * installments);

        for (let i = 0; i < installments; i++) {
          const recId = Utilities.getUuid();
          const instDate = addMonthsSafe_(date, i);
          const instAmount = (i === 0) ? round2_(baseAmount + remainder) : baseAmount;
          const instInfo = (i + 1) + '/' + installments;

          const row = new Array(rowWidth).fill('');
          row[recMap.id] = recId;
          row[recMap.date] = instDate;
          row[recMap.type] = type;
          row[recMap.category] = category;
          row[recMap.amount] = instAmount;
          row[recMap.note] = note;
          row[recMap.created_at] = nowIso;
          row[recMap.payment_method] = 'card';
          row[recMap.account] = account;
          row[recMap.installment_group_id] = groupId;
          row[recMap.installment_info] = instInfo;
          row[recMap.tx_kind] = 'installment';
          row[recMap.transfer_to] = '';
          row[recMap.subcategory] = subcategory;
          row[recMap.rule_id] = '';
          row[recMap.first_installment_date] = date;
          row[recMap.client_id] = clientId;

          rowsToWrite.push(row);
          createdIds.push(recId);
        }
      } else {
        const recId = Utilities.getUuid();
        const row = new Array(rowWidth).fill('');
        row[recMap.id] = recId;
        row[recMap.date] = date;
        row[recMap.type] = type;
        row[recMap.category] = category;
        row[recMap.amount] = totalAmount;
        row[recMap.note] = note;
        row[recMap.created_at] = nowIso;
        row[recMap.payment_method] = paymentMethod;
        row[recMap.account] = account;
        row[recMap.installment_group_id] = '';
        row[recMap.installment_info] = '';
        row[recMap.tx_kind] = 'normal';
        row[recMap.transfer_to] = '';
        row[recMap.subcategory] = subcategory;
        row[recMap.rule_id] = '';
        row[recMap.first_installment_date] = '';
        row[recMap.client_id] = clientId;

        rowsToWrite.push(row);
        createdIds.push(recId);
      }

      const startRow = recordsSheet.getLastRow() + 1;
      recordsSheet.getRange(startRow, recMap.date + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.installment_info + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.first_installment_date + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.client_id + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, 1, rowsToWrite.length, rowWidth).setValues(rowsToWrite);

      return jsonResponse_({
        ok: true,
        action: 'add',
        id: createdIds[0],
        ids: createdIds,
        client_id: clientId,
        count: rowsToWrite.length,
        installment_group_id: groupId
      });
    }

    // =====================================================
    // 2. action === "transfer"（帳戶互轉）
    // =====================================================
    if (action === 'transfer') {
      const date = formatDateCell_(body.date);
      const amount = Number(body.amount);
      const fromAccount = String(body.from_account || body.account || '').trim();
      const toAccount = String(body.to_account || body.transfer_to || '').trim();
      const fromTypeRaw = String(body.from_type || '').trim().toLowerCase();
      const toTypeRaw = String(body.to_type || '').trim().toLowerCase();
      const fromType = fromTypeRaw ? normalizeAccountType_(fromTypeRaw) : '';
      const toType = toTypeRaw ? normalizeAccountType_(toTypeRaw) : '';
      const note = String(body.note || '').trim();
      const clientId = String(body.client_id || '').trim();
      const isSameNameCardPay =
        (fromType && toType && fromType !== toType && toType === 'card') ||
        (!fromType && !toType && /繳卡費|信用卡繳費|卡費/.test(note));

      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !isFinite(amount) || amount <= 0) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '請輸入正確的日期與大於 0 的金額' });
      }
      if (!fromAccount || !toAccount) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '請選擇轉出帳戶與轉入帳戶' });
      }
      if (fromAccount === toAccount && !isSameNameCardPay) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '轉出帳戶與轉入帳戶不能相同' });
      }

      const nowIso = new Date().toISOString();
      const headerWidth = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
      const recHeaderRow = recordsSheet.getRange(1, 1, 1, headerWidth).getValues()[0];
      const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);
      const rowWidth = getMaxColWidth_(recMap, Math.max(recHeaderRow.length, RECORD_HEADERS.length));

      // client_id 冪等去重
      if (clientId) {
        const dup = findRecordByClientId_(recordsSheet, recMap, clientId);
        if (dup) {
          return jsonResponse_({
            ok: true,
            duplicate: true,
            action: 'transfer',
            id: dup.id,
            client_id: clientId,
            message: 'already recorded'
          });
        }
      }

      const recId = Utilities.getUuid();
      const row = new Array(rowWidth).fill('');
      row[recMap.id] = recId;
      row[recMap.date] = date;
      row[recMap.type] = 'transfer';
      row[recMap.category] = '轉帳';
      row[recMap.amount] = amount;
      row[recMap.note] = note;
      row[recMap.created_at] = nowIso;
      row[recMap.payment_method] = 'transfer';
      row[recMap.account] = fromAccount;
      row[recMap.installment_group_id] = '';
      row[recMap.installment_info] = '';
      row[recMap.tx_kind] = 'transfer';
      row[recMap.transfer_to] = toAccount;
      row[recMap.client_id] = clientId;

      const startRow = recordsSheet.getLastRow() + 1;
      recordsSheet.getRange(startRow, recMap.date + 1, 1, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.client_id + 1, 1, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, 1, 1, rowWidth).setValues([row]);

      return jsonResponse_({
        ok: true,
        action: 'transfer',
        id: recId,
        client_id: clientId,
        from_account: fromAccount,
        to_account: toAccount,
        amount: amount
      });
    }

    // =====================================================
    // 3. action === "update"（編輯單筆紀錄，含一般收支與轉帳）
    // =====================================================
    if (action === 'update') {
      const targetId = String(body.id || '').trim();
      const date = formatDateCell_(body.date);
      const recType = normalizeRecordType_(body.type, body.tx_kind);
      const amount = Number(body.amount);
      const note = String(body.note || '').trim();

      if (!targetId) {
        return jsonResponse_({ ok: false, action: 'update', error: '缺少紀錄 id' });
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !isFinite(amount) || amount <= 0) {
        return jsonResponse_({ ok: false, action: 'update', error: '欄位格式不正確（date / amount）' });
      }

      let category = String(body.category || '').trim();
      let paymentMethod = normalizePaymentMethod_(body.payment_method);
      let account = String(body.account || '').trim();
      let transferTo = String(body.transfer_to || '').trim();
      let txKind = String(body.tx_kind || '').trim();

      if (recType === 'transfer') {
        account = String(body.from_account || body.account || '').trim();
        transferTo = String(body.to_account || body.transfer_to || '').trim();
        const fromTypeRaw = String(body.from_type || '').trim().toLowerCase();
        const toTypeRaw = String(body.to_type || '').trim().toLowerCase();
        const fromType = fromTypeRaw ? normalizeAccountType_(fromTypeRaw) : '';
        const toType = toTypeRaw ? normalizeAccountType_(toTypeRaw) : '';
        const isSameNameCardPay =
          (fromType && toType && fromType !== toType && toType === 'card') ||
          (!fromType && !toType && /繳卡費|信用卡繳費|卡費/.test(note));
        if (!account || !transferTo || (account === transferTo && !isSameNameCardPay)) {
          return jsonResponse_({ ok: false, action: 'update', error: '請選擇不同的轉出與轉入帳戶' });
        }
        category = '轉帳';
        paymentMethod = 'transfer';
        txKind = 'transfer';
      } else {
        if (!category) {
          return jsonResponse_({ ok: false, action: 'update', error: '請輸入或選擇分類' });
        }
        transferTo = '';
      }

      const values = recordsSheet.getDataRange().getValues();
      if (values.length < 2) {
        return jsonResponse_({ ok: false, action: 'update', error: '找不到對應紀錄' });
      }

      const recMap = getHeaderMap_(values[0], RECORD_HEADERS);

      for (let i = 1; i < values.length; i++) {
        if (String(values[i][recMap.id]).trim() === targetId) {
          const rowNum = i + 1;
          const origDate = formatDateCell_(values[i][recMap.date]);
          const existingInstGroup = String(values[i][recMap.installment_group_id] || '').trim();
          const finalTxKind = recType === 'transfer'
            ? 'transfer'
            : (existingInstGroup ? 'installment' : 'normal');

          const rowWidth = getMaxColWidth_(recMap, Math.max((values[0] || []).length, RECORD_HEADERS.length));
          const updatedRow = values[i].slice(0, rowWidth);
          while (updatedRow.length < rowWidth) updatedRow.push('');
          updatedRow[recMap.date] = date;
          updatedRow[recMap.type] = recType;
          updatedRow[recMap.category] = category;
          updatedRow[recMap.amount] = amount;
          updatedRow[recMap.note] = note;
          updatedRow[recMap.payment_method] = paymentMethod;
          updatedRow[recMap.account] = account;
          updatedRow[recMap.tx_kind] = finalTxKind;
          updatedRow[recMap.transfer_to] = transferTo;
          if (Object.prototype.hasOwnProperty.call(body, 'subcategory')) {
            updatedRow[recMap.subcategory] = recType === 'transfer' ? '' : String(body.subcategory || '').trim();
          }
          if (Object.prototype.hasOwnProperty.call(body, 'deferred_billing_cycle')) {
            updatedRow[recMap.deferred_billing_cycle] = recType === 'transfer' ? '' : String(body.deferred_billing_cycle || '').trim();
          }

          recordsSheet.getRange(rowNum, recMap.date + 1).setNumberFormat('@');
          if (Object.prototype.hasOwnProperty.call(body, 'deferred_billing_cycle')) {
            recordsSheet.getRange(rowNum, recMap.deferred_billing_cycle + 1).setNumberFormat('@');
          }
          recordsSheet.getRange(rowNum, 1, 1, rowWidth).setValues([updatedRow]);

          // 若編輯分期紀錄並勾選平分剩餘期數，僅重算同 installment_group_id 的剩餘未到期期數（date > 原消費日）
          let redistributedCount = 0;
          if (parseBoolCell_(body.redistribute_remaining) && existingInstGroup) {
            const remTotal = Number(body.remaining_total);
            if (!isFinite(remTotal) || remTotal < 0) {
              return jsonResponse_({ ok: false, action: 'update', error: 'remaining_total 格式不正確' });
            }
            const refDate = origDate || date;
            const remainingRows = [];
            for (let j = 1; j < values.length; j++) {
              if (j === i) continue;
              const grpId = String(values[j][recMap.installment_group_id] || '').trim();
              if (grpId !== existingInstGroup) continue;
              const itemDate = formatDateCell_(values[j][recMap.date]);
              if (itemDate && refDate && itemDate > refDate) {
                remainingRows.push({ idx: j, date: itemDate });
              }
            }
            remainingRows.sort(function (a, b) {
              const cmp = a.date.localeCompare(b.date);
              return cmp !== 0 ? cmp : (a.idx - b.idx);
            });
            const remN = remainingRows.length;
            if (remN > 0) {
              const baseAmt = Math.floor(remTotal / remN);
              const remainder = round2_(remTotal - baseAmt * remN);
              const amountCol = values.slice(1).map(function (r) { return [r[recMap.amount]]; });
              amountCol[i - 1] = [amount];
              for (let k = 0; k < remN; k++) {
                const newAmt = (k === 0) ? round2_(baseAmt + remainder) : baseAmt;
                amountCol[remainingRows[k].idx - 1] = [newAmt];
              }
              recordsSheet.getRange(2, recMap.amount + 1, amountCol.length, 1).setValues(amountCol);
              redistributedCount = remN;
            }
          }

          return jsonResponse_({
            ok: true,
            action: 'update',
            id: targetId,
            redistributed_count: redistributedCount
          });
        }
      }

      return jsonResponse_({ ok: false, action: 'update', error: '找不到對應的紀錄 id: ' + targetId });
    }

    // =====================================================
    // 4. action === "delete"（單筆或整組分期刪除）
    // =====================================================
    if (action === 'delete') {
      const targetId = String(body.id || '').trim();
      const deleteGroup = Boolean(body.delete_group);

      if (!targetId) {
        return jsonResponse_({ ok: false, action: 'delete', error: '缺少紀錄 id' });
      }

      const values = recordsSheet.getDataRange().getValues();
      if (values.length < 2) {
        return jsonResponse_({ ok: false, action: 'delete', error: '找不到對應紀錄' });
      }

      const recMap = getHeaderMap_(values[0], RECORD_HEADERS);
      let targetRowIndex = -1;
      let targetGroupId = '';

      for (let i = 1; i < values.length; i++) {
        if (String(values[i][recMap.id]).trim() === targetId) {
          targetRowIndex = i;
          targetGroupId = String(values[i][recMap.installment_group_id] || '').trim();
          break;
        }
      }

      if (targetRowIndex === -1) {
        return jsonResponse_({ ok: false, action: 'delete', error: '找不到對應的紀錄 id: ' + targetId });
      }

      let deletedCount = 0;
      if (deleteGroup && targetGroupId) {
        for (let i = values.length - 1; i >= 1; i--) {
          if (String(values[i][recMap.installment_group_id] || '').trim() === targetGroupId) {
            recordsSheet.deleteRow(i + 1);
            deletedCount++;
          }
        }
      } else {
        recordsSheet.deleteRow(targetRowIndex + 1);
        deletedCount = 1;
      }

      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: 'delete', id: targetId, deleted_count: deletedCount });
    }

    // =====================================================
    // 5. action === "saveAccount"（支援各卡獨立 credit_limit、opening_adjustment 與結帳／繳款日）
    // =====================================================
    if (action === 'saveAccount') {
      const accountName = String(body.account_name || '').trim();
      const originalName = String(body.original_account_name || body.original_name || '').trim();
      const type = normalizeAccountType_(body.type);
      const originalType = body.original_type ? normalizeAccountType_(body.original_type) : type;
      const rawOpeningAdj = body.opening_adjustment !== undefined
        ? body.opening_adjustment
        : (type === 'card' ? body.initial_balance : 0);
      const openingAdjustment = type === 'card' ? round2_(Number(rawOpeningAdj) || 0) : 0;
      const initialBalance = type === 'card' ? openingAdjustment : (Number(body.initial_balance) || 0);
      const bankName = String(body.bank_name || '').trim();
      const creditLimit = type === 'card' ? Math.max(Number(body.credit_limit) || 0, 0) : 0;

      const rawStatementDay = body.statement_day;
      const rawPaymentDay = body.payment_day !== undefined ? body.payment_day : body.payment_due_day;
      const statementDay = type === 'card' ? normalizeDayOfMonth_(rawStatementDay) : '';
      const paymentDay = type === 'card' ? normalizeDayOfMonth_(rawPaymentDay) : '';

      if (!accountName) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '請輸入帳戶名稱' });
      }
      if (!isFinite(initialBalance) || !isFinite(openingAdjustment)) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '期初餘額或期初差額調整格式不正確' });
      }
      if (!isFinite(creditLimit) || creditLimit < 0) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '信用額度格式不正確' });
      }
      if (type === 'card' && rawStatementDay !== '' && rawStatementDay !== null && rawStatementDay !== undefined && statementDay === '') {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '結帳日請輸入 1 ～ 31 之間的整數' });
      }
      if (type === 'card' && rawPaymentDay !== '' && rawPaymentDay !== null && rawPaymentDay !== undefined && paymentDay === '') {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '繳款日請輸入 1 ～ 31 之間的整數' });
      }

      const accValues = accountsSheet.getDataRange().getValues();
      const accHeaderRow = accValues[0] || [];
      const accMap = getHeaderMap_(accHeaderRow, ACCOUNT_HEADERS);
      const paymentDayCol = resolveAccountPaymentDayCol_(accHeaderRow, accMap);
      const lookupName = originalName || accountName;

      let existingRowNum = -1;
      let existingSortOrder = '';

      for (let i = 1; i < accValues.length; i++) {
        const curName = String(accValues[i][accMap.account_name] || '').trim();
        const curType = normalizeAccountType_(accValues[i][accMap.type]);

        if (curName === lookupName && curType === originalType) {
          existingRowNum = i + 1;
          existingSortOrder = accValues[i][accMap.sort_order] !== undefined ? accValues[i][accMap.sort_order] : '';
        }
      }

      // 若改名後與同類型其他已存在帳戶重複，阻擋避免衝突
      if (originalName && originalName !== accountName) {
        for (let i = 1; i < accValues.length; i++) {
          const curName = String(accValues[i][accMap.account_name] || '').trim();
          const curType = normalizeAccountType_(accValues[i][accMap.type]);
          if (curName === accountName && curType === type && (i + 1) !== existingRowNum) {
            return jsonResponse_({ ok: false, action: 'saveAccount', error: '已有相同名稱的帳戶：' + accountName });
          }
        }
      }

      const hasSortOrderField = Object.prototype.hasOwnProperty.call(body, 'sort_order')
        && body.sort_order !== '' && body.sort_order !== null && body.sort_order !== undefined
        && isFinite(Number(body.sort_order));
      const finalSortOrder = hasSortOrderField ? Number(body.sort_order) : existingSortOrder;

      // 帳戶層級「計入總資產／統計」與「帳戶註記」：僅在前端有帶欄位時才覆寫（舊版前端不帶則保留原值）
      const hasIncludeField = Object.prototype.hasOwnProperty.call(body, 'include_in_total');
      const hasNoteField = Object.prototype.hasOwnProperty.call(body, 'account_note');
      const finalIncludeInTotal = hasIncludeField ? (parseIncludeInTotal_(body.include_in_total) !== false) : true;
      const finalAccountNote = hasNoteField ? normalizeAccountNote_(body.account_note) : '';

      if (existingRowNum !== -1) {
        const accRowWidth = Math.max(getMaxColWidth_(accMap, ACCOUNT_HEADERS.length), paymentDayCol + 1, accHeaderRow.length);
        const updatedAccRow = (accValues[existingRowNum - 1] || []).slice(0, accRowWidth);
        while (updatedAccRow.length < accRowWidth) updatedAccRow.push('');
        updatedAccRow[accMap.account_name] = accountName;
        updatedAccRow[accMap.type] = type;
        updatedAccRow[accMap.initial_balance] = initialBalance;
        updatedAccRow[accMap.bank_name] = bankName;
        updatedAccRow[accMap.credit_limit] = creditLimit;
        updatedAccRow[accMap.statement_day] = statementDay;
        updatedAccRow[paymentDayCol] = paymentDay;
        updatedAccRow[accMap.opening_adjustment] = openingAdjustment;
        if (hasSortOrderField) {
          updatedAccRow[accMap.sort_order] = finalSortOrder;
        }
        if (hasIncludeField) {
          updatedAccRow[accMap.include_in_total] = finalIncludeInTotal;
        }
        if (hasNoteField) {
          updatedAccRow[accMap.account_note] = finalAccountNote;
        }
        accountsSheet.getRange(existingRowNum, 1, 1, accRowWidth).setValues([updatedAccRow]);

        // 若帳戶更名，批次於記憶體更新 Records 中的 account 與 transfer_to 後一次寫回
        if (originalName && originalName !== accountName) {
          const recValues = recordsSheet.getDataRange().getValues();
          if (recValues.length >= 2) {
            const recMap = getHeaderMap_(recValues[0], RECORD_HEADERS);
            let acctChanged = false;
            let transferToChanged = false;
            const acctCol = [];
            const transferToCol = [];
            for (let i = 1; i < recValues.length; i++) {
              const curAcct = recValues[i][recMap.account];
              const curTo = recValues[i][recMap.transfer_to];
              if (String(curAcct || '').trim() === originalName) {
                acctCol.push([accountName]);
                acctChanged = true;
              } else {
                acctCol.push([curAcct]);
              }
              if (String(curTo || '').trim() === originalName) {
                transferToCol.push([accountName]);
                transferToChanged = true;
              } else {
                transferToCol.push([curTo]);
              }
            }
            if (acctChanged) {
              recordsSheet.getRange(2, recMap.account + 1, acctCol.length, 1).setValues(acctCol);
            }
            if (transferToChanged) {
              recordsSheet.getRange(2, recMap.transfer_to + 1, transferToCol.length, 1).setValues(transferToCol);
            }
          }
        }
      } else {
        const accRowWidth = Math.max(getMaxColWidth_(accMap, ACCOUNT_HEADERS.length), paymentDayCol + 1, accHeaderRow.length);
        const newRow = new Array(accRowWidth).fill('');
        newRow[accMap.account_name] = accountName;
        newRow[accMap.type] = type;
        newRow[accMap.initial_balance] = initialBalance;
        newRow[accMap.bank_name] = bankName;
        newRow[accMap.credit_limit] = creditLimit;
        newRow[accMap.statement_day] = statementDay;
        newRow[paymentDayCol] = paymentDay;
        newRow[accMap.opening_adjustment] = openingAdjustment;
        newRow[accMap.sort_order] = finalSortOrder;
        newRow[accMap.include_in_total] = finalIncludeInTotal;
        newRow[accMap.account_note] = finalAccountNote;
        accountsSheet.appendRow(newRow);
      }

      return jsonResponse_({
        ok: true,
        action: 'saveAccount',
        account_name: accountName,
        type: type,
        initial_balance: initialBalance,
        opening_adjustment: openingAdjustment,
        bank_name: bankName,
        credit_limit: creditLimit,
        statement_day: statementDay,
        payment_day: paymentDay,
        payment_due_day: paymentDay,
        sort_order: finalSortOrder === '' ? null : Number(finalSortOrder),
        include_in_total: hasIncludeField ? finalIncludeInTotal : undefined,
        account_note: hasNoteField ? finalAccountNote : undefined
      });
    }

    // =====================================================
    // 6. action === "saveReconcileState"（跨裝置儲存對帳實際金額與已繳費狀態）
    // =====================================================
    if (action === 'saveReconcileState') {
      const accountType = body.account_type ? normalizeAccountType_(body.account_type) : '';
      const accountName = String(body.account_name || '').trim();
      const accountId = String(body.account_id || '').trim() ||
        (accountType && accountName ? (accountType + '::' + accountName) : accountName);
      const periodKey = String(body.period_key || '').trim();

      if (!accountId || !periodKey) {
        return jsonResponse_({
          ok: false,
          action: 'saveReconcileState',
          error: '缺少 account_id 或 period_key'
        });
      }

      const stateKey = String(body.state_key || '').trim() || (accountId + '::' + periodKey);
      const nowIso = new Date().toISOString();

      const hasActualField = Object.prototype.hasOwnProperty.call(body, 'actual_amount');
      const hasPaidFlagField = Object.prototype.hasOwnProperty.call(body, 'paid_flag');
      const hasPaidAtField = Object.prototype.hasOwnProperty.call(body, 'paid_at');
      const hasPaidAmtField = Object.prototype.hasOwnProperty.call(body, 'paid_amount');
      const hasPaymentTxIdField = Object.prototype.hasOwnProperty.call(body, 'payment_tx_id');
      const hasPaidFromField = Object.prototype.hasOwnProperty.call(body, 'paid_from_account');
      const hasClearedAtField = Object.prototype.hasOwnProperty.call(body, 'cleared_at');

      let nextActual = '';
      if (hasActualField) {
        const rawActual = body.actual_amount;
        if (rawActual === '' || rawActual === null || rawActual === undefined) {
          nextActual = '';
        } else {
          const numActual = Number(rawActual);
          if (!isFinite(numActual)) {
            return jsonResponse_({
              ok: false,
              action: 'saveReconcileState',
              error: 'actual_amount 格式不正確'
            });
          }
          nextActual = String(round2_(numActual));
        }
      }

      const values = reconcileStateSheet.getDataRange().getValues();
      const map = getHeaderMap_(values[0] || [], RECONCILE_STATE_HEADERS);
      const rowWidth = getMaxColWidth_(map, RECONCILE_STATE_HEADERS.length);

      let foundRowIdx = -1;
      for (let i = 1; i < values.length; i++) {
        const rowKey = String(values[i][map.state_key] || '').trim();
        const rowAcctId = String(values[i][map.account_id] || '').trim();
        const rowPeriod = String(values[i][map.period_key] || '').trim();
        if (rowKey === stateKey || (rowAcctId === accountId && rowPeriod === periodKey)) {
          foundRowIdx = i;
          break;
        }
      }

      const existingRow = foundRowIdx !== -1 ? values[foundRowIdx] : null;
      const finalActual = hasActualField
        ? nextActual
        : (existingRow && existingRow[map.actual_amount] !== '' && existingRow[map.actual_amount] !== null && existingRow[map.actual_amount] !== undefined
          ? String(existingRow[map.actual_amount]).trim()
          : '');

      const finalPaidFlag = hasPaidFlagField
        ? parseBoolCell_(body.paid_flag)
        : (existingRow ? parseBoolCell_(existingRow[map.paid_flag]) : false);

      let finalPaidAt = existingRow ? formatDateCell_(existingRow[map.paid_at]) : '';
      if (hasPaidAtField) {
        finalPaidAt = body.paid_at ? formatDateCell_(body.paid_at) : '';
      } else if (hasPaidFlagField && !finalPaidFlag) {
        finalPaidAt = '';
      }

      let finalPaidAmount = (existingRow && existingRow[map.paid_amount] !== '' && existingRow[map.paid_amount] !== null && !isNaN(Number(existingRow[map.paid_amount])))
        ? round2_(Number(existingRow[map.paid_amount]))
        : '';
      if (hasPaidAmtField) {
        finalPaidAmount = (body.paid_amount === '' || body.paid_amount === null || body.paid_amount === undefined)
          ? ''
          : (isFinite(Number(body.paid_amount)) ? round2_(Number(body.paid_amount)) : '');
      } else if (hasPaidFlagField && !finalPaidFlag) {
        finalPaidAmount = '';
      }

      let finalPaymentTxId = existingRow ? String(existingRow[map.payment_tx_id] || '').trim() : '';
      if (hasPaymentTxIdField) {
        finalPaymentTxId = String(body.payment_tx_id || '').trim();
      } else if (hasPaidFlagField && !finalPaidFlag) {
        finalPaymentTxId = '';
      }

      let finalPaidFrom = existingRow ? String(existingRow[map.paid_from_account] || '').trim() : '';
      if (hasPaidFromField) {
        finalPaidFrom = String(body.paid_from_account || '').trim();
      } else if (hasPaidFlagField && !finalPaidFlag) {
        finalPaidFrom = '';
      }

      let finalClearedAt = existingRow
        ? (existingRow[map.cleared_at] instanceof Date ? existingRow[map.cleared_at].toISOString() : String(existingRow[map.cleared_at] || '').trim())
        : '';
      if (hasClearedAtField) {
        finalClearedAt = String(body.cleared_at || '').trim();
      } else if (hasPaidFlagField) {
        finalClearedAt = finalPaidFlag ? '' : nowIso;
      }

      const rowData = new Array(rowWidth).fill('');
      rowData[map.state_key] = stateKey;
      rowData[map.account_id] = accountId;
      rowData[map.account_type] = accountType || (existingRow ? String(existingRow[map.account_type] || '').trim() : '');
      rowData[map.account_name] = accountName || (existingRow ? String(existingRow[map.account_name] || '').trim() : '');
      rowData[map.period_key] = periodKey;
      rowData[map.actual_amount] = finalActual;
      rowData[map.paid_flag] = finalPaidFlag;
      rowData[map.paid_at] = finalPaidAt;
      rowData[map.paid_amount] = finalPaidAmount;
      rowData[map.payment_tx_id] = finalPaymentTxId;
      rowData[map.paid_from_account] = finalPaidFrom;
      rowData[map.cleared_at] = finalClearedAt;
      rowData[map.updated_at] = nowIso;

      const targetRowNum = foundRowIdx !== -1 ? (foundRowIdx + 1) : (reconcileStateSheet.getLastRow() + 1);
      reconcileStateSheet.getRange(targetRowNum, map.state_key + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.period_key + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.actual_amount + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.paid_at + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.payment_tx_id + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, 1, 1, rowWidth).setValues([rowData]);
      SpreadsheetApp.flush();

      return jsonResponse_({
        ok: true,
        action: 'saveReconcileState',
        state: {
          state_key: stateKey,
          account_id: accountId,
          account_type: rowData[map.account_type],
          account_name: rowData[map.account_name],
          period_key: periodKey,
          actual_amount: finalActual,
          paid_flag: finalPaidFlag,
          paid_at: finalPaidAt,
          paid_amount: finalPaidAmount,
          payment_tx_id: finalPaymentTxId,
          paid_from_account: finalPaidFrom,
          cleared_at: finalClearedAt,
          updated_at: nowIso
        }
      });
    }

    // =====================================================
    // 7. action === "unmarkReconcilePaid"（取消已繳費標記，並依 payment_tx_id 精準刪帳）
    // =====================================================
    if (action === 'unmarkReconcilePaid') {
      const accountType = body.account_type ? normalizeAccountType_(body.account_type) : '';
      const accountName = String(body.account_name || '').trim();
      const accountId = String(body.account_id || '').trim() ||
        (accountType && accountName ? (accountType + '::' + accountName) : accountName);
      const periodKey = String(body.period_key || '').trim();

      if (!accountId || !periodKey) {
        return jsonResponse_({
          ok: false,
          action: 'unmarkReconcilePaid',
          error: '缺少 account_id 或 period_key'
        });
      }

      const stateKey = String(body.state_key || '').trim() || (accountId + '::' + periodKey);
      const nowIso = new Date().toISOString();

      const stateValues = reconcileStateSheet.getDataRange().getValues();
      const map = getHeaderMap_(stateValues[0] || [], RECONCILE_STATE_HEADERS);
      const rowWidth = getMaxColWidth_(map, RECONCILE_STATE_HEADERS.length);

      let foundRowIdx = -1;
      for (let i = 1; i < stateValues.length; i++) {
        const rowKey = String(stateValues[i][map.state_key] || '').trim();
        const rowAcctId = String(stateValues[i][map.account_id] || '').trim();
        const rowPeriod = String(stateValues[i][map.period_key] || '').trim();
        if (rowKey === stateKey || (rowAcctId === accountId && rowPeriod === periodKey)) {
          foundRowIdx = i;
          break;
        }
      }

      const existingRow = foundRowIdx !== -1 ? stateValues[foundRowIdx] : null;
      const targetTxId = String(body.payment_tx_id || '').trim() ||
        (existingRow ? String(existingRow[map.payment_tx_id] || '').trim() : '');

      // 嚴格只依 payment_tx_id 精準比對 Records.id 刪除，絕不使用金額／日期／卡號模糊比對
      let deletedTx = false;
      let alreadyDeleted = false;

      if (targetTxId) {
        const recValues = recordsSheet.getDataRange().getValues();
        if (recValues.length >= 2) {
          const recMap = getHeaderMap_(recValues[0], RECORD_HEADERS);
          for (let i = 1; i < recValues.length; i++) {
            if (String(recValues[i][recMap.id] || '').trim() === targetTxId) {
              recordsSheet.deleteRow(i + 1);
              deletedTx = true;
              break;
            }
          }
        }
        if (!deletedTx) {
          alreadyDeleted = true;
        }
      } else {
        alreadyDeleted = true;
      }

      const keptActual = (existingRow && existingRow[map.actual_amount] !== '' && existingRow[map.actual_amount] !== null && existingRow[map.actual_amount] !== undefined)
        ? String(existingRow[map.actual_amount]).trim()
        : '';

      const rowData = new Array(rowWidth).fill('');
      rowData[map.state_key] = stateKey;
      rowData[map.account_id] = accountId;
      rowData[map.account_type] = accountType || (existingRow ? String(existingRow[map.account_type] || '').trim() : '');
      rowData[map.account_name] = accountName || (existingRow ? String(existingRow[map.account_name] || '').trim() : '');
      rowData[map.period_key] = periodKey;
      rowData[map.actual_amount] = keptActual;
      rowData[map.paid_flag] = false;
      rowData[map.paid_at] = '';
      rowData[map.paid_amount] = '';
      rowData[map.payment_tx_id] = '';
      rowData[map.paid_from_account] = '';
      rowData[map.cleared_at] = nowIso;
      rowData[map.updated_at] = nowIso;

      const targetRowNum = foundRowIdx !== -1 ? (foundRowIdx + 1) : (reconcileStateSheet.getLastRow() + 1);
      reconcileStateSheet.getRange(targetRowNum, map.state_key + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.period_key + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.actual_amount + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.paid_at + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, map.payment_tx_id + 1).setNumberFormat('@');
      reconcileStateSheet.getRange(targetRowNum, 1, 1, rowWidth).setValues([rowData]);
      SpreadsheetApp.flush();

      return jsonResponse_({
        ok: true,
        action: 'unmarkReconcilePaid',
        deleted_tx: deletedTx,
        already_deleted: alreadyDeleted,
        deleted_tx_id: deletedTx ? targetTxId : '',
        state: {
          state_key: stateKey,
          account_id: accountId,
          account_type: rowData[map.account_type],
          account_name: rowData[map.account_name],
          period_key: periodKey,
          actual_amount: keptActual,
          paid_flag: false,
          paid_at: '',
          paid_amount: '',
          payment_tx_id: '',
          paid_from_account: '',
          cleared_at: nowIso,
          updated_at: nowIso
        }
      });
    }

    // =====================================================
    // 8. action === "saveRule"（新增／編輯／啟停週期性支付規則）
    // =====================================================
    if (action === 'saveRule') {
      const incomingId = String(body.rule_id || body.id || '').trim();
      const rawEnabled = body.enabled !== undefined
        ? body.enabled
        : (body.active !== undefined ? body.active : true);
      const enabled = parseBoolCell_(rawEnabled);
      const frequency = normalizeFrequency_(body.frequency || body.freq);
      const interval = Math.max(Math.floor(Number(body.interval) || 1), 1);
      const type = normalizeRecordType_(body.type, 'normal') === 'income' ? 'income' : 'expense';
      const category = String(body.category || '').trim();
      const subcategory = String(body.subcategory || body.sub_category || '').trim();
      const amount = Number(body.amount);
      const paymentMethod = isCardPaymentMethod_(body.payment_method) ? 'card' : 'cash';
      const account = String(body.account || '').trim();
      const installments = normalizeRuleInstallments_(frequency, type, paymentMethod, body.installments);
      const note = String(body.note || '').trim();
      const runFirstNow = parseBoolCell_(body.run_first_now);

      if (!category) {
        return jsonResponse_({ ok: false, action: 'saveRule', error: '請輸入或選擇分類' });
      }
      if (!isFinite(amount) || amount <= 0) {
        return jsonResponse_({ ok: false, action: 'saveRule', error: '請輸入大於 0 的金額' });
      }

      const values = recurringRulesSheet.getDataRange().getValues();
      const headerRow = values[0] || [];
      const map = getHeaderMap_(headerRow, RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);
      const rowWidth = getMaxColWidth_(map, Math.max(headerRow.length, RECURRING_RULE_HEADERS.length));

      let foundRowIdx = -1;
      if (incomingId) {
        for (let i = 1; i < values.length; i++) {
          if (String(values[i][map.rule_id] || '').trim() === incomingId) {
            foundRowIdx = i;
            break;
          }
        }
      }

      const isNew = foundRowIdx === -1;
      const existingRow = isNew ? null : values[foundRowIdx];
      const ruleId = isNew ? (incomingId || ('rule_' + Utilities.getUuid().slice(0, 8))) : incomingId;

      const existingFirstDate = existingRow ? formatDateCell_(existingRow[map.first_run_date]) : '';
      const rawFirstDate = formatDateCell_(body.first_run_date || body.start_date || body.first_date);
      const rawNextDate = formatDateCell_(body.next_date || body.next_run_date);

      const firstRunDate = rawFirstDate || existingFirstDate || rawNextDate;
      let nextDate = rawNextDate || firstRunDate;

      if (!/^\d{4}-\d{2}-\d{2}$/.test(nextDate)) {
        return jsonResponse_({ ok: false, action: 'saveRule', error: '請選擇正確的第一期或下次執行日期' });
      }

      const nowIso = new Date().toISOString();
      const createdAt = existingRow
        ? (existingRow[map.created_at] instanceof Date
          ? existingRow[map.created_at].toISOString()
          : (String(existingRow[map.created_at] || '').trim() || nowIso))
        : nowIso;

      let generatedCount = 0;
      const ruleObjForRun = {
        rule_id: ruleId,
        frequency: frequency,
        interval: interval,
        type: type,
        category: category,
        subcategory: subcategory,
        amount: round2_(amount),
        payment_method: paymentMethod,
        account: account,
        installments: installments,
        note: note
      };

      // 新增規則且啟用、前端帶 run_first_now: true 時，先檢查 Records 去重，未存在才寫入第一期並將 next_date 往後推一個週期
      if (isNew && enabled && runFirstNow && /^\d{4}-\d{2}-\d{2}$/.test(firstRunDate)) {
        const existingRecurringKeys = buildExistingRecurringKeySet_(recordsSheet);
        const dedupKey = getRecurringDedupKey_(ruleObjForRun, firstRunDate);
        if (!dedupKey || !existingRecurringKeys[dedupKey]) {
          const genRes = writeRecurringOccurrenceToRecords_(recordsSheet, ruleObjForRun, firstRunDate);
          generatedCount = genRes.count;
        }
        nextDate = advanceRecurringDate_(firstRunDate, frequency, interval);
      }

      const rowData = new Array(rowWidth).fill('');
      if (existingRow) {
        for (let c = 0; c < Math.min(existingRow.length, rowWidth); c++) {
          rowData[c] = existingRow[c];
        }
      }
      rowData[map.rule_id] = ruleId;
      rowData[map.enabled] = enabled;
      rowData[map.frequency] = frequency;
      rowData[map.interval] = interval;
      rowData[map.first_run_date] = firstRunDate;
      rowData[map.next_date] = nextDate;
      rowData[map.type] = type;
      rowData[map.category] = category;
      rowData[map.subcategory] = subcategory;
      rowData[map.amount] = round2_(amount);
      rowData[map.payment_method] = paymentMethod;
      rowData[map.account] = account;
      rowData[map.installments] = installments;
      rowData[map.note] = note;
      rowData[map.created_at] = createdAt;
      rowData[map.updated_at] = nowIso;

      const targetRowNum = isNew ? (recurringRulesSheet.getLastRow() + 1) : (foundRowIdx + 1);
      recurringRulesSheet.getRange(targetRowNum, map.rule_id + 1).setNumberFormat('@');
      recurringRulesSheet.getRange(targetRowNum, map.first_run_date + 1).setNumberFormat('@');
      recurringRulesSheet.getRange(targetRowNum, map.next_date + 1).setNumberFormat('@');
      recurringRulesSheet.getRange(targetRowNum, 1, 1, rowWidth).setValues([rowData]);
      SpreadsheetApp.flush();

      return jsonResponse_({
        ok: true,
        action: 'saveRule',
        id: ruleId,
        rule_id: ruleId,
        generated_count: generatedCount,
        rule: {
          id: ruleId,
          rule_id: ruleId,
          enabled: enabled,
          active: enabled,
          frequency: frequency,
          interval: interval,
          first_run_date: firstRunDate,
          next_date: nextDate,
          next_run_date: nextDate,
          type: type,
          category: category,
          subcategory: subcategory,
          amount: round2_(amount),
          payment_method: paymentMethod,
          account: account,
          installments: installments,
          note: note,
          created_at: createdAt,
          updated_at: nowIso
        }
      });
    }

    // =====================================================
    // 9. action === "deleteRule"（依 rule_id 刪除週期性支付規則）
    // =====================================================
    if (action === 'deleteRule') {
      const targetRuleId = String(body.rule_id || body.id || '').trim();
      if (!targetRuleId) {
        return jsonResponse_({ ok: false, action: 'deleteRule', error: '缺少 rule_id' });
      }

      const values = recurringRulesSheet.getDataRange().getValues();
      if (values.length < 2) {
        return jsonResponse_({ ok: false, action: 'deleteRule', error: '找不到對應的週期規則 id: ' + targetRuleId });
      }

      const map = getHeaderMap_(values[0] || [], RECURRING_RULE_HEADERS, RECURRING_RULE_HEADER_ALIASES);
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][map.rule_id] || '').trim() === targetRuleId) {
          recurringRulesSheet.deleteRow(i + 1);
          SpreadsheetApp.flush();
          return jsonResponse_({
            ok: true,
            action: 'deleteRule',
            id: targetRuleId,
            rule_id: targetRuleId
          });
        }
      }

      return jsonResponse_({ ok: false, action: 'deleteRule', error: '找不到對應的週期規則 id: ' + targetRuleId });
    }

    // =====================================================
    // 10. action === "reorderAccounts"（依 account_name + type 跨裝置同步排序）
    // =====================================================
    if (action === 'reorderAccounts') {
      const items = Array.isArray(body.items) ? body.items : [];
      if (items.length === 0) {
        return jsonResponse_({ ok: false, action: 'reorderAccounts', error: '缺少排序項目 items' });
      }

      const orderMap = {};
      for (let i = 0; i < items.length; i++) {
        const it = items[i] || {};
        const name = String(it.account_name || '').trim();
        if (!name || !it.type) continue;
        const t = normalizeAccountType_(it.type);
        const ord = isFinite(Number(it.sort_order)) ? Math.floor(Number(it.sort_order)) : i;
        orderMap[t + '::' + name] = ord;
      }

      const accValues = accountsSheet.getDataRange().getValues();
      if (accValues.length < 2) {
        return jsonResponse_({ ok: true, action: 'reorderAccounts', updated_count: 0 });
      }

      const accMap = getHeaderMap_(accValues[0] || [], ACCOUNT_HEADERS);
      let updatedCount = 0;
      const sortColValues = [];

      for (let i = 1; i < accValues.length; i++) {
        const curName = String(accValues[i][accMap.account_name] || '').trim();
        const curType = normalizeAccountType_(accValues[i][accMap.type]);
        const key = curType + '::' + curName;
        if (Object.prototype.hasOwnProperty.call(orderMap, key)) {
          sortColValues.push([orderMap[key]]);
          updatedCount++;
        } else {
          sortColValues.push([accValues[i][accMap.sort_order] !== undefined ? accValues[i][accMap.sort_order] : '']);
        }
      }

      if (updatedCount > 0) {
        accountsSheet.getRange(2, accMap.sort_order + 1, sortColValues.length, 1).setValues(sortColValues);
      }

      return jsonResponse_({
        ok: true,
        action: 'reorderAccounts',
        updated_count: updatedCount
      });
    }

    // =====================================================
    // 11. action === "deleteAccount"（依 account_name + type 精準刪除帳戶）
    // =====================================================
    if (action === 'deleteAccount') {
      const accountName = String(body.account_name || '').trim();
      const rawType = String(body.type || '').trim();
      if (!accountName || !rawType) {
        return jsonResponse_({ ok: false, action: 'deleteAccount', error: '缺少 account_name 或 type' });
      }
      const targetType = normalizeAccountType_(rawType);

      const accValues = accountsSheet.getDataRange().getValues();
      if (accValues.length < 2) {
        return jsonResponse_({ ok: false, action: 'deleteAccount', error: '找不到對應帳戶：' + accountName });
      }

      const accMap = getHeaderMap_(accValues[0] || [], ACCOUNT_HEADERS);
      for (let i = 1; i < accValues.length; i++) {
        const curName = String(accValues[i][accMap.account_name] || '').trim();
        const curType = normalizeAccountType_(accValues[i][accMap.type]);
        if (curName === accountName && curType === targetType) {
          accountsSheet.deleteRow(i + 1);
          SpreadsheetApp.flush();
          return jsonResponse_({
            ok: true,
            action: 'deleteAccount',
            account_name: accountName,
            type: targetType
          });
        }
      }

      return jsonResponse_({
        ok: false,
        action: 'deleteAccount',
        error: '找不到對應帳戶（' + targetType + '）：' + accountName
      });
    }

    // =====================================================
    // 12. action === "reconcile"（批次標記 Records 已對帳／取消對帳）
    // =====================================================
    if (action === 'reconcile') {
      const rawIds = Array.isArray(body.ids) ? body.ids : [];
      const idSet = {};
      let targetCount = 0;
      for (let i = 0; i < rawIds.length; i++) {
        const idStr = String(rawIds[i] || '').trim();
        if (idStr && !idSet[idStr]) {
          idSet[idStr] = true;
          targetCount++;
        }
      }
      if (targetCount === 0) {
        return jsonResponse_({ ok: false, action: 'reconcile', error: '請提供至少一筆欲更新的紀錄 id' });
      }

      const reconciled = parseBoolCell_(body.reconciled);
      const nowIso = reconciled ? new Date().toISOString() : '';
      const periodLabel = reconciled ? String(body.period_label || '').trim() : '';

      const recValues = recordsSheet.getDataRange().getValues();
      if (recValues.length < 2) {
        return jsonResponse_({ ok: false, action: 'reconcile', error: '找不到對應紀錄' });
      }

      const recMap = getHeaderMap_(recValues[0] || [], RECORD_HEADERS);
      let updatedCount = 0;
      const reconciledCol = [];
      const reconciledAtCol = [];
      const periodLabelCol = [];

      for (let i = 1; i < recValues.length; i++) {
        const rowId = String(recValues[i][recMap.id] || '').trim();
        if (idSet[rowId]) {
          reconciledCol.push([reconciled]);
          reconciledAtCol.push([nowIso]);
          periodLabelCol.push([periodLabel]);
          updatedCount++;
        } else {
          reconciledCol.push([recValues[i][recMap.reconciled] !== undefined ? recValues[i][recMap.reconciled] : '']);
          reconciledAtCol.push([recValues[i][recMap.reconciled_at] !== undefined ? recValues[i][recMap.reconciled_at] : '']);
          periodLabelCol.push([recValues[i][recMap.period_label] !== undefined ? recValues[i][recMap.period_label] : '']);
        }
      }

      if (updatedCount > 0) {
        recordsSheet.getRange(2, recMap.reconciled + 1, reconciledCol.length, 1).setValues(reconciledCol);
        recordsSheet.getRange(2, recMap.reconciled_at + 1, reconciledAtCol.length, 1).setNumberFormat('@').setValues(reconciledAtCol);
        recordsSheet.getRange(2, recMap.period_label + 1, periodLabelCol.length, 1).setNumberFormat('@').setValues(periodLabelCol);
      }

      return jsonResponse_({
        ok: true,
        action: 'reconcile',
        reconciled: reconciled,
        period_label: periodLabel,
        updated_count: updatedCount
      });
    }

    return jsonResponse_({ ok: false, action: action, error: '不支援的 action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  } finally {
    if (locked) {
      lock.releaseLock();
    }
  }
}
