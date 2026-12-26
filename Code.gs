/**
 * 輕記帳 Expense PWA — Google Apps Script 後端 (Code.gs)
 *
 * 試算表結構（首次執行會自動建立或補齊缺少的欄位標題，不影響既有資料）：
 * 1. Records (13 欄)：
 *    id, date, type, category, amount, note, created_at,
 *    payment_method, account, installment_group_id, installment_info,
 *    tx_kind, transfer_to
 * 2. Accounts (5 欄)：
 *    account_name, type (bank / cash / card), initial_balance,
 *    bank_name, credit_limit
 *
 * 使用方式：
 * 1. 修改下方 API_TOKEN（或在「專案設定 → 指令碼屬性」新增 API_TOKEN）。
 * 2. 若為獨立指令碼（非從試算表內建立），請填入 SPREADSHEET_ID。
 * 3. 點選「部署 → 管理部署作業 → 編輯 → 版本選建立新版本 → 部署」。
 */

const API_TOKEN = 'CHANGE_ME_TO_YOUR_TOKEN';
const SPREADSHEET_ID = ''; // 綁定試算表可留空；獨立指令碼請填試算表 ID
const RECORDS_SHEET_NAME = 'Records';
const ACCOUNTS_SHEET_NAME = 'Accounts';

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
  'transfer_to'
];

const ACCOUNT_HEADERS = [
  'account_name',
  'type',
  'initial_balance',
  'bank_name',
  'credit_limit'
];

function getExpectedToken_() {
  const propToken = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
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

function ensureSheetHeaders_(sheet, expectedHeaders) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return;
  }
  const existing = sheet.getRange(1, 1, 1, expectedHeaders.length).getValues()[0];
  let changed = false;
  const merged = expectedHeaders.map(function (h, idx) {
    const cur = existing[idx];
    if (cur !== undefined && String(cur).trim() !== '') {
      return cur;
    }
    changed = true;
    return h;
  });
  if (changed) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([merged]);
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
  ensureSheetHeaders_(accountsSheet, ACCOUNT_HEADERS);

  return { recordsSheet: recordsSheet, accountsSheet: accountsSheet };
}

function getHeaderMap_(headerRow, defaultHeaders) {
  const map = {};
  const normalized = headerRow.map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  defaultHeaders.forEach(function (name, idx) {
    const found = normalized.indexOf(name);
    map[name] = found !== -1 ? found : idx;
  });
  return map;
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

/**
 * GET: ?token=...&month=YYYY-MM
 * 回傳：
 * - records: 當月所有紀錄（含支出、收入、轉帳）
 * - accounts: 各帳戶即時餘額（initial_balance + 收入 - 支出 + 轉入 - 轉出）與銀行額度設定
 * - credit_banks: 依 bank_name 分組的信用卡共用額度總覽（共用額度、已用額度、剩餘額度與底下卡片）
 * - installment_groups: 當月明細有引用到的分期群組完整期數資料
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!isValidToken_(params.token)) {
      return jsonResponse_({ ok: false, error: 'Token 驗證失敗' });
    }

    const tz = Session.getScriptTimeZone();
    const requestedMonth = String(params.month || '').trim() ||
      Utilities.formatDate(new Date(), tz, 'yyyy-MM');

    const sheets = ensureSheets_();
    const recordsSheet = sheets.recordsSheet;
    const accountsSheet = sheets.accountsSheet;

    // 1. 先讀取 Accounts（以利識別信用卡帳戶與所屬 bank_name）
    const accValues = accountsSheet.getDataRange().getValues();
    const accMap = getHeaderMap_(accValues[0] || [], ACCOUNT_HEADERS);
    const rawAccounts = [];
    const cardBankByAccount = {}; // { [cardAccountName]: bankName }

    for (let i = 1; i < accValues.length; i++) {
      const row = accValues[i];
      const name = String(row[accMap.account_name] || '').trim();
      if (!name) continue;

      const type = normalizeAccountType_(row[accMap.type]);
      const initialBalance = Number(row[accMap.initial_balance]) || 0;
      const bankName = String(row[accMap.bank_name] || '').trim();
      const creditLimit = Math.max(Number(row[accMap.credit_limit]) || 0, 0);

      rawAccounts.push({
        account_name: name,
        type: type,
        initial_balance: initialBalance,
        bank_name: bankName,
        credit_limit: creditLimit
      });

      if (type === 'card') {
        cardBankByAccount[name] = bankName || name;
      }
    }

    // 2. 掃描全部 Records（跨月累計帳戶餘額、信用卡已用額度、分期群組）
    const recValues = recordsSheet.getDataRange().getValues();
    const recMap = getHeaderMap_(recValues[0] || [], RECORD_HEADERS);

    const monthRecords = [];
    const accountStats = {};       // { [accountName]: { income, expense, transfer_in, transfer_out } }
    const cardUsedByAccount = {};  // { [cardAccountName]: number }
    const allInstGroups = {};      // { [groupId]: [{ id, date, amount, installment_info }] }
    const referencedGroupIds = {};

    function ensureStat_(acctName) {
      if (!accountStats[acctName]) {
        accountStats[acctName] = { income: 0, expense: 0, transfer_in: 0, transfer_out: 0 };
      }
      return accountStats[acctName];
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

      // 累計帳戶收支與互轉
      if (recType === 'transfer') {
        if (account) {
          ensureStat_(account).transfer_out += amount;
        }
        if (transferTo) {
          ensureStat_(transferTo).transfer_in += amount;
        }
      } else if (recType === 'income') {
        if (account) {
          ensureStat_(account).income += amount;
        }
      } else {
        if (account) {
          ensureStat_(account).expense += amount;
        }
        // 信用卡已用額度：payment_method 為 card（或舊值「信用卡」）且 account 屬於信用卡帳戶，依 expense 累計
        if (account && (isCardPaymentMethod_(rawPayMethod) || cardBankByAccount[account])) {
          cardUsedByAccount[account] = (cardUsedByAccount[account] || 0) + amount;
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
          amount: amount,
          note: note,
          created_at: createdAt,
          payment_method: paymentMethod,
          account: account,
          transfer_to: transferTo,
          installment_group_id: instGroupId,
          installment_info: instInfo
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

    // 4. 組裝 Accounts 與信用卡同銀行共用額度總覽
    const bankGroupMap = {}; // { [bankName]: { bank_name, credit_limit, used_credit, cards: [] } }
    const accounts = rawAccounts.map(function (acc) {
      const stats = accountStats[acc.account_name] || {
        income: 0,
        expense: 0,
        transfer_in: 0,
        transfer_out: 0
      };
      const balance = round2_(
        acc.initial_balance + stats.income - stats.expense + stats.transfer_in - stats.transfer_out
      );
      const cardUsed = round2_(cardUsedByAccount[acc.account_name] || 0);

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
        grp.used_credit = round2_(grp.used_credit + cardUsed);
        grp.cards.push({
          account_name: acc.account_name,
          used_credit: cardUsed
        });
      }

      return {
        account_name: acc.account_name,
        type: acc.type,
        initial_balance: acc.initial_balance,
        bank_name: acc.bank_name,
        credit_limit: acc.credit_limit,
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

    return jsonResponse_({
      ok: true,
      month: requestedMonth,
      records: monthRecords,
      accounts: accounts,
      credit_banks: creditBanks,
      installment_groups: installmentGroups
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * POST (text/plain JSON):
 * - action: "add"         新增收入／支出（信用卡分期期數 > 1 自動拆月為 N 筆）
 * - action: "transfer"    銀行／現金帳戶互轉（不計入收支與支出圓餅圖）
 * - action: "update"      編輯單筆紀錄（保留 id、created_at、分期欄位）
 * - action: "delete"      刪除單筆或整組分期紀錄
 * - action: "saveAccount" 新增或更新 Accounts（支援 bank_name 與同銀行共用 credit_limit）
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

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

    // =====================================================
    // 1. action === "add"（收入／支出，含信用卡分期自動拆月）
    // =====================================================
    if (action === 'add') {
      const date = formatDateCell_(body.date);
      const type = normalizeRecordType_(body.type, 'normal');
      const category = String(body.category || '').trim();
      const totalAmount = Number(body.amount);
      const note = String(body.note || '').trim();
      const paymentMethod = normalizePaymentMethod_(body.payment_method);
      const account = String(body.account || '').trim();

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
      const rowWidth = getMaxColWidth_(recMap, RECORD_HEADERS.length);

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

        rowsToWrite.push(row);
        createdIds.push(recId);
      }

      const startRow = recordsSheet.getLastRow() + 1;
      recordsSheet.getRange(startRow, recMap.date + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, recMap.installment_info + 1, rowsToWrite.length, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, 1, rowsToWrite.length, rowWidth).setValues(rowsToWrite);
      SpreadsheetApp.flush();

      return jsonResponse_({
        ok: true,
        action: 'add',
        id: createdIds[0],
        ids: createdIds,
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
      const note = String(body.note || '').trim();

      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !isFinite(amount) || amount <= 0) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '請輸入正確的日期與大於 0 的金額' });
      }
      if (!fromAccount || !toAccount) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '請選擇轉出帳戶與轉入帳戶' });
      }
      if (fromAccount === toAccount) {
        return jsonResponse_({ ok: false, action: 'transfer', error: '轉出帳戶與轉入帳戶不能相同' });
      }

      const nowIso = new Date().toISOString();
      const headerWidth = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
      const recHeaderRow = recordsSheet.getRange(1, 1, 1, headerWidth).getValues()[0];
      const recMap = getHeaderMap_(recHeaderRow, RECORD_HEADERS);
      const rowWidth = getMaxColWidth_(recMap, RECORD_HEADERS.length);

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

      const startRow = recordsSheet.getLastRow() + 1;
      recordsSheet.getRange(startRow, recMap.date + 1, 1, 1).setNumberFormat('@');
      recordsSheet.getRange(startRow, 1, 1, rowWidth).setValues([row]);
      SpreadsheetApp.flush();

      return jsonResponse_({
        ok: true,
        action: 'transfer',
        id: recId,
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
        if (!account || !transferTo || account === transferTo) {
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
          const existingInstGroup = String(values[i][recMap.installment_group_id] || '').trim();
          const finalTxKind = recType === 'transfer'
            ? 'transfer'
            : (existingInstGroup ? 'installment' : 'normal');

          recordsSheet.getRange(rowNum, recMap.date + 1).setNumberFormat('@').setValue(date);
          recordsSheet.getRange(rowNum, recMap.type + 1).setValue(recType);
          recordsSheet.getRange(rowNum, recMap.category + 1).setValue(category);
          recordsSheet.getRange(rowNum, recMap.amount + 1).setValue(amount);
          recordsSheet.getRange(rowNum, recMap.note + 1).setValue(note);
          recordsSheet.getRange(rowNum, recMap.payment_method + 1).setValue(paymentMethod);
          recordsSheet.getRange(rowNum, recMap.account + 1).setValue(account);
          recordsSheet.getRange(rowNum, recMap.tx_kind + 1).setValue(finalTxKind);
          recordsSheet.getRange(rowNum, recMap.transfer_to + 1).setValue(transferTo);
          SpreadsheetApp.flush();

          return jsonResponse_({ ok: true, action: 'update', id: targetId });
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
    // 5. action === "saveAccount"（支援 bank_name 與同銀行共用 credit_limit）
    // =====================================================
    if (action === 'saveAccount') {
      const accountName = String(body.account_name || '').trim();
      const originalName = String(body.original_name || '').trim();
      const type = normalizeAccountType_(body.type);
      const initialBalance = type === 'card' ? 0 : (Number(body.initial_balance) || 0);
      const bankName = String(body.bank_name || '').trim();
      let creditLimit = type === 'card' ? Math.max(Number(body.credit_limit) || 0, 0) : 0;

      if (!accountName) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '請輸入帳戶名稱' });
      }
      if (!isFinite(initialBalance)) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '期初餘額格式不正確' });
      }
      if (!isFinite(creditLimit) || creditLimit < 0) {
        return jsonResponse_({ ok: false, action: 'saveAccount', error: '信用額度格式不正確' });
      }

      const accValues = accountsSheet.getDataRange().getValues();
      const accMap = getHeaderMap_(accValues[0] || [], ACCOUNT_HEADERS);
      const lookupName = originalName || accountName;

      let existingRowNum = -1;
      let existingBankLimit = 0;

      for (let i = 1; i < accValues.length; i++) {
        const curName = String(accValues[i][accMap.account_name] || '').trim();
        const curType = normalizeAccountType_(accValues[i][accMap.type]);
        const curBank = String(accValues[i][accMap.bank_name] || '').trim();
        const curLimit = Math.max(Number(accValues[i][accMap.credit_limit]) || 0, 0);

        if (curName === lookupName) {
          existingRowNum = i + 1;
        }
        if (type === 'card' && bankName && curType === 'card' && curBank === bankName && curLimit > existingBankLimit) {
          existingBankLimit = curLimit;
        }
      }

      // 若新增同銀行第二張卡未填額度，自動沿用該銀行現有共用額度
      if (type === 'card' && bankName && creditLimit === 0 && existingBankLimit > 0) {
        creditLimit = existingBankLimit;
      }

      // 若改名後與其他已存在帳戶重複，阻擋避免衝突
      if (originalName && originalName !== accountName) {
        for (let i = 1; i < accValues.length; i++) {
          const curName = String(accValues[i][accMap.account_name] || '').trim();
          if (curName === accountName && (i + 1) !== existingRowNum) {
            return jsonResponse_({ ok: false, action: 'saveAccount', error: '已有相同名稱的帳戶：' + accountName });
          }
        }
      }

      if (existingRowNum !== -1) {
        accountsSheet.getRange(existingRowNum, accMap.account_name + 1).setValue(accountName);
        accountsSheet.getRange(existingRowNum, accMap.type + 1).setValue(type);
        accountsSheet.getRange(existingRowNum, accMap.initial_balance + 1).setValue(initialBalance);
        accountsSheet.getRange(existingRowNum, accMap.bank_name + 1).setValue(bankName);
        accountsSheet.getRange(existingRowNum, accMap.credit_limit + 1).setValue(creditLimit);

        // 若帳戶更名，同步更新 Records 中的 account 與 transfer_to
        if (originalName && originalName !== accountName) {
          const recValues = recordsSheet.getDataRange().getValues();
          if (recValues.length >= 2) {
            const recMap = getHeaderMap_(recValues[0], RECORD_HEADERS);
            for (let i = 1; i < recValues.length; i++) {
              if (String(recValues[i][recMap.account] || '').trim() === originalName) {
                recordsSheet.getRange(i + 1, recMap.account + 1).setValue(accountName);
              }
              if (String(recValues[i][recMap.transfer_to] || '').trim() === originalName) {
                recordsSheet.getRange(i + 1, recMap.transfer_to + 1).setValue(accountName);
              }
            }
          }
        }
      } else {
        const accRowWidth = getMaxColWidth_(accMap, ACCOUNT_HEADERS.length);
        const newRow = new Array(accRowWidth).fill('');
        newRow[accMap.account_name] = accountName;
        newRow[accMap.type] = type;
        newRow[accMap.initial_balance] = initialBalance;
        newRow[accMap.bank_name] = bankName;
        newRow[accMap.credit_limit] = creditLimit;
        accountsSheet.appendRow(newRow);
      }

      // 同銀行信用卡共用額度同步：若此卡設定了 bank_name 與 credit_limit > 0，同步更新該銀行其他卡片的 credit_limit
      if (type === 'card' && bankName && creditLimit > 0) {
        const latestAccValues = accountsSheet.getDataRange().getValues();
        for (let i = 1; i < latestAccValues.length; i++) {
          const curType = normalizeAccountType_(latestAccValues[i][accMap.type]);
          const curBank = String(latestAccValues[i][accMap.bank_name] || '').trim();
          if (curType === 'card' && curBank === bankName) {
            accountsSheet.getRange(i + 1, accMap.credit_limit + 1).setValue(creditLimit);
          }
        }
      }

      SpreadsheetApp.flush();
      return jsonResponse_({
        ok: true,
        action: 'saveAccount',
        account_name: accountName,
        type: type,
        initial_balance: initialBalance,
        bank_name: bankName,
        credit_limit: creditLimit
      });
    }

    return jsonResponse_({ ok: false, action: action, error: '不支援的 action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}
