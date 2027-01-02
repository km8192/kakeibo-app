/**
 * 家計簿アプリ バックエンド（Google Apps Script）
 *
 * このファイルは、家計簿を保存するGoogleスプレッドシートに「拡張機能 > Apps Script」で
 * スクリプトエディタを開き、その中に貼り付けて使います（コンテナバインド方式）。
 * デプロイ手順は README.md を参照してください。
 */

// ===== シート定義 =====
var SHEETS = {
  TRANSACTIONS: '取引',
  CATEGORIES: 'カテゴリ',
  MEMBERS: 'メンバー',
  PAYMENT_METHODS: '支払い方法',
  FIXED_COSTS: '固定費',
  MONTHLY_BUDGET: '月次予算',
  SETTINGS: '設定'
};

var HEADERS = {};
HEADERS[SHEETS.TRANSACTIONS] = ['ID', '日付', '種別', '誰が', '支払い方法', 'カテゴリ', '金額', 'メモ', '登録日時'];
HEADERS[SHEETS.CATEGORIES] = ['ID', 'カテゴリ名', '種別', 'アイコン', '表示順', '予算上限（月）'];
HEADERS[SHEETS.MEMBERS] = ['ID', 'メンバー名', '表示順'];
HEADERS[SHEETS.PAYMENT_METHODS] = ['ID', '支払い方法名', '表示順'];
HEADERS[SHEETS.FIXED_COSTS] = ['ID', '名称', '誰の', '支払い方法', '紐づけるカテゴリ', '金額（月）', '自動更新', '表示順', '行位置'];
HEADERS[SHEETS.MONTHLY_BUDGET] = ['年月', '金額'];
HEADERS[SHEETS.SETTINGS] = ['締め日'];

var TIMEZONE = 'Asia/Tokyo';

// ===== エントリーポイント =====

function doGet(e) {
  return handleRequest(e.parameter.action, e.parameter);
}

function doPost(e) {
  var body = {};
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    body = {};
  }
  return handleRequest(body.action, body.payload || {});
}

function handleRequest(action, params) {
  _sheetDataCache = {}; // 1リクエストの中で同じシートを何度も読み直さないためのキャッシュ
  ensureSheets();
  var result, lock = null;
  try {
    // 書き込みは1件ずつ順番に行う（読んでから書くまでの間に、別の端末の操作で行がずれるのを防ぐ）。
    // 取り込みと取り込みの取り消しは、それぞれの処理の中でロックする
    if (/^(add|update|delete|reorder|set)/.test(String(action))) {
      lock = LockService.getScriptLock();
      lock.waitLock(30000);
    }
    preloadSheetsBatch();
    switch (action) {
      case 'getInitialData': result = apiGetInitialData(params); break;
      case 'getTransactions': result = apiGetTransactions(params); break;
      case 'addTransaction': result = apiAddTransaction(params); break;
      case 'updateTransaction': result = apiUpdateTransaction(params); break;
      case 'deleteTransaction': result = apiDeleteTransaction(params); break;

      case 'getTransactionKeys': result = apiGetTransactionKeys(params); break;
      case 'importTransactions': result = apiImportTransactions(params); break;
      case 'undoImport': result = apiUndoImport(params); break;

      case 'getMasters': result = apiGetMasters(); break;

      case 'addCategory': result = apiAddCategory(params); break;
      case 'updateCategory': result = apiUpdateCategory(params); break;
      case 'getCategoryUsage': result = apiGetCategoryUsage(params); break;
      case 'deleteCategory': result = apiDeleteCategory(params); break;

      case 'addMember': result = apiAddMember(params); break;
      case 'updateMember': result = apiUpdateMember(params); break;
      case 'deleteMember': result = apiDeleteMember(params); break;
      case 'reorderMembers': result = apiReorderMembers(params); break;

      case 'addPaymentMethod': result = apiAddPaymentMethod(params); break;
      case 'updatePaymentMethod': result = apiUpdatePaymentMethod(params); break;
      case 'deletePaymentMethod': result = apiDeletePaymentMethod(params); break;
      case 'reorderPaymentMethods': result = apiReorderPaymentMethods(params); break;

      case 'getFixedCosts': result = apiGetFixedCosts(params); break;
      case 'addFixedCost': result = apiAddFixedCost(params); break;
      case 'updateFixedCost': result = apiUpdateFixedCost(params); break;
      case 'deleteFixedCost': result = apiDeleteFixedCost(params); break;
      case 'reorderFixedCosts': result = apiReorderFixedCosts(params); break;

      case 'getAverageAmount': result = apiGetAverageAmount(params); break;
      case 'getAverageAmountsForMember': result = apiGetAverageAmountsForMember(params); break;

      case 'getMonthlyBudget': result = apiGetMonthlyBudget(params); break;
      case 'setMonthlyBudget': result = apiSetMonthlyBudget(params); break;
      case 'getWeeklyBreakdown': result = apiGetWeeklyBreakdown(params); break;

      case 'getSettings': result = apiGetSettings(); break;
      case 'updateSettings': result = apiUpdateSettings(params); break;

      case 'getReport': result = apiGetReport(params); break;
      case 'getCategoryYearComparison': result = apiGetCategoryYearComparison(params); break;

      default:
        throw new Error('不明なaction: ' + action);
    }
    return jsonResponse({ ok: true, data: result });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (lock && lock.hasLock()) {
      SpreadsheetApp.flush(); // 次の操作が書き込み前の内容を読まないよう、確定させてから解放する
      lock.releaseLock();
    }
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===== 初期化（シート作成・シード投入） =====

function ensureSheets() {
  // 初期化済みなら、毎回シートの有無を確認する重い処理は丸ごとスキップする
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('sheetsInitialized') === 'true') return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(HEADERS).forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    var isNew = false;
    if (!sheet) {
      sheet = ss.insertSheet(name);
      isNew = true;
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
      sheet.setFrozenRows(1);
      isNew = true;
    }
    if (isNew) {
      seedSheet(name, sheet);
    }
  });

  // 「年月」列がスプレッドシート側で日付型に自動変換されないよう、プレーンテキスト形式に固定する
  ss.getSheetByName(SHEETS.MONTHLY_BUDGET).getRange('A2:A1000').setNumberFormat('@');

  // デフォルトシート「シート1」が残っていれば削除（新規スプレッドシートの初期化時のみ）
  var defaultSheet = ss.getSheetByName('シート1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  props.setProperty('sheetsInitialized', 'true');
}

function seedSheet(name, sheet) {
  if (name === SHEETS.CATEGORIES && sheet.getLastRow() === 1) {
    var expense = [
      ['家賃', '支出', 'ti-home', 1, 80000],
      ['食費', '支出', 'ti-tools-kitchen-2', 2, 30000],
      ['交通費', '支出', 'ti-bus', 3, 5000],
      ['日用品', '支出', 'ti-shopping-cart', 4, 5000],
      ['交際費', '支出', 'ti-users', 5, 5000],
      ['電気代', '支出', 'ti-bolt', 6, ''],
      ['ガス代', '支出', 'ti-flame', 7, ''],
      ['水道代', '支出', 'ti-droplet', 8, ''],
      ['その他', '支出', 'ti-dots', 9, 5000]
    ];
    var income = [
      ['給与', '収入', 'ti-cash', 1, ''],
      ['その他', '収入', 'ti-dots', 2, '']
    ];
    expense.concat(income).forEach(function (row) {
      sheet.appendRow([generateId('c'), row[0], row[1], row[2], row[3], row[4]]);
    });
  }
  if (name === SHEETS.MEMBERS && sheet.getLastRow() === 1) {
    [['パパ', 1], ['ママ', 2]].forEach(function (row) {
      sheet.appendRow([generateId('m'), row[0], row[1]]);
    });
  }
  if (name === SHEETS.PAYMENT_METHODS && sheet.getLastRow() === 1) {
    [['現金', 1], ['クレジット', 2]].forEach(function (row) {
      sheet.appendRow([generateId('p'), row[0], row[1]]);
    });
  }
  if (name === SHEETS.SETTINGS && sheet.getLastRow() === 1) {
    sheet.appendRow(['']);
  }
}

function generateId(prefix) {
  return prefix + '_' + Utilities.getUuid();
}

// 追加する行のID。画面が付けた番号（requestId）があればそれを使い、通信の再試行で
// 同じ追加が2回届いても、2回目は登録済みだと分かるようにする
function idForAdd(prefix, p) {
  return /^[A-Za-z0-9]{8,40}$/.test(String(p.requestId || '')) ? prefix + '_' + p.requestId : generateId(prefix);
}

function isAlreadyAdded(sheetName, id) {
  return !!findRowById(getSheetData(sheetName).rows, id);
}

// ===== シート読み書き共通ヘルパー =====

// 1回のAPI呼び出しの中で同じシートを何度も読み直すと遅くなるため、リクエスト単位でキャッシュする
// （handleRequestの先頭で毎回空にしているので、リクエストをまたいで古いデータが残ることはない）
var _sheetDataCache = {};

function getSheetData(sheetName) {
  if (_sheetDataCache[sheetName]) return _sheetDataCache[sheetName];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  var values = sheet.getDataRange().getValues();
  var headers = values[0];
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = values[i][j];
    }
    obj.__row = i + 1;
    rows.push(obj);
  }
  var data = { sheet: sheet, headers: headers, rows: rows };
  _sheetDataCache[sheetName] = data;
  return data;
}

// 項目名（ヘッダー）はHEADERS定数で分かっているため、書き込み専用の処理では
// シートの全データを読み込まずにシート参照だけを取得する（履歴が増えても遅くならないように）
function getSheetRef(sheetName) {
  if (_sheetDataCache[sheetName] && _sheetDataCache[sheetName].sheet) return _sheetDataCache[sheetName].sheet;
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
}

// 日付を含まないシートは、Sheets API（拡張サービス）のbatchGetで1回の通信にまとめて読み込む。
// 「取引」シートだけは日付列の型の扱いが変わってしまうリスクがあるため、対象に含めず
// 従来通りSpreadsheetAppで個別に読み込む（getSheetDataのフォールバックに任せる）。
// 拡張サービス「Sheets API」が未有効化の環境でも壊れないよう、失敗時は何もせず
// 通常の個別読み込みにフォールバックする。
var BATCHABLE_SHEETS = [SHEETS.CATEGORIES, SHEETS.MEMBERS, SHEETS.PAYMENT_METHODS, SHEETS.FIXED_COSTS, SHEETS.MONTHLY_BUDGET, SHEETS.SETTINGS];

function preloadSheetsBatch() {
  try {
    var ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
    var res = Sheets.Spreadsheets.Values.batchGet(ssId, {
      ranges: BATCHABLE_SHEETS,
      valueRenderOption: 'UNFORMATTED_VALUE'
    });
    res.valueRanges.forEach(function (vr, idx) {
      var name = BATCHABLE_SHEETS[idx];
      var values = vr.values || [];
      var headers = HEADERS[name];
      var rows = [];
      for (var i = 1; i < values.length; i++) {
        var obj = {};
        for (var j = 0; j < headers.length; j++) {
          obj[headers[j]] = values[i][j] !== undefined ? values[i][j] : '';
        }
        obj.__row = i + 1;
        rows.push(obj);
      }
      _sheetDataCache[name] = { sheet: null, headers: headers, rows: rows };
    });
  } catch (err) {
    // Sheets APIが未有効化などの場合はここで何もしない（各APIが必要な時に個別に読みに行く）
  }
}

function appendRowByHeaders(sheetName, obj) {
  var headers = HEADERS[sheetName];
  var row = headers.map(function (h) {
    return obj[h] !== undefined ? obj[h] : '';
  });
  getSheetRef(sheetName).appendRow(row);
  delete _sheetDataCache[sheetName];
  return row;
}

function updateRowByHeaders(sheetName, rowNumber, obj) {
  var headers = HEADERS[sheetName];
  var row = headers.map(function (h) {
    return obj[h] !== undefined ? obj[h] : '';
  });
  getSheetRef(sheetName).getRange(rowNumber, 1, 1, headers.length).setValues([row]);
  delete _sheetDataCache[sheetName];
}

function deleteRowByRowNumber(sheetName, rowNumber) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheetByName(sheetName).deleteRow(rowNumber);
  delete _sheetDataCache[sheetName];
}

function findRowById(rows, id) {
  for (var i = 0; i < rows.length; i++) {
    if (rows[i]['ID'] === id) return rows[i];
  }
  return null;
}

function formatDate(date) {
  return Utilities.formatDate(new Date(date), TIMEZONE, 'yyyy-MM-dd');
}

function formatDateTime(date) {
  return Utilities.formatDate(new Date(date), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

// ===== 会計月（締め日）ロジック =====

function getClosingDay() {
  var rows = getSheetData(SHEETS.SETTINGS).rows;
  if (rows.length === 0) return 31;
  var d = rows[0]['締め日'];
  d = Number(d);
  if (!d || d < 1 || d > 31) return 31;
  return d;
}

// その年月における「実際の締め日」を返す（例：31日締め設定・2月なら28日/29日になる）
function closingDateOf(year, monthIndex0, closingDay) {
  var lastDay = new Date(year, monthIndex0 + 1, 0).getDate();
  var day = Math.min(closingDay, lastDay);
  return new Date(year, monthIndex0, day, 23, 59, 59, 999);
}

function fmtYm(y, m) {
  return y + '-' + (m < 10 ? '0' + m : String(m));
}

// スプレッドシート側が「年月」列（例："2026-09"）を日付型に自動変換してしまうことがあるため、
// Dateで返ってきた場合でも文字列キーに正規化してから比較する
function normalizeYearMonthKey(value) {
  if (value instanceof Date) {
    return fmtYm(value.getFullYear(), value.getMonth() + 1);
  }
  return String(value);
}

// 指定した日付が属する会計月（年月キー・開始日・終了日）を返す
function getFiscalMonth(dateInput, closingDay) {
  var date = new Date(dateInput);
  date = new Date(date.getFullYear(), date.getMonth(), date.getDate(), 12, 0, 0, 0);

  if (!closingDay || closingDay >= 31) {
    var y0 = date.getFullYear(), m0 = date.getMonth();
    return { key: fmtYm(y0, m0 + 1), startDate: new Date(y0, m0, 1), endDate: new Date(y0, m0 + 1, 0, 23, 59, 59, 999) };
  }

  var y = date.getFullYear(), m = date.getMonth();
  var thisClose = closingDateOf(y, m, closingDay);
  var belongY = y, belongM = m;
  if (date.getTime() > thisClose.getTime()) {
    belongM = m + 1;
    if (belongM > 11) { belongM = 0; belongY = y + 1; }
  }
  return fiscalMonthRangeOf(belongY, belongM, closingDay);
}

function fiscalMonthRangeOf(belongY, belongM, closingDay) {
  var endDate = closingDateOf(belongY, belongM, closingDay);
  var prevM = belongM - 1, prevY = belongY;
  if (prevM < 0) { prevM = 11; prevY = belongY - 1; }
  var prevClose = closingDateOf(prevY, prevM, closingDay);
  var startDate = new Date(prevClose.getFullYear(), prevClose.getMonth(), prevClose.getDate() + 1, 0, 0, 0, 0);
  return { key: fmtYm(belongY, belongM + 1), startDate: startDate, endDate: endDate };
}

// 「2026-09」のような年月キーから、その会計月の開始日・終了日を求める
function fiscalMonthRangeForKey(key, closingDay) {
  var parts = key.split('-');
  var y = Number(parts[0]), m = Number(parts[1]) - 1;
  if (!closingDay || closingDay >= 31) {
    return { key: key, startDate: new Date(y, m, 1), endDate: new Date(y, m + 1, 0, 23, 59, 59, 999) };
  }
  return fiscalMonthRangeOf(y, m, closingDay);
}

function shiftFiscalMonthKey(key, delta) {
  var parts = key.split('-');
  var y = Number(parts[0]), m = Number(parts[1]) - 1;
  m += delta;
  y += Math.floor(m / 12);
  m = ((m % 12) + 12) % 12;
  return fmtYm(y, m + 1);
}

// ===== 初期データ一括取得 =====

function apiGetInitialData(params) {
  var closingDay = getClosingDay();
  var monthKey = params && params.monthKey ? params.monthKey : getFiscalMonth(new Date(), closingDay).key;

  return {
    masters: apiGetMasters(),
    settings: { closingDay: closingDay },
    fixedCosts: apiGetFixedCosts({}),
    monthKey: monthKey,
    transactions: apiGetTransactions({ monthKey: monthKey }),
    monthlyBudget: apiGetMonthlyBudget({ monthKey: monthKey })
  };
}

// ===== 取引 =====

function computeSummaryForMonth(monthKey) {
  var closingDay = getClosingDay();
  var range = fiscalMonthRangeForKey(monthKey, closingDay);
  var txRows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    var d = new Date(r['日付']);
    return d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime();
  });

  var income = 0;
  txRows.forEach(function (r) {
    if (r['種別'] === '収入') income += Number(r['金額']) || 0;
  });

  var fixedCostTotal = 0;
  getSheetData(SHEETS.FIXED_COSTS).rows.forEach(function (r) {
    fixedCostTotal += effectiveFixedCostAmount(r, txRows);
  });

  // 支出＝「固定費に一致しない実際の支出」＋「登録済みの固定費合計」。
  // 家賃などを実際に取引として記録済みでも、その取引は固定費に一致するため
  // variableExpenseの時点で除外され、代わりに固定費側の金額が使われるので二重計上にならない
  var variableExpense = computeVariableExpense(txRows);
  var expense = variableExpense + fixedCostTotal;

  var balance = income - expense;
  var availableBalance = income - fixedCostTotal;

  var budgetAmount = getBudgetAmountForMonth(monthKey) || 0;

  return {
    monthKey: monthKey,
    income: income,
    expense: expense,
    balance: balance,
    fixedCostTotal: fixedCostTotal,
    availableBalance: availableBalance,
    budget: {
      amount: budgetAmount,
      used: variableExpense,
      remaining: budgetAmount - variableExpense,
      usageRate: budgetAmount > 0 ? variableExpense / budgetAmount : 0
    }
  };
}

// 固定費に「紐づくカテゴリ×誰が」の組み合わせに一致する支出は、ざっくり予算の対象から除外する
function computeVariableExpense(txRows) {
  var fixedPairs = getFixedCostPairs();
  var total = 0;
  txRows.forEach(function (r) {
    if (r['種別'] !== '支出') return;
    var pairKey = r['カテゴリ'] + '|' + r['誰が'];
    if (fixedPairs[pairKey]) return;
    total += Number(r['金額']) || 0;
  });
  return total;
}

function getFixedCostPairs() {
  var pairs = {};
  getSheetData(SHEETS.FIXED_COSTS).rows.forEach(function (r) {
    pairs[r['紐づけるカテゴリ'] + '|' + r['誰の']] = true;
  });
  return pairs;
}

// 固定費1件分の「ある会計月における実際の金額」を返す。
// 自動更新ONの項目は、対応するカテゴリ×誰がの支出取引を、締め日までの会計月の範囲内で
// 全件合計する（月に何度記録しても積算されるようにし、上書きにはしない）。
// ただし該当する取引がまだ1件もない月は、固定費シートに登録済みの金額（月）を仮の金額として使う。
// 自動更新OFFの項目は、固定費シートに保存されている金額（月）をそのまま使う。
function effectiveFixedCostAmount(fixedCostRow, monthTxRows) {
  var isAuto = (fixedCostRow['自動更新'] === true || fixedCostRow['自動更新'] === 'TRUE');
  var registeredAmount = Number(fixedCostRow['金額（月）']) || 0;
  if (!isAuto) return registeredAmount;
  var total = 0;
  var hasRecord = false;
  monthTxRows.forEach(function (t) {
    if (t['種別'] === '支出' && t['カテゴリ'] === fixedCostRow['紐づけるカテゴリ'] && t['誰が'] === fixedCostRow['誰の']) {
      hasRecord = true;
      total += Number(t['金額']) || 0;
    }
  });
  return hasRecord ? total : registeredAmount;
}

function apiGetTransactions(params) {
  params = params || {};
  var closingDay = getClosingDay();
  var monthKey = params.monthKey || getFiscalMonth(new Date(), closingDay).key;
  var range = fiscalMonthRangeForKey(monthKey, closingDay);

  var rows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    var d = new Date(r['日付']);
    return d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime();
  });

  if (params.category) rows = rows.filter(function (r) { return r['カテゴリ'] === params.category; });
  if (params.member) rows = rows.filter(function (r) { return r['誰が'] === params.member; });
  if (params.paymentMethod) rows = rows.filter(function (r) { return r['支払い方法'] === params.paymentMethod; });
  if (params.keyword) {
    var kw = String(params.keyword).toLowerCase();
    rows = rows.filter(function (r) {
      return String(r['メモ']).toLowerCase().indexOf(kw) >= 0 || String(r['金額']).indexOf(kw) >= 0;
    });
  }

  rows.sort(function (a, b) {
    var da = new Date(a['日付']).getTime(), db = new Date(b['日付']).getTime();
    if (db !== da) return db - da;
    return new Date(b['登録日時']).getTime() - new Date(a['登録日時']).getTime();
  });

  var list = rows.map(function (r) {
    return {
      id: r['ID'],
      date: formatDate(r['日付']),
      type: r['種別'],
      member: r['誰が'],
      paymentMethod: r['支払い方法'],
      category: r['カテゴリ'],
      amount: Number(r['金額']) || 0,
      memo: memoText(r['メモ'])
    };
  });

  return {
    monthKey: monthKey,
    list: list,
    summary: computeSummaryForMonth(monthKey)
  };
}

function apiAddTransaction(p) {
  var amount = Number(p.amount);
  if (!p.date || !p.type || !p.member || !p.paymentMethod || !p.category || !amount || amount <= 0) {
    throw new Error('入力内容が不足しています');
  }
  var id = idForAdd('t', p);
  var data = getSheetData(SHEETS.TRANSACTIONS);
  if (!findRowById(data.rows, id)) {
    var added = {
      'ID': id,
      '日付': p.date,
      '種別': p.type,
      '誰が': p.member,
      '支払い方法': p.paymentMethod,
      'カテゴリ': p.category,
      '金額': amount,
      'メモ': toSafeText(p.memo),
      '登録日時': formatDateTime(new Date())
    };
    appendRowByHeaders(SHEETS.TRANSACTIONS, added);
    // 追加した分をメモリ上の一覧にも足し、シート全体の読み直しを省く
    data.rows.push(added);
    _sheetDataCache[SHEETS.TRANSACTIONS] = data;
  }

  var closingDay = getClosingDay();
  var monthKey = getFiscalMonth(p.date, closingDay).key;
  // 固定費の自動更新ONの項目は、都度シートを書き換えるのではなく、読み取り時に
  // その会計月の該当取引を積算して表示する（effectiveFixedCostAmount）ため、ここでの処理は不要
  // 画面の再描画に必要な情報をまとめて返し、保存直後にもう一度通信しなくて済むようにする
  return { id: id, transactions: apiGetTransactions({ monthKey: monthKey }) };
}

function apiUpdateTransaction(p) {
  var data = getSheetData(SHEETS.TRANSACTIONS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('取引が見つかりません');
  var amount = Number(p.amount);
  if (!p.date || !p.type || !p.member || !p.paymentMethod || !p.category || !amount || amount <= 0) {
    throw new Error('入力内容が不足しています');
  }
  updateRowByHeaders(SHEETS.TRANSACTIONS, row.__row, {
    'ID': row['ID'],
    '日付': p.date,
    '種別': p.type,
    '誰が': p.member,
    '支払い方法': p.paymentMethod,
    'カテゴリ': p.category,
    '金額': amount,
    'メモ': toSafeText(p.memo),
    '登録日時': row['登録日時']
  });
  var closingDay = getClosingDay();
  var monthKey = getFiscalMonth(p.date, closingDay).key;
  return { transactions: apiGetTransactions({ monthKey: monthKey }) };
}

function apiDeleteTransaction(p) {
  var data = getSheetData(SHEETS.TRANSACTIONS);
  var row = findRowById(data.rows, p.id);
  // すでに無い場合は削除済みとして扱う（通信の再試行で、同じ削除が2回届くことがあるため）
  if (!row) return { transactions: apiGetTransactions({ monthKey: p.monthKey }) };
  var closingDay = getClosingDay();
  var monthKey = getFiscalMonth(row['日付'], closingDay).key;
  deleteRowByRowNumber(SHEETS.TRANSACTIONS, row.__row);
  return { transactions: apiGetTransactions({ monthKey: monthKey }) };
}

// ===== Excel・CSVからの取り込み =====

var IMPORT_MAX_ROWS = 2000;

// 取り込み前の重複チェック用に、指定期間（両端を含む）の取引の要点だけを返す
function apiGetTransactionKeys(p) {
  return getSheetData(SHEETS.TRANSACTIONS).rows.map(function (r) {
    return { date: r['日付'] ? formatDate(r['日付']) : '', type: r['種別'], amount: Number(r['金額']) || 0, memo: memoText(r['メモ']) };
  }).filter(function (x) { return x.date >= p.from && x.date <= p.to; });
}

// 取り込みで作る取引のIDの先頭部分。再送時の二重登録の防止と、まとめて取り消す時の目印に使う
function importIdPrefix(importId) {
  if (!/^[A-Za-z0-9]{8,40}$/.test(String(importId || ''))) throw new Error('取り込み番号が正しくありません');
  return 'ti_' + importId + '_';
}

// スプレッドシートが「=」で始まるメモを数式、「1/2」などを日付に自動変換しないよう、
// 変換されうる文字で始まるメモには先頭に「'」を付けて文字列として書き込む（「'」自体は値に残らない）
function toSafeText(value) {
  var text = String(value || '').replace(/[\r\n\t]+/g, ' ').slice(0, 200);
  return /^[^A-Za-zぁ-んァ-ヶ一-龠]/.test(text) || /^(true|false|[a-z]+[\s\-\/.]*\d)/i.test(text) ? "'" + text : text;
}

// シートのメモを画面用の文字にする。以前に日付へ自動変換されたものは年月日で返し、
// 文字列の目印の「'」が残っている場合は外す
function memoText(value) {
  if (value instanceof Date) return formatDate(value);
  return String(value || '').replace(/^'/, '');
}

// 1件でも不正な行があれば何も書き込まずにエラーにする（一部だけ取り込まれた状態を作らない）
function apiImportTransactions(p) {
  var prefix = importIdPrefix(p.importId);
  var list = p.rows || [];
  if (list.length === 0) throw new Error('取り込む行がありません');
  if (list.length > IMPORT_MAX_ROWS) throw new Error('一度に取り込めるのは' + IMPORT_MAX_ROWS + '件までです');

  var masters = apiGetMasters();
  var categories = {}, members = {}, payments = {};
  masters.categories.forEach(function (c) { categories[c.type + '|' + c.name] = true; });
  masters.members.forEach(function (m) { members[m.name] = true; });
  masters.paymentMethods.forEach(function (m) { payments[m.name] = true; });

  var now = formatDateTime(new Date());
  var values = list.map(function (x, i) {
    var amount = Number(x.amount);
    var ok = /^\d{4}-\d{2}-\d{2}$/.test(x.date) && !isNaN(new Date(x.date).getTime()) &&
      amount > 0 && amount === Math.floor(amount) && amount < 1e12 &&
      categories[x.type + '|' + x.category] && members[x.member] && payments[x.paymentMethod];
    if (!ok) throw new Error((i + 1) + '件目の内容が正しくありません');
    var obj = {
      'ID': prefix + (i + 1), '日付': x.date, '種別': x.type, '誰が': x.member, '支払い方法': x.paymentMethod,
      'カテゴリ': x.category, '金額': amount, 'メモ': toSafeText(x.memo), '登録日時': now
    };
    return HEADERS[SHEETS.TRANSACTIONS].map(function (h) { return obj[h]; });
  });

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 通信の再試行などで同じ取り込みが2回届いても、二重に登録しない
    delete _sheetDataCache[SHEETS.TRANSACTIONS];
    var already = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) { return String(r['ID']).indexOf(prefix) === 0; }).length;
    if (already > 0) return { count: already };
    var sheet = getSheetRef(SHEETS.TRANSACTIONS);
    var start = sheet.getLastRow() + 1;
    var lacking = start + values.length - 1 - sheet.getMaxRows();
    if (lacking > 0) sheet.insertRowsAfter(sheet.getMaxRows(), lacking);
    sheet.getRange(start, 1, values.length, values[0].length).setValues(values);
    SpreadsheetApp.flush();
    delete _sheetDataCache[SHEETS.TRANSACTIONS];
  } finally {
    lock.releaseLock();
  }
  return { count: values.length };
}

// 指定した取り込みで登録した取引だけを、まとめて削除する
function apiUndoImport(p) {
  var prefix = importIdPrefix(p.importId);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    delete _sheetDataCache[SHEETS.TRANSACTIONS];
    var targets = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) { return String(r['ID']).indexOf(prefix) === 0; })
      .map(function (r) { return r.__row; });
    var sheet = getSheetRef(SHEETS.TRANSACTIONS);
    // 行番号がずれないよう下から順に、連続した行はまとめて削除する
    var end = targets.length - 1;
    while (end >= 0) {
      var begin = end;
      while (begin > 0 && targets[begin - 1] === targets[begin] - 1) begin--;
      sheet.deleteRows(targets[begin], end - begin + 1);
      end = begin - 1;
    }
    SpreadsheetApp.flush();
    delete _sheetDataCache[SHEETS.TRANSACTIONS];
    return { count: targets.length };
  } finally {
    lock.releaseLock();
  }
}

// ===== マスタ一括取得 =====

function apiGetMasters() {
  var categories = getSheetData(SHEETS.CATEGORIES).rows
    .map(function (r) {
      return { id: r['ID'], name: r['カテゴリ名'], type: r['種別'], icon: r['アイコン'], order: Number(r['表示順']) || 0, budgetLimit: r['予算上限（月）'] === '' ? null : Number(r['予算上限（月）']) };
    })
    .sort(function (a, b) { return a.order - b.order; });

  var members = getSheetData(SHEETS.MEMBERS).rows
    .map(function (r) { return { id: r['ID'], name: r['メンバー名'], order: Number(r['表示順']) || 0 }; })
    .sort(function (a, b) { return a.order - b.order; });

  var paymentMethods = getSheetData(SHEETS.PAYMENT_METHODS).rows
    .map(function (r) { return { id: r['ID'], name: r['支払い方法名'], order: Number(r['表示順']) || 0 }; })
    .sort(function (a, b) { return a.order - b.order; });

  return { categories: categories, members: members, paymentMethods: paymentMethods };
}

// ===== カテゴリ =====

function nextOrder(sheetName) {
  var rows = getSheetData(sheetName).rows;
  var max = 0;
  rows.forEach(function (r) { max = Math.max(max, Number(r['表示順']) || 0); });
  return max + 1;
}

// 同じ種別に同じ名前のカテゴリがあると記録を区別できなくなるため、重複を防ぐ
function checkCategoryName(rows, id, type, name) {
  var used = rows.some(function (r) { return r['ID'] !== id && r['種別'] === type && String(r['カテゴリ名']) === name; });
  if (used) throw new Error('「' + name + '」はすでにあります。別の名前にしてください');
}

// そのカテゴリを使っている記録と固定費の件数
function apiGetCategoryUsage(p) {
  var row = findRowById(getSheetData(SHEETS.CATEGORIES).rows, p.id);
  if (!row) throw new Error('カテゴリが見つかりません');
  return countCategoryUsage(row['種別'], String(row['カテゴリ名']));
}

function countCategoryUsage(type, name) {
  return {
    transactions: getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) { return r['種別'] === type && String(r['カテゴリ']) === name; }).length,
    fixedCosts: type !== '支出' ? 0 : getSheetData(SHEETS.FIXED_COSTS).rows.filter(function (r) { return String(r['紐づけるカテゴリ']) === name; }).length
  };
}

// 条件に合う行の、指定した列の値だけを書き換える（列全体を1回でまとめて書き込む）
function replaceInColumn(sheetName, header, isTarget, value) {
  var rows = getSheetData(sheetName).rows;
  if (!rows.some(isTarget)) return;
  var values = rows.map(function (r) { return [isTarget(r) ? value : r[header]]; });
  getSheetRef(sheetName).getRange(2, HEADERS[sheetName].indexOf(header) + 1, values.length, 1).setValues(values);
  delete _sheetDataCache[sheetName];
}

function apiAddCategory(p) {
  if (!p.name || !p.type) throw new Error('カテゴリ名・種別は必須です');
  var id = idForAdd('c', p);
  if (isAlreadyAdded(SHEETS.CATEGORIES, id)) return apiGetMasters();
  checkCategoryName(getSheetData(SHEETS.CATEGORIES).rows, id, p.type, String(p.name));
  appendRowByHeaders(SHEETS.CATEGORIES, {
    'ID': id, 'カテゴリ名': p.name, '種別': p.type, 'アイコン': p.icon || 'ti-dots',
    '表示順': nextOrder(SHEETS.CATEGORIES), '予算上限（月）': p.budgetLimit || ''
  });
  return apiGetMasters();
}

function apiUpdateCategory(p) {
  var data = getSheetData(SHEETS.CATEGORIES);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('カテゴリが見つかりません');
  var oldName = String(row['カテゴリ名']), oldType = row['種別'];
  var newName = p.name !== undefined ? String(p.name) : oldName;
  var newType = p.type !== undefined ? p.type : oldType;
  if (!newName) throw new Error('カテゴリ名は必須です');
  if (newName !== oldName || newType !== oldType) checkCategoryName(data.rows, row['ID'], newType, newName);
  if (newName !== oldName) {
    var usage = countCategoryUsage(oldType, oldName);
    if (newType !== oldType && usage.transactions + usage.fixedCosts > 0) {
      throw new Error('使用中のカテゴリは、名前と種別を同時に変更できません');
    }
    // 過去の記録と固定費も新しい名前に揃える（揃えないと固定費とのつながりが切れ、二重に計算される）。
    // カテゴリ自体は最後に変える。途中で失敗しても、もう一度保存すれば残りも揃う
    replaceInColumn(SHEETS.TRANSACTIONS, 'カテゴリ', function (r) { return r['種別'] === oldType && String(r['カテゴリ']) === oldName; }, newName);
    if (oldType === '支出') {
      replaceInColumn(SHEETS.FIXED_COSTS, '紐づけるカテゴリ', function (r) { return String(r['紐づけるカテゴリ']) === oldName; }, newName);
    }
  }
  updateRowByHeaders(SHEETS.CATEGORIES, row.__row, {
    'ID': row['ID'],
    'カテゴリ名': newName,
    '種別': newType,
    'アイコン': p.icon !== undefined ? p.icon : row['アイコン'],
    '表示順': p.order !== undefined ? p.order : row['表示順'],
    '予算上限（月）': p.budgetLimit !== undefined ? (p.budgetLimit || '') : row['予算上限（月）']
  });
  return apiGetMasters();
}

function apiDeleteCategory(p) {
  var data = getSheetData(SHEETS.CATEGORIES);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('カテゴリが見つかりません');
  deleteRowByRowNumber(SHEETS.CATEGORIES, row.__row);
  return apiGetMasters();
}

// ===== メンバー =====

function apiAddMember(p) {
  if (!p.name) throw new Error('メンバー名は必須です');
  var id = idForAdd('m', p);
  if (isAlreadyAdded(SHEETS.MEMBERS, id)) return apiGetMasters();
  appendRowByHeaders(SHEETS.MEMBERS, { 'ID': id, 'メンバー名': p.name, '表示順': nextOrder(SHEETS.MEMBERS) });
  return apiGetMasters();
}

function apiUpdateMember(p) {
  var data = getSheetData(SHEETS.MEMBERS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('メンバーが見つかりません');
  updateRowByHeaders(SHEETS.MEMBERS, row.__row, { 'ID': row['ID'], 'メンバー名': p.name || row['メンバー名'], '表示順': row['表示順'] });
  return apiGetMasters();
}

function apiDeleteMember(p) {
  var data = getSheetData(SHEETS.MEMBERS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('メンバーが見つかりません');
  // 固定費だけが残ると、表に出ないまま計算され続けるため、先に片付けてもらう
  var left = getSheetData(SHEETS.FIXED_COSTS).rows.filter(function (r) { return r['誰の'] === row['メンバー名']; }).length;
  var sameName = data.rows.some(function (r) { return r['ID'] !== row['ID'] && r['メンバー名'] === row['メンバー名']; });
  if (left > 0 && !sameName) throw new Error('固定費が' + left + '件あるため削除できません');
  deleteRowByRowNumber(SHEETS.MEMBERS, row.__row);
  return apiGetMasters();
}

function apiReorderMembers(p) {
  applyOrder(SHEETS.MEMBERS, p.ids);
  return apiGetMasters();
}

// ===== 支払い方法 =====

function apiAddPaymentMethod(p) {
  if (!p.name) throw new Error('支払い方法名は必須です');
  var id = idForAdd('p', p);
  if (isAlreadyAdded(SHEETS.PAYMENT_METHODS, id)) return apiGetMasters();
  appendRowByHeaders(SHEETS.PAYMENT_METHODS, { 'ID': id, '支払い方法名': p.name, '表示順': nextOrder(SHEETS.PAYMENT_METHODS) });
  return apiGetMasters();
}

function apiUpdatePaymentMethod(p) {
  var data = getSheetData(SHEETS.PAYMENT_METHODS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('支払い方法が見つかりません');
  updateRowByHeaders(SHEETS.PAYMENT_METHODS, row.__row, { 'ID': row['ID'], '支払い方法名': p.name || row['支払い方法名'], '表示順': row['表示順'] });
  return apiGetMasters();
}

function apiDeletePaymentMethod(p) {
  var data = getSheetData(SHEETS.PAYMENT_METHODS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('支払い方法が見つかりません');
  deleteRowByRowNumber(SHEETS.PAYMENT_METHODS, row.__row);
  return apiGetMasters();
}

function apiReorderPaymentMethods(p) {
  applyOrder(SHEETS.PAYMENT_METHODS, p.ids);
  return apiGetMasters();
}

function applyOrder(sheetName, ids) {
  var data = getSheetData(sheetName);
  ids.forEach(function (id, index) {
    var row = findRowById(data.rows, id);
    if (row) {
      var obj = Object.assign({}, row);
      obj['表示順'] = index + 1;
      updateRowByHeaders(sheetName, row.__row, obj);
    }
  });
}

// ===== 固定費 =====

// 固定費の各項目を「誰の」列の何行目に表示するかを決める（1始まり。途中の空きはそのまま残す）。
// 行位置が未設定の項目（追加した直後など）や、同じ行に重なった項目は、その列の一番下に続けて置く。
function resolveFixedCostRows(rows) {
  var result = {}, used = {}, lastRow = {}, rest = [];
  var sorted = rows.slice().sort(function (a, b) { return (Number(a['表示順']) || 0) - (Number(b['表示順']) || 0); });
  sorted.forEach(function (r) {
    var member = r['誰の'], pos = Math.floor(Number(r['行位置']) || 0);
    if (pos < 1 || used[member + '|' + pos]) { rest.push(r); return; }
    used[member + '|' + pos] = true;
    result[r['ID']] = pos;
    lastRow[member] = Math.max(lastRow[member] || 0, pos);
  });
  rest.forEach(function (r) {
    lastRow[r['誰の']] = (lastRow[r['誰の']] || 0) + 1;
    result[r['ID']] = lastRow[r['誰の']];
  });
  return result;
}

function apiGetFixedCosts(params) {
  params = params || {};
  var closingDay = getClosingDay();
  var monthKey = getFiscalMonth(new Date(), closingDay).key;
  var range = fiscalMonthRangeForKey(monthKey, closingDay);
  var monthTxRows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    var d = new Date(r['日付']);
    return d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime();
  });

  var rows = getSheetData(SHEETS.FIXED_COSTS).rows;
  var rowPositions = resolveFixedCostRows(rows); // 絞り込み前の全件で決める
  if (params.paymentMethod) {
    rows = rows.filter(function (r) { return r['支払い方法'] === params.paymentMethod; });
  }
  rows = rows.slice().sort(function (a, b) {
    return rowPositions[a['ID']] - rowPositions[b['ID']] || (Number(a['表示順']) || 0) - (Number(b['表示順']) || 0);
  });

  var list = rows.map(function (r) {
    return {
      id: r['ID'], name: r['名称'], member: r['誰の'], paymentMethod: r['支払い方法'],
      category: r['紐づけるカテゴリ'], amount: effectiveFixedCostAmount(r, monthTxRows),
      // 編集画面用。今月の記録の合計ではなく、シートに登録済みの金額をそのまま返す
      registeredAmount: Number(r['金額（月）']) || 0,
      autoUpdate: (r['自動更新'] === true || r['自動更新'] === 'TRUE'), order: Number(r['表示順']) || 0,
      row: rowPositions[r['ID']]
    };
  });

  var subtotalsByMember = {};
  var total = 0;
  list.forEach(function (item) {
    subtotalsByMember[item.member] = (subtotalsByMember[item.member] || 0) + item.amount;
    total += item.amount;
  });

  return { list: list, subtotalsByMember: subtotalsByMember, total: total };
}

function apiAddFixedCost(p) {
  if (!p.name || !p.member || !p.paymentMethod || !p.category) throw new Error('入力内容が不足しています');
  var id = idForAdd('f', p);
  if (isAlreadyAdded(SHEETS.FIXED_COSTS, id)) return apiGetFixedCosts({});
  appendRowByHeaders(SHEETS.FIXED_COSTS, {
    'ID': id, '名称': p.name, '誰の': p.member, '支払い方法': p.paymentMethod,
    '紐づけるカテゴリ': p.category, '金額（月）': Number(p.amount) || 0,
    '自動更新': !!p.autoUpdate, '表示順': nextOrder(SHEETS.FIXED_COSTS)
  });
  return apiGetFixedCosts({});
}

function apiUpdateFixedCost(p) {
  var data = getSheetData(SHEETS.FIXED_COSTS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('固定費が見つかりません');
  if (p.name === '' || p.member === '' || p.paymentMethod === '' || p.category === '') throw new Error('入力内容が不足しています');
  updateRowByHeaders(SHEETS.FIXED_COSTS, row.__row, {
    'ID': row['ID'],
    '名称': p.name !== undefined ? p.name : row['名称'],
    '誰の': p.member !== undefined ? p.member : row['誰の'],
    '支払い方法': p.paymentMethod !== undefined ? p.paymentMethod : row['支払い方法'],
    '紐づけるカテゴリ': p.category !== undefined ? p.category : row['紐づけるカテゴリ'],
    '金額（月）': p.amount !== undefined ? Number(p.amount) || 0 : row['金額（月）'],
    '自動更新': p.autoUpdate !== undefined ? !!p.autoUpdate : row['自動更新'],
    '表示順': row['表示順'],
    // 「誰の」が変わった時は位置を白紙に戻し、移った先の列の一番下に置く
    '行位置': p.member !== undefined && p.member !== row['誰の'] ? '' : row['行位置']
  });
  return apiGetFixedCosts({});
}

function apiDeleteFixedCost(p) {
  var data = getSheetData(SHEETS.FIXED_COSTS);
  var row = findRowById(data.rows, p.id);
  if (!row) throw new Error('固定費が見つかりません');
  deleteRowByRowNumber(SHEETS.FIXED_COSTS, row.__row);
  return apiGetFixedCosts({});
}

// p.positions = [{ id, row }] で、各項目を置く行を保存する。
// p.ids（上から詰めた並び）だけが届いた場合は、以前の画面からの操作とみなして従来通り並べる。
function apiReorderFixedCosts(p) {
  if (p.positions) {
    var rowById = {};
    p.positions.forEach(function (x) { rowById[x.id] = Number(x.row); });
    saveFixedCostRows(function (r) { return rowById[r['ID']] || r['行位置'] || ''; });
  } else {
    applyOrder(SHEETS.FIXED_COSTS, p.ids);
    saveFixedCostRows(function () { return ''; });
  }
  return apiGetFixedCosts({});
}

// 「行位置」列だけを、見出しも含めて1回でまとめて書き込む（列がまだ無いシートでは、ここで作られる）
function saveFixedCostRows(getRow) {
  var col = HEADERS[SHEETS.FIXED_COSTS].indexOf('行位置') + 1;
  var rows = getSheetData(SHEETS.FIXED_COSTS).rows;
  var sheet = getSheetRef(SHEETS.FIXED_COSTS);
  var header = sheet.getRange(1, col).getValue();
  if (header !== '' && header !== '行位置') throw new Error('固定費シートの' + col + '列目が別の用途で使われています');
  var values = [['行位置']].concat(rows.map(function (r) { return [getRow(r)]; }));
  sheet.getRange(1, col, values.length, 1).setValues(values);
  delete _sheetDataCache[SHEETS.FIXED_COSTS];
}

// ===== 過去の平均額 =====

function apiGetAverageAmount(p) {
  var rows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    return r['誰が'] === p.member && r['カテゴリ'] === p.category;
  });
  if (rows.length === 0) return { average: 0, count: 0 };
  var sum = 0;
  rows.forEach(function (r) { sum += Number(r['金額']) || 0; });
  return { average: Math.round(sum / rows.length), count: rows.length };
}

// カテゴリボタンの数だけ通信するとApps Scriptの応答が遅くなるため、
// 誰が×種別を指定して、対象カテゴリすべての平均額を1回の通信でまとめて返す
function apiGetAverageAmountsForMember(p) {
  var rows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    return r['誰が'] === p.member && r['種別'] === (p.type || '支出');
  });
  var sums = {}, counts = {};
  rows.forEach(function (r) {
    var cat = r['カテゴリ'];
    sums[cat] = (sums[cat] || 0) + (Number(r['金額']) || 0);
    counts[cat] = (counts[cat] || 0) + 1;
  });
  var result = {};
  Object.keys(counts).forEach(function (cat) {
    result[cat] = { average: Math.round(sums[cat] / counts[cat]), count: counts[cat] };
  });
  return result;
}

// ===== 今月の予算（ざっくり） =====

// その月に使うざっくり予算を返す。その月に設定がなければ、それより前で一番新しい月の設定を引き継ぐ。
// 一度も設定していない（または最初に設定した月より前の）場合はnull。0円で保存した月からは「予算なし」を引き継ぐ。
// 引き継いだ金額はシートには書き込まない（設定し直した月だけが行として残る）
function getBudgetAmountForMonth(monthKey) {
  var latestKey = '', amount = null;
  getSheetData(SHEETS.MONTHLY_BUDGET).rows.forEach(function (r) {
    var key = normalizeYearMonthKey(r['年月']);
    // 「年月」は"2026-10"の形なので、文字の大小がそのまま月の前後になる
    if (!/^\d{4}-\d{2}$/.test(key) || key > monthKey || key <= latestKey) return;
    latestKey = key;
    amount = Number(r['金額']) || 0;
  });
  return amount;
}

function apiGetMonthlyBudget(p) {
  var monthKey = p.monthKey;
  return { monthKey: monthKey, amount: getBudgetAmountForMonth(monthKey), summary: computeSummaryForMonth(monthKey) };
}

function apiSetMonthlyBudget(p) {
  var data = getSheetData(SHEETS.MONTHLY_BUDGET);
  var row = data.rows.filter(function (r) { return normalizeYearMonthKey(r['年月']) === p.monthKey; })[0];
  var amount = Number(p.amount) || 0;
  if (row) {
    updateRowByHeaders(SHEETS.MONTHLY_BUDGET, row.__row, { '年月': p.monthKey, '金額': amount });
    row['金額'] = amount;
  } else {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.MONTHLY_BUDGET);
    var newRowNumber = sheet.getLastRow() + 1;
    // 「年月」列（例:"2026-10"）はプレーンテキスト形式を明示してから書き込まないと、
    // スプレッドシート側で日付や数値式として自動変換されてしまい、次回以降この月を
    // 検索しても一致しなくなる（＝保存したはずの予算が「未設定」に戻って見える）ため、
    // 書き込む直前に毎回セルの形式をプレーンテキストに固定する
    sheet.getRange(newRowNumber, 1).setNumberFormat('@').setValue(p.monthKey);
    sheet.getRange(newRowNumber, 2).setValue(amount);
    delete _sheetDataCache[SHEETS.MONTHLY_BUDGET];
    data.rows.push({ '年月': p.monthKey, '金額': amount, __row: newRowNumber });
  }
  // 書き込み直後にもう一度シートを読み直さずに済むよう、メモリ上のキャッシュを更新済みの内容で復元する
  // （updateRowByHeaders/appendRowByHeadersが書き込み後にキャッシュを削除するため）
  _sheetDataCache[SHEETS.MONTHLY_BUDGET] = data;
  return { monthKey: p.monthKey, amount: amount, summary: computeSummaryForMonth(p.monthKey) };
}

// ===== 週別内訳 =====

function apiGetWeeklyBreakdown(p) {
  var closingDay = getClosingDay();
  var monthKey = p.monthKey;
  var range = fiscalMonthRangeForKey(monthKey, closingDay);
  var budgetAmount = getBudgetAmountForMonth(monthKey) || 0;

  var totalDays = Math.round((range.endDate - range.startDate) / 86400000) + 1;

  var txRows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    var d = new Date(r['日付']);
    return d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime();
  });
  var fixedPairs = getFixedCostPairs();

  // 日曜始まりの暦週に分割
  var weeks = [];
  var cursor = new Date(range.startDate);
  while (cursor.getTime() <= range.endDate.getTime()) {
    var weekStart = new Date(cursor);
    var weekEndCandidate = new Date(cursor);
    weekEndCandidate.setDate(weekEndCandidate.getDate() + (6 - weekEndCandidate.getDay()));
    var weekEnd = weekEndCandidate.getTime() < range.endDate.getTime() ? weekEndCandidate : new Date(range.endDate);
    weekEnd.setHours(23, 59, 59, 999);
    weeks.push({ start: new Date(weekStart), end: new Date(weekEnd) });
    cursor = new Date(weekEnd);
    cursor.setDate(cursor.getDate() + 1);
    cursor.setHours(0, 0, 0, 0);
  }

  var result = weeks.map(function (w) {
    var daysInWeek = Math.round((w.end - w.start) / 86400000) + 1;
    var weekBudget = totalDays > 0 ? Math.round(budgetAmount * (daysInWeek / totalDays)) : 0;
    var actual = 0;
    txRows.forEach(function (r) {
      if (r['種別'] !== '支出') return;
      var pairKey = r['カテゴリ'] + '|' + r['誰が'];
      if (fixedPairs[pairKey]) return;
      var d = new Date(r['日付']);
      if (d.getTime() >= w.start.getTime() && d.getTime() <= w.end.getTime()) {
        actual += Number(r['金額']) || 0;
      }
    });
    return {
      label: formatDate(w.start) + '〜' + formatDate(w.end),
      startDate: formatDate(w.start),
      endDate: formatDate(w.end),
      budgetAmount: weekBudget,
      actualAmount: actual,
      usageRate: weekBudget > 0 ? actual / weekBudget : 0
    };
  });

  return { monthKey: monthKey, totalBudget: budgetAmount, weeks: result };
}

// ===== 設定（締め日） =====

function apiGetSettings() {
  return { closingDay: getClosingDay() === 31 ? null : getClosingDay() };
}

function apiUpdateSettings(p) {
  var data = getSheetData(SHEETS.SETTINGS);
  var closingDay = p.closingDay === null || p.closingDay === undefined || p.closingDay === '' ? '' : Number(p.closingDay);
  if (data.rows.length > 0) {
    updateRowByHeaders(SHEETS.SETTINGS, data.rows[0].__row, { '締め日': closingDay });
  } else {
    appendRowByHeaders(SHEETS.SETTINGS, { '締め日': closingDay });
  }
  return apiGetSettings();
}

// ===== 集計・グラフ =====

function apiGetReport(p) {
  var closingDay = getClosingDay();
  var monthKey = p.monthKey || getFiscalMonth(new Date(), closingDay).key;
  var prevMonthKey = shiftFiscalMonthKey(monthKey, -1);

  var current = computeSummaryForMonth(monthKey);
  var prev = computeSummaryForMonth(prevMonthKey);

  function pctChange(cur, prevVal) {
    if (!prevVal) return null;
    return (cur - prevVal) / Math.abs(prevVal); // 前月が赤字でも、良くなればプラスになるようにする
  }

  var range = fiscalMonthRangeForKey(monthKey, closingDay);
  var allExpenseRows = getSheetData(SHEETS.TRANSACTIONS).rows.filter(function (r) {
    var d = new Date(r['日付']);
    return d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime() && r['種別'] === '支出';
  });

  // カテゴリ別／誰が別／支払い方法別の内訳は、固定費に一致する取引を除外したうえで
  // 固定費側の登録金額を合算する（支出の合計とグラフの内訳の合計が一致するように）
  var fixedPairs = getFixedCostPairs();
  var variableRows = allExpenseRows.filter(function (r) {
    return !fixedPairs[r['カテゴリ'] + '|' + r['誰が']];
  });
  var fixedCosts = getSheetData(SHEETS.FIXED_COSTS).rows;
  // 自動更新ONの項目は、この会計月（monthKey）の範囲で実際に記録された取引を積算した金額にする
  var fixedCostAmounts = fixedCosts.map(function (r) { return effectiveFixedCostAmount(r, allExpenseRows); });

  function groupBy(txKey, fcKey) {
    var map = {};
    variableRows.forEach(function (r) {
      var k = r[txKey];
      map[k] = (map[k] || 0) + (Number(r['金額']) || 0);
    });
    fixedCosts.forEach(function (r, i) {
      var k = r[fcKey];
      map[k] = (map[k] || 0) + fixedCostAmounts[i];
    });
    return Object.keys(map).map(function (k) { return { label: k, amount: map[k] }; })
      .filter(function (x) { return x.amount !== 0; })
      .sort(function (a, b) { return b.amount - a.amount; });
  }

  var dailyMap = {};
  // 日別の推移は特定の日付を持たない固定費を含められないため、実際に記録した取引のみで作る
  allExpenseRows.forEach(function (r) {
    var d = formatDate(r['日付']);
    dailyMap[d] = (dailyMap[d] || 0) + (Number(r['金額']) || 0);
  });
  var dailyTrend = [];
  var cursor = new Date(range.startDate);
  while (cursor.getTime() <= range.endDate.getTime()) {
    var key = formatDate(cursor);
    dailyTrend.push({ date: key, amount: dailyMap[key] || 0 });
    cursor.setDate(cursor.getDate() + 1);
  }

  return {
    monthKey: monthKey,
    prevMonthKey: prevMonthKey,
    income: current.income,
    expense: current.expense,
    balance: current.balance,
    incomeChangeRate: pctChange(current.income, prev.income),
    expenseChangeRate: pctChange(current.expense, prev.expense),
    balanceChangeRate: pctChange(current.balance, prev.balance),
    byCategory: groupBy('カテゴリ', '紐づけるカテゴリ'),
    byMember: groupBy('誰が', '誰の'),
    byPaymentMethod: groupBy('支払い方法', '支払い方法'),
    dailyTrend: dailyTrend
  };
}

// ===== カテゴリ別の前年比較（光熱費など季節変動のあるカテゴリ向け） =====

function sumCategoryForMonth(category, monthKey, closingDay) {
  var range = fiscalMonthRangeForKey(monthKey, closingDay);
  var total = 0;
  getSheetData(SHEETS.TRANSACTIONS).rows.forEach(function (r) {
    if (r['カテゴリ'] !== category || r['種別'] !== '支出') return;
    var d = new Date(r['日付']);
    if (d.getTime() >= range.startDate.getTime() && d.getTime() <= range.endDate.getTime()) {
      total += Number(r['金額']) || 0;
    }
  });
  return total;
}

function apiGetCategoryYearComparison(p) {
  var closingDay = getClosingDay();
  var baseKey = p.monthKey || getFiscalMonth(new Date(), closingDay).key;
  var baseYear = Number(baseKey.split('-')[0]);
  var months = [];
  for (var m = 1; m <= 12; m++) {
    months.push({
      month: m,
      current: sumCategoryForMonth(p.category, fmtYm(baseYear, m), closingDay),
      previous: sumCategoryForMonth(p.category, fmtYm(baseYear - 1, m), closingDay)
    });
  }
  return { category: p.category, year: baseYear, prevYear: baseYear - 1, months: months };
}
