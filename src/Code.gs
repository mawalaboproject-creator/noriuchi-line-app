/**
 * ノリ打ちアプリ Web版 + GAS Backend（高速化・ホール連動レート自動入力版）
 */

const SS_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '1p8EXdXEyEz7-1VXo1-WPEDd1iibnWz-15C2Wc2iCo_Y';
const CACHE_TTL_SEC = 600;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ノリ打ちアプリ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getCache() {
  return CacheService.getScriptCache();
}

function getTodayStr() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}

function getNowStr() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}

function getInitialData(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = getTodayStr();
  const bundle = getMasterBundleCached(ss);
  const dailySetting = getDailySettingCached(ss, todayStr);
  const activeSession = getActiveSessionFast(ss, clientId);
  const history = getRecentHistoryFast(ss, 10);

  return {
    todayStr,
    members: bundle.members,
    rates: bundle.rates,
    halls: bundle.halls,
    hallRateMap: bundle.hallRateMap,
    topMachinesByType: bundle.topMachinesByType,
    dailySetting,
    activeSession,
    history
  };
}

function getRecentHistoryWeb(limit) {
  const ss = SpreadsheetApp.openById(SS_ID);
  return getRecentHistoryFast(ss, limit || 15);
}

function saveDailySettingWeb(clientId, val) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = getTodayStr();
  saveDailySetting(ss, todayStr, clientId, val);
  getCache().remove('daily_' + todayStr);
  return {
    todayStr,
    dailySetting: getDailySettingCached(ss, todayStr)
  };
}

function cancelSessionWeb(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  cancelActiveSessionFast(ss, clientId);
  return {
    activeSession: null,
    history: getRecentHistoryFast(ss, 10)
  };
}

/**
 * 稼働開始時の入力データを一括送信して「稼働中（PLAYING）」にする
 */
function startAndSubmitBulkWeb(clientId, payload) {
  if (!payload) throw new Error('入力データが送信されていません。');

  const player = String(payload.player || '').trim();
  const hall = String(payload.hall || '').trim();
  const gameType = String(payload.gameType || '').trim();
  const rate = String(payload.rate || '').trim();
  const machine = String(payload.machine || '').trim();
  const aim = String(payload.aim || '').trim();
  const startCond = String(payload.startCond || '').trim();
  const startBallsRaw = payload.startBalls;

  if (!player) throw new Error('稼働者を選択してください。');
  if (!hall) throw new Error('ホール名を入力または選択してください。');
  if (!gameType) throw new Error('遊技種別を選択してください。');
  if (!rate) throw new Error('レートを選択または入力してください。');
  if (!machine) throw new Error('機種名を入力または選択してください。');
  if (startBallsRaw === '' || startBallsRaw === null || startBallsRaw === undefined || isNaN(Number(startBallsRaw))) {
    throw new Error('開始時の持ち球・持ちメダルを半角数字で入力してください（0も可）。');
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const existing = getActiveSessionFast(ss, clientId);
  const session = existing || createSessionFast(ss, clientId);
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const row = session.rowIndex;
  const nowStr = getNowStr();
  const startBallsNum = Number(startBallsRaw);

  sheet.getRange(row, 3, 1, 11).setValues([[
    '稼働中',
    'PLAYING',
    player,
    hall,
    gameType,
    machine,
    rate,
    aim,
    startCond,
    startBallsNum,
    nowStr
  ]]);

  return {
    status: 'PLAYING',
    activeSession: {
      rowIndex: row,
      sessionId: session.sessionId,
      status: '稼働中',
      step: 'PLAYING',
      player,
      hall,
      gameType,
      machine,
      rate,
      aim,
      startCond,
      startBalls: startBallsNum
    },
    history: getRecentHistoryFast(ss, 10)
  };
}

function searchMachinesWeb(keyword, gameType, limit) {
  const ss = SpreadsheetApp.openById(SS_ID);
  return searchMachinesCached(ss, keyword || '', gameType || '', limit || 15);
}

function submitStepWeb(clientId, inputValue) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = getTodayStr();
  const dailySetting = getDailySettingCached(ss, todayStr);
  const session = getActiveSessionFast(ss, clientId);

  if (!session) {
    throw new Error('アクティブなセッションがありません。「稼働開始（一括入力）」を押してください。');
  }

  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const row = session.rowIndex;
  const step = session.step;
  const text = String(inputValue == null ? '' : inputValue).trim();

  switch (step) {
    case 'PLAYING':
      sheet.getRange(row, 3, 1, 2).setValues([['終了確認中', 'WAIT_HIT_BALLS']]);
      break;

    case 'WAIT_HIT_BALLS':
      if (text === '' || isNaN(Number(text))) {
        throw new Error('当選時の持ち球・持ちメダルを半角数字で入力してください。');
      }
      sheet.getRange(row, 4).setValue('WAIT_CASH_INVEST');
      sheet.getRange(row, 14).setValue(Number(text));
      break;

    case 'WAIT_CASH_INVEST':
      if (text === '' || isNaN(Number(text))) {
        throw new Error('現金投資額（円）を半角数字で入力してください（なければ 0）。');
      }
      sheet.getRange(row, 4).setValue('WAIT_END_BALLS');
      sheet.getRange(row, 15).setValue(Number(text));
      break;

    case 'WAIT_END_BALLS': {
      if (text === '' || isNaN(Number(text))) {
        throw new Error('終了時の持ち球・持ちメダルを半角数字で入力してください。');
      }
      const endStr = getNowStr();
      sheet.getRange(row, 3, 1, 2).setValues([['完了', 'DONE']]);
      sheet.getRange(row, 16, 1, 2).setValues([[Number(text), endStr]]);

      SpreadsheetApp.flush();
      const result = recordToOperationLog(ss, row, dailySetting);
      return {
        status: 'COMPLETED',
        result,
        activeSession: null,
        history: getRecentHistoryFast(ss, 10)
      };
    }

    default:
      throw new Error('不明なステップです: ' + step);
  }

  return {
    status: 'NEXT_STEP',
    activeSession: getActiveSessionFast(ss, clientId),
    history: getRecentHistoryFast(ss, 10)
  };
}

/**
 * 送信履歴（アプリ_稼働中セッションの行）の誤りを訂正・更新する
 */
function updateSessionHistoryWeb(editPayload) {
  if (!editPayload || !editPayload.rowIndex) {
    throw new Error('訂正対象の履歴行が指定されていません。');
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const row = Number(editPayload.rowIndex);
  if (row < 2 || row > sheet.getLastRow()) {
    throw new Error('対象の行が見つかりません。');
  }

  const status = String(editPayload.status || '入力中').trim();
  const player = String(editPayload.player || '').trim();
  const hall = String(editPayload.hall || '').trim();
  const gameType = String(editPayload.gameType || '').trim();
  const machine = String(editPayload.machine || '').trim();
  const rate = String(editPayload.rate || '').trim();
  const aim = String(editPayload.aim || '').trim();
  const startCond = String(editPayload.startCond || '').trim();

  const toNumOrBlank = (v) => (v === '' || v === null || v === undefined ? '' : Number(v));
  const startBalls = toNumOrBlank(editPayload.startBalls);
  const hitBalls = toNumOrBlank(editPayload.hitBalls);
  const cashInvest = toNumOrBlank(editPayload.cashInvest);
  const endBalls = toNumOrBlank(editPayload.endBalls);

  if (startBalls !== '' && isNaN(startBalls)) throw new Error('開始持球は数値で入力してください。');
  if (hitBalls !== '' && isNaN(hitBalls)) throw new Error('当選持球は数値で入力してください。');
  if (cashInvest !== '' && isNaN(cashInvest)) throw new Error('現金投資額は数値で入力してください。');
  if (endBalls !== '' && isNaN(endBalls)) throw new Error('終了持球は数値で入力してください。');

  sheet.getRange(row, 3).setValue(status);
  sheet.getRange(row, 5, 1, 8).setValues([[
    player,
    hall,
    gameType,
    machine,
    rate,
    aim,
    startCond,
    startBalls
  ]]);

  if (hitBalls !== '') sheet.getRange(row, 14).setValue(hitBalls);
  if (cashInvest !== '') sheet.getRange(row, 15).setValue(cashInvest);
  if (endBalls !== '') sheet.getRange(row, 16).setValue(endBalls);

  SpreadsheetApp.flush();

  if (status === '完了') {
    syncOperationLogRow(ss, row);
  }

  return {
    history: getRecentHistoryFast(ss, 10)
  };
}

function syncOperationLogRow(ss, sessionRow) {
  const sesSheet = ss.getSheetByName('アプリ_稼働中セッション');
  const rowVals = sesSheet.getRange(sessionRow, 1, 1, 23).getValues()[0];
  const logSheet = ss.getSheetByName('稼働ログ');
  const lastLogRow = logSheet.getLastRow();
  if (lastLogRow < 2) return;

  const startRow = Math.max(2, lastLogRow - 100);
  const vals = logSheet.getRange(startRow, 1, lastLogRow - startRow + 1, 14).getValues();

  const sesDate = rowVals[12] instanceof Date
    ? Utilities.formatDate(rowVals[12], 'Asia/Tokyo', 'yyyy-MM-dd')
    : String(rowVals[12] || '').slice(0, 10);

  let targetRow = -1;
  for (let i = vals.length - 1; i >= 0; i--) {
    const d = vals[i][0] instanceof Date
      ? Utilities.formatDate(vals[i][0], 'Asia/Tokyo', 'yyyy-MM-dd')
      : String(vals[i][0] || '').slice(0, 10);
    if (d === sesDate && String(vals[i][1]) === String(rowVals[4]) && String(vals[i][4]) === String(rowVals[7])) {
      targetRow = startRow + i;
      break;
    }
  }

  if (targetRow > 1) {
    const gameType = rowVals[6];
    const unit = gameType === 'パチンコ' ? '球' : '枚';
    const recoverBalls = rowVals[18];
    const investYen = rowVals[19];

    logSheet.getRange(targetRow, 2, 1, 13).setValues([[
      rowVals[4],
      rowVals[5],
      gameType,
      rowVals[7],
      'ハイエナ',
      rowVals[9],
      rowVals[10],
      0,
      rowVals[8],
      investYen,
      '円',
      recoverBalls,
      unit
    ]]);
  }
}

// --- マスタ一括キャッシュ ---

function getMasterBundleCached(ss) {
  const cache = getCache();
  const cached = cache.get('master_bundle_v2');
  if (cached) return JSON.parse(cached);

  const masterSheet = ss.getSheetByName('設定・マスタ');
  const members = masterSheet.getRange('B4:B6').getValues().flat().filter(String);
  const rates = masterSheet.getRange('E4:E10').getValues().flat().filter(String);

  const hallSheet = ss.getSheetByName('ホールマスタ');
  const hallVals = hallSheet.getRange('A2:F30').getValues();
  const hallRateMap = {};
  const halls = hallVals
    .filter(r => r[0])
    .sort((a, b) => (b[3] || 0) - (a[3] || 0))
    .slice(0, 20)
    .map(r => {
      const hName = String(r[0]);
      // ホールマスタ内のレート列（B/C/E/F列など文字列・数値）から最初にヒットするレートを紐付け
      const foundRate = [r[1], r[2], r[4], r[5]].find(v => v !== '' && v !== null && v !== undefined);
      if (foundRate !== undefined) {
        hallRateMap[hName] = String(foundRate);
      } else if (rates.length > 0) {
        hallRateMap[hName] = String(rates[0]);
      }
      return hName;
    });

  const allMachines = getAllMachinesCached(ss);
  const topMachinesByType = {
    ALL: allMachines.slice(0, 10).map(r => r[0]),
    スロット: allMachines.filter(r => r[1] === 'スロット').slice(0, 10).map(r => r[0]),
    パチンコ: allMachines.filter(r => r[1] === 'パチンコ').slice(0, 10).map(r => r[0])
  };

  const bundle = { members, rates, halls, hallRateMap, topMachinesByType };
  cache.put('master_bundle_v2', JSON.stringify(bundle), CACHE_TTL_SEC);
  return bundle;
}

function getAllMachinesCached(ss) {
  const cache = getCache();
  const cached = cache.get('master_machines_v1');
  if (cached) return JSON.parse(cached);
  const vals = ss.getSheetByName('アプリ_統合機種マスタ').getRange('A2:B200').getValues();
  const data = vals.filter(r => r[0]).map(r => [String(r[0]), String(r[1] || '')]);
  cache.put('master_machines_v1', JSON.stringify(data), CACHE_TTL_SEC);
  return data;
}

function searchMachinesCached(ss, keyword, gameType, limit) {
  const all = getAllMachinesCached(ss);
  const kw = String(keyword || '').toLowerCase();
  return all
    .filter(r => (!gameType || r[1] === gameType) && (!kw || r[0].toLowerCase().includes(kw)))
    .slice(0, limit)
    .map(r => r[0]);
}

// --- 日次設定・セッション・履歴 ---

function getDailySettingCached(ss, dateStr) {
  const cache = getCache();
  const key = 'daily_' + dateStr;
  const cached = cache.get(key);
  if (cached) return JSON.parse(cached);

  const sheet = ss.getSheetByName('アプリ_日次設定');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const startRow = Math.max(2, lastRow - 40);
  const vals = sheet.getRange(startRow, 1, lastRow - startRow + 1, 6).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const d = vals[i][0] instanceof Date ? Utilities.formatDate(vals[i][0], 'Asia/Tokyo', 'yyyy-MM-dd') : String(vals[i][0]);
    if (d === dateStr) {
      const setting = { noriuchi: vals[i][2], m1: vals[i][3], m2: vals[i][4], m3: vals[i][5] };
      cache.put(key, JSON.stringify(setting), 300);
      return setting;
    }
  }
  return null;
}

function saveDailySetting(ss, dateStr, userId, val) {
  const sheet = ss.getSheetByName('アプリ_日次設定');
  const nowStr = getNowStr();
  const isOff = val === 'OFF';
  const nori = isOff ? 'OFF' : 'ON';
  sheet.appendRow([dateStr, userId, nori, val.includes('山中'), val.includes('吉信'), val.includes('伊加'), nowStr]);
}

function getActiveSessionFast(ss, userId) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const lookback = 60;
  const startRow = Math.max(2, lastRow - lookback + 1);
  const numRows = lastRow - startRow + 1;
  const vals = sheet.getRange(startRow, 1, numRows, 12).getValues();

  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i][1] === userId && ['入力中', '稼働中', '終了確認中'].includes(vals[i][2])) {
      const r = vals[i];
      return {
        rowIndex: startRow + i,
        sessionId: r[0],
        status: r[2],
        step: r[3],
        player: r[4] || '',
        hall: r[5] || '',
        gameType: r[6] || '',
        machine: r[7] || '',
        rate: r[8] || '',
        aim: r[9] || '',
        startCond: r[10] || '',
        startBalls: r[11]
      };
    }
  }
  return null;
}

function getRecentHistoryFast(ss, limit) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const maxFetch = Math.max(limit || 10, 10);
  const startRow = Math.max(2, lastRow - maxFetch + 1);
  const numRows = lastRow - startRow + 1;
  const vals = sheet.getRange(startRow, 1, numRows, 17).getValues();
  const list = [];

  for (let i = vals.length - 1; i >= 0 && list.length < (limit || 10); i--) {
    const r = vals[i];
    if (!r[0]) continue;
    const startTimeStr = r[12] instanceof Date
      ? Utilities.formatDate(r[12], 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss')
      : String(r[12] || '');

    list.push({
      rowIndex: startRow + i,
      sessionId: String(r[0] || ''),
      status: String(r[2] || ''),
      step: String(r[3] || ''),
      player: String(r[4] || ''),
      hall: String(r[5] || ''),
      gameType: String(r[6] || ''),
      machine: String(r[7] || ''),
      rate: String(r[8] || ''),
      aim: String(r[9] || ''),
      startCond: String(r[10] || ''),
      startBalls: r[11] === '' ? '' : r[11],
      startTime: startTimeStr,
      hitBalls: r[13] === '' ? '' : r[13],
      cashInvest: r[14] === '' ? '' : r[14],
      endBalls: r[15] === '' ? '' : r[15]
    });
  }
  return list;
}

function createSessionFast(ss, userId) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const sesId = 'SES_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  const nextRow = Math.max(2, sheet.getLastRow() + 1);
  sheet.getRange(nextRow, 1, 1, 4).setValues([[sesId, userId, '入力中', 'WAIT_PLAYER']]);
  sheet.getRange(2, 18, 1, 6).copyTo(sheet.getRange(nextRow, 18, 1, 6));
  return {
    rowIndex: nextRow,
    sessionId: sesId,
    status: '入力中',
    step: 'WAIT_PLAYER',
    player: '',
    hall: '',
    gameType: '',
    machine: '',
    rate: '',
    aim: '',
    startCond: '',
    startBalls: ''
  };
}

function cancelActiveSessionFast(ss, userId) {
  const ses = getActiveSessionFast(ss, userId);
  if (ses) {
    ss.getSheetByName('アプリ_稼働中セッション').getRange(ses.rowIndex, 3).setValue('キャンセル');
  }
}

function recordToOperationLog(ss, sessionRow, dailySetting) {
  const sesSheet = ss.getSheetByName('アプリ_稼働中セッション');
  const rowVals = sesSheet.getRange(sessionRow, 1, 1, 23).getValues()[0];
  const logSheet = ss.getSheetByName('稼働ログ');
  const todayStr = getTodayStr();

  const gameType = rowVals[6];
  const unit = gameType === 'パチンコ' ? '球' : '枚';
  const recoverBalls = rowVals[18];
  const investYen = rowVals[19];
  const recoverYen = rowVals[20];
  const profitYen = rowVals[21];
  const hours = rowVals[22];

  const lastLogRow = Math.max(1, logSheet.getLastRow());
  const startScanRow = Math.max(2, lastLogRow - 200);
  const colA = logSheet.getRange(startScanRow, 1, lastLogRow - startScanRow + 1, 1).getValues();
  const offset = colA.findIndex(r => !r[0]);
  const targetRow = offset >= 0 ? startScanRow + offset : lastLogRow + 1;

  logSheet.getRange(targetRow, 1, 1, 19).setValues([[
    todayStr,
    rowVals[4],
    rowVals[5],
    gameType,
    rowVals[7],
    'ハイエナ',
    rowVals[9],
    rowVals[10],
    0,
    rowVals[8],
    investYen,
    '円',
    recoverBalls,
    unit,
    dailySetting ? dailySetting.noriuchi : 'ON',
    dailySetting ? dailySetting.m1 : true,
    dailySetting ? dailySetting.m2 : true,
    dailySetting ? dailySetting.m3 : false,
    '未清算'
  ]]);
  logSheet.getRange(targetRow, 27).setValue(hours);

  return { machine: rowVals[7], investYen, recoverYen, profitYen, hours };
}
