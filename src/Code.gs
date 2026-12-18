/**
 * ノリ打ちアプリ Web版 + GAS Backend（キャッシュ・読み込み最小化・高速化版）
 */

const SS_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '1p8EXdXEyEz7-1VXo1-WPEDd1iibnWz-15C2Wc2iCo_Y';
const CACHE_TTL_SEC = 600; // 10分キャッシュ（設定更新時は即時削除）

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
  const members = getMembersCached(ss);
  const rates = getRatesCached(ss);
  const halls = getTopHallsCached(ss, 20);
  const dailySetting = getDailySettingCached(ss, todayStr);
  const activeSession = getActiveSessionFast(ss, clientId);

  return {
    todayStr,
    members,
    rates,
    halls,
    dailySetting,
    activeSession
  };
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
  return { activeSession: null };
}

function startSessionWeb(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const existing = getActiveSessionFast(ss, clientId);
  if (existing) {
    return { activeSession: existing };
  }
  const created = createSessionFast(ss, clientId);
  return { activeSession: created };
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
    throw new Error('アクティブなセッションがありません。「稼働開始」を押してください。');
  }

  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const row = session.rowIndex;
  const step = session.step;
  const text = String(inputValue == null ? '' : inputValue).trim();

  switch (step) {
    case 'WAIT_PLAYER':
      if (!text) throw new Error('稼働者を選択してください。');
      sheet.getRange(row, 4, 1, 2).setValues([['WAIT_HALL', text]]);
      break;

    case 'WAIT_HALL':
      if (!text) throw new Error('ホール名を入力または選択してください。');
      sheet.getRange(row, 4, 1, 3).setValues([['WAIT_TYPE', session.player, text]]);
      break;

    case 'WAIT_TYPE':
      if (!text) throw new Error('遊技種別を選択してください。');
      sheet.getRange(row, 4, 1, 4).setValues([['WAIT_RATE', session.player, session.hall, text]]);
      break;

    case 'WAIT_RATE':
      if (!text) throw new Error('レートを選択または入力してください。');
      sheet.getRange(row, 4, 1, 6).setValues([[
        'WAIT_MACHINE',
        session.player,
        session.hall,
        session.gameType,
        session.machine,
        text
      ]]);
      break;

    case 'WAIT_MACHINE': {
      if (!text) throw new Error('機種名を入力または選択してください。');
      const exact = isExactMachineCached(ss, text);
      if (!exact) {
        const hits = searchMachinesCached(ss, text, session.gameType, 10);
        if (hits.length > 0 && hits[0] !== text) {
          return {
            status: 'SEARCH_RESULTS',
            keyword: text,
            candidates: hits,
            activeSession: session
          };
        }
      }
      sheet.getRange(row, 4, 1, 5).setValues([[
        'WAIT_AIM',
        session.player,
        session.hall,
        session.gameType,
        text
      ]]);
      break;
    }

    case 'WAIT_AIM':
      sheet.getRange(row, 4).setValue('WAIT_START_COND');
      sheet.getRange(row, 10).setValue(text);
      break;

    case 'WAIT_START_COND':
      sheet.getRange(row, 4).setValue('WAIT_START_BALLS');
      sheet.getRange(row, 11).setValue(text);
      break;

    case 'WAIT_START_BALLS': {
      if (text === '' || isNaN(Number(text))) {
        throw new Error('半角数字で入力してください（例: 500、または 0）。');
      }
      const nowStr = getNowStr();
      sheet.getRange(row, 3, 1, 2).setValues([['稼働中', 'PLAYING']]);
      sheet.getRange(row, 12, 1, 2).setValues([[Number(text), nowStr]]);
      break;
    }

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
        activeSession: null
      };
    }

    default:
      throw new Error('不明なステップです: ' + step);
  }

  return {
    status: 'NEXT_STEP',
    activeSession: getActiveSessionFast(ss, clientId)
  };
}

// --- キャッシュ付きマスタ取得 ---

function getMembersCached(ss) {
  const cache = getCache();
  const cached = cache.get('master_members');
  if (cached) return JSON.parse(cached);
  const data = ss.getSheetByName('設定・マスタ').getRange('B4:B6').getValues().flat().filter(String);
  cache.put('master_members', JSON.stringify(data), CACHE_TTL_SEC);
  return data;
}

function getRatesCached(ss) {
  const cache = getCache();
  const cached = cache.get('master_rates');
  if (cached) return JSON.parse(cached);
  const data = ss.getSheetByName('設定・マスタ').getRange('E4:E10').getValues().flat().filter(String);
  cache.put('master_rates', JSON.stringify(data), CACHE_TTL_SEC);
  return data;
}

function getTopHallsCached(ss, limit) {
  const cache = getCache();
  const key = 'master_halls_' + limit;
  const cached = cache.get(key);
  if (cached) return JSON.parse(cached);
  const vals = ss.getSheetByName('ホールマスタ').getRange('A2:D30').getValues();
  const data = vals.filter(r => r[0]).sort((a, b) => (b[3] || 0) - (a[3] || 0)).slice(0, limit).map(r => r[0]);
  cache.put(key, JSON.stringify(data), CACHE_TTL_SEC);
  return data;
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

function isExactMachineCached(ss, name) {
  const all = getAllMachinesCached(ss);
  return all.some(r => r[0] === name);
}

// --- 日次設定・セッション（末尾行限定読み込みで高速化） ---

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

  const lookback = 80;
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
