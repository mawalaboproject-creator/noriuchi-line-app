/**
 * ノリ打ちアプリ Web版 + GAS Backend
 * スプレッドシートをDBとして、日次ノリ打ち設定・稼働開始〜当選終了・稼働ログ転記を制御します。
 */

const SS_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '1p8EXdXEyEz7-1VXo1-WPEDd1iibnWz-15C2Wc2iCo_Y';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ノリ打ちアプリ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getInitialData(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const members = getMembers(ss);
  const rates = getRates(ss);
  const halls = getTopHalls(ss, 20);
  const dailySetting = getDailySetting(ss, todayStr);
  const activeSession = getActiveSession(ss, clientId);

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
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  saveDailySetting(ss, todayStr, clientId, val);
  return {
    todayStr,
    dailySetting: getDailySetting(ss, todayStr)
  };
}

function cancelSessionWeb(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  cancelActiveSession(ss, clientId);
  return { activeSession: null };
}

function startSessionWeb(clientId) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const existing = getActiveSession(ss, clientId);
  if (existing) {
    return { activeSession: existing };
  }
  const created = createSession(ss, clientId);
  return { activeSession: getActiveSession(ss, clientId) || created };
}

function searchMachinesWeb(keyword, gameType, limit) {
  const ss = SpreadsheetApp.openById(SS_ID);
  return searchMachines(ss, keyword || '', gameType || '', limit || 15);
}

function submitStepWeb(clientId, inputValue) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const dailySetting = getDailySetting(ss, todayStr);
  let session = getActiveSession(ss, clientId);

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
      sheet.getRange(row, 5).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_HALL');
      break;

    case 'WAIT_HALL':
      if (!text) throw new Error('ホール名を入力または選択してください。');
      sheet.getRange(row, 6).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_TYPE');
      break;

    case 'WAIT_TYPE':
      if (!text) throw new Error('遊技種別を選択してください。');
      sheet.getRange(row, 7).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_RATE');
      break;

    case 'WAIT_RATE':
      if (!text) throw new Error('レートを選択または入力してください。');
      sheet.getRange(row, 9).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_MACHINE');
      break;

    case 'WAIT_MACHINE': {
      if (!text) throw new Error('機種名を入力または選択してください。');
      const gType = sheet.getRange(row, 7).getValue();
      const exact = isExactMachine(ss, text);
      if (!exact) {
        const hits = searchMachines(ss, text, gType, 10);
        if (hits.length > 0 && hits[0] !== text) {
          return {
            status: 'SEARCH_RESULTS',
            keyword: text,
            candidates: hits,
            activeSession: getActiveSession(ss, clientId)
          };
        }
      }
      sheet.getRange(row, 8).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_AIM');
      break;
    }

    case 'WAIT_AIM':
      sheet.getRange(row, 10).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_START_COND');
      break;

    case 'WAIT_START_COND':
      sheet.getRange(row, 11).setValue(text);
      sheet.getRange(row, 4).setValue('WAIT_START_BALLS');
      break;

    case 'WAIT_START_BALLS': {
      if (text === '' || isNaN(Number(text))) {
        throw new Error('半角数字で入力してください（例: 500、または 0）。');
      }
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(row, 12).setValue(Number(text));
      sheet.getRange(row, 13).setValue(nowStr);
      sheet.getRange(row, 3).setValue('稼働中');
      sheet.getRange(row, 4).setValue('PLAYING');
      break;
    }

    case 'PLAYING':
      sheet.getRange(row, 3).setValue('終了確認中');
      sheet.getRange(row, 4).setValue('WAIT_HIT_BALLS');
      break;

    case 'WAIT_HIT_BALLS':
      if (text === '' || isNaN(Number(text))) {
        throw new Error('当選時の持ち球・持ちメダルを半角数字で入力してください。');
      }
      sheet.getRange(row, 14).setValue(Number(text));
      sheet.getRange(row, 4).setValue('WAIT_CASH_INVEST');
      break;

    case 'WAIT_CASH_INVEST':
      if (text === '' || isNaN(Number(text))) {
        throw new Error('現金投資額（円）を半角数字で入力してください（なければ 0）。');
      }
      sheet.getRange(row, 15).setValue(Number(text));
      sheet.getRange(row, 4).setValue('WAIT_END_BALLS');
      break;

    case 'WAIT_END_BALLS': {
      if (text === '' || isNaN(Number(text))) {
        throw new Error('終了時の持ち球・持ちメダルを半角数字で入力してください。');
      }
      const endStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(row, 16).setValue(Number(text));
      sheet.getRange(row, 17).setValue(endStr);
      sheet.getRange(row, 3).setValue('完了');
      sheet.getRange(row, 4).setValue('DONE');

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
    activeSession: getActiveSession(ss, clientId)
  };
}

// --- DBヘルパー関数 ---

function getMembers(ss) {
  return ss.getSheetByName('設定・マスタ').getRange('B4:B6').getValues().flat().filter(String);
}

function getRates(ss) {
  return ss.getSheetByName('設定・マスタ').getRange('E4:E10').getValues().flat().filter(String);
}

function getTopHalls(ss, limit) {
  const vals = ss.getSheetByName('ホールマスタ').getRange('A2:D30').getValues();
  return vals.filter(r => r[0]).sort((a, b) => (b[3] || 0) - (a[3] || 0)).slice(0, limit).map(r => r[0]);
}

function searchMachines(ss, keyword, gameType, limit) {
  const vals = ss.getSheetByName('アプリ_統合機種マスタ').getRange('A2:C200').getValues();
  return vals
    .filter(r => r[0] && (!gameType || r[1] === gameType) && (!keyword || String(r[0]).toLowerCase().includes(String(keyword).toLowerCase())))
    .slice(0, limit)
    .map(r => r[0]);
}

function isExactMachine(ss, name) {
  const vals = ss.getSheetByName('アプリ_統合機種マスタ').getRange('A2:A200').getValues().flat();
  return vals.includes(name);
}

function getDailySetting(ss, dateStr) {
  const sheet = ss.getSheetByName('アプリ_日次設定');
  const vals = sheet.getDataRange().getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    const d = vals[i][0] instanceof Date ? Utilities.formatDate(vals[i][0], 'Asia/Tokyo', 'yyyy-MM-dd') : String(vals[i][0]);
    if (d === dateStr) {
      return { noriuchi: vals[i][2], m1: vals[i][3], m2: vals[i][4], m3: vals[i][5] };
    }
  }
  return null;
}

function saveDailySetting(ss, dateStr, userId, val) {
  const sheet = ss.getSheetByName('アプリ_日次設定');
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  const isOff = val === 'OFF';
  const nori = isOff ? 'OFF' : 'ON';
  sheet.appendRow([dateStr, userId, nori, val.includes('山中'), val.includes('吉信'), val.includes('伊加'), nowStr]);
}

function getActiveSession(ss, userId) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const vals = sheet.getDataRange().getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (vals[i][1] === userId && ['入力中', '稼働中', '終了確認中'].includes(vals[i][2])) {
      const r = vals[i];
      return {
        rowIndex: i + 1,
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

function createSession(ss, userId) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const sesId = 'SES_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  const nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 4).setValues([[sesId, userId, '入力中', 'WAIT_PLAYER']]);
  sheet.getRange(2, 18, 1, 6).copyTo(sheet.getRange(nextRow, 18, 1, 6));
  return { rowIndex: nextRow, status: '入力中', step: 'WAIT_PLAYER' };
}

function cancelActiveSession(ss, userId) {
  const ses = getActiveSession(ss, userId);
  if (ses) ss.getSheetByName('アプリ_稼働中セッション').getRange(ses.rowIndex, 3).setValue('キャンセル');
}

function recordToOperationLog(ss, sessionRow, dailySetting) {
  const sesSheet = ss.getSheetByName('アプリ_稼働中セッション');
  const rowVals = sesSheet.getRange(sessionRow, 1, 1, 23).getValues()[0];
  const logSheet = ss.getSheetByName('稼働ログ');
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');

  const gameType = rowVals[6];
  const unit = gameType === 'パチンコ' ? '球' : '枚';
  const recoverBalls = rowVals[18];
  const investYen = rowVals[19];
  const recoverYen = rowVals[20];
  const profitYen = rowVals[21];
  const hours = rowVals[22];

  const colA = logSheet.getRange('A:A').getValues();
  let targetRow = colA.findIndex(r => !r[0]) + 1;
  if (targetRow <= 1) targetRow = logSheet.getLastRow() + 1;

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
