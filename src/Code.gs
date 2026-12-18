/**
 * ノリ打ちアプリ LINE Bot + GAS Backend
 * スプレッドシートをDBとして、日次ノリ打ち設定・稼働開始〜当選終了・稼働ログ転記を制御します。
 */

const SS_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '1p8EXdXEyEz7-1VXo1-WPEDd1iibnWz-15C2Wc2iCo_Y';
const LINE_TOKEN = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');

function doPost(e) {
  const json = JSON.parse(e.postData.contents);
  const events = json.events || [];
  events.forEach(handleEvent);
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
}

function handleEvent(event) {
  if (event.type !== 'message' || event.message.type !== 'text') return;

  const userId = event.source.userId;
  const text = event.message.text.trim();
  const replyToken = event.replyToken;
  const ss = SpreadsheetApp.openById(SS_ID);

  // リセット・キャンセルコマンド
  if (text === 'キャンセル' || text === 'リセット') {
    cancelActiveSession(ss, userId);
    replyText(replyToken, '現在の入力・稼働セッションをキャンセルしました。\n新しく始める場合は「稼働開始」と送信してください。', [
      quickReplyItem('稼働開始', '稼働開始'),
      quickReplyItem('ノリ打ち変更', 'ノリ打ち変更')
    ]);
    return;
  }

  // 1. 当日のノリ打ち設定チェック（1日のはじめのみ）
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  let dailySetting = getDailySetting(ss, todayStr);

  if (text === 'ノリ打ち変更' || (!dailySetting && !isSelectingNoriuchi(ss, userId))) {
    // 日次ノリ打ち設定の選択を促す
    const members = getMembers(ss); // ['山中', '吉信', '伊加']
    const items = [
      quickReplyItem('全員(山中・吉信・伊加)', 'ノリ打ち:山中,吉信,伊加'),
      quickReplyItem('山中・吉信', 'ノリ打ち:山中,吉信'),
      quickReplyItem('山中・伊加', 'ノリ打ち:山中,伊加'),
      quickReplyItem('吉信・伊加', 'ノリ打ち:吉信,伊加'),
      quickReplyItem('ピン(ノリ打ちOFF)', 'ノリ打ち:OFF')
    ];
    replyText(replyToken, `【${todayStr}】本日のノリ打ちメンバーを選択してください（本日初回のみ表示）`, items);
    return;
  }

  if (text.startsWith('ノリ打ち:')) {
    const val = text.replace('ノリ打ち:', '');
    saveDailySetting(ss, todayStr, userId, val);
    replyText(replyToken, `本日のノリ打ち設定を「${val}」で登録しました！\n稼働を始めるには「稼働開始」を押してください。`, [
      quickReplyItem('稼働開始', '稼働開始')
    ]);
    return;
  }

  // 2. アクティブなセッションを取得
  let session = getActiveSession(ss, userId);

  if (text === '稼働開始' && !session) {
    session = createSession(ss, userId);
    const members = getMembers(ss);
    replyText(replyToken, '【1/7】稼働する人を選択してください。', members.map(m => quickReplyItem(m, m)));
    return;
  }

  if (!session) {
    replyText(replyToken, 'メニューを選択してください。', [
      quickReplyItem('稼働開始', '稼働開始'),
      quickReplyItem('ノリ打ち変更', 'ノリ打ち変更')
    ]);
    return;
  }

  // 3. 対話ステップに応じた処理
  processSessionStep(ss, session, text, replyToken, dailySetting);
}

function processSessionStep(ss, session, text, replyToken, dailySetting) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const row = session.rowIndex;
  const step = session.step;

  switch (step) {
    case 'WAIT_PLAYER':
      sheet.getRange(row, 5).setValue(text); // 稼働者
      sheet.getRange(row, 4).setValue('WAIT_HALL');
      const halls = getTopHalls(ss, 10);
      replyText(replyToken, '【2/7】ホール名を選択（または入力）してください。', halls.map(h => quickReplyItem(h, h)));
      break;

    case 'WAIT_HALL':
      sheet.getRange(row, 6).setValue(text); // ホール名
      sheet.getRange(row, 4).setValue('WAIT_TYPE');
      replyText(replyToken, '【3/7】遊技種別を選択してください。', [
        quickReplyItem('スロット', 'スロット'),
        quickReplyItem('パチンコ', 'パチンコ')
      ]);
      break;

    case 'WAIT_TYPE':
      sheet.getRange(row, 7).setValue(text); // 遊技種別
      // ホールマスタからデフォルトレート候補を取得
      const hallName = sheet.getRange(row, 6).getValue();
      const rates = getRates(ss);
      sheet.getRange(row, 4).setValue('WAIT_RATE');
      replyText(replyToken, `【4/7】レートを選択してください（ホール: ${hallName}）。`, rates.slice(0, 10).map(r => quickReplyItem(r, r)));
      break;

    case 'WAIT_RATE':
      sheet.getRange(row, 9).setValue(text); // レート
      sheet.getRange(row, 4).setValue('WAIT_MACHINE');
      const gameType = sheet.getRange(row, 7).getValue();
      const topMachines = searchMachines(ss, '', gameType, 10);
      replyText(replyToken, '【5/7】機種名を選択、または機種名の一部を入力して検索してください（稼働数順）。', topMachines.map(m => quickReplyItem(m.slice(0, 20), m)));
      break;

    case 'WAIT_MACHINE':
      // 完全一致しなければ検索結果を返す
      const gType = sheet.getRange(row, 7).getValue();
      const exact = isExactMachine(ss, text);
      if (!exact) {
        const hits = searchMachines(ss, text, gType, 10);
        if (hits.length > 0) {
          replyText(replyToken, `「${text}」の検索結果（稼働数順）です。選択してください：`, hits.map(m => quickReplyItem(m.slice(0, 20), m)));
          return;
        }
      }
      sheet.getRange(row, 8).setValue(text); // 機種名
      sheet.getRange(row, 4).setValue('WAIT_AIM');
      replyText(replyToken, '【6/7】狙い目を入力してください（例: 天井狙い、遊タイム狙い）。');
      break;

    case 'WAIT_AIM':
      sheet.getRange(row, 10).setValue(text); // 狙い目
      sheet.getRange(row, 4).setValue('WAIT_START_COND');
      replyText(replyToken, '【7/7】開始条件を入力してください（例: 650G〜、当日400回転〜）。');
      break;

    case 'WAIT_START_COND':
      sheet.getRange(row, 11).setValue(text); // 開始条件
      sheet.getRange(row, 4).setValue('WAIT_START_BALLS');
      replyText(replyToken, '現在の持ち球（または持ちメダル数）を半角数字で入力してください（0も可）。');
      break;

    case 'WAIT_START_BALLS':
      if (isNaN(Number(text))) {
        replyText(replyToken, '半角数字で入力してください（例: 500）。');
        return;
      }
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(row, 12).setValue(Number(text)); // 開始時持ち球
      sheet.getRange(row, 13).setValue(nowStr);       // 開始時刻
      sheet.getRange(row, 3).setValue('稼働中');
      sheet.getRange(row, 4).setValue('PLAYING');
      replyText(replyToken, `稼働開始を記録しました！（${nowStr}）\n当選・終了したら「当選」と送信してください。`, [
        quickReplyItem('当選・終了', '当選')
      ]);
      break;

    case 'PLAYING':
      if (text.includes('当選') || text.includes('終了')) {
        sheet.getRange(row, 3).setValue('終了確認中');
        sheet.getRange(row, 4).setValue('WAIT_HIT_BALLS');
        replyText(replyToken, 'お疲れ様です！\n【1/3】当選した時の持ち球（または持ちメダル）を半角数字で入力してください。');
      } else {
        replyText(replyToken, '現在稼働中です。当選・終了したら「当選」を押してください。', [
          quickReplyItem('当選・終了', '当選'),
          quickReplyItem('キャンセル', 'キャンセル')
        ]);
      }
      break;

    case 'WAIT_HIT_BALLS':
      if (isNaN(Number(text))) {
        replyText(replyToken, '半角数字で入力してください。');
        return;
      }
      sheet.getRange(row, 14).setValue(Number(text)); // 当選時持ち球
      sheet.getRange(row, 4).setValue('WAIT_CASH_INVEST');
      replyText(replyToken, '【2/3】現金投資額（円）を半角数字で入力してください（なければ 0）。');
      break;

    case 'WAIT_CASH_INVEST':
      if (isNaN(Number(text))) {
        replyText(replyToken, '半角数字で入力してください（例: 3000）。');
        return;
      }
      sheet.getRange(row, 15).setValue(Number(text)); // 現金投資額(円)
      sheet.getRange(row, 4).setValue('WAIT_END_BALLS');
      replyText(replyToken, '【3/3】当選後の持ち球（終了時の持ち球/メダル）を半角数字で入力してください。');
      break;

    case 'WAIT_END_BALLS':
      if (isNaN(Number(text))) {
        replyText(replyToken, '半角数字で入力してください。');
        return;
      }
      const endStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(row, 16).setValue(Number(text)); // 終了時持ち球
      sheet.getRange(row, 17).setValue(endStr);       // 終了時刻
      sheet.getRange(row, 3).setValue('完了');
      sheet.getRange(row, 4).setValue('DONE');

      // 数式が計算された結果を読み取って稼働ログへ転記
      SpreadsheetApp.flush();
      const result = recordToOperationLog(ss, row, dailySetting);

      replyText(
        replyToken,
        `稼働ログへ記録しました！\n` +
        `機種: ${result.machine}\n` +
        `投資: ¥${result.investYen.toLocaleString()} / 回収: ¥${result.recoverYen.toLocaleString()}\n` +
        `実収支: ¥${result.profitYen.toLocaleString()}\n` +
        `稼働時間: ${result.hours}時間`,
        [quickReplyItem('次の台へ(稼働開始)', '稼働開始')]
      );
      break;
  }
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
    .filter(r => r[0] && (!gameType || r[1] === gameType) && (!keyword || r[0].toLowerCase().includes(keyword.toLowerCase())))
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

function isSelectingNoriuchi() { return false; }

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
      return { rowIndex: i + 1, status: vals[i][2], step: vals[i][3] };
    }
  }
  return null;
}

function createSession(ss, userId) {
  const sheet = ss.getSheetByName('アプリ_稼働中セッション');
  const sesId = 'SES_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  const nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 4).setValues([[sesId, userId, '入力中', 'WAIT_PLAYER']]);
  // 計算列(R:W)の数式をコピー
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
  const investBalls = rowVals[17];
  const cashInvest = rowVals[14];
  const recoverBalls = rowVals[18];
  const investYen = rowVals[19];
  const recoverYen = rowVals[20];
  const profitYen = rowVals[21];
  const hours = rowVals[22];

  // 稼働ログの次の空き行を検索（日付列Aで判定）
  const colA = logSheet.getRange('A:A').getValues();
  let targetRow = colA.findIndex(r => !r[0]) + 1;
  if (targetRow <= 1) targetRow = logSheet.getLastRow() + 1;

  // A〜S列に転記（T〜AB列は既存の数式を維持）
  logSheet.getRange(targetRow, 1, 1, 19).setValues([[
    todayStr,                // A: 日付
    rowVals[4],              // B: 記録者
    rowVals[5],              // C: ホール名
    gameType,                // D: 遊技種別
    rowVals[7],              // E: 機種名
    'ハイエナ',              // F: 種別
    rowVals[9],              // G: 狙い目
    rowVals[10],             // H: 開始条件
    0,                       // I: 期待値(円)
    rowVals[8],              // J: レート
    investYen,               // K: 投資額
    '円',                    // L: 投資単位
    recoverBalls,            // M: 回収額
    unit,                    // N: 回収単位
    dailySetting ? dailySetting.noriuchi : 'ON', // O: ノリ打ち
    dailySetting ? dailySetting.m1 : true,       // P: 山中
    dailySetting ? dailySetting.m2 : true,       // Q: 吉信
    dailySetting ? dailySetting.m3 : false,      // R: 伊加
    '未清算'                 // S: 清算ステータス
  ]]);
  logSheet.getRange(targetRow, 27).setValue(hours); // AA: 稼働時間

  return { machine: rowVals[7], investYen, recoverYen, profitYen, hours };
}

// --- LINE Messaging API ---

function replyText(replyToken, text, quickReplyItems) {
  const message = { type: 'text', text: text };
  if (quickReplyItems && quickReplyItems.length > 0) {
    message.quickReply = { items: quickReplyItems.slice(0, 13) };
  }
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post',
    headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + LINE_TOKEN },
    payload: JSON.stringify({ replyToken: replyToken, messages: [message] })
  });
}

function quickReplyItem(label, text) {
  return { type: 'action', action: { type: 'message', label: label.slice(0, 20), text: text } };
}
