const TAB_NAME = 'Pomodoro実行ログ';
const HEADERS = ['イベントID', '時刻(UTC)', 'UTCオフセット(分)', '端末ID', '実行ID', 'モード', 'フェーズ', '操作', '経過秒', '残り秒', '受信時刻(UTC)'];
const MODES = { cycle: '繰り返し25/5', single: '単発25+5', focus: '集中25分', rest: '休憩5分' };
const PHASES = { focus: '集中', rest: '休憩' };
const EVENTS = { start: '開始', phase_start: 'フェーズ開始', pause: '一時停止', resume: '再開', phase_end: 'フェーズ終了', complete: '完了', reset: 'リセット', mode_change: 'モード変更' };

// Run once from the Apps Script editor to generate a private connection token.
function setup() {
  const properties = PropertiesService.getScriptProperties();
  if (!properties.getProperty('LOG_TOKEN')) {
    properties.setProperty('LOG_TOKEN', Utilities.getUuid() + Utilities.getUuid());
  }
  console.log('ログ用トークン: ' + properties.getProperty('LOG_TOKEN'));
}

function doPost(e) {
  let lock;
  try {
    const payload = JSON.parse(e.postData.contents);
    const expected = PropertiesService.getScriptProperties().getProperty('LOG_TOKEN');
    if (!expected || payload.token !== expected) return response({ ok: false, error: '認証エラー' });
    if (!/^[A-Za-z0-9_-]+$/.test(payload.spreadsheetId) || !Array.isArray(payload.events) || payload.events.length > 100) {
      return response({ ok: false, error: '不正なリクエスト' });
    }
    if (!payload.events.every(validEvent)) return response({ ok: false, error: 'ログ形式エラー' });

    lock = LockService.getScriptLock();
    lock.waitLock(20000);
    const spreadsheet = SpreadsheetApp.openById(payload.spreadsheetId);
    const sheet = spreadsheet.getSheetByName(TAB_NAME) || spreadsheet.insertSheet(TAB_NAME);
    if (sheet.getLastRow() === 0) {
      const header = sheet.getRange(1, 1, 1, HEADERS.length);
      header.setValues([HEADERS]);
      header.setFontWeight('bold').setBackground('#eeeeee');
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 240);
      sheet.setColumnWidth(2, 190);
      sheet.setColumnWidth(4, 240);
      sheet.setColumnWidth(5, 240);
      sheet.setColumnWidth(11, 190);
    } else if (JSON.stringify(sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0]) !== JSON.stringify(HEADERS)) {
      return response({ ok: false, error: 'ログ用タブの形式が異なります' });
    }

    const count = sheet.getLastRow() - 1;
    const existing = new Set(count ? sheet.getRange(2, 1, count, 1).getValues().flat() : []);
    const rows = [];
    const received = new Date().toISOString();
    for (const event of payload.events) {
      if (existing.has(event.eventId)) continue;
      existing.add(event.eventId);
      rows.push([event.eventId, event.timestamp, event.timezoneOffset, event.deviceId, event.runId,
        MODES[event.mode], PHASES[event.phase], EVENTS[event.event], event.elapsedSeconds, event.remainingSeconds, received]);
    }
    if (rows.length) {
      const firstRow = sheet.getLastRow() + 1;
      if (firstRow + rows.length - 1 > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(100, rows.length));
      sheet.getRange(firstRow, 1, rows.length, HEADERS.length).setValues(rows);
    }
    SpreadsheetApp.flush();
    return response({ ok: true, accepted: payload.events.map(event => event.eventId) });
  } catch (error) {
    console.error('Pomodoro log request failed: ' + error.message);
    return response({ ok: false, error: '保存先・権限・接続設定を確認してください' });
  } finally {
    if (lock?.hasLock()) lock.releaseLock();
  }
}

function validEvent(event) {
  const id = /^[a-f0-9-]{32,36}$/i;
  const iso = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
  return event && id.test(event.eventId) && id.test(event.deviceId) && (event.runId === '' || id.test(event.runId)) &&
    iso.test(event.timestamp) && Number.isInteger(event.timezoneOffset) && Math.abs(event.timezoneOffset) <= 840 &&
    Object.prototype.hasOwnProperty.call(MODES, event.mode) && Object.prototype.hasOwnProperty.call(PHASES, event.phase) &&
    Object.prototype.hasOwnProperty.call(EVENTS, event.event) && Number.isInteger(event.elapsedSeconds) &&
    Number.isInteger(event.remainingSeconds) && event.elapsedSeconds >= 0 && event.remainingSeconds >= 0 &&
    event.elapsedSeconds + event.remainingSeconds === (event.phase === 'focus' ? 1500 : 300);
}

function response(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
