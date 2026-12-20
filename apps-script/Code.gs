const TAB_NAME = 'Pomodoro実行ログ';
const HEADERS = ['イベントID', '時刻(JST)', 'UTCオフセット(分)', '端末ID', '実行ID', 'モード', 'フェーズ', '操作', '経過秒', '残り秒', '受信時刻(JST)'];
const LEGACY_HEADERS = HEADERS.map(label => label.replace('(JST)', '(UTC)'));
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
  let payload;
  const formRequest = Boolean(e.parameter && e.parameter.payload);
  try {
    payload = JSON.parse(formRequest ? e.parameter.payload : e.postData.contents);
  } catch (error) {
    return response({ ok: false, error: '不正なリクエスト' });
  }
  const result = handleRequest_(payload);
  if (formRequest) return formResponse_(payload.callbackNonce, result);
  return response(result);
}

function handleRequest_(payload) {
  let lock;
  try {
    const expected = PropertiesService.getScriptProperties().getProperty('LOG_TOKEN');
    if (!expected || payload.token !== expected) return { ok: false, error: '認証エラー' };
    if (!/^[A-Za-z0-9_-]+$/.test(payload.spreadsheetId) || !Array.isArray(payload.events) || payload.events.length > 100) {
      return { ok: false, error: '不正なリクエスト' };
    }
    if (!payload.events.every(validEvent)) return { ok: false, error: 'ログ形式エラー' };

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
      sheet.setColumnWidth(2, 245);
      sheet.setColumnWidth(4, 240);
      sheet.setColumnWidth(5, 240);
      sheet.setColumnWidth(11, 245);
    } else {
      const header = sheet.getRange(1, 1, 1, HEADERS.length);
      const current = JSON.stringify(header.getValues()[0]);
      if (current === JSON.stringify(LEGACY_HEADERS)) {
        migrateTimestamps_(sheet);
        header.setValues([HEADERS]);
        sheet.setColumnWidth(2, 245);
        sheet.setColumnWidth(11, 245);
      } else if (current !== JSON.stringify(HEADERS)) {
        return { ok: false, error: 'ログ用タブの形式が異なります' };
      }
    }

    const count = sheet.getLastRow() - 1;
    const existing = new Set(count ? sheet.getRange(2, 1, count, 1).getValues().flat() : []);
    const rows = [];
    const received = jstTimestamp_(new Date());
    for (const event of payload.events) {
      if (existing.has(event.eventId)) continue;
      existing.add(event.eventId);
      rows.push([event.eventId, jstTimestamp_(event.timestamp), event.timezoneOffset, event.deviceId, event.runId,
        MODES[event.mode], PHASES[event.phase], EVENTS[event.event], event.elapsedSeconds, event.remainingSeconds, received]);
    }
    if (rows.length) {
      const firstRow = sheet.getLastRow() + 1;
      if (firstRow + rows.length - 1 > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(100, rows.length));
      sheet.getRange(firstRow, 2, rows.length, 1).setNumberFormat('@');
      sheet.getRange(firstRow, 11, rows.length, 1).setNumberFormat('@');
      sheet.getRange(firstRow, 1, rows.length, HEADERS.length).setValues(rows);
    }
    SpreadsheetApp.flush();
    return { ok: true, accepted: payload.events.map(event => event.eventId) };
  } catch (error) {
    console.error('Pomodoro log request failed: ' + error.message);
    return { ok: false, error: '保存先・権限・接続設定を確認してください' };
  } finally {
    if (lock?.hasLock()) lock.releaseLock();
  }
}

function jstTimestamp_(value) {
  const instant = new Date(value);
  if (Number.isNaN(instant.getTime())) throw new Error('日時を変換できません');
  return new Date(instant.getTime() + 9 * 60 * 60 * 1000).toISOString().replace(/Z$/, '+09:00');
}

function migrateTimestamps_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (!count) return;
  const timestampColumns = [2, 11].map(column => {
    const range = sheet.getRange(2, column, count, 1);
    // Explicit offsets make conversion idempotent even if a migration is retried.
    const values = range.getValues().map(([value]) => [value === '' ? '' : jstTimestamp_(value)]);
    return { range, values };
  });
  for (const { range, values } of timestampColumns) range.setNumberFormat('@').setValues(values);
  SpreadsheetApp.flush();
}

// Fallback for browsers that block cross-origin fetch. The response contains
// no token or log contents, and can only be delivered to the published timer.
function formResponse_(nonce, result) {
  if (!/^[a-f0-9-]{32,36}$/i.test(nonce || '')) return response({ ok: false, error: '不正なリクエスト' });
  const message = JSON.stringify({ type: 'pomodoro-log-response', nonce, result }).replace(/</g, '\\u003c');
  return HtmlService.createHtmlOutput('<!DOCTYPE html><html><body><script>' +
    'let receiver=window.parent; for(let i=0;i<8;i++){' +
    'receiver.postMessage(' + message + ',"https://cassandra-maker.github.io");' +
    'if(receiver===window.top)break; receiver=receiver.parent;}' +
    '</script></body></html>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// The web-app URL can also be opened directly to test access to a spreadsheet.
function doGet() {
  return HtmlService.createHtmlOutput(`<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><style>body{font:16px sans-serif;max-width:560px;margin:40px auto;padding:0 20px;color:#222}input,button{box-sizing:border-box;display:block;width:100%;margin:8px 0 20px;padding:12px;font:inherit}button{cursor:pointer}</style></head><body>
    <h2>Pomodoro ログ接続確認</h2><p>保存先とトークンを入力すると、Google側の接続を確認してログ用タブを準備します。</p>
    <label for="sheet">保存先スプレッドシートURL</label><input id="sheet" type="url">
    <label for="token">ログ用トークン</label><input id="token" type="password" autocomplete="off">
    <button id="check">接続確認</button><p id="result" role="status"></p>
    <script>document.getElementById('check').onclick=function(){const result=document.getElementById('result');result.textContent='確認中…';this.disabled=true;
    const done=msg=>{result.textContent=msg;document.getElementById('check').disabled=false;};
    google.script.run.withSuccessHandler(value=>done(value.ok?'接続成功：ログ用タブとヘッダーを確認しました':value.error)).withFailureHandler(()=>done('Google側で接続エラーが発生しました')).verifyConnection(document.getElementById('sheet').value,document.getElementById('token').value);};</script>
    </body></html>`);
}

function verifyConnection(url, token) {
  const match = /^https:\/\/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]+)(?:\/|$)/.exec(String(url).trim());
  if (!match) return { ok: false, error: '保存先スプレッドシートのURLを確認してください' };
  return handleRequest_({ token: String(token).trim(), spreadsheetId: match[1], events: [] });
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
