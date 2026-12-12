/**
 * おかねのき 同期API
 * 専用スプレッドシートの Apps Script に貼り付けて使う。
 *  1. この内容を貼って保存
 *  2. 関数「setup」を実行 → ログに「親用の合言葉」が出る
 *  3. デプロイ → ウェブアプリ（実行ユーザー：自分／アクセス：全員）
 * 合言葉はスクリプトプロパティに保存し、コードには書かない。
 * 親用の合言葉は読み書き、子ども用は読むだけ。
 */
const CHUNK = 40000; /* 1セルの上限5万文字より小さく区切る */

function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PARENT_TOKEN')) p.setProperty('PARENT_TOKEN', newToken_());
  if (!p.getProperty('KID_TOKEN')) p.setProperty('KID_TOKEN', newToken_());
  SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getRange('B1').getValue();
  /* 株価（基準価額）を取りに行く許可も、ここでまとめてもらう */
  Logger.log('今の基準価額: ' + JSON.stringify(fetchNav_()));
  Logger.log('親用の合言葉: ' + p.getProperty('PARENT_TOKEN'));
}

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '');
}

function json_(v) {
  return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);
}

function role_(token) {
  const p = PropertiesService.getScriptProperties();
  if (!token) return '';
  if (token === p.getProperty('PARENT_TOKEN')) return 'parent';
  if (token === p.getProperty('KID_TOKEN')) return 'kid';
  return '';
}

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

/* B1 = 版番号、A列 = データ（分割） */
function read_() {
  const sh = sheet_();
  const rev = Number(sh.getRange('B1').getValue()) || 0;
  if (!rev) return { rev: 0, state: null };
  const n = Number(sh.getRange('C1').getValue()) || 1;
  const text = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]).slice(1); }).join('');
  return { rev: rev, state: JSON.parse(text) };
}

function write_(state, rev) {
  const sh = sheet_();
  const text = JSON.stringify(state);
  const rows = [];
  /* 先頭の "~" は、数字や数式と解釈されないための目印 */
  for (let i = 0; i < text.length; i += CHUNK) rows.push(['~' + text.slice(i, i + CHUNK)]);
  sh.getRange('A:A').clearContent();
  sh.getRange(1, 1, rows.length, 1).setValues(rows);
  sh.getRange('B1:C1').setValues([[rev, rows.length]]);
}

function fetchNav_() {
  const html = UrlFetchApp.fetch('https://finance.yahoo.co.jp/quote/0331418A').getContentText();
  return parseNav_(html);
}

function parseNav_(html) {
  /* ページで最初に大きく表示される数字が基準価額 */
  const m = html.match(/StyledNumber__value[^>]*>([0-9]{1,3}(?:,[0-9]{3})+)</);
  const nav = m ? Number(m[1].replace(/,/g, '')) : 0;
  if (nav < 5000 || nav > 500000) throw new Error('基準価額が読み取れませんでした');
  return { nav: nav };
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const role = role_(body.token);
    if (!role) return json_({ ok: false, error: 'unauthorized' });

    if (body.action === 'load') {
      const cur = read_();
      return json_({ ok: true, role: role, rev: cur.rev, state: cur.state });
    }
    if (role !== 'parent') return json_({ ok: false, error: 'read only' });

    if (body.action === 'kidtoken') {
      return json_({ ok: true, token: PropertiesService.getScriptProperties().getProperty('KID_TOKEN') });
    }
    if (body.action === 'nav') {
      return json_(Object.assign({ ok: true }, fetchNav_()));
    }
    if (body.action === 'save' && body.state && Array.isArray(body.state.kids)) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const cur = read_();
        if (cur.rev !== Number(body.baseRev || 0)) {
          return json_({ ok: false, conflict: true, rev: cur.rev, state: cur.state });
        }
        write_(body.state, cur.rev + 1);
        return json_({ ok: true, rev: cur.rev + 1 });
      } finally {
        lock.releaseLock();
      }
    }
    return json_({ ok: false, error: 'invalid request' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
