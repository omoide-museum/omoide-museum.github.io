/**
 * おもいでミュージアム 招待コード管理（ヨウコさんのGoogleアカウントで動かす）
 *
 * ・管理用スプレッドシートに「コード一覧」シートを作り、発行したコードを記録します
 * ・このスクリプトの URL を管理者（スプレッドシートの持ち主）が開くと、コード発行ページになります
 * ・アプリは「URL?mode=codes」から、有効なコードを暗号化したもの（ハッシュ）の一覧だけを受け取ります
 *   お客さまの名前やコードそのものは、外には出ません
 *
 * はじめに一度だけ、エディタで setup を実行してください。
 */

const SHEET_NAME = 'コード一覧';
const APP_URL = 'https://omoide-museum.github.io/';
const HEAD = ['番号', 'お客さま名', '招待コード', '発行日', '状態', 'メモ', 'ハッシュ（さわらないでください）'];
const COL = { no: 1, name: 2, code: 3, at: 4, status: 5, memo: 6, hash: 7 };

// これまで codes.json で使っていたコード（中島家）を引き継ぐ
const LEGACY = [
  { no: 1, name: '中島家（家族）', code: '（最初のコード）', at: '2026-12-14', memo: '最初に発行したコード', hash: 'c452a1bb56528c38cc90dd1815498ec43444e9a67dc587c985cd464f2727d9b3' },
];

/** 最初に一度だけ実行：シートを用意する */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME, 0);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#f3ede4');
    LEGACY.forEach(r => sh.appendRow([r.no, r.name, r.code, r.at, '有効', r.memo, r.hash]));
  }
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['有効', '無効'], true).build();
  sh.getRange(2, COL.status, 999, 1).setDataValidation(rule);
  sh.getRange(2, COL.code, 999, 1).setNumberFormat('@');
  sh.setColumnWidth(COL.name, 180);
  sh.setColumnWidth(COL.code, 120);
  sh.setColumnWidth(COL.memo, 220);
  sh.hideColumns(COL.hash);
  // 空の「シート1」があれば消す
  ss.getSheets().forEach(s => { if (s.getName() !== SHEET_NAME && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s); });
  CacheService.getScriptCache().remove('codes');
  Logger.log('準備ができました。次は「デプロイ」→「新しいデプロイ」でウェブアプリとして公開してください。');
}

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('先にエディタで setup を実行してください');
  return sh;
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  return String(v || '');
}

function rows_() {
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEAD.length).getValues()
    .map((r, i) => ({
      row: i + 2, no: Number(r[0]) || 0, name: String(r[1] || ''), code: String(r[2] || ''),
      at: fmtDate_(r[3]), status: String(r[4] || '有効'), memo: String(r[5] || ''), hash: String(r[6] || ''),
    }))
    .filter(r => r.no || r.hash);
}

// 管理者 = このスクリプトの持ち主（ヨウコさん）だけ
function isAdmin_() {
  const active = Session.getActiveUser().getEmail();
  const owner = Session.getEffectiveUser().getEmail();
  return !!active && active === owner;
}
function guard_() {
  if (!isAdmin_()) throw new Error('このページは管理者だけが使えます');
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.mode === 'codes') {
    // アプリ用：有効なコードのハッシュだけを返す
    const cache = CacheService.getScriptCache();
    let body = cache.get('codes');
    if (!body) {
      body = JSON.stringify({ codes: rows_().filter(r => r.status !== '無効' && r.hash).map(r => ({ h: r.hash })) });
      cache.put('codes', body, 60);
    }
    return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
  }
  if (!isAdmin_()) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:sans-serif;padding:28px;line-height:1.8;color:#3a2e25">' +
      '<b>このページは管理者だけが使えます。</b><br>管理者のGoogleアカウントでログインしたブラウザで開いてください。<br>' +
      '<span style="color:#8a7a6b;font-size:13px">（いくつかのGoogleアカウントでログインしているときは、管理者のアカウントだけにすると開けます）</span></div>'
    ).setTitle('おもいでミュージアム');
  }
  return HtmlService.createTemplateFromFile('Admin').evaluate()
    .setTitle('招待コードの発行｜おもいでミュージアム')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 発行ページから呼ばれる：一覧 */
function listCodes() {
  guard_();
  return {
    app: APP_URL,
    rows: rows_().sort((a, b) => b.no - a.no).map(r => ({ no: r.no, name: r.name, code: r.code, at: r.at, status: r.status, memo: r.memo })),
  };
}

/** 発行ページから呼ばれる：新しいコードを記録（ハッシュはページ側で計算済み） */
function issueCode(name, memo, code, hash) {
  guard_();
  name = String(name || '').trim().slice(0, 60);
  memo = String(memo || '').trim().slice(0, 200);
  code = String(code || '').trim();
  hash = String(hash || '').trim();
  if (!name) throw new Error('お客さまの名前を入れてください');
  if (!/^[A-Z0-9]{4}-[A-Z0-9]{4}$/.test(code) || !/^[0-9a-f]{64}$/.test(hash)) throw new Error('コードを作れませんでした。もう一度お試しください');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rs = rows_();
    if (rs.some(r => r.hash === hash)) throw new Error('同じコードがすでにあります。もう一度お試しください');
    const no = rs.reduce((m, r) => Math.max(m, r.no), 0) + 1;
    const now = new Date();
    sheet_().appendRow([no, name, code, now, '有効', memo, hash]);
    CacheService.getScriptCache().remove('codes');
    return { no, name, code, at: fmtDate_(now), status: '有効', memo };
  } finally {
    lock.releaseLock();
  }
}

/** 発行ページから呼ばれる：有効／無効の切り替え */
function setStatus(no, status) {
  guard_();
  if (status !== '有効' && status !== '無効') throw new Error('状態が正しくありません');
  const r = rows_().find(x => x.no === Number(no));
  if (!r) throw new Error('その番号が見つかりません');
  sheet_().getRange(r.row, COL.status).setValue(status);
  CacheService.getScriptCache().remove('codes');
  return { no: r.no, status };
}
