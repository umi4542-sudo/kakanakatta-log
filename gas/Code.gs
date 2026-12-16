/**
 * ことばの深海 ― 書かなかったことログ
 * サーバー側スクリプト
 *
 * - バインドされたスプレッドシートの「ログ」シートをデータベースとして使います
 * - カラム: ID | 作成日時 | 本文 | 感情タグ | ステータス(active / archived / released)
 *     active   … いまの水槽で泳いでいる
 *     archived … 水槽が20匹を超えたとき、古い順に保管庫へ移ったもの（過去の水槽として見られる）
 *     released … 「この記憶を海へ還す」で手放したもの
 * - 行は消さずに残します
 */

const SHEET_NAME = 'ログ';
const HEADERS = ['ID', '作成日時', '本文', '感情タグ', 'ステータス'];
const COL = { ID: 1, CREATED: 2, TEXT: 3, TAG: 4, STATUS: 5 };
const STATUS = { ACTIVE: 'active', ARCHIVED: 'archived', RELEASED: 'released' };
const MAX_ACTIVE = 20;
const MAX_LENGTH = 140;
// 感情タグ → 生まれる生き物
//   嫌われたくないから → 海水魚 / 負けた気がするから → イルカ / 自分だけのもの → シャチ
//   うまく言えないから → クジラ / 傷つけたくないから → ウミガメ / 言っても変わらないから → マンタ・エイ
//   （以前の名前のタグの行はそのまま残り、画面では新しい名前で表示されます）
const TAGS = ['嫌われたくないから', '負けた気がするから', '自分だけのもの', 'うまく言えないから', '傷つけたくないから', '言っても変わらないから'];

/* ------------------------------------------------------------------ */
/* Webアプリの入口                                                      */
/* ------------------------------------------------------------------ */

function doGet() {
  getSheet_(); // 初回アクセス時にシートとヘッダー行を用意
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ことばの深海')
    .setFaviconUrl('https://umi4542-sudo.github.io/kakanakatta-log/favicon-32.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** エディタから一度実行して、権限の承認とシート作成を済ませるための関数 */
function setup() {
  const sheet = getSheet_();
  Logger.log('「' + sheet.getName() + '」シートの準備ができました。');
}

/* ------------------------------------------------------------------ */
/* クライアントから呼ばれる関数（google.script.run）                     */
/* ------------------------------------------------------------------ */

/** active な記憶を古い順に返す */
function getActiveLogs() {
  const sheet = getSheet_();
  return activeSorted_(readRows_(sheet)).map(toClient_);
}

/** 保管庫（archived）の記憶を古い順に返す */
function getArchivedLogs() {
  const sheet = getSheet_();
  return readRows_(sheet)
    .filter(function (r) { return r.status === STATUS.ARCHIVED; })
    .sort(function (a, b) { return timeOf_(a.created) - timeOf_(b.created); })
    .map(toClient_);
}

/**
 * 新しい言葉を沈める
 * @return {{entry: Object, released: string[]}} 保存した記録と、保管庫へ移した記録のID
 */
function addLog(text, tag) {
  text = String(text == null ? '' : text).replace(/\r\n?/g, '\n').trim();
  tag = String(tag == null ? '' : tag);

  if (!text) throw new Error('本文が空です。');
  if (Array.from(text).length > MAX_LENGTH) throw new Error(MAX_LENGTH + '文字以内で入力してください。');
  if (TAGS.indexOf(tag) === -1) throw new Error('感情タグが正しくありません。');

  const lock = LockService.getUserLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const id = Utilities.getUuid();
    const now = new Date();
    const row = sheet.getLastRow() + 1;

    sheet.getRange(row, 1, 1, HEADERS.length).setValues([[id, now, '', tag, STATUS.ACTIVE]]);
    // 本文はリッチテキストとして書き込む（「=」始まりの数式化や、日付・数値への自動変換を防ぐ）
    sheet.getRange(row, COL.TEXT)
      .setNumberFormat('@')
      .setRichTextValue(SpreadsheetApp.newRichTextValue().setText(text).build());

    // 上限20件ルール：超えた分を古い順に保管庫（archived）へ
    const active = activeSorted_(readRows_(sheet));
    const released = [];
    let overflow = active.length - MAX_ACTIVE;
    for (let i = 0; i < active.length && overflow > 0; i++) {
      const r = active[i];
      if (r.id === id) continue;
      sheet.getRange(r.row, COL.STATUS).setValue(STATUS.ARCHIVED);
      released.push(r.id);
      overflow--;
    }
    SpreadsheetApp.flush();

    return {
      entry: { id: id, createdAt: now.toISOString(), text: text, tag: tag },
      released: released
    };
  } finally {
    lock.releaseLock();
  }
}

/** 指定した記憶を海へ還す（いまの水槽・保管庫のどちらからでも。ステータスを released に更新。行は残す） */
function releaseLog(id) {
  id = String(id == null ? '' : id);
  if (!id) throw new Error('IDが指定されていません。');

  const lock = LockService.getUserLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const target = readRows_(sheet).find(function (r) { return r.id === id; });
    if (!target) return { ok: false };
    if (target.status === STATUS.ACTIVE || target.status === STATUS.ARCHIVED) {
      sheet.getRange(target.row, COL.STATUS).setValue(STATUS.RELEASED);
      SpreadsheetApp.flush();
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* 内部処理                                                             */
/* ------------------------------------------------------------------ */

/**
 * アクセスしている人専用のスプレッドシートを返す
 * - 作成者本人：このスクリプトがバインドされたスプレッドシートを使う
 * - 友達：初回アクセス時に、その人のGoogleドライブへ専用のスプレッドシートを作る
 * 保存先IDは各ユーザーのユーザープロパティに記録されるので、他の人の記録は互いに見えません。
 */
function getSpreadsheet_() {
  const props = PropertiesService.getUserProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) { /* 削除された等 → 作り直す */ }
  }

  // 作成者本人ならバインド先をそのまま使う
  try {
    const bound = SpreadsheetApp.getActiveSpreadsheet();
    const me = Session.getEffectiveUser().getEmail();
    if (bound && me && bound.getOwner() && bound.getOwner().getEmail() === me) {
      props.setProperty('SPREADSHEET_ID', bound.getId());
      return bound;
    }
  } catch (e) { /* 友達はバインド先にアクセスできないので、ここに来る */ }

  // 友達用：自分のドライブに新しく作る
  const ss = SpreadsheetApp.create('ことばの深海');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

/** 「ログ」シートを取得。なければ作成し、ヘッダー行も用意する */
function getSheet_() {
  const ss = getSpreadsheet_();

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // 新規作成時の空の既定シート（「シート1」など）は片付ける
    ss.getSheets().forEach(function (s) {
      if (s.getName() !== SHEET_NAME && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
    });
  }

  const header = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  const isEmpty = header.every(function (v) { return v === '' || v === null; });
  if (isEmpty) {
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setValues([HEADERS])
      .setFontWeight('bold')
      .setBackground('#0b1a33')
      .setFontColor('#dfe8f3');
    sheet.setFrozenRows(1);
    sheet.getRange('B2:B').setNumberFormat('yyyy/MM/dd HH:mm:ss');
    sheet.getRange('C2:C').setNumberFormat('@').setWrap(true);
    sheet.setColumnWidth(COL.ID, 290);
    sheet.setColumnWidth(COL.CREATED, 160);
    sheet.setColumnWidth(COL.TEXT, 380);
    sheet.setColumnWidth(COL.TAG, 130);
    sheet.setColumnWidth(COL.STATUS, 100);
  }
  return sheet;
}

/** データ行をすべて読み込む */
function readRows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    const id = String(v[COL.ID - 1] || '').trim();
    if (!id) continue;
    rows.push({
      row: i + 2,
      id: id,
      created: toDate_(v[COL.CREATED - 1]),
      text: String(v[COL.TEXT - 1] == null ? '' : v[COL.TEXT - 1]),
      tag: String(v[COL.TAG - 1] || ''),
      status: String(v[COL.STATUS - 1] || '').trim().toLowerCase()
    });
  }
  return rows;
}

/** active のみを作成日時の古い順に並べる */
function activeSorted_(rows) {
  return rows
    .filter(function (r) { return r.status === STATUS.ACTIVE; })
    .sort(function (a, b) { return timeOf_(a.created) - timeOf_(b.created); });
}

/** クライアントへ返す形に変換（Date はそのまま渡せないので ISO 文字列に） */
function toClient_(r) {
  const t = timeOf_(r.created);
  return {
    id: r.id,
    createdAt: t ? new Date(t).toISOString() : '',
    text: r.text,
    tag: r.tag
  };
}

function toDate_(v) {
  if (v instanceof Date) return v;
  if (v === '' || v == null) return null;
  const d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function timeOf_(d) {
  return d && !isNaN(d.getTime()) ? d.getTime() : 0;
}
