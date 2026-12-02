/**
 * シート名・列名と、シートの読み書きの共通処理。
 * 名前が「_」で終わる関数は google.script.run から呼べない（非公開）。
 */

const SHEET = {
  STAFF: 'スタッフ',
  RESPONSE: '回答',
  SHIFT: 'シフト',
  VENUE: '会場',
  SLOT: '枠',
  SETTING: '設定',
};

const HEADERS = {
  STAFF: ['スタッフID', '氏名', 'メール', '電話', '語学', '前回会場', '備考', 'トークン', '招待送信日時', 'リマインド送信日時'],
  RESPONSE: ['スタッフID', '氏名', '出欠', '希望枠', '希望会場', '希望ポジション', '語学', 'メッセージ', '回答日時'],
  VENUE: ['会場名', 'リーダー名', 'リーダーメール', '閲覧キー'],
  SLOT: ['枠ID', '表示名'],
  SHIFT_FIXED: ['スタッフID', '氏名', '会場', 'ポジション'],
};

const ATTEND = '参加';
const ABSENT = '不参加';
const LIST_SEPARATOR = '、';

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  const sheet = ss_().getSheetByName(name);
  if (!sheet) throw new Error(`シート「${name}」がありません。メニューの「初期設定」を実行してください。`);
  return sheet;
}

/** シートを見出し付きのオブジェクト配列として読む。_row にシート上の行番号を入れる。 */
function readTable_(name) {
  const values = sheet_(name).getDataRange().getValues();
  if (values.length === 0) return { headers: [], rows: [] };
  const headers = values[0].map(String);
  const rows = values.slice(1)
    .map((line, i) => {
      const obj = { _row: i + 2 };
      headers.forEach((h, j) => { obj[h] = line[j]; });
      return obj;
    })
    .filter((obj) => headers.some((h) => obj[h] !== '' && obj[h] !== null));
  return { headers, rows };
}

/** 見出し行（シート上の実際の列順）に合わせて、2行目以降を書き直す。 */
function writeTable_(name, rows) {
  const sheet = sheet_(name);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  if (rows.length === 0) return;
  const values = rows.map((obj) => headers.map((h) => (obj[h] === undefined || obj[h] === null ? '' : obj[h])));
  sheet.getRange(2, 1, values.length, headers.length).setValues(values);
}

function getSettings_() {
  const settings = {};
  const sheet = ss_().getSheetByName(SHEET.SETTING);
  if (!sheet) return settings;
  sheet.getDataRange().getValues().slice(1).forEach(([key, value]) => {
    if (key) settings[String(key).trim()] = value;
  });
  return settings;
}

function getVenues_() {
  return readTable_(SHEET.VENUE).rows
    .filter((v) => v['会場名'])
    .map((v) => ({
      name: String(v['会場名']).trim(),
      leaderName: String(v['リーダー名'] || ''),
      leaderEmail: String(v['リーダーメール'] || '').trim(),
      viewKey: String(v['閲覧キー'] || ''),
    }));
}

function getSlots_() {
  return readTable_(SHEET.SLOT).rows
    .filter((s) => s['枠ID'])
    .map((s) => ({ id: String(s['枠ID']).trim(), label: String(s['表示名'] || s['枠ID']) }));
}

function getPositions_() {
  return splitList_(getSettings_()['ポジション']);
}

function splitList_(value) {
  return String(value || '').split(/[,、，]/).map((s) => s.trim()).filter(Boolean);
}

function getWebAppUrl_() {
  const url = String(getSettings_()['WebアプリURL'] || '').trim();
  if (!url) throw new Error('「設定」シートの「WebアプリURL」が空です。デプロイ後のURLを入力してください。');
  return url;
}

function newKey_() {
  return Utilities.getUuid().replace(/-/g, '');
}

/** シフトシートの見出し「表示名（枠ID）」から枠IDを取り出す。 */
function slotIdFromHeader_(header) {
  const m = String(header).match(/（([^（）]+)）$/);
  return m ? m[1] : null;
}

function slotHeader_(slot) {
  return `${slot.label}（${slot.id}）`;
}

/** シフトシートを { スタッフID: {venue, position, slots[]} } として読む。 */
function readShift_() {
  const { headers, rows } = readTable_(SHEET.SHIFT);
  const slotCols = headers.map((h) => ({ header: h, id: slotIdFromHeader_(h) })).filter((c) => c.id);
  const result = {};
  rows.forEach((r) => {
    const id = String(r['スタッフID'] || '').trim();
    if (!id) return;
    result[id] = {
      id,
      name: String(r['氏名'] || ''),
      venue: String(r['会場'] || '').trim(),
      position: String(r['ポジション'] || '').trim(),
      slots: slotCols.filter((c) => r[c.header] !== '' && r[c.header] !== false && r[c.header] !== 0).map((c) => c.id),
    };
  });
  return result;
}

function formatDate_(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date)) return String(value);
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy/MM/dd');
}

/** HTML テンプレートからファイルを読み込む（共通スタイル用）。 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
