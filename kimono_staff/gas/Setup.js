/**
 * メニュー・初期設定・管理者チェック。
 */

const DEFAULT_SETTINGS = [
  ['イベント名', '東京キモノショー2027'],
  ['回答締切', ''],
  ['WebアプリURL', ''],
  ['管理者メール', ''],
  ['ポジション', '受付、誘導、スタイル、マルシェ、ステージ'],
  ['差出人名', '東京キモノショー ボランティア事務局'],
  ['問い合わせ先', ''],
  ['全体閲覧キー', ''],
];

// 2024年の実績をもとにした初期値。日付が決まったら「枠」シートの表示名を書き換える。
const DEFAULT_SLOTS = [
  ['IN', '搬入日'],
  ['D1AM', '1日目 午前'],
  ['D1PM', '1日目 午後'],
  ['D2AM', '2日目 午前'],
  ['D2PM', '2日目 午後'],
  ['D3AM', '3日目 午前'],
  ['D3PM', '3日目 午後'],
  ['OUT', '搬出日'],
];

const DEFAULT_VENUES = ['綿商会館', 'サンライズ', '田源ビル', 'ブルーミング中西', '会場5（名称を入力）'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('スタッフ管理')
    .addItem('① 初期設定（シート作成）', 'setupSheets')
    .addSeparator()
    .addItem('② 出欠確認メールを送信（未送信の人のみ）', 'sendInvitations')
    .addItem('③ 未回答の人にリマインド', 'sendReminders')
    .addSeparator()
    .addItem('④ シフト作成画面を開く', 'openShiftEditor')
    .addItem('⑤ シフト確定メールを送信', 'sendShiftNotices')
    .addSeparator()
    .addItem('会場別の閲覧リンクを表示', 'showViewLinks')
    .addToUi();
}

/**
 * 実行者が「設定」シートの管理者メールに含まれているか確認する。
 * Webアプリ経由（匿名アクセス）ではメールが取れないため、必ず拒否される。
 */
function assertAdmin_(allowBootstrap) {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const admins = splitList_(getSettings_()['管理者メール']).map((e) => e.toLowerCase());
  if (admins.length === 0 && allowBootstrap && email) return email;
  if (!email || admins.indexOf(email) < 0) {
    throw new Error('この操作は管理者のみ実行できます。（「設定」シートの「管理者メール」に登録してください）');
  }
  return email;
}

function setupSheets() {
  const me = assertAdmin_(true);
  const ss = ss_();

  const ensure = (name, headers) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f3e5f5');
      sheet.setFrozenRows(1);
    }
    return sheet;
  };

  const setting = ensure(SHEET.SETTING, ['項目', '値']);
  const existing = getSettings_();
  DEFAULT_SETTINGS.forEach(([key, value]) => {
    if (!(key in existing)) setting.appendRow([key, value]);
  });
  const current = getSettings_();
  if (!current['管理者メール']) setSettingValue_('管理者メール', me);
  if (!current['全体閲覧キー']) setSettingValue_('全体閲覧キー', newKey_());
  setting.setColumnWidth(1, 140).setColumnWidth(2, 420);

  ensure(SHEET.STAFF, HEADERS.STAFF);
  ensure(SHEET.RESPONSE, HEADERS.RESPONSE);

  const slotSheet = ensure(SHEET.SLOT, HEADERS.SLOT);
  if (slotSheet.getLastRow() === 1) {
    slotSheet.getRange(2, 1, DEFAULT_SLOTS.length, 2).setValues(DEFAULT_SLOTS);
  }

  const venueSheet = ensure(SHEET.VENUE, HEADERS.VENUE);
  if (venueSheet.getLastRow() === 1) {
    venueSheet.getRange(2, 1, DEFAULT_VENUES.length, 1).setValues(DEFAULT_VENUES.map((v) => [v]));
  }
  fillViewKeys_();

  ensure(SHEET.SHIFT, HEADERS.SHIFT_FIXED.concat(getSlots_().map(slotHeader_)));

  ['Sheet1', 'シート1'].forEach((n) => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  SpreadsheetApp.getUi().alert(
    '初期設定が完了しました。\n\n' +
    '次にやること:\n' +
    '1.「スタッフ」シートに名簿を取り込む\n' +
    '2.「枠」「会場」シートを今年の内容に直す（リーダー名・メールも）\n' +
    '3. Webアプリとしてデプロイし、URLを「設定」シートに入れる'
  );
}

function setSettingValue_(key, value) {
  const sheet = sheet_(SHEET.SETTING);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function fillViewKeys_() {
  const table = readTable_(SHEET.VENUE);
  let changed = false;
  table.rows.forEach((v) => {
    if (v['会場名'] && !v['閲覧キー']) {
      v['閲覧キー'] = newKey_();
      changed = true;
    }
  });
  if (changed) writeTable_(SHEET.VENUE, table.rows);
}

/** スタッフIDとトークン（個人別フォームURL用）が無い行に発行する。 */
function ensureStaffIds_() {
  const table = readTable_(SHEET.STAFF);
  let maxNumber = 0;
  table.rows.forEach((r) => {
    const m = String(r['スタッフID'] || '').match(/^S(\d+)$/);
    if (m) maxNumber = Math.max(maxNumber, Number(m[1]));
  });
  let changed = false;
  table.rows.forEach((r) => {
    if (!r['氏名']) return;
    if (!r['スタッフID']) {
      maxNumber += 1;
      r['スタッフID'] = 'S' + String(maxNumber).padStart(3, '0');
      changed = true;
    }
    if (!r['トークン']) {
      r['トークン'] = newKey_();
      changed = true;
    }
  });
  if (changed) writeTable_(SHEET.STAFF, table.rows);
  return table.rows.filter((r) => r['氏名']);
}

function showViewLinks() {
  assertAdmin_();
  fillViewKeys_();
  const url = getWebAppUrl_();
  const all = String(getSettings_()['全体閲覧キー'] || '');
  const lines = getVenues_().map((v) => `<p><b>${escapeHtml_(v.name)}</b><br><a href="${url}?k=${v.viewKey}" target="_blank">${url}?k=${v.viewKey}</a></p>`);
  if (all) lines.unshift(`<p><b>全会場（リーダー・管理者向け）</b><br><a href="${url}?k=${all}" target="_blank">${url}?k=${all}</a></p>`);
  const html = HtmlService.createHtmlOutput(
    `<div style="font-family:sans-serif;font-size:13px;word-break:break-all">${lines.join('')}` +
    '<p style="color:#888">リンクを知っている人は誰でも閲覧できます（編集はできません）。キーを変えたいときは「会場」シートの閲覧キーを消して、このメニューを再実行してください。</p></div>'
  ).setWidth(560).setHeight(460);
  SpreadsheetApp.getUi().showModalDialog(html, '会場別の閲覧リンク');
}

function escapeHtml_(value) {
  return String(value).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}
