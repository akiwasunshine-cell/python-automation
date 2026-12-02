/**
 * Webアプリ（スタッフ向け）。
 *   ?t=トークン  … 個人別の出欠フォーム（本人の回答だけ書き換えられる）
 *   ?k=閲覧キー  … 会場別のシフト閲覧（読み取り専用・連絡先は表示しない）
 */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.t) return renderForm_(String(p.t));
  if (p.k) return renderView_(String(p.k));
  return page_('Message', { title: 'ページが見つかりません', message: 'メールに記載されたリンクから開いてください。' });
}

function page_(file, data) {
  const template = HtmlService.createTemplateFromFile(file);
  // </script> による埋め込み崩れを防ぐため < をエスケープして渡す
  template.data = JSON.stringify(data).replace(/</g, '\\u003c');
  return template.evaluate()
    .setTitle(String(getSettings_()['イベント名'] || 'スタッフ'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function findStaffByToken_(token) {
  if (!token || token.length < 16) return null;
  return readTable_(SHEET.STAFF).rows.find((r) => String(r['トークン']) === token) || null;
}

function isClosed_() {
  const deadline = getSettings_()['回答締切'];
  if (!deadline) return false;
  const end = new Date(deadline);
  if (isNaN(end)) return false;
  end.setHours(23, 59, 59, 999);
  return new Date() > end;
}

function renderForm_(token) {
  const staff = findStaffByToken_(token);
  if (!staff) {
    return page_('Message', { title: 'リンクが無効です', message: 'お手数ですが、事務局までお問い合わせください。' });
  }
  const s = getSettings_();
  const response = readTable_(SHEET.RESPONSE).rows.find((r) => String(r['スタッフID']) === String(staff['スタッフID']));
  return page_('Form', {
    token,
    event: s['イベント名'] || '',
    deadline: formatDate_(s['回答締切']),
    contact: s['問い合わせ先'] || '',
    closed: isClosed_(),
    name: staff['氏名'],
    slots: getSlots_(),
    venues: getVenues_().map((v) => v.name),
    positions: getPositions_(),
    answer: response ? {
      attendance: response['出欠'],
      slots: splitList_(response['希望枠']),
      venues: splitList_(response['希望会場']),
      positions: splitList_(response['希望ポジション']),
      language: response['語学'] || '',
      message: response['メッセージ'] || '',
    } : { language: staff['語学'] || '' },
  });
}

/** フォームからの送信。トークンが一致する本人の行だけを追加・更新する。 */
function submitResponse(token, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const staff = findStaffByToken_(String(token || ''));
    if (!staff) throw new Error('リンクが無効です。');
    if (isClosed_()) throw new Error('回答の受付は締め切りました。変更は事務局へご連絡ください。');

    const p = payload || {};
    const attendance = p.attendance === ATTEND ? ATTEND : p.attendance === ABSENT ? ABSENT : null;
    if (!attendance) throw new Error('参加・不参加を選んでください。');

    const pick = (values, allowed) => (Array.isArray(values) ? values : []).map(String).filter((v) => allowed.includes(v));
    const slotIds = getSlots_().map((x) => x.id);
    const venueNames = getVenues_().map((v) => v.name).concat(['どこでも']);
    const slots = attendance === ATTEND ? pick(p.slots, slotIds) : [];
    if (attendance === ATTEND && slots.length === 0) throw new Error('参加できる日時を1つ以上選んでください。');

    const row = {
      'スタッフID': staff['スタッフID'],
      '氏名': staff['氏名'],
      '出欠': attendance,
      '希望枠': slots.join(LIST_SEPARATOR),
      '希望会場': attendance === ATTEND ? pick(p.venues, venueNames).join(LIST_SEPARATOR) : '',
      '希望ポジション': attendance === ATTEND ? pick(p.positions, getPositions_().concat(['希望なし'])).join(LIST_SEPARATOR) : '',
      '語学': String(p.language || '').slice(0, 100),
      'メッセージ': String(p.message || '').slice(0, 1000),
      '回答日時': new Date(),
    };
    // 先頭が = + - @ の文字列は数式として解釈されないようにする
    ['語学', 'メッセージ'].forEach((k) => { if (/^[=+\-@]/.test(row[k])) row[k] = "'" + row[k]; });

    const table = readTable_(SHEET.RESPONSE);
    const index = table.rows.findIndex((r) => String(r['スタッフID']) === String(staff['スタッフID']));
    if (index >= 0) table.rows[index] = row; else table.rows.push(row);
    writeTable_(SHEET.RESPONSE, table.rows);
    return { ok: true, attendance };
  } finally {
    lock.releaseLock();
  }
}

function renderView_(key) {
  const s = getSettings_();
  const venues = getVenues_();
  const isAll = s['全体閲覧キー'] && key === String(s['全体閲覧キー']);
  const targets = isAll ? venues : venues.filter((v) => v.viewKey && v.viewKey === key);
  if (targets.length === 0) {
    return page_('Message', { title: 'リンクが無効です', message: '最新のリンクをリーダーまたは事務局にご確認ください。' });
  }
  const shift = Object.values(readShift_()).filter((x) => x.venue);
  const staffById = Object.fromEntries(readTable_(SHEET.STAFF).rows.map((r) => [String(r['スタッフID']), r]));
  return page_('View', {
    event: s['イベント名'] || '',
    slots: getSlots_(),
    updated: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
    venues: targets.map((v) => ({
      name: v.name,
      leader: v.leaderName,
      members: shift.filter((x) => x.venue === v.name).map((x) => ({
        name: x.name,
        position: x.position,
        language: staffById[x.id] ? String(staffById[x.id]['語学'] || '') : '',
        slots: x.slots,
      })),
    })),
  });
}
