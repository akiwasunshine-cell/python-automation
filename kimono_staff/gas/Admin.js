/**
 * 管理者向けシフト作成画面（スプレッドシートのダイアログ）。
 * どの関数も最初に管理者チェックを行う。
 */

function openShiftEditor() {
  assertAdmin_();
  const html = HtmlService.createTemplateFromFile('ShiftEditor').evaluate().setWidth(1280).setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'シフト作成（参加者のみ表示）');
}

function getShiftEditorData() {
  assertAdmin_();
  const staffById = Object.fromEntries(readTable_(SHEET.STAFF).rows.map((r) => [String(r['スタッフID']), r]));
  const shift = readShift_();
  const responses = readTable_(SHEET.RESPONSE).rows;
  const attending = responses.filter((r) => r['出欠'] === ATTEND);
  const attendingIds = new Set(attending.map((r) => String(r['スタッフID'])));

  const people = attending.map((r) => {
    const id = String(r['スタッフID']);
    const st = staffById[id] || {};
    const current = shift[id] || {};
    return {
      id,
      name: String(r['氏名']),
      language: String(r['語学'] || st['語学'] || ''),
      previous: String(st['前回会場'] || ''),
      note: String(st['備考'] || ''),
      message: String(r['メッセージ'] || ''),
      wishSlots: splitList_(r['希望枠']),
      wishVenues: splitList_(r['希望会場']),
      wishPositions: splitList_(r['希望ポジション']),
      venue: current.venue || '',
      position: current.position || '',
      slots: current.slots || [],
    };
  });

  return {
    slots: getSlots_(),
    venues: getVenues_().map((v) => v.name),
    positions: getPositions_(),
    people,
    counts: {
      staff: Object.keys(staffById).length,
      answered: responses.length,
      attending: attending.length,
      absent: responses.filter((r) => r['出欠'] === ABSENT).length,
    },
    // 一度シフトに入れたが、その後「不参加」に変わった人
    dropped: Object.values(shift).filter((x) => !attendingIds.has(x.id) && (x.venue || x.slots.length)).map((x) => x.name),
  };
}

function saveShift(assignments) {
  assertAdmin_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const slots = getSlots_();
    const slotIds = slots.map((s) => s.id);
    const venues = getVenues_().map((v) => v.name);
    const positions = getPositions_();
    const attending = Object.fromEntries(
      readTable_(SHEET.RESPONSE).rows.filter((r) => r['出欠'] === ATTEND).map((r) => [String(r['スタッフID']), String(r['氏名'])])
    );

    const rows = (Array.isArray(assignments) ? assignments : [])
      .filter((a) => a && attending[String(a.id)])
      .map((a) => ({
        id: String(a.id),
        venue: venues.includes(a.venue) ? a.venue : '',
        position: positions.includes(a.position) ? a.position : '',
        slots: (Array.isArray(a.slots) ? a.slots : []).filter((s) => slotIds.includes(s)),
      }))
      .filter((a) => a.venue || a.slots.length);

    // 見出しは「枠」シートに合わせて毎回作り直す
    const sheet = sheet_(SHEET.SHIFT);
    const headers = HEADERS.SHIFT_FIXED.concat(slots.map(slotHeader_));
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f3e5f5');
    sheet.setFrozenRows(1);
    if (rows.length) {
      const order = Object.fromEntries(venues.map((v, i) => [v, i]));
      rows.sort((a, b) => (order[a.venue] ?? 99) - (order[b.venue] ?? 99) || attending[a.id].localeCompare(attending[b.id], 'ja'));
      const values = rows.map((a) => [a.id, attending[a.id], a.venue, a.position].concat(slotIds.map((s) => (a.slots.includes(s) ? 1 : ''))));
      sheet.getRange(2, 1, values.length, headers.length).setValues(values);
    }
    return { ok: true, saved: rows.length, savedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HH:mm:ss') };
  } finally {
    lock.releaseLock();
  }
}
