/**
 * 一斉メール（出欠確認・リマインド・シフト確定）。
 * 無料のGoogleアカウントは1日100通まで。上限に達したら、残りは翌日に同じメニューを実行すれば続きから送られる。
 */

function sendInvitations() {
  assertAdmin_();
  const ui = SpreadsheetApp.getUi();
  const url = getWebAppUrl_();
  const staff = ensureStaffIds_();
  const targets = staff.filter((r) => r['メール'] && !r['招待送信日時']);
  if (targets.length === 0) {
    ui.alert('未送信の人はいません。');
    return;
  }
  const answer = ui.alert(`${targets.length} 名に出欠確認メールを送信します。よろしいですか？`, ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;

  const result = sendToRows_(targets, '招待送信日時', (r) => buildInvitation_(r, url, false));
  ui.alert(result);
}

function sendReminders() {
  assertAdmin_();
  const ui = SpreadsheetApp.getUi();
  const url = getWebAppUrl_();
  const answered = new Set(readTable_(SHEET.RESPONSE).rows.map((r) => String(r['スタッフID'])));
  const targets = ensureStaffIds_().filter((r) => r['メール'] && r['招待送信日時'] && !answered.has(String(r['スタッフID'])));
  if (targets.length === 0) {
    ui.alert('未回答の人はいません。');
    return;
  }
  const answer = ui.alert(`未回答の ${targets.length} 名にリマインドを送信します。よろしいですか？`, ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;

  const result = sendToRows_(targets, 'リマインド送信日時', (r) => buildInvitation_(r, url, true));
  ui.alert(result);
}

/** 1通ずつ送り、送れた行に送信日時を記録する。途中で止まっても送信済みは記録される。 */
function sendToRows_(targets, stampColumn, build) {
  const settings = getSettings_();
  const quota = MailApp.getRemainingDailyQuota();
  const sentIds = new Set();
  const errors = [];
  try {
    for (const r of targets) {
      if (sentIds.size >= quota) break;
      try {
        const mail = build(r);
        MailApp.sendEmail({ to: String(r['メール']).trim(), subject: mail.subject, body: mail.body, name: settings['差出人名'] || undefined });
        sentIds.add(String(r['スタッフID']));
      } catch (e) {
        errors.push(`${r['氏名']}: ${e.message}`);
      }
    }
  } finally {
    const table = readTable_(SHEET.STAFF);
    const now = new Date();
    table.rows.forEach((row) => {
      if (sentIds.has(String(row['スタッフID']))) row[stampColumn] = now;
    });
    writeTable_(SHEET.STAFF, table.rows);
  }
  const rest = targets.length - sentIds.size - errors.length;
  let message = `${sentIds.size} 名に送信しました。`;
  if (rest > 0) message += `\n本日の送信上限に達したため ${rest} 名が未送信です。明日もう一度同じメニューを実行してください。`;
  if (errors.length) message += `\n\n送信できなかった人:\n${errors.join('\n')}`;
  return message;
}

function buildInvitation_(r, url, isReminder) {
  const s = getSettings_();
  const event = s['イベント名'] || 'イベント';
  const deadline = s['回答締切'] ? `回答締切: ${formatDate_(s['回答締切'])}\n` : '';
  const contact = s['問い合わせ先'] ? `\nお問い合わせ: ${s['問い合わせ先']}\n` : '';
  const subject = `${isReminder ? '【再送】' : ''}${event} ボランティアスタッフ 出欠確認のお願い`;
  const body =
`${r['氏名']} 様

${isReminder ? 'まだご回答をいただいていない方にお送りしています。行き違いの際はご容赦ください。\n\n' : ''}いつも${event.replace(/\d{4}$/, '')}にご協力いただき、ありがとうございます。
今年もボランティアスタッフを募集いたします。
下記の専用ページから、参加・不参加と、ご希望の日時・場所をお知らせください。

▼ あなた専用の回答ページ
${url}?t=${r['トークン']}

${deadline}※このリンクはあなた専用です。他の方には転送しないでください。
※回答後も、同じリンクから何度でも修正できます。
${contact}
${s['差出人名'] || ''}
`;
  return { subject, body };
}

function sendShiftNotices() {
  assertAdmin_();
  const ui = SpreadsheetApp.getUi();
  const s = getSettings_();
  const url = getWebAppUrl_();
  const slots = getSlots_();
  const slotLabel = Object.fromEntries(slots.map((x) => [x.id, x.label]));
  const venues = getVenues_();
  const venueByName = Object.fromEntries(venues.map((v) => [v.name, v]));
  const shift = Object.values(readShift_()).filter((x) => x.venue && x.slots.length);
  const staffById = Object.fromEntries(readTable_(SHEET.STAFF).rows.map((r) => [String(r['スタッフID']), r]));

  const mails = [];
  shift.forEach((x) => {
    const st = staffById[x.id];
    if (!st || !st['メール']) return;
    const v = venueByName[x.venue] || { leaderName: '', viewKey: '' };
    const lines = slots.filter((sl) => x.slots.includes(sl.id)).map((sl) => `・${sl.label}`).join('\n');
    mails.push({
      to: String(st['メール']).trim(),
      subject: `${s['イベント名']} シフトのお知らせ`,
      body:
`${st['氏名']} 様

${s['イベント名']} のシフトが決まりましたのでお知らせします。

■ 担当場所: ${x.venue}${x.position ? `（${x.position}）` : ''}
■ リーダー: ${v.leaderName || '未定'}
■ 出勤日時:
${lines}

▼ ${x.venue} のメンバーとシフト
${url}?k=${v.viewKey}

都合が悪くなった場合は、お早めにリーダーまたは事務局までご連絡ください。
${s['問い合わせ先'] ? `お問い合わせ: ${s['問い合わせ先']}\n` : ''}
${s['差出人名'] || ''}
`,
    });
  });

  venues.filter((v) => v.leaderEmail).forEach((v) => {
    const members = shift.filter((x) => x.venue === v.name);
    const bySlot = slots.map((sl) => {
      const names = members.filter((x) => x.slots.includes(sl.id)).map((x) => x.name);
      return `■ ${sl.label}（${names.length}名）\n${names.join('、') || '—'}`;
    }).join('\n\n');
    mails.push({
      to: v.leaderEmail,
      subject: `${s['イベント名']} 【リーダー用】${v.name} のシフト`,
      body:
`${v.leaderName || 'リーダー'} 様

${v.name} のシフトをお送りします。メンバーには個別にシフトのメールを送っています。

${bySlot}

▼ ${v.name} のシフト（最新版はこちら）
${url}?k=${v.viewKey}

${s['差出人名'] || ''}
`,
    });
  });

  if (mails.length === 0) {
    ui.alert('送信対象がありません。シフト作成画面で会場と枠を割り当ててください。');
    return;
  }
  const quota = MailApp.getRemainingDailyQuota();
  if (mails.length > quota) {
    ui.alert(`送信予定 ${mails.length} 通に対して、本日の残り送信可能数は ${quota} 通です。\n明日実行するか、Google Workspace のアカウントで実行してください。`);
    return;
  }
  const answer = ui.alert(`スタッフとリーダーに計 ${mails.length} 通のシフト確定メールを送信します。よろしいですか？`, ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;

  const errors = [];
  mails.forEach((m) => {
    try {
      MailApp.sendEmail({ to: m.to, subject: m.subject, body: m.body, name: s['差出人名'] || undefined });
    } catch (e) {
      errors.push(`${m.to}: ${e.message}`);
    }
  });
  ui.alert(`${mails.length - errors.length} 通送信しました。${errors.length ? '\n\n失敗:\n' + errors.join('\n') : ''}`);
}
