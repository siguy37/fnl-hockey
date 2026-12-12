/**
 * FNL Roller Hockey — back end for the website.
 * Lives inside the "FNL Roller hockey 2027" Google Sheet (Extensions → Apps Script).
 * The sheet stays the master: the site reads and writes these tabs:
 *   "Schedule", "Player Availability", "Contact / Signup"
 * and writes a "Week N Teams & Schedule" tab when you save teams.
 */

const CFG = {
  LEAGUE: 'FNL Roller Hockey',
  SITE_URL: 'https://siguy37.github.io/fnl-hockey/',
  ADMIN_EMAIL: 'simon@eatrevelkitchen.com',
  // Reminders only go out when the next game night is this many days away or fewer.
  REMIND_DAYS_AHEAD: 14,
  TEAM_NAMES: ['Captain America', 'Hawk Eye', 'Dead Pool', 'Thing'],
  SLOTS: ['6:00-6:15', '6:20-6:35', '6:40-6:55', '7:00-7:15', '7:20-7:35', '7:40-7:55', '8:00-8:15', '8:20-8:35']
};

// Contact / Signup columns (1-based)
const C = { FIRST: 3, LAST: 4, POS: 5, BIRTH: 6, DAD_EMAIL: 7, MOM_EMAIL: 8, DAD_PHONE: 9, MOM_PHONE: 10, NOTES: 11, CODE: 12, SKILL: 13, STATUS: 14 };
const CONTACT_HEADER_ROW = 2;
const AVAIL_FIRST_WEEK_COL = 4; // column D

/* ------------------------------------------------------------------ */
/* Menu + setup                                                        */
/* ------------------------------------------------------------------ */

function onOpen() {
  // Keep the older "FNL Weekly Team Generator" menu working if it's in this project.
  try { if (typeof onOpenTeamGenerator_ === 'function') onOpenTeamGenerator_(); } catch (e) {}
  SpreadsheetApp.getUi().createMenu('FNL Hockey')
    .addItem('Set up / repair the site', 'setup')
    .addItem('Send availability reminders now', 'sendRemindersFromMenu')
    .addItem('Change admin PIN', 'changePin')
    .addToUi();
}

function setup() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();

  if (!props.getProperty('ADMIN_PIN')) changePin();

  // 1. Link-code + skill columns on Contact / Signup
  const cs = sheet_('Contact / Signup');
  cs.getRange(CONTACT_HEADER_ROW, C.CODE).setValue('Link code');
  cs.getRange(CONTACT_HEADER_ROW, C.SKILL).setValue('Skill 1-5 (private)');
  cs.getRange(CONTACT_HEADER_ROW, C.STATUS).setValue('Status (Regular / Sub / New)');
  const last = cs.getLastRow();
  if (last > CONTACT_HEADER_ROW) {
    const rng = cs.getRange(CONTACT_HEADER_ROW + 1, 1, last - CONTACT_HEADER_ROW, C.STATUS);
    const v = rng.getValues();
    v.forEach((r, i) => {
      const hasName = String(r[C.FIRST - 1]).trim() || String(r[C.LAST - 1]).trim();
      if (hasName && !String(r[C.CODE - 1]).trim()) {
        cs.getRange(CONTACT_HEADER_ROW + 1 + i, C.CODE).setValue(newCode_());
      }
      if (hasName && !String(r[C.STATUS - 1]).trim()) cs.getRange(CONTACT_HEADER_ROW + 1 + i, C.STATUS).setValue('Regular');
    });
  }

  // 2. Availability headers to match the 2027 Schedule tab
  const weeks = gameWeeks_();
  const av = sheet_('Player Availability');
  const hr = availHeaderRow_(av);
  const heads = weeks.map(w => 'Week ' + w.num + ' ' + Utilities.formatDate(w.dateObj, tz_(), 'MMM d'));
  av.getRange(hr, AVAIL_FIRST_WEEK_COL, 1, heads.length).setValues([heads]);

  // 3. Last season's marks?
  const ans = ui.alert('Clear old In/Out marks?',
    'The Player Availability tab still has In/Out marks from the last sheet. Clear them so families fill in 2027 fresh? (Names stay.)',
    ui.ButtonSet.YES_NO);
  if (ans === ui.Button.YES) {
    const rows = availRows_(av).map(r => r.row);
    rows.forEach(r => av.getRange(r, AVAIL_FIRST_WEEK_COL, 1, weeks.length).clearContent());
  }

  // 4. Monday + Wednesday reminder triggers (9 am, script time zone)
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendReminders').forEach(t => ScriptApp.deleteTrigger(t));
  [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.WEDNESDAY].forEach(d =>
    ScriptApp.newTrigger('sendReminders').timeBased().onWeekDay(d).atHour(9).create());

  ui.alert('FNL Hockey is set up',
    'Link codes added, availability headers updated, and Monday/Wednesday 9 am reminders scheduled.\n\n' +
    'Next: Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone) and send Claude the web app URL.',
    ui.ButtonSet.OK);
}

function changePin() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Admin PIN', 'Pick a PIN for the admin page (4+ characters):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pin = r.getResponseText().trim();
  if (pin.length < 4) { ui.alert('PIN must be at least 4 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', pin);
  ui.alert('Admin PIN saved.');
}

/* ------------------------------------------------------------------ */
/* Web API                                                             */
/* ------------------------------------------------------------------ */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'public') return json_(publicData_());
    if (p.action === 'player') return json_(playerData_(p.code));
    return json_({ ok: true, league: CFG.LEAGUE });
  } catch (err) { return json_({ error: String(err.message || err) }); }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (x) { return json_({ error: 'Bad request' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    switch (b.action) {
      case 'setAvail': return json_(setAvailByCode_(b.code, b.week, b.value));
      case 'signup': return json_(signup_(b));
    }
    if (!isAdmin_(b.pin)) return json_({ error: 'Wrong PIN' });
    switch (b.action) {
      case 'admin': return json_(adminData_());
      case 'adminSetAvail': return json_(setAvailByRow_(b.contactRow, b.week, b.value));
      case 'setSkill': return json_(setSkill_(b.contactRow, b.skill));
      case 'setStatus': return json_(setStatus_(b.contactRow, b.status));
      case 'askSubs': return json_(askSubs_(b.week, b.contactRows));
      case 'saveTeams': return json_(saveTeams_(b.week, b.teams, b.games));
      case 'remind': return json_(sendReminders(b.week));
    }
    return json_({ error: 'Unknown action' });
  } catch (err) {
    return json_({ error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ------------------------------------------------------------------ */
/* Data                                                                */
/* ------------------------------------------------------------------ */

function publicData_() {
  return { league: CFG.LEAGUE, nights: allNights_(), notes: scheduleNotes_() };
}

function playerData_(code) {
  const p = loadPlayers_().find(x => x.code && x.code === String(code || '').trim());
  if (!p) return { error: 'That link is not valid. Ask Simon for your player link.' };
  const weeks = gameWeeks_().map(w => ({ num: w.num, date: w.date }));
  const posted = postedTeams_();
  return {
    league: CFG.LEAGUE,
    player: { first: p.first, last: p.last, goalie: p.goalie, status: p.status },
    weeks, avail: p.avail,
    nights: allNights_(), notes: scheduleNotes_(),
    teams: posted
  };
}

function adminData_() {
  const players = loadPlayers_();
  return {
    league: CFG.LEAGUE,
    siteUrl: CFG.SITE_URL,
    weeks: gameWeeks_().map(w => ({ num: w.num, date: w.date })),
    nights: allNights_(),
    players,
    teams: postedTeams_(),
    teamNames: CFG.TEAM_NAMES,
    slots: CFG.SLOTS,
    remindDaysAhead: CFG.REMIND_DAYS_AHEAD
  };
}

function loadPlayers_() {
  const weeks = gameWeeks_();
  const cs = sheet_('Contact / Signup');
  const last = cs.getLastRow();
  if (last <= CONTACT_HEADER_ROW) return [];
  const v = cs.getRange(CONTACT_HEADER_ROW + 1, 1, last - CONTACT_HEADER_ROW, C.STATUS).getValues();

  const av = sheet_('Player Availability');
  const aRows = availRows_(av);
  const aVals = aRows.length ? av.getRange(1, 1, av.getLastRow(), AVAIL_FIRST_WEEK_COL - 1 + weeks.length).getValues() : [];
  const byName = {};
  aRows.forEach(r => {
    const vals = aVals[r.row - 1].slice(AVAIL_FIRST_WEEK_COL - 1, AVAIL_FIRST_WEEK_COL - 1 + weeks.length).map(normAvail_);
    byName[key_(r.first, r.last)] = { row: r.row, avail: vals };
    if (!byName[key_(r.last, r.first)]) byName[key_(r.last, r.first)] = { row: r.row, avail: vals };
  });

  const out = [];
  v.forEach((r, i) => {
    const first = clean_(r[C.FIRST - 1]), lastN = clean_(r[C.LAST - 1]);
    if (!first && !lastN) return;
    const a = byName[key_(first, lastN)];
    out.push({
      contactRow: CONTACT_HEADER_ROW + 1 + i,
      first, last: lastN,
      goalie: /goal/i.test(String(r[C.POS - 1])),
      birth: clean_(r[C.BIRTH - 1]),
      dadEmail: clean_(r[C.DAD_EMAIL - 1]), momEmail: clean_(r[C.MOM_EMAIL - 1]),
      dadPhone: clean_(r[C.DAD_PHONE - 1]), momPhone: clean_(r[C.MOM_PHONE - 1]),
      notes: clean_(r[C.NOTES - 1]),
      code: clean_(r[C.CODE - 1]),
      skill: Number(r[C.SKILL - 1]) || 3,
      status: normStatus_(r[C.STATUS - 1]),
      availRow: a ? a.row : null,
      avail: a ? a.avail : weeks.map(() => '')
    });
  });
  return out;
}

/* ------------------------------------------------------------------ */
/* Writes                                                              */
/* ------------------------------------------------------------------ */

function setAvailByCode_(code, week, value) {
  const p = loadPlayers_().find(x => x.code && x.code === String(code || '').trim());
  if (!p) return { error: 'That link is not valid.' };
  return writeAvail_(p, week, value);
}

function setAvailByRow_(contactRow, week, value) {
  const p = loadPlayers_().find(x => x.contactRow === Number(contactRow));
  if (!p) return { error: 'Player not found' };
  return writeAvail_(p, week, value);
}

function writeAvail_(p, week, value) {
  const weeks = gameWeeks_();
  const idx = weeks.findIndex(w => w.num === Number(week));
  if (idx < 0) return { error: 'Unknown week' };
  const val = value === 'In' ? 'In' : value === 'Out' ? 'Out' : '';
  const av = sheet_('Player Availability');
  let row = p.availRow;
  if (!row) row = addAvailRow_(av, p.first, p.last, p.goalie);
  av.getRange(row, AVAIL_FIRST_WEEK_COL + idx).setValue(val);
  return { ok: true, week: Number(week), value: val };
}

function setSkill_(contactRow, skill) {
  const s = Math.max(1, Math.min(5, Math.round(Number(skill) || 3)));
  sheet_('Contact / Signup').getRange(Number(contactRow), C.SKILL).setValue(s);
  return { ok: true, skill: s };
}

function setStatus_(contactRow, status) {
  const s = normStatus_(status);
  sheet_('Contact / Signup').getRange(Number(contactRow), C.STATUS).setValue(s);
  return { ok: true, status: s };
}

// Email subs asking if they can play a given week. contactRows (optional) limits who is asked.
function askSubs_(weekNum, contactRows) {
  const weeks = gameWeeks_();
  const wk = weeks.find(w => w.num === Number(weekNum));
  if (!wk) return { error: 'Unknown week' };
  const idx = weeks.indexOf(wk);
  const only = Array.isArray(contactRows) && contactRows.length ? contactRows.map(Number) : null;
  const subs = loadPlayers_().filter(p => p.status === 'Sub' && p.avail[idx] !== 'Out' && p.avail[idx] !== 'In' &&
    (!only || only.indexOf(p.contactRow) >= 0));
  const when = Utilities.formatDate(wk.dateObj, tz_(), 'EEEE, MMMM d');
  let sent = 0; const noEmail = [];
  subs.forEach(p => {
    const to = [p.dadEmail, p.momEmail].filter(e => /@/.test(e));
    if (!to.length || !p.code) { noEmail.push(p.first + ' ' + p.last); return; }
    const link = CFG.SITE_URL + '?p=' + p.code;
    try {
      MailApp.sendEmail({
        to: to.join(','),
        subject: 'Can ' + p.first + ' sub in for roller hockey ' + Utilities.formatDate(wk.dateObj, tz_(), 'EEE M/d') + '?',
        htmlBody:
          '<p>Hi! We could use a few more players on <b>' + when + '</b> (6–9 pm). Can <b>' + esc_(p.first) + '</b> play?</p>' +
          '<p><a href="' + link + '" style="display:inline-block;background:#0b3d91;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold">Mark In or Out</a></p>' +
          '<p>No app or login needed.</p><p style="color:#666;font-size:13px">' + link + '</p>'
      });
      sent++;
    } catch (x) { noEmail.push(p.first + ' ' + p.last); }
  });
  return { ok: true, sent, noEmail, message: 'Asked ' + sent + ' sub' + (sent === 1 ? '' : 's') + ' about Week ' + wk.num + '.' };
}

function signup_(b) {
  const first = clean_(b.first), last = clean_(b.last);
  if (!first || !last) return { error: 'Please enter the player\'s first and last name.' };
  if (!clean_(b.dadEmail) && !clean_(b.momEmail)) return { error: 'Please enter at least one parent email.' };
  const existing = loadPlayers_().find(p => key_(p.first, p.last) === key_(first, last));
  if (existing) return { error: first + ' ' + last + ' is already signed up. Use the personal link from your reminder email, or ask Simon to resend it.' };

  const cs = sheet_('Contact / Signup');
  const last_ = Math.max(cs.getLastRow(), CONTACT_HEADER_ROW + 1);
  const v = cs.getRange(CONTACT_HEADER_ROW + 1, 1, last_ - CONTACT_HEADER_ROW, C.STATUS).getValues();
  let row = -1;
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    const empty = [C.FIRST, C.LAST, C.DAD_EMAIL, C.MOM_EMAIL, C.DAD_PHONE, C.MOM_PHONE].every(c => !String(r[c - 1]).trim());
    if (empty) { row = CONTACT_HEADER_ROW + 1 + i; break; }
  }
  if (row < 0) row = last_ + 1;

  const goalie = /goal/i.test(b.position || '');
  const code = newCode_();
  cs.getRange(row, C.FIRST, 1, C.STATUS - C.FIRST + 1).setValues([[
    first, last, goalie ? 'Goalie' : 'Player ', clean_(b.birth),
    clean_(b.dadEmail), clean_(b.momEmail), clean_(b.dadPhone), clean_(b.momPhone),
    clean_(b.notes), code, '', 'New'
  ]]);
  addAvailRow_(sheet_('Player Availability'), first, last, goalie);

  try {
    MailApp.sendEmail(CFG.ADMIN_EMAIL, 'New FNL Hockey sign-up: ' + first + ' ' + last,
      first + ' ' + last + ' (' + (goalie ? 'Goalie' : 'Skater') + ', born ' + (clean_(b.birth) || '?') + ') signed up.\n' +
      'Parents: ' + [b.dadEmail, b.momEmail, b.dadPhone, b.momPhone].filter(Boolean).join(', ') + '\n' +
      (b.notes ? 'Notes: ' + b.notes + '\n' : '') +
      'Their personal link: ' + CFG.SITE_URL + '?p=' + code + '\n\n' +
      'Decide Regular or Sub on the admin page (Roster): ' + CFG.SITE_URL + 'admin.html\n' +
      'Until you decide, they get no automatic reminders.');
  } catch (x) {}
  const emails = [clean_(b.dadEmail), clean_(b.momEmail)].filter(Boolean);
  if (emails.length) {
    try {
      MailApp.sendEmail({
        to: emails.join(','),
        subject: first + ' is signed up for ' + CFG.LEAGUE,
        htmlBody: '<p>Thanks for signing up ' + esc_(first) + '!</p><p>Use this personal link to mark which Friday nights ' +
          esc_(first) + ' can play. Keep it handy; it is also in every reminder.</p><p><a href="' + CFG.SITE_URL + '?p=' + code + '">Set ' +
          esc_(first) + '\'s availability</a></p><p>' + CFG.SITE_URL + '?p=' + code + '</p>'
      });
    } catch (x) {}
  }
  return { ok: true, code };
}

function saveTeams_(week, teams, games) {
  const wk = gameWeeks_().find(w => w.num === Number(week));
  if (!wk) return { error: 'Unknown week' };
  if (!Array.isArray(teams) || !teams.length) return { error: 'No teams' };
  const data = { week: wk.num, date: wk.date, teams, games: games || [], savedAt: new Date().toISOString() };
  PropertiesService.getScriptProperties().setProperty('TEAMS_' + wk.num, JSON.stringify(data));

  // Write a tab in the same layout as the existing "Week N Teams & Schedule" tabs
  const ss = SpreadsheetApp.getActive();
  const name = 'Week ' + wk.num + ' Teams & Schedule';
  let sh = ss.getSheets().find(s => s.getName().trim().toLowerCase() === name.toLowerCase());
  if (!sh) sh = ss.insertSheet(name, 0); else sh.clear();
  const n = teams.length;
  sh.getRange(1, 2).setValue(CFG.LEAGUE + ' — Week ' + wk.num + ' — ' + Utilities.formatDate(wk.dateObj, tz_(), 'EEEE MMM d'));
  sh.getRange(3, 2, 1, n).setValues([teams.map(t => 'Team ' + t.name)]).setFontWeight('bold');
  const depth = Math.max.apply(null, teams.map(t => t.players.length + 1));
  const grid = [];
  for (let i = 0; i < depth; i++) {
    grid.push(teams.map(t => {
      if (i === 0) return t.goalie ? t.goalie + ' (G)' : 'Goalie rotation';
      return t.players[i - 1] || '';
    }));
  }
  sh.getRange(4, 2, depth, n).setValues(grid);
  const gRow = 4 + depth + 1;
  sh.getRange(gRow, 2).setValue('Game Schedule').setFontWeight('bold');
  if (games && games.length) {
    sh.getRange(gRow + 1, 2, 1, games.length).setValues([games.map(g => g.time)]).setFontWeight('bold');
    sh.getRange(gRow + 2, 2, 1, games.length).setValues([games.map(g => g.label)]).setWrap(true);
  }
  sh.setColumnWidths(2, Math.max(n, games ? games.length : 0), 190);
  return { ok: true, tab: name };
}

/* ------------------------------------------------------------------ */
/* Reminders (Mon + Wed trigger, admin button, sheet menu)             */
/* ------------------------------------------------------------------ */

function sendRemindersFromMenu() {
  const r = sendReminders();
  SpreadsheetApp.getUi().alert(r.message);
}

function sendReminders(weekNum) {
  const weeks = gameWeeks_();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  let wk;
  if (weekNum) wk = weeks.find(w => w.num === Number(weekNum));
  else {
    wk = weeks.find(w => w.dateObj >= today);
    if (!wk) return { ok: true, sent: 0, message: 'Season is over — no reminders sent.' };
    const days = Math.round((wk.dateObj - today) / 864e5);
    if (days > CFG.REMIND_DAYS_AHEAD) return { ok: true, sent: 0, message: 'Next game night is ' + days + ' days away; reminders start ' + CFG.REMIND_DAYS_AHEAD + ' days out.' };
  }
  if (!wk) return { error: 'Unknown week' };
  const idx = weeks.indexOf(wk);
  const players = loadPlayers_();
  // Only regulars get automatic reminders. Subs are asked from the admin page when needed.
  const missing = players.filter(p => p.status === 'Regular' && !p.avail[idx]);
  const when = Utilities.formatDate(wk.dateObj, tz_(), 'EEEE, MMMM d');
  let sent = 0;
  const noEmail = [];
  missing.forEach(p => {
    const to = [p.dadEmail, p.momEmail].filter(e => /@/.test(e));
    if (!to.length || !p.code) { noEmail.push(p); return; }
    const link = CFG.SITE_URL + '?p=' + p.code;
    try {
      MailApp.sendEmail({
        to: to.join(','),
        subject: 'Is ' + p.first + ' in for roller hockey ' + Utilities.formatDate(wk.dateObj, tz_(), 'EEE M/d') + '?',
        htmlBody:
          '<p>Hi! We still need to know if <b>' + esc_(p.first) + '</b> can play on <b>' + when + '</b> (6–9 pm).</p>' +
          '<p><a href="' + link + '" style="display:inline-block;background:#0b3d91;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold">Mark In or Out</a></p>' +
          '<p>One tap, no app or login. You can fill in the rest of the season there too.</p>' +
          '<p style="color:#666;font-size:13px">' + link + '</p>'
      });
      sent++;
    } catch (x) { noEmail.push(p); }
  });
  const ins = players.filter(p => p.avail[idx] === 'In');
  const summary =
    'Week ' + wk.num + ' (' + when + ')\n' +
    'In: ' + ins.filter(p => !p.goalie).length + ' skaters, ' + ins.filter(p => p.goalie).length + ' goalies\n' +
    'Subs in: ' + ins.filter(p => p.status === 'Sub').length + '\n' +
    (players.some(p => p.status === 'New') ? 'New sign-ups waiting for Regular/Sub decision: ' + players.filter(p => p.status === 'New').map(p => p.first + ' ' + p.last).join(', ') + '\n' : '') +
    'Reminded (' + sent + '): ' + missing.filter(p => noEmail.indexOf(p) < 0).map(p => p.first + ' ' + p.last).join(', ') + '\n' +
    (noEmail.length ? '\nNo email on file — text these families:\n' + noEmail.map(p => p.first + ' ' + p.last + ': ' + [p.dadPhone, p.momPhone].filter(Boolean).join(' / ')).join('\n') + '\n' : '') +
    '\nAdmin page: ' + CFG.SITE_URL + 'admin.html';
  try { MailApp.sendEmail(CFG.ADMIN_EMAIL, 'FNL reminders sent — Week ' + wk.num, summary); } catch (x) {}
  return { ok: true, sent, week: wk.num, noEmail: noEmail.map(p => p.first + ' ' + p.last), message: 'Sent ' + sent + ' reminder emails for Week ' + wk.num + '.' };
}

/* ------------------------------------------------------------------ */
/* Sheet helpers                                                       */
/* ------------------------------------------------------------------ */

function allNights_() {
  const sh = sheet_('Schedule');
  const v = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 3).getValues();
  const out = [];
  for (const r of v) {
    const wk = String(r[0]).trim();
    if (!wk) break;
    const d = toDate_(r[1]);
    if (!d) continue;
    out.push({
      num: /^\d+$/.test(wk) ? Number(wk) : null,
      off: !/^\d+$/.test(wk),
      date: Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'),
      time: String(r[2]).trim()
    });
  }
  return out;
}

function gameWeeks_() {
  return allNights_().filter(n => !n.off).map(n => {
    const p = n.date.split('-').map(Number);
    return { num: n.num, date: n.date, dateObj: new Date(p[0], p[1] - 1, p[2]) };
  });
}

function scheduleNotes_() {
  const sh = sheet_('Schedule');
  const v = sh.getRange(1, 6, Math.min(sh.getLastRow(), 22), 2).getDisplayValues();
  return v.map(r => r.map(x => String(x).trim()).filter(Boolean).join(' · ')).filter(Boolean);
}

function postedTeams_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  return Object.keys(props).filter(k => k.indexOf('TEAMS_') === 0).map(k => {
    try { return JSON.parse(props[k]); } catch (x) { return null; }
  }).filter(Boolean).sort((a, b) => a.week - b.week);
}

function availHeaderRow_(av) {
  const v = av.getRange(1, 2, Math.min(av.getLastRow(), 15), 1).getValues();
  for (let i = 0; i < v.length; i++) if (/first\s*name/i.test(String(v[i][0]))) return i + 1;
  throw new Error('Could not find the "First Name" header on Player Availability');
}

// Every player row on Player Availability: skaters, then goalies after the GOALIES label.
function availRows_(av) {
  const hr = availHeaderRow_(av);
  const last = av.getLastRow();
  if (last <= hr) return [];
  const v = av.getRange(hr + 1, 2, last - hr, 2).getValues();
  const out = [];
  let goalies = false;
  v.forEach((r, i) => {
    const b = String(r[0]).trim(), c = String(r[1]).trim();
    if (/^goalies$/i.test(b)) { goalies = true; return; }
    if (!b || /total/i.test(b) || /total/i.test(c)) return;
    out.push({ row: hr + 1 + i, first: b, last: c, goalie: goalies });
  });
  return out;
}

function addAvailRow_(av, first, last, goalie) {
  const rows = availRows_(av);
  const group = rows.filter(r => r.goalie === !!goalie);
  let after = group.length ? group[group.length - 1].row : availHeaderRow_(av);
  av.insertRowAfter(after);
  av.getRange(after + 1, 2, 1, 2).setValues([[first, last]]);
  return after + 1;
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  const want = name.trim().toLowerCase();
  const sh = ss.getSheets().find(s => s.getName().trim().toLowerCase() === want);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}

function isAdmin_(pin) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  return !!real && String(pin || '') === real;
}

function toDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2])) : null;
}

function normStatus_(v) {
  const s = String(v || '').trim().toLowerCase();
  return s.indexOf('sub') === 0 ? 'Sub' : s === 'new' || s === '' ? (s === '' ? 'Regular' : 'New') : 'Regular';
}

function normAvail_(v) {
  const s = String(v).trim().toLowerCase();
  return s === 'in' ? 'In' : s === 'out' ? 'Out' : '';
}

function newCode_() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += a[Math.floor(Math.random() * a.length)];
  return s;
}

function key_(a, b) { return (String(a).trim() + ' ' + String(b).trim()).toLowerCase().replace(/\s+/g, ' '); }
function clean_(v) { return String(v == null ? '' : v).trim(); }
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'America/Chicago'; }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
