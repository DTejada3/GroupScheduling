const ZONE = 'Asia/Manila';
const LEGACY_ZONE = 'America/Chicago';
const APP_URL = 'https://dtejada3.github.io/GroupScheduling/';
const HOUR = 3600000;
const SHORT_SESSION = 24 * HOUR;
const LONG_SESSION = 30 * 24 * HOUR;
const MAX_SESSIONS = 10;
// Crockford base32: no I, L, O or U, so codes survive being read aloud or retyped.
const CODE_ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('FREE ka beh?')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
    .setFaviconUrl(APP_URL + 'icons/icon-192.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function require_(condition, message) {
  if (!condition) throw new Error(message);
}

function secret_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function digest_(value) {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('signingKey');
  if (!key) {
    key = secret_();
    props.setProperty('signingKey', key);
  }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(value, key));
}

function database_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('database');
  if (!id) {
    const book = SpreadsheetApp.create('FREE ka beh? · private scheduling data');
    book.getSheets()[0].appendRow(['Record']);
    id = book.getId();
    props.setProperty('database', id);
  }
  const workbook = SpreadsheetApp.openById(id);
  if (props.getProperty('databaseZone') !== ZONE) {
    workbook.setSpreadsheetTimeZone(ZONE);
    props.setProperty('databaseZone', ZONE);
  }
  const sheet = workbook.getSheets()[0];
  const rows = sheet.getDataRange().getValues().slice(1)
    .map((row, i) => row[0] ? Object.assign(JSON.parse(row[0]), {row: i + 2}) : null).filter(Boolean);
  function save(record) {
    const {row, ...data} = record;
    if (row) sheet.getRange(row, 1).setValue(JSON.stringify(data));
    else {
      sheet.appendRow([JSON.stringify(data)]);
      record.row = sheet.getLastRow();
      rows.push(record);
    }
    return record;
  }
  return {rows, save};
}

function email_(raw) {
  const email = String(raw || '').trim().toLowerCase();
  require_(email.length <= 254 && /^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/.test(email), 'Enter a valid email address.');
  return email;
}

function title_(raw) {
  const title = String(raw || '').trim();
  require_(title && title.length <= 100 && !/[\x00-\x1f]/.test(title), 'Enter a name of 1 to 100 characters.');
  return title;
}

// Called only after authentication, inside the script lock.
function ensureUserFolder_(user) {
  if (user.folderId) return;
  const props = PropertiesService.getScriptProperties();
  const parentId = props.getProperty('userFoldersParentId');
  let parent;
  if (parentId) {
    parent = DriveApp.getFolderById(parentId);
    require_(!parent.isTrashed(), 'The owner must restore the user folders parent.');
  } else {
    const matches = DriveApp.searchFolders("trashed = false and title = 'Group Scheduling User' and 'me' in owners");
    parent = matches.hasNext() ? matches.next() : DriveApp.getRootFolder().createFolder('Group Scheduling User');
    require_(!matches.hasNext(), 'Multiple Group Scheduling User folders found. Set userFoldersParentId in Script Properties.');
    props.setProperty('userFoldersParentId', parent.getId());
  }
  const children = parent.getFoldersByName(user.email);
  const folder = children.hasNext() ? children.next() : parent.createFolder(user.email);
  require_(!children.hasNext(), 'Multiple folders exist for this account. Contact the project owner.');
  user.folderId = folder.getId();
}

function authenticate_(db, action, input) {
  const email = email_(input.email);
  const user = db.rows.find(r => r.type === 'user' && r.email === email);
  const now = Date.now();
  if (action === 'register') {
    if (user && (user.pin || user.sent > now - HOUR / 6)) return {};
    const recent = db.rows.filter(r => r.type === 'user' && r.sent > now - HOUR);
    require_(recent.length < 30, 'Registration is busy. Try again later.');
    const code = secret_().slice(0, 16);
    db.save(Object.assign(user || {type:'user', email}, {code:digest_(code), sent:now}));
    MailApp.sendEmail(email, 'Verify your FREE ka beh? account', 'Enter this code to choose your PIN. It expires in 20 minutes.\n\n' + code);
    return {};
  }
  require_(/^\d{6}$/.test(String(input.pin)) && typeof input.pin === 'string', 'Enter a six-digit PIN.');
  const error = 'Check your credentials or try again later.';
  require_(user && !(user.locked > now), error);
  const pin = digest_('pin|' + email + '|' + input.pin);
  const valid = action === 'verify'
    ? !user.pin && user.sent > now - HOUR / 3 && user.code === digest_(String(input.code).trim())
    : user.pin && user.pin === pin;
  if (!valid) {
    user.failures = (user.failures || 0) + 1;
    if (user.failures >= 5) {
      user.locked = now + HOUR / 4;
      user.failures = 0;
    }
    db.save(user);
    throw new Error(error);
  }
  if (action === 'verify') user.displayName = title_(input.displayName);
  ensureUserFolder_(user);
  Object.assign(user, {pin, code:null, failures:0});
  const token = startSession_(user, input.remember === true, now);
  db.save(user);
  return {token, remember:input.remember === true};
}

// Each device gets its own session, so signing out on one leaves the others signed in.
// Only a digest of each token is stored. Remembered sessions last 30 days and renew on use.
function startSession_(user, remember, now) {
  const token = secret_();
  const sessions = (user.sessions || []).filter(s => s.expires > now);
  sessions.push({key:digest_(token), expires:now + (remember ? LONG_SESSION : SHORT_SESSION), remember});
  user.sessions = sessions.slice(-MAX_SESSIONS);
  delete user.session;
  delete user.expires;
  return token;
}

function sessionUser_(db, token, now) {
  require_(typeof token === 'string' && token.length === 64, 'Please sign in.');
  const key = digest_(token);
  for (const r of db.rows) {
    if (r.type !== 'user') continue;
    const session = (r.sessions || []).find(s => s.key === key && s.expires > now);
    if (session) return {user:r, session};
    if (r.session === key && r.expires > now) return {user:r, session:null};
  }
  throw new Error('Please sign in.');
}

function endSession_(user, session) {
  if (session) user.sessions = (user.sessions || []).filter(s => s !== session);
  else user.session = '';
}

function renewSession_(user, session, now) {
  if (!session || !session.remember || session.expires - now > LONG_SESSION / 2) return false;
  session.expires = now + LONG_SESSION;
  user.sessions = user.sessions.filter(s => s.expires > now);
  return true;
}

function joinCode_(groups) {
  for (;;) {
    const bytes = Utilities.computeHmacSha256Signature(secret_(), secret_());
    let code = '';
    for (let i = 0; i < 12; i++) code += CODE_ALPHABET[bytes[i] & 31];
    code = code.replace(/(.{4})(?=.)/g, '$1-');
    if (!groups.some(g => g.joinCode === code)) return code;
  }
}

function normalizeCode_(raw) {
  return String(raw || '').toUpperCase().replace(/[^0-9A-Z]/g, '').replace(/O/g, '0').replace(/[IL]/g, '1');
}

// Group join codes are visible only to the group owner.
function groupView_(group, me) {
  const {row, joinCode, photoId, ...rest} = group;
  const view = {...rest, photo:photoData_(photoId)};
  return group.owner === me ? {...view, joinCode:joinCode || ''} : view;
}

const MAX_RANGE_DAYS = 31;

function addDays_(day, n) {
  return new Date(Date.parse(day + 'T00:00:00Z') + n * 24 * HOUR).toISOString().slice(0, 10);
}

function daysBetween_(from, to) {
  return Math.round((Date.parse(to + 'T00:00:00Z') - Date.parse(from + 'T00:00:00Z')) / (24 * HOUR));
}

// A slot runs from its start date and time to its end date and time, Manila time.
// All-day slots cover 00:00 on the start date to 23:59 on the end date.
function interval_(input) {
  const allDay = input.allDay === true;
  const day = input.day;
  const endDay = input.endDay || day;
  const start = allDay ? '00:00' : input.start;
  const end = allDay ? '23:59' : input.end;
  const date = /^\d{4}-\d{2}-\d{2}$/, time = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
  require_(date.test(day) && date.test(endDay), 'Choose a start date and an end date.');
  require_(endDay >= day, 'The end date must be on or after the start date.');
  require_(daysBetween_(day, endDay) < MAX_RANGE_DAYS, 'Choose a range of up to ' + MAX_RANGE_DAYS + ' days.');
  require_(time.test(start) && time.test(end), 'Choose a start time and an end time.');
  require_(endDay > day || start < end, 'The end time must be after the start time.');
  for (const [d, value] of [[day, start], [endDay, end]]) {
    const local = d + ' ' + value;
    const instant = Utilities.parseDate(local, ZONE, 'yyyy-MM-dd HH:mm');
    require_(Utilities.formatDate(instant, ZONE, 'yyyy-MM-dd HH:mm') === local, 'Choose an existing date and local time.');
  }
  const slot = {day, endDay, start, end, zone:ZONE};
  if (allDay) slot.allDay = true;
  return slot;
}

// Whether a repeating (or single) block occurs on `slot.day` with clock times overlapping the slot.
function sameZoneOverlap_(block, slot) {
  if (block.day > slot.day || block.start >= slot.end || slot.start >= block.end) return false;
  if (block.day === slot.day || block.repeat === 'daily') return true;
  return block.repeat === 'weekly' && new Date(block.day).getUTCDay() === new Date(slot.day).getUTCDay();
}

function instant_(day, time, zone) {
  return Utilities.parseDate(day + ' ' + time, zone, 'yyyy-MM-dd HH:mm');
}

// Start and end instants (ms). An all-day end of 23:59 counts through midnight.
function span_(r) {
  const zone = r.zone || LEGACY_ZONE;
  const from = instant_(r.day, r.start, zone).getTime();
  const to = instant_(r.endDay || r.day, r.end, zone).getTime() + (r.allDay ? 60000 : 0);
  return [from, to];
}

function repeats_(r) {
  return r.repeat === 'daily' || r.repeat === 'weekly';
}

function overlaps_(block, slot) {
  const [from, to] = span_(slot);
  if (!repeats_(block)) {
    const [a, b] = span_(block);
    return a < to && from < b;
  }
  // Repeating blocks are single-day windows: test each date the slot touches in the block's zone.
  const zone = block.zone || LEGACY_ZONE;
  const last = Utilities.formatDate(new Date(to - 1), zone, 'yyyy-MM-dd');
  for (let day = Utilities.formatDate(new Date(from), zone, 'yyyy-MM-dd'); day <= last; day = addDays_(day, 1)) {
    if (!sameZoneOverlap_(block, {day, start:'00:00', end:'24:00'})) continue;
    const a = instant_(day, block.start, zone).getTime();
    const b = instant_(day, block.end, zone).getTime() + (block.allDay ? 60000 : 0);
    if (a < to && from < b) return true;
  }
  return false;
}

function manilaView_(record) {
  if (record.zone === ZONE) return record;
  const start = instant_(record.day, record.start, LEGACY_ZONE);
  const end = instant_(record.day, record.end, LEGACY_ZONE);
  const format = (t, pattern) => Utilities.formatDate(t, ZONE, pattern);
  return {...record, day:format(start,'yyyy-MM-dd'), endDay:format(end,'yyyy-MM-dd'),
    start:format(start,'HH:mm'), end:format(end,'HH:mm'), legacyRepeat:record.repeat && record.repeat !== 'once' || false};
}

function clockMinutes_(time) {
  require_(typeof time === 'string' && /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(time), 'Enter a valid start and end time.');
  return Number(time.slice(0, 2)) * 60 + Number(time.slice(3));
}

// Minutes from midnight on the day a shift starts. Overnight times can exceed 1440.
function shiftSegments_(shift) {
  const start = clockMinutes_(shift.start);
  const endMinute = clockMinutes_(shift.end);
  require_(endMinute !== start, 'Shift start and end must differ.');
  const end = endMinute + (endMinute < start ? 1440 : 0);
  const onShiftDay = time => {
    const minute = clockMinutes_(time);
    return minute + (minute < start && endMinute < start ? 1440 : 0);
  };
  const breaks = shift.breaks.map(b => [onShiftDay(b.start), onShiftDay(b.end)])
    .sort((a, b) => a[0] - b[0]);
  const busy = [];
  let cursor = start;
  for (const [from, to] of breaks) {
    require_(from >= cursor && from < to && to <= end, 'Breaks must be inside the shift and cannot overlap.');
    if (cursor < from) busy.push([cursor, from]);
    cursor = to;
  }
  if (cursor < end) busy.push([cursor, end]);
  return busy;
}

function workSchedule_(input) {
  require_(Array.isArray(input) && input.length <= 7, 'Choose up to seven workdays.');
  const days = new Set();
  return input.map(shift => {
    require_(shift && Number.isInteger(shift.day) && shift.day >= 0 && shift.day < 7 && !days.has(shift.day), 'Choose each workday once.');
    days.add(shift.day);
    require_(Array.isArray(shift.breaks) && shift.breaks.length <= 24, 'Use up to 24 breaks per shift.');
    const breaks = shift.breaks.map(b => ({start:b && b.start, end:b && b.end}));
    const clean = {day:shift.day, start:shift.start, end:shift.end, breaks};
    shiftSegments_(clean);
    return clean;
  });
}

const MAX_LEAVE = 100;
const MAX_LEAVE_DAYS = 366;

// PTO / leave: date ranges (Manila) on which the weekly work schedule does not apply.
function leaveRange_(input) {
  const date = /^\d{4}-\d{2}-\d{2}$/;
  const day = input.day, endDay = input.endDay || day;
  require_(date.test(day) && date.test(endDay) && new Date(day + 'T00:00:00Z').toISOString().slice(0, 10) === day &&
    new Date(endDay + 'T00:00:00Z').toISOString().slice(0, 10) === endDay, 'Choose a start date and an end date.');
  require_(endDay >= day, 'The end date must be on or after the start date.');
  require_(daysBetween_(day, endDay) < MAX_LEAVE_DAYS, 'Choose leave of up to ' + MAX_LEAVE_DAYS + ' days at a time.');
  return {id:secret_(), day, endDay, label:String(input.label || '').trim().slice(0, 60)};
}

function leaveView_(user) {
  return (user.leave || []).map(({id, day, endDay, label}) => ({id, day, endDay, label}));
}

function onLeave_(user, day) {
  return (user.leave || []).some(l => l.day <= day && day <= l.endDay);
}

// Busy minutes from the weekly work schedule, counted from 00:00 Manila on `fromDay`, for
// shifts that touch fromDay..toDay. A full-day schedule blocks each whole workday as well as
// its shift hours. Leave dates drop the shifts that start on them and any overnight hours
// that spill onto them, so the person is free unless a busy block or event says otherwise.
function workBusy_(user, fromDay, toDay) {
  const schedule = user.workSchedule || [];
  const busy = [];
  if (!schedule.length) return busy;
  const leaveOn = new Map();
  const isLeave = index => {
    if (!leaveOn.has(index)) leaveOn.set(index, onLeave_(user, addDays_(fromDay, index)));
    return leaveOn.get(index);
  };
  const days = daysBetween_(fromDay, toDay);
  for (let i = -1; i <= days; i++) {
    if (isLeave(i)) continue;
    const shift = schedule.find(s => s.day === new Date(addDays_(fromDay, i) + 'T00:00:00Z').getUTCDay());
    if (!shift) continue;
    const segments = shiftSegments_(shift);
    if (user.workFullDay) segments.push([0, 1440]);
    for (const [a, b] of segments) {
      // Split at midnights so hours that fall on a leave day can be dropped.
      for (let from = i * 1440 + a, to = i * 1440 + b; from < to;) {
        const day = Math.floor(from / 1440), cut = Math.min(to, (day + 1) * 1440);
        if (!isLeave(day)) busy.push([from, cut]);
        from = cut;
      }
    }
  }
  return busy;
}

function workOverlaps_(user, slot) {
  if (!user.workSchedule || !user.workSchedule.length) return false;
  const endDay = slot.endDay || slot.day;
  const from = clockMinutes_(slot.start);
  const to = daysBetween_(slot.day, endDay) * 1440 + clockMinutes_(slot.end) + (slot.allDay ? 1 : 0);
  return workBusy_(user, slot.day, endDay).some(([a, b]) => a < to && from < b);
}

function conflicts_(rows, members, slot, skip) {
  const local = manilaView_(slot);
  return members.filter(email => rows.some(r => {
    if (r.type === 'user') return r.email === email && workOverlaps_(r, local);
    return r.id !== skip &&
    ((r.type === 'block' && r.email === email) ||
     (r.type === 'event' && r.responses[email] && r.responses[email] !== 'Declined')) && overlaps_(r, slot);
  }));
}

// Only the signed-in user and people who share a group receive these thumbnails.
function profileDirectory_(rows, groups, me) {
  const visible = new Set([me]);
  groups.forEach(g => g.members.forEach(m => visible.add(m)));
  const profiles = {};
  for (const u of rows) {
    if (u.type !== 'user' || !visible.has(u.email)) continue;
    profiles[u.email] = {name:u.displayName || '', photo:photoData_(u.photoId)};
  }
  return profiles;
}

// A stored 128px JPEG as a data URL, cached for an hour.
function photoData_(id) {
  if (!id) return '';
  const cache = CacheService.getScriptCache();
  let photo = cache.get(id);
  if (!photo) {
    try {
      photo = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes());
      cache.put(id, photo, 3600);
    } catch (_) { photo = ''; }
  }
  return photo;
}

// Validates a base64 JPEG thumbnail from the browser and returns its bytes.
function jpeg_(base64) {
  require_(typeof base64 === 'string' && base64.length <= 32000 &&
    /^\/9j\/[A-Za-z0-9+/]+={0,2}$/.test(base64), 'Choose a smaller JPEG photo.');
  const bytes = Utilities.base64Decode(base64);
  require_(bytes.length >= 4 && (bytes[bytes.length-2] & 255) === 255 &&
    (bytes[bytes.length-1] & 255) === 217, 'Invalid photo.');
  return bytes;
}

function savePhoto_(user, bytes, name) {
  ensureUserFolder_(user);
  return DriveApp.getFolderById(user.folderId).createFile(Utilities.newBlob(bytes, 'image/jpeg', name)).getId();
}

function trashPhoto_(id) {
  if (!id) return;
  try { DriveApp.getFileById(id).setTrashed(true); } catch (_) { /* Already gone. */ }
  CacheService.getScriptCache().remove(id);
}

function saveProfile_(db, user, input) {
  user.displayName = title_(input.displayName);
  if (input.photo) {
    user.photoId = savePhoto_(user, jpeg_(input.photo), 'Profile photo.jpg');
  } else if (input.removePhoto === true) {
    delete user.photoId;
  }
  db.save(user);
}

// Group photos live in the owner's folder. Replacing or removing one trashes the old file.
function saveGroupPhoto_(db, user, group, input) {
  if (input.photo) {
    const id = savePhoto_(user, jpeg_(input.photo), 'Group photo - ' + group.title + '.jpg');
    trashPhoto_(group.photoId);
    group.photoId = id;
  } else {
    require_(input.removePhoto === true && group.photoId, 'Choose a photo to upload.');
    trashPhoto_(group.photoId);
    delete group.photoId;
  }
  db.save(group);
  db.save(user);
}

// Build busy ranges once per month. Only daily availability leaves the server.
function groupCalendar_(rows, group, month, now) {
  const today = Utilities.formatDate(now, ZONE, 'yyyy-MM-dd');
  month = month || today.slice(0,7);
  require_(/^\d{4}-(0[1-9]|1[0-2])$/.test(month), 'Invalid calendar month.');
  const first = Date.parse(month + '-01T00:00:00Z');
  const last = new Date(first);
  last.setUTCMonth(last.getUTCMonth()+1,0);
  const count = last.getUTCDate();
  const members = new Set(group.members);
  const busy = new Map(group.members.map(m => [m, []]));
  const days = {};
  const todayMinute = clockMinutes_(Utilities.formatDate(now,ZONE,'HH:mm'))+1;
  const blocks = rows.filter(r => r.type === 'block' && members.has(r.email));
  const workers = rows.filter(r => r.type === 'user' && members.has(r.email) && r.workSchedule);
  const localEpoch = first - 8 * HOUR;
  for (const e of rows) {
    if (e.type !== 'event') continue;
    const guests = Object.keys(e.responses).filter(m => members.has(m) && e.responses[m] !== 'Declined');
    if (!guests.length) continue;
    const range = span_(e).map(t => (t-localEpoch)/60000);
    guests.forEach(m => busy.get(m).push(range));
  }
  // One-off blocks (possibly several days long) use their instants; repeating ones are expanded per day below.
  for (const b of blocks) {
    if (!repeats_(b)) busy.get(b.email).push(span_(b).map(t => (t-localEpoch)/60000));
  }
  for (const u of workers) {
    workBusy_(u, month + '-01', month + '-' + String(count).padStart(2, '0')).forEach(range => busy.get(u.email).push(range));
  }
  for (let i=-1; i<count; i++) {
    const day = new Date(first + i*24*HOUR).toISOString().slice(0,10);
    const base = i*1440;
    for (const b of blocks) {
      if (!repeats_(b) || !sameZoneOverlap_(b,{day,start:'00:00',end:'24:00'})) continue;
      const range = [b.start,b.end].map(t => b.zone === ZONE ? base+clockMinutes_(t) :
        (instant_(day,t,LEGACY_ZONE)-localEpoch)/60000);
      if (b.allDay) range[1] += 1;
      busy.get(b.email).push(range);
    }
  }
  busy.forEach(ranges => ranges.sort((a,b) => a[0]-b[0]));
  for (let i=0; i<count; i++) {
    const day = new Date(first+i*24*HOUR).toISOString().slice(0,10);
    const end = i*1440+1439; // Latest end time accepted by the booking form.
    days[day] = day < today ? [] : group.members.filter(m => {
      let cursor = i*1440+(day === today ? todayMinute : 0);
      for (const [a,b] of busy.get(m)) {
        if (a >= end) break;
        if (a-cursor >= 30) return true;
        cursor = Math.max(cursor,b);
      }
      return end-cursor >= 30;
    });
  }
  return {group:group.id, month, today, days};
}

const REMINDER_DAYS = [0, 1, 2, 3, 7, 14];

function description_(raw) {
  const text = String(raw || '').replace(/\r\n?/g, '\n').trim();
  require_(text.length <= 2000 && !/[\x00-\x08\x0b-\x1f]/.test(text), 'Keep event details under 2,000 characters.');
  return text;
}

// "2026-12-09, 10:00–11:00", "2026-12-09 10:00 – 2026-12-11 17:00" or "2026-12-09 – 2026-12-11, all day".
function whenText_(event) {
  const local = manilaView_(event);
  const endDay = local.endDay || local.day;
  const text = event.allDay ? local.day + (endDay !== local.day ? ' – ' + endDay : '') + ', all day'
    : endDay !== local.day ? local.day + ' ' + local.start + ' – ' + endDay + ' ' + local.end
    : local.day + ', ' + local.start + '–' + local.end;
  return text + ' (Manila, UTC+8)';
}

function displayName_(db, email) {
  const user = db.rows.find(r => r.type === 'user' && r.email === email);
  return user && user.displayName ? user.displayName + ' (' + email + ')' : email;
}

function sendEvent_(db, event) {
  const details = event.description ? '\n\nDetails:\n' + event.description : '';
  for (const email of event.pending.slice()) {
    const heads = (event.conflicts || []).includes(email)
      ? '\n\nHeads-up: this overlaps something already on your FREE ka beh? schedule. Please confirm whether you can attend.' : '';
    try {
      MailApp.sendEmail(email, 'RSVP requested · ' + event.title,
        displayName_(db, event.owner) + ' invited you to ' + event.title + '.\n' + whenText_(event) + details + heads +
        '\n\nSign in and respond under Your schedule:\n' + APP_URL);
    } catch (e) { continue; }
    event.pending = event.pending.filter(address => address !== email);
    db.save(event);
  }
  return {message:event.pending.length ? 'Booked. Some emails are pending. Use Retry emails on your schedule.' : 'Booked. RSVP emails sent.'};
}

// Run once from the editor (as the owner) to schedule the daily reminder job at 8 AM Manila time.
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendReminders')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(8).inTimezone(ZONE).create();
}

// Daily: email everyone still attending once the event is within its reminder window.
// Recipients already reminded are recorded, so a failed send is retried the next day.
function sendReminders() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const db = database_();
    const now = Date.now();
    const today = Utilities.formatDate(new Date(now), ZONE, 'yyyy-MM-dd');
    for (const event of db.rows) {
      if (event.type !== 'event' || !event.reminderDays) continue;
      const local = manilaView_(event);
      if (span_(event)[0] <= now || today < addDays_(local.day, -event.reminderDays)) continue;
      const reminded = event.reminded || [];
      const due = Object.keys(event.responses).filter(m => event.responses[m] !== 'Declined' && !reminded.includes(m));
      if (!due.length) continue;
      const left = daysBetween_(today, local.day);
      const lead = left === 0 ? 'today' : left === 1 ? 'tomorrow' : 'in ' + left + ' days';
      for (const email of due) {
        try {
          MailApp.sendEmail(email, 'Reminder · ' + event.title + ' ' + lead,
            event.title + ' is ' + lead + '.\n' + whenText_(event) +
            (event.description ? '\n\nDetails:\n' + event.description : '') +
            '\n\nYour RSVP: ' + event.responses[email] + '\nOpen FREE ka beh? at ' + APP_URL);
          reminded.push(email);
        } catch (e) { /* Retry tomorrow. */ }
      }
      event.reminded = reminded;
      db.save(event);
    }
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

// Only the organizer sees who else has a conflict; guests see just their own.
function eventView_(event, me) {
  const view = manilaView_(event);
  const {row, reminded, ...rest} = view;
  const [startMs, endMs] = span_(event);
  return {...rest, endDay:view.endDay || view.day, startMs, endMs,
    conflicts:(event.conflicts || []).filter(m => event.owner === me || m === me)};
}

// The script lock covers the final conflict check, writes and RSVP transitions.
function request(action, token, input) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const db = database_();
    input = input || {};
    if (['register','verify','login'].includes(action)) return authenticate_(db, action, input);
    const now = Date.now();
    const {user, session} = sessionUser_(db, token, now);
    const me = user.email;
    const groups = db.rows.filter(r => r.type === 'group' && r.members.includes(me));
    const blocks = db.rows.filter(r => r.type === 'block' && r.email === me);
    const events = db.rows.filter(r => r.type === 'event' && r.responses[me]);
    const group = groups.find(r => r.id === input.group);
    const event = events.find(r => r.id === input.id);
    if (action === 'state') {
      let changed = renewSession_(user, session, now);
      if (!user.folderId) { ensureUserFolder_(user); changed = true; }
      if (changed) db.save(user);
      return {me, groups:groups.map(g => groupView_(g, me)), profiles:profileDirectory_(db.rows,groups,me),
        workSchedule:user.workSchedule || [], workFullDay:!!user.workFullDay, leave:leaveView_(user), blocks:blocks.map(manilaView_), events:events.map(e => eventView_(e, me))};
    }
    // Light polling for browser notifications: no profiles, groups or calendar work.
    if (action === 'upcoming') {
      const names = new Map(db.rows.filter(r => r.type === 'user').map(r => [r.email, r.displayName || r.email]));
      return {me, events:events.filter(e => span_(e)[1] > now).map(e => {
        const [startMs, endMs] = span_(e);
        return {id:e.id, title:e.title, owner:e.owner, ownerName:names.get(e.owner) || e.owner, status:e.responses[me],
          startMs, endMs, allDay:!!e.allDay, reminderDays:e.reminderDays || 0, when:whenText_(e)};
      })};
    }
    if (action === 'calendar') {
      require_(group, 'Choose one of your groups.');
      return groupCalendar_(db.rows,group,input.month,new Date());
    }
    if (action === 'profile') { saveProfile_(db,user,input); return {message:'Profile saved.'}; }
    if (action === 'logout') { endSession_(user, session); db.save(user); return {}; }
    if (action === 'saveWorkSchedule') {
      user.workSchedule = workSchedule_(input.shifts);
      user.workFullDay = input.fullDay === true;
      db.save(user);
      return {message:'Weekly work schedule saved.'};
    }
    if (action === 'addLeave') {
      const today = Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd');
      const leave = leaveRange_(input);
      require_(leave.endDay >= today, 'Choose leave dates from today onward.');
      // Leave that ended over a year ago no longer affects anything.
      const kept = (user.leave || []).filter(l => l.endDay >= addDays_(today, -365));
      require_(kept.length < MAX_LEAVE, 'Remove some old leave first (up to ' + MAX_LEAVE + ' entries).');
      user.leave = [...kept, leave].sort((a, b) => a.day < b.day ? -1 : a.day > b.day ? 1 : 0);
      db.save(user);
      return {message:'Leave saved. Your work schedule is off on ' + (leave.day === leave.endDay ? 'that day.' : 'those days.')};
    }
    if (action === 'removeLeave') {
      const before = (user.leave || []).length;
      user.leave = (user.leave || []).filter(l => l.id !== input.id);
      require_(user.leave.length < before, 'Leave unavailable.');
      db.save(user);
      return {message:'Leave removed.'};
    }
    if (action === 'create') {
      const created = db.save({type:'group', id:secret_(), title:title_(input.title), owner:me, members:[me]});
      return {message:'Group created.', group:created.id};
    } else if (['rename','invite','joinCode','clearJoinCode','removeMember','groupPhoto'].includes(action)) {
      require_(group && group.owner === me, 'Only the group owner can do that.');
      if (action === 'rename') { group.title = title_(input.title); db.save(group); }
      else if (action === 'groupPhoto') {
        saveGroupPhoto_(db, user, group, input);
        return {message:input.photo ? 'Group photo saved.' : 'Group photo removed.'};
      }
      else if (action === 'joinCode') {
        const fresh = !group.joinCode;
        group.joinCode = joinCode_(db.rows.filter(r => r.type === 'group'));
        db.save(group);
        return {message:fresh ? 'Invite code created.' : 'New invite code created. The old code no longer works.'};
      } else if (action === 'clearJoinCode') {
        group.joinCode = '';
        db.save(group);
        return {message:'Invite code turned off.'};
      } else if (action === 'removeMember') {
        const email = email_(input.email);
        require_(email !== me, 'The owner cannot be removed.');
        require_(group.members.includes(email), 'That person is not a member.');
        group.members = group.members.filter(m => m !== email);
        db.save(group);
        // An unused emailed invitation would let the removed member rejoin.
        db.rows.filter(r => r.type === 'invite' && r.group === group.id && r.email === email && r.code)
          .forEach(r => { r.code = ''; db.save(r); });
        return {message:'Member removed.'};
      } else {
        const email = email_(input.email);
        require_(!group.members.includes(email), 'Already a member.');
        const old = db.rows.find(r => r.type === 'invite' && r.group === group.id && r.email === email);
        require_(!old || old.sent < Date.now() - HOUR / 12, 'Wait five minutes before resending.');
        const code = secret_();
        db.save(Object.assign(old || {}, {type:'invite', group:group.id, email, code:digest_(code), sent:Date.now()}));
        MailApp.sendEmail(email, 'Join ' + group.title + ' on FREE ka beh?',
          me + ' invited you to ' + group.title + '. Sign in with this email and enter this code under Groups within 7 days.\n\n' + code + '\n\n' + APP_URL);
      }
    } else if (action === 'join') {
      require_(!(user.joinLocked > now), 'Too many invalid codes. Try again in 15 minutes.');
      const raw = String(input.code || '').trim();
      const short = normalizeCode_(raw);
      const code = digest_(raw);
      const invite = db.rows.find(r => r.type === 'invite' && r.email === me && r.code === code && r.sent > now-168*HOUR);
      const target = invite ? db.rows.find(r => r.type === 'group' && r.id === invite.group)
        : short.length === 12 && db.rows.find(r => r.type === 'group' && r.joinCode && normalizeCode_(r.joinCode) === short);
      if (!target) {
        user.joinFailures = (user.joinFailures || 0) + 1;
        if (user.joinFailures >= 10) { user.joinLocked = now + HOUR / 4; user.joinFailures = 0; }
        db.save(user);
        throw new Error('This invite code is invalid or expired.');
      }
      const already = target.members.includes(me);
      if (!already) { target.members.push(me); db.save(target); }
      if (invite) { invite.code = ''; db.save(invite); }
      if (user.joinFailures) { user.joinFailures = 0; db.save(user); }
      return {message:already ? 'You are already in ' + target.title + '.' : 'You joined ' + target.title + '.', group:target.id};
    } else if (action === 'block') {
      const slot = interval_(input);
      require_(['once','daily','weekly'].includes(input.repeat), 'Choose a repeat option.');
      require_(input.repeat === 'once' || slot.endDay === slot.day, 'Repeating blocks must start and end on the same day.');
      const block = {...slot, repeat:input.repeat};
      require_(!events.some(e => e.responses[me] !== 'Declined' && overlaps_(block,e)), 'This block overlaps a booked event.');
      db.save({...block, type:'block', id:secret_(), title:title_(input.title), email:me});
    } else if (action === 'remove') {
      const block = blocks.find(r => r.id === input.id);
      require_(block, 'Block unavailable.');
      block.type = 'removed'; db.save(block);
    } else if (action === 'book' || action === 'check') {
      const slot = interval_(input);
      require_(group && Array.isArray(input.members) && input.members.every(m => group.members.includes(m)), 'Select members of your group.');
      const members = [...new Set([me, ...input.members])];
      require_(members.length >= 2, 'Select at least one other member.');
      // An all-day event can still be booked for the rest of today.
      require_(slot.allDay ? slot.day >= Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd')
        : Utilities.parseDate(slot.day+' '+slot.start, ZONE,'yyyy-MM-dd HH:mm').getTime() > Date.now(), 'Choose a future time.');
      const title = action === 'book' ? title_(input.title) : '';
      const description = description_(input.description);
      const reminderDays = Number(input.reminderDays || 0);
      require_(REMINDER_DAYS.includes(reminderDays), 'Choose a reminder option.');
      // Conflicts are a warning, not a block: busy guests confirm by RSVP.
      const busy = conflicts_(db.rows, members, slot, '');
      const names = busy.map(m => m === me ? 'you' : (db.rows.find(r => r.type === 'user' && r.email === m) || {}).displayName || m);
      if (action === 'check') {
        return busy.length ? {conflicts:busy, message:'Busy at this time: ' + names.join(', ') + '. You can still book; they will get an RSVP email to confirm.'}
          : {conflicts:[], message:'Everyone selected is available.'};
      }
      if (busy.length && input.confirmConflicts !== true) return {needsConfirm:true, conflicts:busy, names};
      const responses = {};
      members.forEach(m => responses[m] = m === me ? 'Going' : 'Invited');
      return sendEvent_(db, db.save({...slot, type:'event', id:secret_(), title, description, reminderDays, conflicts:busy,
        group:group.id, owner:me, responses, pending:members.filter(m => m !== me)}));
    } else if (action === 'rsvp') {
      require_(event && event.owner !== me && ['Going','Declined'].includes(input.answer), 'Invalid RSVP.');
      event.responses[me] = input.answer; db.save(event);
      if (input.answer === 'Declined') return {message:'You declined ' + event.title + '.'};
      return {message:conflicts_(db.rows,[me],event,event.id).length
        ? 'You are going. Heads-up: this overlaps something else on your schedule.' : 'You are going to ' + event.title + '.'};
    } else if (action === 'retry') {
      require_(event && event.owner === me, 'Only the organizer can retry emails.');
      return sendEvent_(db,event);
    } else throw new Error('Unknown action.');
    return {};
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}
