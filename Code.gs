const ZONE = 'Asia/Manila';
const LEGACY_ZONE = 'America/Chicago';
const APP_URL = 'https://dtejada3.github.io/GroupScheduling/';
const HOUR = 3600000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Common Hours')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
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
    const book = SpreadsheetApp.create('Common Hours · private scheduling data');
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
    MailApp.sendEmail(email, 'Verify your Common Hours account', 'Enter this code to choose your PIN. It expires in 20 minutes.\n\n' + code);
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
  const token = secret_();
  if (action === 'verify') user.displayName = title_(input.displayName);
  ensureUserFolder_(user);
  Object.assign(user, {pin, code:null, failures:0, session:digest_(token), expires:now + 24 * HOUR});
  db.save(user);
  return {token};
}

function interval_(input) {
  const {day, start, end} = input;
  const time = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
  require_(/^\d{4}-\d{2}-\d{2}$/.test(day) && time.test(start) && time.test(end) && start < end,
    'Choose a date and an end time after the start on the same day.');
  for (const value of [start, end]) {
    const local = day + ' ' + value;
    const instant = Utilities.parseDate(local, ZONE, 'yyyy-MM-dd HH:mm');
    require_(Utilities.formatDate(instant, ZONE, 'yyyy-MM-dd HH:mm') === local, 'Choose an existing date and local time.');
  }
  return {day, start, end, zone:ZONE};
}

function sameZoneOverlap_(block, slot) {
  if (block.day > slot.day || block.start >= slot.end || slot.start >= block.end) return false;
  if (block.day === slot.day || block.repeat === 'daily') return true;
  return block.repeat === 'weekly' && new Date(block.day).getUTCDay() === new Date(slot.day).getUTCDay();
}

function instant_(day, time, zone) {
  return Utilities.parseDate(day + ' ' + time, zone, 'yyyy-MM-dd HH:mm');
}

function overlaps_(block, slot) {
  const blockZone = block.zone || LEGACY_ZONE;
  const slotZone = slot.zone || LEGACY_ZONE;
  if (blockZone === slotZone) return sameZoneOverlap_(block, slot);
  const from = instant_(slot.day, slot.start, slotZone);
  const to = instant_(slot.day, slot.end, slotZone);
  const dates = new Set([from, new Date(to.getTime() - 1)].map(t => Utilities.formatDate(t, blockZone, 'yyyy-MM-dd')));
  for (const day of dates) {
    if (!sameZoneOverlap_(block, {day, start:'00:00', end:'24:00'})) continue;
    if (instant_(day, block.start, blockZone) < to && from < instant_(day, block.end, blockZone)) return true;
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

function workOverlaps_(schedule, slot) {
  if (!schedule || !schedule.length) return false;
  const day = new Date(slot.day).getUTCDay();
  const from = day * 1440 + clockMinutes_(slot.start);
  const to = day * 1440 + clockMinutes_(slot.end) + (slot.endDay && slot.endDay !== slot.day ? 1440 : 0);
  const week = 7 * 1440;
  return schedule.some(shift => shiftSegments_(shift).some(([start, end]) => {
    const offset = shift.day * 1440;
    return [-week, 0, week].some(w => offset + start + w < to && from < offset + end + w);
  }));
}

function conflicts_(rows, members, slot, skip) {
  const local = manilaView_(slot);
  return members.filter(email => rows.some(r => {
    if (r.type === 'user') return r.email === email && workOverlaps_(r.workSchedule, local);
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
    let photo = '';
    if (u.photoId) {
      const cache = CacheService.getScriptCache();
      photo = cache.get(u.photoId);
      if (!photo) {
        try {
          const bytes = DriveApp.getFileById(u.photoId).getBlob().getBytes();
          photo = 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes);
          cache.put(u.photoId, photo, 3600);
        } catch (_) { photo = ''; }
      }
    }
    profiles[u.email] = {name:u.displayName || '', photo};
  }
  return profiles;
}

function saveProfile_(db, user, input) {
  user.displayName = title_(input.displayName);
  if (input.photo) {
    require_(typeof input.photo === 'string' && input.photo.length <= 32000 &&
      /^\/9j\/[A-Za-z0-9+/]+={0,2}$/.test(input.photo), 'Choose a smaller JPEG photo.');
    const bytes = Utilities.base64Decode(input.photo);
    require_(bytes.length >= 4 && (bytes[bytes.length-2] & 255) === 255 &&
      (bytes[bytes.length-1] & 255) === 217, 'Invalid photo.');
    ensureUserFolder_(user);
    const file = DriveApp.getFolderById(user.folderId).createFile(Utilities.newBlob(bytes,'image/jpeg','Profile photo.jpg'));
    user.photoId = file.getId();
  } else if (input.removePhoto === true) {
    delete user.photoId;
  }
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
    const range = [e.start,e.end].map(t => (instant_(e.day,t,e.zone || LEGACY_ZONE)-localEpoch)/60000);
    guests.forEach(m => busy.get(m).push(range));
  }
  for (let i=-1; i<count; i++) {
    const date = new Date(first + i*24*HOUR);
    const day = date.toISOString().slice(0,10);
    const base = i*1440;
    for (const u of workers) {
      const shift = u.workSchedule.find(s => s.day === date.getUTCDay());
      if (shift) shiftSegments_(shift).forEach(([a,b]) => busy.get(u.email).push([base+a,base+b]));
    }
    for (const b of blocks) {
      if (!sameZoneOverlap_(b,{day,start:'00:00',end:'24:00'})) continue;
      const range = [b.start,b.end].map(t => b.zone === ZONE ? base+clockMinutes_(t) :
        (instant_(day,t,LEGACY_ZONE)-localEpoch)/60000);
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

function sendEvent_(db, event) {
  const local = manilaView_(event);
  for (const email of event.pending.slice()) {
    try {
      MailApp.sendEmail(email, 'RSVP requested · ' + event.title,
        event.owner + ' invited you to ' + event.title + '.\n' + local.day + ', ' + local.start + '–' +
        (local.endDay && local.endDay !== local.day ? local.endDay + ' ' : '') + local.end +
        ' (Manila, UTC+8).\n\nSign in and respond under Your schedule:\n' + APP_URL);
    } catch (e) { continue; }
    event.pending = event.pending.filter(address => address !== email);
    db.save(event);
  }
  return {message:event.pending.length ? 'Booked. Some emails are pending. Use Retry emails on your schedule.' : 'Booked. RSVP emails sent.'};
}

// The script lock covers the final conflict check, writes and RSVP transitions.
function request(action, token, input) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const db = database_();
    input = input || {};
    if (['register','verify','login'].includes(action)) return authenticate_(db, action, input);
    require_(typeof token === 'string' && token.length === 64, 'Please sign in.');
    const key = digest_(token);
    const user = db.rows.find(r => r.type === 'user' && r.session === key && r.expires > Date.now());
    require_(user, 'Please sign in.');
    const me = user.email;
    const groups = db.rows.filter(r => r.type === 'group' && r.members.includes(me));
    const blocks = db.rows.filter(r => r.type === 'block' && r.email === me);
    const events = db.rows.filter(r => r.type === 'event' && r.responses[me]);
    const group = groups.find(r => r.id === input.group);
    const event = events.find(r => r.id === input.id);
    if (action === 'state') {
      if (!user.folderId) { ensureUserFolder_(user); db.save(user); }
      return {me, groups, profiles:profileDirectory_(db.rows,groups,me), workSchedule:user.workSchedule || [], blocks:blocks.map(manilaView_), events:events.map(manilaView_)};
    }
    if (action === 'calendar') {
      require_(group, 'Choose one of your groups.');
      return groupCalendar_(db.rows,group,input.month,new Date());
    }
    if (action === 'profile') { saveProfile_(db,user,input); return {message:'Profile saved.'}; }
    if (action === 'logout') { user.session = ''; db.save(user); return {}; }
    if (action === 'saveWorkSchedule') {
      user.workSchedule = workSchedule_(input.shifts);
      db.save(user);
      return {message:'Weekly work schedule saved.'};
    }
    if (action === 'create') {
      db.save({type:'group', id:secret_(), title:title_(input.title), owner:me, members:[me]});
    } else if (action === 'rename' || action === 'invite') {
      require_(group && group.owner === me, 'Only the group owner can do that.');
      if (action === 'rename') { group.title = title_(input.title); db.save(group); }
      else {
        const email = email_(input.email);
        require_(!group.members.includes(email), 'Already a member.');
        const old = db.rows.find(r => r.type === 'invite' && r.group === group.id && r.email === email);
        require_(!old || old.sent < Date.now() - HOUR / 12, 'Wait five minutes before resending.');
        const code = secret_();
        db.save(Object.assign(old || {}, {type:'invite', group:group.id, email, code:digest_(code), sent:Date.now()}));
        MailApp.sendEmail(email, 'Join ' + group.title + ' on Common Hours',
          me + ' invited you to ' + group.title + '. Sign in with this email and enter this code under Groups within 7 days.\n\n' + code + '\n\n' + APP_URL);
      }
    } else if (action === 'join') {
      const code = digest_(String(input.code).trim());
      const invite = db.rows.find(r => r.type === 'invite' && r.email === me && r.code === code && r.sent > Date.now()-168*HOUR);
      require_(invite, 'This invite is invalid or expired for your email.');
      const target = db.rows.find(r => r.type === 'group' && r.id === invite.group);
      if (!target.members.includes(me)) { target.members.push(me); db.save(target); }
      invite.code = ''; db.save(invite);
    } else if (action === 'block') {
      const slot = interval_(input);
      require_(['once','daily','weekly'].includes(input.repeat), 'Choose a repeat option.');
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
      require_(Utilities.parseDate(slot.day+' '+slot.start, ZONE,'yyyy-MM-dd HH:mm').getTime() > Date.now(), 'Choose a future time.');
      const busy = conflicts_(db.rows, members, slot, '');
      require_(!busy.length, 'Unavailable at this time: ' + busy.join(', '));
      if (action === 'check') return {message:'Everyone selected is available.'};
      const responses = {};
      members.forEach(m => responses[m] = m === me ? 'Going' : 'Invited');
      return sendEvent_(db, db.save({...slot, type:'event', id:secret_(), title:title_(input.title), group:group.id, owner:me, responses, pending:members.filter(m => m !== me)}));
    } else if (action === 'rsvp') {
      require_(event && event.owner !== me && ['Going','Declined'].includes(input.answer), 'Invalid RSVP.');
      if (input.answer === 'Going') require_(!conflicts_(db.rows,[me],event,event.id).length, 'Your schedule now conflicts.');
      event.responses[me] = input.answer; db.save(event);
    } else if (action === 'retry') {
      require_(event && event.owner === me, 'Only the organizer can retry emails.');
      return sendEvent_(db,event);
    } else throw new Error('Unknown action.');
    return {};
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}
