// Decides which notifications FREE ka beh? should show. Pure functions: no DOM, storage or timers,
// so the rules can be tested on their own. index.html stores the state and shows the notifications.
'use strict';
var CommonHoursNotify = (function () {
  var MINUTE = 60 * 1000, DAY = 24 * 60 * MINUTE;
  var LEAD = 15 * MINUTE;            // "Starting soon" alert this long before an event
  var STATUSES = ['Going', 'Invited', 'Declined'];

  function str(value, max) { return typeof value === 'string' ? value.slice(0, max) : ''; }

  // Accept only the fields we use, with sane types, from the embedded app.
  function clean(events) {
    if (!Array.isArray(events)) return [];
    return events.slice(0, 500).map(function (e) {
      e = e || {};
      return {
        id: str(e.id, 100), title: str(e.title, 100), owner: str(e.owner, 254), ownerName: str(e.ownerName, 254),
        status: STATUSES.indexOf(e.status) >= 0 ? e.status : 'Invited',
        startMs: Number(e.startMs), endMs: Number(e.endMs), allDay: e.allDay === true,
        reminderDays: [0, 1, 2, 3, 7, 14].indexOf(Number(e.reminderDays)) >= 0 ? Number(e.reminderDays) : 0,
        when: str(e.when, 200)
      };
    }).filter(function (e) { return e.id && isFinite(e.startMs) && isFinite(e.endMs); });
  }

  // New invitations since the last sync. The first sync for an account only records what exists,
  // so turning notifications on (or signing in) never floods you with old invitations.
  function sync(store, me, events) {
    var same = store && store.me === me;
    var next = {me: me, known: same && Array.isArray(store.known) ? store.known.slice() : null, sent: same && store.sent ? store.sent : {}};
    var notes = [];
    if (next.known === null) {
      next.known = events.map(function (e) { return e.id; });
    } else {
      events.forEach(function (e) {
        if (next.known.indexOf(e.id) < 0 && e.owner !== me && e.status === 'Invited') {
          notes.push({key: 'new:' + e.id, title: 'New invitation · ' + e.title, body: e.ownerName + ' invited you. ' + e.when});
        }
      });
      events.forEach(function (e) { if (next.known.indexOf(e.id) < 0) next.known.push(e.id); });
      next.known = next.known.slice(-500);
    }
    return {store: next, notes: unsent(next, notes)};
  }

  // Alerts due now: 15 minutes before a timed event starts, and from the event's reminder day.
  function due(store, events, now) {
    var notes = [];
    events.forEach(function (e) {
      if (e.status === 'Declined') return;
      var until = e.startMs - now;
      if (!e.allDay && until <= LEAD && until > -5 * MINUTE) {
        var mins = Math.round(until / MINUTE);
        notes.push({key: 'soon:' + e.id, title: 'Starting soon · ' + e.title, body: (mins > 0 ? 'Starts in ' + mins + ' minute' + (mins === 1 ? '' : 's') + '. ' : 'Starting now. ') + e.when});
      }
      if (e.reminderDays && until > LEAD && until <= e.reminderDays * DAY) {
        var days = Math.ceil(until / DAY);
        notes.push({key: 'remind:' + e.id, title: 'Reminder · ' + e.title, body: (days <= 1 ? 'Coming up within a day. ' : 'Coming up in ' + days + ' days. ') + e.when});
      }
    });
    return unsent(store, notes);
  }

  function unsent(store, notes) {
    return notes.filter(function (n) { return !(store.sent && store.sent[n.key]); });
  }

  // Remember what was shown; forget entries after 60 days.
  function markSent(store, notes, now) {
    var sent = {};
    Object.keys(store.sent || {}).forEach(function (k) { if (now - store.sent[k] < 60 * DAY) sent[k] = store.sent[k]; });
    notes.forEach(function (n) { sent[n.key] = now; });
    return {me: store.me, known: store.known, sent: sent};
  }

  return {clean: clean, sync: sync, due: due, markSent: markSent, LEAD: LEAD};
})();
