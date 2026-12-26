// Calendar helpers for the free tools. Everything runs in the browser; nothing is uploaded.
(function (root) {
  var p2 = function (n) { return (n < 10 ? '0' : '') + n; };
  // Minutes east of UTC for a zone at an instant.
  function offset(zone, ms) {
    var p = {}, s = Math.floor(ms / 1000) * 1000;
    new Intl.DateTimeFormat('en-US', { timeZone: zone, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' })
      .formatToParts(new Date(s)).forEach(function (x) { p[x.type] = x.value; });
    return Math.round((Date.UTC(+p.year, p.month - 1, +p.day, p.hour % 24, +p.minute, +p.second) - s) / 60000);
  }
  // Wall clock 'YYYY-MM-DD', 'HH:MM' in a zone => UTC ms. Skipped hours move forward, repeated hours take the first.
  function toUtc(date, time, zone) {
    var d = date.split('-'), t = (time || '00:00').split(':'), wall = Date.UTC(+d[0], d[1] - 1, +d[2], +t[0], +t[1]);
    var a = offset(zone, wall - 864e5), b = offset(zone, wall + 864e5), best = null;
    [a, b].forEach(function (o) { var c = wall - o * 6e4; if (offset(zone, c) === o && (best === null || c < best)) best = c; });
    return best === null ? wall - a * 6e4 : best;
  }
  function stamp(ms) { return new Date(ms).toISOString().replace(/[-:]/g, '').replace(/\.\d+/, ''); }
  function addDays(date, n) { var d = date.split('-'); return new Date(Date.UTC(+d[0], d[1] - 1, +d[2] + n)).toISOString().slice(0, 10); }
  function validDate(y, m, d) { var x = new Date(Date.UTC(y, m - 1, d)); return x.getUTCFullYear() === y && x.getUTCMonth() === m - 1 && x.getUTCDate() === d; }

  // ev: { title, date, time, endDate, endTime, allDay, zone, location, notes } => { start, end } stamps (end exclusive for all-day)
  function range(ev) {
    var end = ev.endDate || ev.date;
    if (ev.allDay || !ev.time) return { allDay: true, start: ev.date.replace(/-/g, ''), end: addDays(end < ev.date ? ev.date : end, 1).replace(/-/g, '') };
    var s = toUtc(ev.date, ev.time, ev.zone), e = ev.endTime ? toUtc(end, ev.endTime, ev.zone) : s + 36e5;
    if (e <= s) e = toUtc(addDays(end, 1), ev.endTime, ev.zone);
    return { allDay: false, start: stamp(s), end: stamp(e) };
  }
  function query(o) { return Object.keys(o).filter(function (k) { return o[k]; }).map(function (k) { return k + '=' + encodeURIComponent(o[k]); }).join('&'); }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function dash(s) { return s.replace(/^(\d{4})(\d\d)(\d\d)/, '$1-$2-$3').replace(/T(\d\d)(\d\d)(\d\d)/, 'T$1:$2:$3'); }
  function links(ev) {
    var r = range(ev), o = { path: '/calendar/action/compose', rru: 'addevent', subject: ev.title, startdt: dash(r.start), enddt: dash(r.end), body: ev.notes && esc(ev.notes).replace(/\n/g, '<br>'), location: ev.location, allday: r.allDay ? 'true' : '' };
    return {
      google: 'https://calendar.google.com/calendar/render?' + query({ action: 'TEMPLATE', text: ev.title, dates: r.start + '/' + r.end, details: ev.notes, location: ev.location }),
      outlook: 'https://outlook.live.com/calendar/deeplink/compose?' + query(o),
      office: 'https://outlook.office.com/calendar/deeplink/compose?' + query(o),
    };
  }

  // ── .ics ──
  function fold(line) {
    var out = '', n = 0;
    Array.from(line).forEach(function (c) { var b = new TextEncoder().encode(c).length; if (n + b > 74) { out += '\r\n '; n = 1; } out += c; n += b; });
    return out;
  }
  function toIcs(events) {
    var q = function (s) { return String(s || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n'); };
    var L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//browser-extensions//Free tools//EN', 'CALSCALE:GREGORIAN'], now = Date.now();
    events.forEach(function (ev, i) {
      var r = range(ev), k = r.allDay ? ';VALUE=DATE:' : ':';
      L.push('BEGIN:VEVENT', 'UID:' + now + '-' + i + '-' + Math.random().toString(36).slice(2, 8) + '@ami3466.github.io', 'DTSTAMP:' + stamp(now), 'DTSTART' + k + r.start, 'DTEND' + k + r.end, 'SUMMARY:' + q(ev.title));
      if (ev.location) L.push('LOCATION:' + q(ev.location));
      if (ev.notes) L.push('DESCRIPTION:' + q(ev.notes));
      L.push('END:VEVENT');
    });
    return L.concat('END:VCALENDAR').map(fold).join('\r\n') + '\r\n';
  }
  var WIN = { 'Eastern Standard Time': 'America/New_York', 'Central Standard Time': 'America/Chicago', 'Mountain Standard Time': 'America/Denver', 'Pacific Standard Time': 'America/Los_Angeles', 'GMT Standard Time': 'Europe/London', 'W. Europe Standard Time': 'Europe/Berlin', 'Romance Standard Time': 'Europe/Paris', 'Central Europe Standard Time': 'Europe/Budapest', 'Israel Standard Time': 'Asia/Jerusalem', 'India Standard Time': 'Asia/Kolkata', 'Tokyo Standard Time': 'Asia/Tokyo', 'AUS Eastern Standard Time': 'Australia/Sydney', UTC: 'UTC' };
  function when(line) {
    if (!line) return null;
    var m = /^(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z)?)?$/.exec(line.value.trim());
    if (!m) return null;
    var date = m[1] + '-' + m[2] + '-' + m[3];
    if (!m[4]) return { date: date, allDay: true };
    var time = m[4] + ':' + m[5], z = m[7] ? 'UTC' : line.params.TZID || '', zone = WIN[z] || z.replace(/^\/[^/]+\/[^/]+\//, '');
    try { if (zone) return { date: date, time: time, zone: zone, ms: toUtc(date, time, zone) }; } catch (e) {}
    return { date: date, time: time, zone: '', unknownZone: z }; // no zone: the reader's own clock
  }
  function parseIcs(text) {
    var lines = String(text).replace(/\r\n?/g, '\n').replace(/\n[ \t]/g, '').split('\n'), out = [], cur = null, depth = 0;
    if (!/BEGIN:VCALENDAR/i.test(text)) return null;
    lines.forEach(function (l) {
      var m = /^([A-Za-z0-9-]+)((?:;[^:;="]+=(?:"[^"]*"|[^:;"]*))*):([\s\S]*)$/.exec(l);
      if (!m) return;
      var name = m[1].toUpperCase(), params = {};
      m[2].replace(/;([^=;]+)=("[^"]*"|[^;]*)/g, function (s, k, v) { params[k.toUpperCase()] = v.replace(/^"|"$/g, ''); });
      if (name === 'BEGIN') { if (/^VEVENT$/i.test(m[3])) cur = {}; else if (cur) depth++; return; }
      if (name === 'END') { if (/^VEVENT$/i.test(m[3])) { out.push(cur); cur = null; } else if (cur) depth--; return; }
      if (cur && !depth && !cur[name]) cur[name] = { value: m[3], params: params };
    });
    var txt = function (x) { return x ? x.value.replace(/\\n/gi, '\n').replace(/\\([,;\\])/g, '$1') : ''; };
    return out.map(function (e) {
      var s = when(e.DTSTART), en = when(e.DTEND), d = e.DURATION && /^P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:\d+S)?)?$/.exec(e.DURATION.value);
      if (en && en.allDay) en.date = addDays(en.date, -1); // the file stores the day after
      if (!en && d && s) {
        var mins = ((+d[1] || 0) * 7 + (+d[2] || 0)) * 1440 + (+d[3] || 0) * 60 + (+d[4] || 0);
        if (s.ms) en = { ms: s.ms + mins * 6e4, zone: s.zone }; else if (s.allDay) en = { date: addDays(s.date, Math.max(0, mins / 1440 - 1)), allDay: true };
      }
      return { title: txt(e.SUMMARY), location: txt(e.LOCATION), notes: txt(e.DESCRIPTION), url: txt(e.URL), repeats: e.RRULE ? e.RRULE.value : '', cancelled: !!e.STATUS && /CANCELLED/i.test(e.STATUS.value), start: s, end: en };
    });
  }

  // ── Spreadsheet ──
  function parseCsv(text) {
    text = String(text).replace(/^\ufeff/, '');
    var first = text.split(/\r?\n/)[0], sep = [',', ';', '\t'].sort(function (a, b) { return first.split(b).length - first.split(a).length; })[0];
    var rows = [], row = [], cell = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"' && !cell) q = true;
      else if (c === sep) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (x) { return x.trim(); }); });
  }
  var MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  function readDate(s, dayFirst) {
    s = String(s || '').trim();
    var m, y, mo, d;
    if ((m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if ((m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4}|\d{2})$/.exec(s))) { y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; mo = dayFirst ? +m[2] : +m[1]; d = dayFirst ? +m[1] : +m[2]; }
    else if ((m = /^(?:[a-z]+,?\s+)?(\d{1,2})(?:st|nd|rd|th)?[\s-]+([a-z]{3})[a-z]*\.?,?[\s-]+(\d{4})$/i.exec(s))) { d = +m[1]; mo = MON[m[2].toLowerCase()]; y = +m[3]; }
    else if ((m = /^(?:[a-z]+,\s+)?([a-z]{3})[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/i.exec(s))) { mo = MON[m[1].toLowerCase()]; d = +m[2]; y = +m[3]; }
    return mo && validDate(y, mo, d) ? y + '-' + p2(mo) + '-' + p2(d) : '';
  }
  function readTime(s) {
    var m = /^(\d{1,2})(?:[:.](\d{2}))?(?::\d{2})?\s*([ap])?\.?m?\.?$/i.exec(String(s || '').trim());
    if (!m || (!m[2] && !m[3])) return '';
    var h = +m[1], mi = +(m[2] || 0);
    if (m[3]) { if (h < 1 || h > 12) return ''; h = h % 12 + (m[3].toLowerCase() === 'p' ? 12 : 0); }
    return h < 24 && mi < 60 ? p2(h) + ':' + p2(mi) : '';
  }
  var COLS = { title: ['subject', 'title', 'event', 'name', 'summary', 'event name'], date: ['start date', 'date', 'start', 'day'], time: ['start time', 'time', 'from'], endDate: ['end date', 'end'], endTime: ['end time', 'to', 'until'], allDay: ['all day event', 'all day'], notes: ['description', 'notes', 'details'], location: ['location', 'place', 'venue', 'address'] };
  // Rows => { events, errors: ['Row 3: ...'], dayFirst }. order: 'auto' | 'mdy' | 'dmy'
  function sheetToEvents(text, zone, order) {
    var rows = parseCsv(text), errors = [], events = [], at = {};
    if (rows.length < 2) return { events: [], errors: ['Add a row of column names and at least one event.'] };
    var head = rows[0].map(function (h) { return h.trim().toLowerCase(); });
    Object.keys(COLS).forEach(function (k) { COLS[k].some(function (n) { var i = head.indexOf(n); if (i >= 0) at[k] = i; return i >= 0; }); });
    if (at.title == null || at.date == null) return { events: [], errors: ['The first row needs a column named Subject and one named Start Date.'] };
    var get = function (r, k) { return at[k] == null ? '' : (r[at[k]] || '').trim(); };
    var dayFirst = order === 'dmy', unsure = false;
    if (order === 'auto' || !order) {
      var d = 0, m = 0, both = 0;
      rows.slice(1).forEach(function (r) { [get(r, 'date'), get(r, 'endDate')].forEach(function (s) { var x = /^(\d{1,2})[-\/.](\d{1,2})[-\/.]\d{2,4}$/.exec(s); if (!x) return; if (+x[1] > 12) d++; else if (+x[2] > 12) m++; else both++; }); });
      dayFirst = d > m; unsure = both > 0 && !d && !m;
    }
    rows.slice(1).forEach(function (r, i) {
      var n = 'Row ' + (i + 2) + ': ', ev = { title: get(r, 'title'), location: get(r, 'location'), notes: get(r, 'notes'), zone: zone };
      ev.date = readDate(get(r, 'date'), dayFirst);
      if (!ev.title) return errors.push(n + 'no title.');
      if (!ev.date) return errors.push(n + 'could not read the date "' + get(r, 'date') + '".');
      var ed = get(r, 'endDate'), t = get(r, 'time'), et = get(r, 'endTime');
      ev.endDate = ed ? readDate(ed, dayFirst) : ev.date;
      if (!ev.endDate) return errors.push(n + 'could not read the end date "' + ed + '".');
      if (ev.endDate < ev.date) return errors.push(n + 'it ends before it starts.');
      ev.allDay = /^(true|yes|y|1)$/i.test(get(r, 'allDay')) || !t;
      if (!ev.allDay) {
        ev.time = readTime(t); ev.endTime = et ? readTime(et) : '';
        if (!ev.time) return errors.push(n + 'could not read the time "' + t + '".');
        if (et && !ev.endTime) return errors.push(n + 'could not read the end time "' + et + '".');
      }
      events.push(ev);
    });
    return { events: events, errors: errors, dayFirst: dayFirst, unsure: unsure };
  }
  // Parsed .ics events => rows for a spreadsheet, oldest first. Times are written in `zone`; times without a zone stay as they are.
  function toRows(events, zone) {
    var ms = function (w) { return w.ms || toUtc(w.date, w.time || '00:00', w.zone || zone); };
    var at = function (w) { if (!w) return ['', '']; if (w.allDay) return [w.date, '']; if (!w.ms) return [w.date, w.time]; var i = new Date(w.ms + offset(zone, w.ms) * 6e4).toISOString(); return [i.slice(0, 10), i.slice(11, 16)]; };
    var list = events.filter(function (e) { return e.start; }).sort(function (a, b) { return ms(a.start) - ms(b.start); });
    return [['Subject', 'Start Date', 'Start Time', 'End Date', 'End Time', 'All Day Event', 'Location', 'Description', 'Repeats', 'Cancelled']].concat(list.map(function (e) {
      var s = at(e.start), n = at(e.end || (e.start.allDay ? e.start : null));
      return [e.title, s[0], s[1], n[0], n[1], e.start.allDay ? 'True' : 'False', e.location, e.notes, e.repeats, e.cancelled ? 'True' : ''];
    }));
  }
  // A cell that starts like a formula gets a leading ' so a spreadsheet shows it as text.
  function toCsv(rows, sep) {
    sep = sep || ',';
    return rows.map(function (r) { return r.map(function (c) { c = String(c == null ? '' : c).replace(/\r\n?/g, '\n'); if (/^[\s]*[=+\-@]/.test(c)) c = "'" + c; return /["\n,;\t]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(sep); }).join('\r\n') + '\r\n';
  }
  var api = { toRows: toRows, toCsv: toCsv, offset: offset, toUtc: toUtc, range: range, links: links, toIcs: toIcs, parseIcs: parseIcs, parseCsv: parseCsv, readDate: readDate, readTime: readTime, sheetToEvents: sheetToEvents, esc: esc };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Cal = api;
})(this);
