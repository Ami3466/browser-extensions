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
    if (ev.endTime === ev.time && end === ev.date) e = s + 36e5; // the same time twice is no end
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
  // Outlook's names for time zones (Unicode CLDR windowsZones). ~ stands for " Standard Time".
  var WIN = {}, BY_ZONE = {'Etc/GMT+12':['Dateline~'],'Etc/GMT+11':['UTC-11'],'America/Adak':['Aleutian~'],'Pacific/Honolulu':['Hawaiian~'],'Pacific/Marquesas':['Marquesas~'],'America/Anchorage':['Alaskan~'],'Etc/GMT+9':['UTC-09'],'America/Tijuana':['Pacific~ (Mexico)'],'Etc/GMT+8':['UTC-08'],'America/Los_Angeles':['Pacific~'],'America/Phoenix':['US Mountain~'],'America/Mazatlan':['Mountain~ (Mexico)'],'America/Denver':['Mountain~'],'America/Vancouver':['British Columbia~'],'America/Whitehorse':['Yukon~'],'America/Edmonton':['Alberta~'],'America/Guatemala':['Central America~'],'America/Chicago':['Central~'],'Pacific/Easter':['Easter Island~'],'America/Mexico_City':['Central~ (Mexico)'],'America/Regina':['Canada Central~'],'America/Winnipeg':['Manitoba~'],'America/Bogota':['SA Pacific~'],'America/Cancun':['Eastern~ (Mexico)'],'America/New_York':['Eastern~'],'America/Port-au-Prince':['Haiti~'],'America/Havana':['Cuba~'],'America/Indiana/Indianapolis':['US Eastern~'],'America/Grand_Turk':['Turks And Caicos~'],'America/Asuncion':['Paraguay~'],'America/Halifax':['Atlantic~'],'America/Caracas':['Venezuela~'],'America/Cuiaba':['Central Brazilian~'],'America/La_Paz':['SA Western~'],'America/Santiago':['Pacific SA~'],'America/St_Johns':['Newfoundland~'],'America/Araguaina':['Tocantins~'],'America/Sao_Paulo':['E. South America~'],'America/Cayenne':['SA Eastern~'],'America/Argentina/Buenos_Aires':['Argentina~'],'America/Nuuk':['Greenland~'],'America/Montevideo':['Montevideo~'],'America/Punta_Arenas':['Magallanes~'],'America/Miquelon':['Saint Pierre~'],'America/Bahia':['Bahia~'],'Etc/GMT+2':['UTC-02'],'Atlantic/Azores':['Azores~'],'Atlantic/Cape_Verde':['Cape Verde~'],'UTC':['UTC'],'Europe/London':['GMT~'],'Atlantic/Reykjavik':['Greenwich~'],'Africa/Sao_Tome':['Sao Tome~'],'Africa/Casablanca':['Morocco~'],'Europe/Berlin':['W. Europe~'],'Europe/Budapest':['Central Europe~'],'Europe/Paris':['Romance~'],'Europe/Warsaw':['Central European~'],'Africa/Lagos':['W. Central Africa~'],'Asia/Amman':['Jordan~'],'Europe/Bucharest':['GTB~'],'Asia/Beirut':['Middle East~'],'Africa/Cairo':['Egypt~'],'Europe/Chisinau':['E. Europe~'],'Asia/Damascus':['Syria~'],'Asia/Hebron':['West Bank~'],'Africa/Johannesburg':['South Africa~'],'Europe/Kiev':['FLE~'],'Asia/Jerusalem':['Israel~'],'Africa/Juba':['South Sudan~'],'Europe/Kaliningrad':['Kaliningrad~'],'Africa/Khartoum':['Sudan~'],'Africa/Tripoli':['Libya~'],'Africa/Windhoek':['Namibia~'],'Asia/Baghdad':['Arabic~'],'Europe/Istanbul':['Turkey~'],'Asia/Riyadh':['Arab~'],'Europe/Minsk':['Belarus~'],'Europe/Moscow':['Russian~'],'Africa/Nairobi':['E. Africa~'],'Asia/Tehran':['Iran~'],'Asia/Dubai':['Arabian~'],'Europe/Astrakhan':['Astrakhan~'],'Asia/Baku':['Azerbaijan~'],'Europe/Samara':['Russia Time Zone 3'],'Indian/Mauritius':['Mauritius~'],'Europe/Saratov':['Saratov~'],'Asia/Tbilisi':['Georgian~'],'Europe/Volgograd':['Volgograd~'],'Asia/Yerevan':['Caucasus~'],'Asia/Kabul':['Afghanistan~'],'Asia/Tashkent':['West Asia~'],'Asia/Yekaterinburg':['Ekaterinburg~'],'Asia/Karachi':['Pakistan~'],'Asia/Qyzylorda':['Qyzylorda~'],'Asia/Kolkata':['India~'],'Asia/Colombo':['Sri Lanka~'],'Asia/Kathmandu':['Nepal~'],'Asia/Bishkek':['Central Asia~'],'Asia/Dhaka':['Bangladesh~'],'Asia/Omsk':['Omsk~'],'Asia/Yangon':['Myanmar~'],'Asia/Bangkok':['SE Asia~'],'Asia/Barnaul':['Altai~'],'Asia/Hovd':['W. Mongolia~'],'Asia/Krasnoyarsk':['North Asia~'],'Asia/Novosibirsk':['N. Central Asia~'],'Asia/Tomsk':['Tomsk~'],'Asia/Shanghai':['China~'],'Asia/Irkutsk':['North Asia East~'],'Asia/Singapore':['Singapore~'],'Australia/Perth':['W. Australia~'],'Asia/Taipei':['Taipei~'],'Asia/Ulaanbaatar':['Ulaanbaatar~'],'Australia/Eucla':['Aus Central W.~'],'Asia/Chita':['Transbaikal~'],'Asia/Tokyo':['Tokyo~'],'Asia/Pyongyang':['North Korea~'],'Asia/Seoul':['Korea~'],'Asia/Yakutsk':['Yakutsk~'],'Australia/Adelaide':['Cen. Australia~'],'Australia/Darwin':['AUS Central~'],'Australia/Brisbane':['E. Australia~'],'Australia/Sydney':['AUS Eastern~'],'Pacific/Port_Moresby':['West Pacific~'],'Australia/Hobart':['Tasmania~'],'Asia/Vladivostok':['Vladivostok~'],'Australia/Lord_Howe':['Lord Howe~'],'Pacific/Bougainville':['Bougainville~'],'Asia/Srednekolymsk':['Russia Time Zone 10'],'Asia/Magadan':['Magadan~'],'Pacific/Norfolk':['Norfolk~'],'Asia/Sakhalin':['Sakhalin~'],'Pacific/Guadalcanal':['Central Pacific~'],'Asia/Kamchatka':['Russia Time Zone 11'],'Pacific/Auckland':['New Zealand~'],'Etc/GMT-12':['UTC+12'],'Pacific/Fiji':['Fiji~'],'Pacific/Chatham':['Chatham Islands~'],'Etc/GMT-13':['UTC+13'],'Pacific/Tongatapu':['Tonga~'],'Pacific/Apia':['Samoa~'],'Pacific/Kiritimati':['Line Islands~']};
  Object.keys(BY_ZONE).forEach(function (z) { BY_ZONE[z].forEach(function (n) { WIN[n.replace('~', ' Standard Time')] = z; }); });
  // A zone the file describes itself (VTIMEZONE): the wall clock => UTC ms, or null.
  function ownZone(rules, date, time) {
    var d = date.split('-'), t = time.split(':'), wall = Date.UTC(+d[0], d[1] - 1, +d[2], +t[0], +t[1]), best = null;
    (rules || []).forEach(function (r) {
      [+d[0] - 1, +d[0]].forEach(function (y) {
        var on = r.start, by = r.rule && /BYDAY=(-?\d)(SU|MO|TU|WE|TH|FR|SA)/.exec(r.rule), mo = r.rule && /BYMONTH=(\d+)/.exec(r.rule);
        if (by && mo) {
          var n = +by[1], w = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'].indexOf(by[2]), day, last = new Date(Date.UTC(y, +mo[1], 0));
          if (n > 0) day = 1 + (w - new Date(Date.UTC(y, mo[1] - 1, 1)).getUTCDay() + 7) % 7 + (n - 1) * 7;
          else day = last.getUTCDate() - (last.getUTCDay() - w + 7) % 7 + (n + 1) * 7;
          on = Date.UTC(y, mo[1] - 1, day) + (r.start % 864e5 + 864e5) % 864e5;
          if (on < r.start) return;
        }
        if (on <= wall && (!best || on > best.on)) best = { on: on, to: r.to };
      });
    });
    best = best || (rules || [])[0];
    return best ? wall - best.to * 6e4 : null;
  }
  function when(line, own) {
    if (!line) return null;
    var m = /^(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z)?)?$/.exec(line.value.trim());
    if (!m) return null;
    var date = m[1] + '-' + m[2] + '-' + m[3];
    if (!m[4]) return { date: date, allDay: true };
    var time = m[4] + ':' + m[5], z = m[7] ? 'UTC' : line.params.TZID || '', zone = WIN[z] || z.replace(/^\/[^/]+\/[^/]+\//, '');
    try { if (zone) return { date: date, time: time, zone: zone, ms: toUtc(date, time, zone) }; } catch (e) {}
    var ms = z && own ? ownZone(own[z], date, time) : null;
    if (ms !== null) return { date: date, time: time, zone: '', ms: ms };
    return { date: date, time: time, zone: '', unknownZone: z }; // no zone: the reader's own clock
  }
  function parseIcs(text) {
    var lines = String(text).replace(/\r\n?/g, '\n').replace(/\n[ \t]/g, '').split('\n'), out = [], cur = null, depth = 0, own = {}, tz = null, rule = null;
    if (!/BEGIN:VCALENDAR/i.test(text)) return null;
    lines.forEach(function (l) {
      var m = /^([A-Za-z0-9-]+)((?:;[^:;="]+=(?:"[^"]*"|[^:;"]*))*):([\s\S]*)$/.exec(l);
      if (!m) return;
      var name = m[1].toUpperCase(), params = {};
      m[2].replace(/;([^=;]+)=("[^"]*"|[^;]*)/g, function (s, k, v) { params[k.toUpperCase()] = v.replace(/^"|"$/g, ''); });
      if (name === 'BEGIN' && /^VTIMEZONE$/i.test(m[3])) { tz = []; return; }
      if (name === 'END' && /^VTIMEZONE$/i.test(m[3])) { if (tz && tz.id) own[tz.id] = tz; tz = null; return; }
      if (tz) {
        var at = /^(\d{4})(\d\d)(\d\d)T(\d\d)(\d\d)/.exec(m[3]), off = /^([+-])(\d\d)(\d\d)/.exec(m[3]);
        if (name === 'BEGIN') rule = { start: 0, to: 0 };
        else if (name === 'END' && rule) { if (/STANDARD/i.test(m[3])) tz.unshift(rule); else tz.push(rule); rule = null; }
        else if (name === 'TZID') tz.id = m[3];
        else if (rule && name === 'DTSTART' && at) { rule.start = new Date(Date.UTC(2000, at[2] - 1, +at[3], +at[4], +at[5])).setUTCFullYear(+at[1]); }
        else if (rule && name === 'RRULE') rule.rule = m[3].toUpperCase();
        else if (rule && name === 'TZOFFSETTO' && off) rule.to = (off[1] === '-' ? -1 : 1) * (off[2] * 60 + +off[3]);
        return;
      }
      if (name === 'BEGIN') { if (/^VEVENT$/i.test(m[3])) cur = {}; else if (cur) depth++; return; }
      if (name === 'END') { if (/^VEVENT$/i.test(m[3])) { out.push(cur); cur = null; } else if (cur) depth--; return; }
      if (cur && !depth && name === 'EXDATE') (cur.gone = cur.gone || []).push({ value: m[3], params: params });
      if (cur && !depth && !cur[name]) cur[name] = { value: m[3], params: params };
    });
    var txt = function (x) { return x ? x.value.replace(/\\([\\;,nN])/g, function (a, c) { return /n/i.test(c) ? '\n' : c; }) : ''; };
    var moved = {};
    out.forEach(function (e) { if (e['RECURRENCE-ID'] && e.UID) moved[e.UID.value] = true; });
    return out.map(function (e) {
      var s = when(e.DTSTART, own), en = when(e.DTEND, own), d = e.DURATION && /^P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:\d+S)?)?$/.exec(e.DURATION.value);
      if (en && en.allDay) en.date = s && en.date <= s.date ? s.date : addDays(en.date, -1); // the file stores the day after
      var gone = [];
      (e.gone || []).forEach(function (x) { x.value.split(',').forEach(function (v) { var w = when({ value: v, params: x.params }, own); if (w) gone.push(w); }); });
      if (!en && d && s) {
        var mins = ((+d[1] || 0) * 7 + (+d[2] || 0)) * 1440 + (+d[3] || 0) * 60 + (+d[4] || 0);
        if (s.ms) en = { ms: s.ms + mins * 6e4, zone: s.zone }; else if (s.allDay) en = { date: addDays(s.date, Math.max(0, mins / 1440 - 1)), allDay: true };
        else { var w = new Date(Date.parse(s.date + 'T' + s.time + ':00Z') + mins * 6e4).toISOString(); en = { date: w.slice(0, 10), time: w.slice(11, 16), zone: '', unknownZone: s.unknownZone }; }
      }
      return { title: txt(e.SUMMARY), location: txt(e.LOCATION), notes: txt(e.DESCRIPTION), url: txt(e.URL), repeats: e.RRULE ? e.RRULE.value : '', changed: !!e.RRULE && (gone.length > 0 || !!(e.UID && moved[e.UID.value])), firstGone: !!s && gone.some(function (g) { return g.ms && s.ms ? g.ms === s.ms : g.date === s.date && g.time === s.time; }), cancelled: !!e.STATUS && /CANCELLED/i.test(e.STATUS.value), start: s, end: en };
    });
  }

  // ── Spreadsheet ──
  // Does the quote at i open a quoted cell? A ditto mark or "Finals" night is just text.
  function closes(text, i, sep) {
    if (sep === '\t' && (text[i + 1] === undefined || /[\t\r\n]/.test(text[i + 1]))) return false;
    for (var j = text.indexOf('"', i + 1); j >= 0; j = text.indexOf('"', j + 1)) {
      if (text[j + 1] === '"') { j++; continue; }
      return text[j + 1] === undefined || text[j + 1] === sep || /[\r\n]/.test(text[j + 1]);
    }
    return false;
  }
  // A file => text. Excel on Windows still saves plain CSV as Windows-1252, and "Unicode text" as UTF-16.
  function decode(buf, unfold) {
    var b = new Uint8Array(buf);
    if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
    if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
    if (unfold) { // a long line may be cut in the middle of a letter, so join the bytes first
      var o = new Uint8Array(b.length), n = 0;
      for (var i = 0; i < b.length; i++) {
        var k = b[i] === 13 && b[i + 1] === 10 ? 2 : b[i] === 10 || b[i] === 13 ? 1 : 0;
        if (k && (b[i + k] === 32 || b[i + k] === 9)) i += k; else o[n++] = b[i];
      }
      b = o.subarray(0, n);
    }
    try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch (e) { return new TextDecoder('windows-1252').decode(b); }
  }
  function parseCsv(text) {
    text = String(text).replace(/^\ufeff/, '');
    var first = text.split(/\r?\n/)[0], sep = [',', ';', '\t'].sort(function (a, b) { return first.split(b).length - first.split(a).length; })[0];
    var rows = [], row = [], cell = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"' && !cell && closes(text, i, sep)) q = true;
      else if (c === sep) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    rows.forEach(function (r, i) { r.n = i + 1; }); // the row number people see in their spreadsheet
    return rows.filter(function (r) { return r.some(function (x) { return x.trim(); }); });
  }
  // ── Excel (.xlsx) ── a zip of XML files. Read here, so that the file stays on the computer.
  function xml(s) { return s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi, function (_, h, d, n) { return n ? { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[n.toLowerCase()] : String.fromCodePoint(h ? parseInt(h, 16) : +d); }).replace(/_x000D_/g, ''); }
  function attr(s, n) { var m = new RegExp('(?:^|\\s)' + n + '=(?:"([^"]*)"|\'([^\']*)\')').exec(s); return m ? xml(m[1] != null ? m[1] : m[2]) : ''; }
  function tags(s, n) { var out = [], m, re = new RegExp('<(?:\\w+:)?' + n + '(?=[\\s/>])([^>]*?)(?:/>|>([\\s\\S]*?)</(?:\\w+:)?' + n + '>)', 'g'); while ((m = re.exec(s))) out.push({ a: m[1], t: m[2] || '' }); return out; }
  function words(s) { return tags(s.replace(/<(?:\w+:)?rPh[\s>][\s\S]*?<\/(?:\w+:)?rPh>/g, ''), 't').map(function (t) { return xml(t.t); }).join(''); }
  // What a number format shows: 'd' a date, 't' a time, 'dt' both, '' a plain number.
  function kind(id, code) {
    if (code == null) return id >= 14 && id <= 17 || id >= 27 && id <= 31 || id >= 34 && id <= 36 || id >= 50 && id <= 58 ? 'd' : id >= 18 && id <= 21 || id === 32 || id === 33 || id >= 45 && id <= 47 ? 't' : id === 22 ? 'dt' : '';
    code = code.replace(/"[^"]*"|\\.|[_*]./g, '').split(';')[0].replace(/\[(h+|m+|s+)\]/gi, '$1').replace(/\[[^\]]*\]/g, '');
    if (/general/i.test(code)) return '';
    var t = /[hs]/i.test(code), d = /[dy]/i.test(code) || !t && /m/i.test(code);
    return (d ? 'd' : '') + (t ? 't' : '');
  }
  function serial(n, k, y1904) {
    var min = Math.round(n * 1440), x = new Date(Date.UTC(1899, 11, 30 + (y1904 ? 1462 : 0)) + (k === 'd' ? Math.floor(n) * 1440 : min) * 6e4), iso = isNaN(x) ? '' : x.toISOString();
    return !iso ? String(n) : k === 'd' ? iso.slice(0, 10) : k === 't' ? iso.slice(11, 16) : iso.slice(0, 16).replace('T', ' ');
  }
  function unzip(buf) {
    var v = new DataView(buf), e = buf.byteLength - 22, files = {};
    while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('zip');
    for (var i = 0, n = v.getUint16(e + 10, true), p = v.getUint32(e + 16, true); i < n; i++) {
      var len = v.getUint16(p + 28, true), at = v.getUint32(p + 42, true), name = new TextDecoder().decode(new Uint8Array(buf, p + 46, len));
      files[name.replace(/^\//, '').toLowerCase()] = { how: v.getUint16(p + 10, true), from: at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true), size: v.getUint32(p + 20, true) };
      p += 46 + len + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    return function (name) {
      var f = files[name.replace(/^\//, '').toLowerCase()];
      if (!f) return Promise.resolve('');
      var s = new Blob([new Uint8Array(buf, f.from, f.size)]).stream();
      return new Response(f.how ? s.pipeThrough(new DecompressionStream('deflate-raw')) : s).text();
    };
  }
  // ArrayBuffer => { csv, sheet, sheets } for the first sheet that is not hidden. Rejects with a sentence to show.
  function readXlsx(buf) {
    var b = new Uint8Array(buf, 0, Math.min(4, buf.byteLength)), file;
    if (b[0] === 0xd0 && b[1] === 0xcf) return Promise.reject(new Error('This is an old Excel file (.xls) or it has a password. In Excel, use Save As, choose .xlsx without a password, and try again.'));
    try { file = unzip(buf); } catch (e) { return Promise.reject(new Error('This file could not be opened. Save it as .xlsx or .csv and try again.')); }
    return Promise.all(['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml', 'xl/styles.xml'].map(file)).then(function (x) {
      var all = tags(x[0], 'sheet').filter(function (s) { return !/hidden/i.test(attr(s.a, 'state')); }), sh = all[0];
      var rel = sh && tags(x[1], 'Relationship').filter(function (r) { return attr(r.a, 'Id') === attr(sh.a, '(?:\\w+:)?id'); })[0];
      if (!rel) throw new Error('This is not an Excel file with a sheet in it. Save your list as .xlsx or .csv and try again.');
      var target = attr(rel.a, 'Target'), y1904 = /<(?:\w+:)?workbookPr[^>]*date1904=["'](1|true)/.test(x[0]);
      var text = tags(x[2], 'si').map(function (s) { return words(s.t); }), codes = {};
      tags(x[3], 'numFmt').forEach(function (f) { codes[attr(f.a, 'numFmtId')] = attr(f.a, 'formatCode'); });
      var kinds = tags((tags(x[3], 'cellXfs')[0] || { t: '' }).t, 'xf').map(function (f) { var id = attr(f.a, 'numFmtId'); return kind(+id, codes[id]); });
      return file(target[0] === '/' ? target : 'xl/' + target).then(function (s) {
        var rows = [];
        tags((tags(s, 'sheetData')[0] || { t: '' }).t, 'row').forEach(function (r) {
          var n = (+attr(r.a, 'r') || rows.length + 1) - 1, row = [];
          if (n > 20000) return;
          while (rows.length < n) rows.push([]);
          tags(r.t, 'c').forEach(function (c) {
            var ref = /^[A-Z]+/.exec(attr(c.a, 'r')), col = ref ? ref[0].split('').reduce(function (a, l) { return a * 26 + l.charCodeAt(0) - 64; }, 0) - 1 : row.length, t = attr(c.a, 't'), v = tags(c.t, 'v')[0], k = kinds[+attr(c.a, 's') || 0];
            if (col > 200) return;
            v = v ? xml(v.t) : '';
            while (row.length < col) row.push('');
            row[col] = t === 's' ? text[+v] || '' : t === 'inlineStr' ? words(c.t) : t === 'b' ? (v === '1' ? 'TRUE' : 'FALSE') : t === 'e' ? '' : t === 'd' ? v.replace('T', ' ').slice(0, 16).replace(/ 00:00$/, '') : t !== 'str' && v && k && isFinite(v) ? serial(+v, k, y1904) : v;
          });
          rows[n] = row;
        });
        while (rows.length && !rows[rows.length - 1].some(Boolean)) rows.pop();
        var wide = rows.reduce(function (a, r) { return Math.max(a, r.reduce(function (z, c, i) { return c ? i + 1 : z; }, 0)); }, 1);
        if (!rows.length) throw new Error('The first sheet, “' + attr(sh.a, 'name') + '”, is empty. Move your list to the first sheet and try again.');
        return { sheet: attr(sh.a, 'name'), sheets: all.length, csv: rows.map(function (r) { return Array.from({ length: wide }, function (_, i) { var c = String(r[i] || '').replace(/\r\n?/g, '\n'); return /["\n,;\t]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(','); }).join('\n') };
      });
    });
  }
  var MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  function readDate(s, dayFirst) {
    s = String(s || '').trim();
    var m, y, mo, d;
    if ((m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if ((m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4}|\d{2})$/.exec(s))) { y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; mo = dayFirst ? +m[2] : +m[1]; d = dayFirst ? +m[1] : +m[2]; }
    else if ((m = /^(?:[a-z]+,?\s+)?(\d{1,2})(?:st|nd|rd|th)?[\s-]+([a-z]{3})[a-z]*\.?,?[\s-]+(\d{4}|\d{2})$/i.exec(s))) { d = +m[1]; mo = MON[m[2].toLowerCase()]; y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; }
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
    // "Date, Start, End" with times under Start and End.
    var times = function (i) { var v = rows.slice(1).map(function (r) { return (r[i] || '').trim(); }).filter(Boolean); return v.length > 0 && v.every(readTime); };
    var st = head.indexOf('start'), en = head.indexOf('end');
    if (st >= 0 && at.date !== st && at.time == null && times(st)) at.time = st;
    if (en >= 0 && at.endDate === en && at.endTime == null && times(en)) { at.endTime = en; delete at.endDate; }
    // One cell can hold the date and the time: "2027-02-18 18:00".
    var both2 = function (s) { var m = /^(.*\d)(?:,?\s+|T)(\d{1,2}:\d{2}(?::\d{2})?\s*(?:[ap]\.?m\.?)?)$/i.exec(s); return m && (readDate(m[1]) || readDate(m[1], true)) ? [m[1], m[2]] : [s, '']; };
    var raw = function (r, k) { return at[k] == null ? '' : (r[at[k]] || '').trim(); };
    var get = function (r, k) { return k === 'date' || k === 'endDate' ? both2(raw(r, k))[0] : k === 'time' ? raw(r, k) || both2(raw(r, 'date'))[1] : k === 'endTime' ? raw(r, k) || both2(raw(r, 'endDate'))[1] : raw(r, k); };
    var dayFirst = order === 'dmy', unsure = false;
    if (order === 'auto' || !order) {
      var d = 0, m = 0, both = 0;
      rows.slice(1).forEach(function (r) { [get(r, 'date'), get(r, 'endDate')].forEach(function (s) { var x = /^(\d{1,2})[-\/.](\d{1,2})[-\/.]\d{2,4}$/.exec(s); if (!x) return; if (+x[1] > 12) d++; else if (+x[2] > 12) m++; else both++; }); });
      dayFirst = d > m; unsure = both > 0 && !d && !m;
    }
    rows.slice(1).forEach(function (r, i) {
      var n = 'Row ' + (r.n || i + 2) + ': ', ev = { title: get(r, 'title'), location: get(r, 'location'), notes: get(r, 'notes'), zone: zone };
      ev.date = readDate(get(r, 'date'), dayFirst);
      if (!ev.title && r.every(function (c) { return /^(true|false)?$/i.test(c.trim()); })) return; // an unused row with a tick box
      if (!ev.title) return errors.push(n + 'no title.');
      if (!get(r, 'date')) return errors.push(n + 'no date.');
      if (!ev.date) return errors.push(n + 'could not read the date "' + get(r, 'date') + '".');
      var ed = get(r, 'endDate'), t = get(r, 'time'), et = get(r, 'endTime');
      ev.endDate = ed ? readDate(ed, dayFirst) : ev.date;
      if (!ev.endDate) return errors.push(n + 'could not read the end date "' + ed + '".');
      if (ev.endDate < ev.date) return errors.push(n + 'it ends before it starts.');
      ev.allDay = /^(true|yes|y|1)$/i.test(get(r, 'allDay')) || !t;
      // Outlook: all day from midnight to midnight, so the last day is the one before.
      if (ev.allDay && ev.endDate > ev.date && readTime(t) === '00:00' && readTime(et) === '00:00') ev.endDate = addDays(ev.endDate, -1);
      if (!ev.allDay) {
        ev.time = readTime(t); ev.endTime = et ? readTime(et) : '';
        if (!ev.time) return errors.push(n + 'could not read the time "' + t + '".');
        if (et && !ev.endTime) return errors.push(n + 'could not read the end time "' + et + '".');
        if (!et && ev.endDate > ev.date) return errors.push(n + 'it ends on another day, so add an end time.');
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
      return [e.title, s[0], s[1], n[0], n[1], e.start.allDay ? 'True' : 'False', e.location, e.notes, e.repeats + (e.changed ? ' (' + (e.firstGone ? 'first date cancelled, ' : '') + 'some dates cancelled or moved)' : ''), e.cancelled ? 'True' : ''];
    }));
  }
  // A cell that starts like a formula gets a leading ' so a spreadsheet shows it as text.
  function toCsv(rows, sep) {
    sep = sep || ',';
    return rows.map(function (r) { return r.map(function (c) { c = String(c == null ? '' : c).replace(/\r\n?/g, '\n'); if (/^[\s]*[=+\-@]/.test(c)) c = "'" + c; return /["\n,;\t]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(sep); }).join('\r\n') + '\r\n';
  }
  var api = { toRows: toRows, toCsv: toCsv, offset: offset, toUtc: toUtc, range: range, links: links, toIcs: toIcs, parseIcs: parseIcs, parseCsv: parseCsv, decode: decode, readXlsx: readXlsx, readDate: readDate, readTime: readTime, sheetToEvents: sheetToEvents, esc: esc };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Cal = api;
})(this);
