/**
 * Offers index - טבלת הצעות מחיר מתוך Dropbox /Ness/offers
 * ==============================================
 * גליון "הצעות" בקובץ הזה מתעדכן אוטומטית מתיקיית ההצעות ב-Dropbox:
 *   - כל שעתיים בימים א'-ה' בין 8:00 ל-17:00 (שעון ישראל)
 *   - טעינה ראשונית של כל ההצעות הקיימות ברקע (כל 10 דקות עד סיום, ואז נעצרת)
 *
 * הפעלה חד פעמית: לבחור offersSetup ולהריץ (Run).
 * קריאה מהאתר: ?action=getOffers  (או ?action=getOffers&code=<סמל מוסד>)
 */

var OFFERS_SHEET_ = 'הצעות';
var OFFERS_HEADERS_ = ['מס הצעה', 'מספר לקוח', 'שם לקוח', 'תאריך', 'סה"כ כולל מע"מ', 'הערות', 'קובץ', 'rev', 'עודכן'];
var OFFERS_TZ_ = 'Asia/Jerusalem';
var OFFERS_FOLDER_ = '/Ness/offers';
var OFFERS_BUDGET_MS_ = 4.5 * 60 * 1000;

// === הפעלה חד פעמית ===
function offersSetup() {
  offersSheet_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var f = t.getHandlerFunction();
    if (f === 'offersSyncScheduled' || f === 'offersBackfillTick') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('offersSyncScheduled').timeBased().everyHours(1).inTimezone(OFFERS_TZ_).create();
  ScriptApp.newTrigger('offersBackfillTick').timeBased().everyMinutes(10).create();
  var res = offersSync_();
  Logger.log('offersSetup: ' + JSON.stringify(res));
}

// טריגר שעתי: מריץ בפועל רק בשעות 8,10,12,14,16 בימים א'-ה'
function offersSyncScheduled() {
  var now = new Date();
  var dow = +Utilities.formatDate(now, OFFERS_TZ_, 'u'); // 1=Mon ... 7=Sun
  var hour = +Utilities.formatDate(now, OFFERS_TZ_, 'H');
  if (!(dow === 7 || dow <= 4)) return;
  if (hour < 8 || hour > 16 || hour % 2) return;
  offersSync_();
}

// טעינה ראשונית: רצה עד שאין יותר הצעות חדשות, ואז מוחקת את עצמה
function offersBackfillTick() {
  var res = offersSync_();
  if (res && res.remaining === 0) {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'offersBackfillTick') ScriptApp.deleteTrigger(t);
    });
  }
}

// === getOffers: מחזיר את טבלת ההצעות, מהחדשה לישנה ===
function getOffers_(params) {
  var code = String((params && params.code) || '').trim();
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(OFFERS_SHEET_);
  var list = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues().forEach(function (r) {
      if (!r[0] || !r[1] || (code && r[1] !== code)) return;
      list.push({serial: r[0], customer: r[1], name: r[2], date: r[3], total: r[4], notes: r[5]});
    });
  }
  list.sort(offersCompare_);
  return jsonOut_({offers: list, updated: PropertiesService.getScriptProperties().getProperty('OFFERS_LAST_SYNC') || ''});
}

function offersCompare_(a, b) {
  if (a.date !== b.date) return a.date < b.date ? 1 : -1;
  return Number(b.serial) - Number(a.serial);
}

function offersSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(OFFERS_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(OFFERS_SHEET_);
    sh.getRange(1, 1, 1, OFFERS_HEADERS_.length).setValues([OFFERS_HEADERS_]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  sh.getRange('A:I').setNumberFormat('@');
  return sh;
}

function offersDropboxToken_() {
  var props = PropertiesService.getScriptProperties();
  var res = UrlFetchApp.fetch('https://api.dropbox.com/oauth2/token', {
    method: 'post',
    payload: {
      grant_type: 'refresh_token',
      refresh_token: props.getProperty('DROPBOX_REFRESH_TOKEN'),
      client_id: props.getProperty('DROPBOX_APP_KEY'),
      client_secret: props.getProperty('DROPBOX_APP_SECRET')
    }
  });
  return JSON.parse(res.getContentText()).access_token;
}

function offersListFolder_(token) {
  var opts = function (body) {
    return {method: 'post', contentType: 'application/json', headers: {Authorization: 'Bearer ' + token}, payload: JSON.stringify(body), muteHttpExceptions: true};
  };
  var res = UrlFetchApp.fetch('https://api.dropboxapi.com/2/files/list_folder', opts({path: OFFERS_FOLDER_, limit: 2000}));
  if (res.getResponseCode() !== 200) throw new Error('list_folder: ' + res.getContentText());
  var r = JSON.parse(res.getContentText()), entries = r.entries;
  while (r.has_more) {
    res = UrlFetchApp.fetch('https://api.dropboxapi.com/2/files/list_folder/continue', opts({cursor: r.cursor}));
    if (res.getResponseCode() !== 200) throw new Error('list_folder/continue: ' + res.getContentText());
    r = JSON.parse(res.getContentText());
    entries = entries.concat(r.entries);
  }
  var bySerial = {};
  entries.forEach(function (e) {
    var m = e['.tag'] === 'file' && /_(\d+)\.pdf$/i.exec(e.name);
    if (!m) return;
    var cur = bySerial[m[1]];
    if (!cur || e.server_modified > cur.server_modified) bySerial[m[1]] = e;
  });
  return bySerial;
}

// === סנכרון: מוסיף/מעדכן הצעות חדשות או ששונו, ומוחק הצעות שנמחקו מ-Dropbox ===
function offersSync_() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return null;
  try {
    var start = Date.now();
    var sh = offersSheet_();
    var token = offersDropboxToken_();
    var files = offersListFolder_(token);

    var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, OFFERS_HEADERS_.length).getDisplayValues() : [];
    var known = {};
    rows.forEach(function (r, i) { if (r[0]) known[r[0]] = {row: i + 2, rev: r[7]}; });

    var todo = Object.keys(files).filter(function (s) { return !known[s] || known[s].rev !== files[s].rev; });
    todo.sort(function (a, b) { return Number(b) - Number(a); });

    var done = 0, appended = [], stamp = Utilities.formatDate(new Date(), OFFERS_TZ_, 'yyyy-MM-dd HH:mm');
    for (var i = 0; i < todo.length && Date.now() - start < OFFERS_BUDGET_MS_; i += 10) {
      var batch = todo.slice(i, i + 10);
      var responses = UrlFetchApp.fetchAll(batch.map(function (s) {
        return {
          url: 'https://content.dropboxapi.com/2/files/download',
          method: 'post',
          headers: {Authorization: 'Bearer ' + token, 'Dropbox-API-Arg': JSON.stringify({path: files[s].id})},
          muteHttpExceptions: true
        };
      }));
      batch.forEach(function (s, k) {
        var f = files[s], p = {};
        if (responses[k].getResponseCode() !== 200) return;
        try { p = offersParsePdf_(responses[k].getContent()); } catch (err) { p = {}; }
        var row = [s, p.customer || '', p.name || '', p.date || '', p.total || '', p.notes || '', f.name, f.rev, stamp];
        if (known[s]) sh.getRange(known[s].row, 1, 1, row.length).setValues([row]);
        else appended.push(row);
        done++;
      });
    }
    if (appended.length) sh.getRange(sh.getLastRow() + 1, 1, appended.length, OFFERS_HEADERS_.length).setValues(appended);

    var removed = 0;
    for (var j = rows.length - 1; j >= 0; j--) {
      if (rows[j][0] && !files[rows[j][0]]) { sh.deleteRow(j + 2); removed++; }
    }

    PropertiesService.getScriptProperties().setProperty('OFFERS_LAST_SYNC', stamp);
    return {files: Object.keys(files).length, processed: done, remaining: todo.length - done, removed: removed};
  } finally {
    lock.releaseLock();
  }
}

// === קריאת PDF של הצעת מחיר (SAP Business One) ===
function offersInflate_(src) {
  var pos = 2, bitBuf = 0, bitCnt = 0, out = [];
  function bits(n) {
    while (bitCnt < n) { bitBuf |= src[pos++] << bitCnt; bitCnt += 8; }
    var v = bitBuf & ((1 << n) - 1); bitBuf >>>= n; bitCnt -= n; return v;
  }
  function build(lengths) {
    var counts = [], offs = [], syms = [], i;
    for (i = 0; i < 16; i++) counts[i] = 0;
    for (i = 0; i < lengths.length; i++) counts[lengths[i]]++;
    counts[0] = 0; offs[1] = 0;
    for (i = 1; i < 15; i++) offs[i + 1] = offs[i] + counts[i];
    for (i = 0; i < lengths.length; i++) if (lengths[i]) syms[offs[lengths[i]]++] = i;
    return {counts: counts, syms: syms};
  }
  function decode(t) {
    var code = 0, first = 0, index = 0;
    for (var len = 1; len < 16; len++) {
      code |= bits(1); var c = t.counts[len];
      if (code - c < first) return t.syms[index + (code - first)];
      index += c; first += c; first <<= 1; code <<= 1;
    }
    throw new Error('bad huffman');
  }
  var LB = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
  var LE = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
  var DB = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577];
  var DE = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
  var fixedL, fixedD, last;
  do {
    last = bits(1); var type = bits(2), lt, dt, i;
    if (type === 0) {
      bitBuf = 0; bitCnt = 0;
      var len = src[pos] | (src[pos + 1] << 8); pos += 4;
      for (i = 0; i < len; i++) out.push(src[pos++]);
      continue;
    }
    if (type === 1) {
      if (!fixedL) {
        var l = [];
        for (i = 0; i < 288; i++) l[i] = i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8;
        fixedL = build(l); var d = []; for (i = 0; i < 30; i++) d[i] = 5; fixedD = build(d);
      }
      lt = fixedL; dt = fixedD;
    } else {
      var hlit = bits(5) + 257, hdist = bits(5) + 1, hclen = bits(4) + 4;
      var ord = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15], cl = [];
      for (i = 0; i < 19; i++) cl[i] = 0;
      for (i = 0; i < hclen; i++) cl[ord[i]] = bits(3);
      var ct = build(cl), lens = [];
      while (lens.length < hlit + hdist) {
        var sym = decode(ct);
        if (sym < 16) lens.push(sym);
        else if (sym === 16) { var p = lens[lens.length - 1], r = bits(2) + 3; while (r--) lens.push(p); }
        else if (sym === 17) { r = bits(3) + 3; while (r--) lens.push(0); }
        else { r = bits(7) + 11; while (r--) lens.push(0); }
      }
      lt = build(lens.slice(0, hlit)); dt = build(lens.slice(hlit));
    }
    for (;;) {
      var s = decode(lt);
      if (s < 256) out.push(s);
      else if (s === 256) break;
      else {
        s -= 257; var n = LB[s] + bits(LE[s]); var ds = decode(dt); var dist = DB[ds] + bits(DE[ds]);
        var st = out.length - dist; for (i = 0; i < n; i++) out.push(out[st + i]);
      }
    }
  } while (!last);
  return out;
}

function offersBytesToStr_(b) {
  var s = '', CH = 8192;
  for (var i = 0; i < b.length; i += CH) s += String.fromCharCode.apply(null, b.slice(i, i + CH));
  return s;
}

// Returns text items in content-stream order: [{font, x, y, text}]
function offersPdfItems_(bytes) {
  var b = []; for (var i = 0; i < bytes.length; i++) b[i] = bytes[i] & 255;
  var raw = offersBytesToStr_(b);
  var objs = {}, re = /(\d+) 0 obj\s*([\s\S]*?)endobj/g, m;
  while ((m = re.exec(raw))) {
    var body = m[2], o = {dict: body, start: m.index + m[0].indexOf(body)};
    var sIdx = body.indexOf('stream');
    if (sIdx > -1) {
      var dStart = o.start + sIdx + 6;
      if (raw[dStart] === '\r') dStart++;
      if (raw[dStart] === '\n') dStart++;
      var lm = /\/Length (\d+)/.exec(body.substring(0, sIdx));
      var data = b.slice(dStart, dStart + (lm ? +lm[1] : 0));
      o.dict = body.substring(0, sIdx);
      o.stream = function (d, dict) { return function () { return /FlateDecode/.test(dict) ? offersInflate_(d) : d; }; }(data, o.dict);
    }
    objs[m[1]] = o;
  }
  var cmaps = {};
  function fontMap(fontObjNum) {
    if (cmaps[fontObjNum]) return cmaps[fontObjNum];
    var map = {}, tu = /\/ToUnicode (\d+) 0 R/.exec(objs[fontObjNum].dict);
    if (tu) {
      var cm = offersBytesToStr_(objs[tu[1]].stream()), mm;
      var bc = /beginbfchar([\s\S]*?)endbfchar/g, br = /beginbfrange([\s\S]*?)endbfrange/g;
      while ((mm = bc.exec(cm))) {
        var p = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g, q;
        while ((q = p.exec(mm[1]))) map[parseInt(q[1], 16)] = String.fromCharCode(parseInt(q[2], 16));
      }
      while ((mm = br.exec(cm))) {
        var p2 = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g, q2;
        while ((q2 = p2.exec(mm[1]))) {
          for (var c = parseInt(q2[1], 16), e = parseInt(q2[2], 16), u = parseInt(q2[3], 16); c <= e; c++, u++) map[c] = String.fromCharCode(u);
        }
      }
    }
    return (cmaps[fontObjNum] = map);
  }
  function pdfStr(s) {
    return s.replace(/\\([nrtbf()\\]|[0-7]{1,3})/g, function (a, x) {
      var t = {n: '\n', r: '\r', t: '\t', b: '\b', f: '\f'};
      if (t[x]) return t[x];
      if (/[0-7]/.test(x)) return String.fromCharCode(parseInt(x, 8));
      return x;
    });
  }
  var pages = [], pr = /\/Type\s*\/Page[^s]/;
  Object.keys(objs).forEach(function (k) { if (pr.test(objs[k].dict)) pages.push(+k); });
  pages.sort(function (a, b2) { return a - b2; });
  var items = [];
  pages.forEach(function (pn, pageIdx) {
    var d = objs[pn].dict, fonts = {}, fm, fr = /\/(\w+) (\d+) 0 R/g;
    var fd = /\/Font\s*<<([\s\S]*?)>>/.exec(d);
    if (fd) while ((fm = fr.exec(fd[1]))) fonts[fm[1]] = fm[2];
    var cr = /\/Contents (\d+) 0 R/.exec(d);
    if (!cr) return;
    var content = offersBytesToStr_(objs[cr[1]].stream());
    var bt = /(?:^|\s)BT\s([\s\S]*?)\sET(?=\s)/g, t;
    while ((t = bt.exec(content))) {
      var blk = t[1], font = /\/(\w+) [\d.]+ Tf/.exec(blk), tm = /([-\d.]+) ([-\d.]+) Tm/.exec(blk);
      var map = font && fonts[font[1]] ? fontMap(fonts[font[1]]) : {};
      var txt = '', sr = /\(((?:\\[\s\S]|[^\\)])*)\)/g, sm;
      while ((sm = sr.exec(blk))) {
        var s = pdfStr(sm[1]);
        for (var j = 0; j + 1 < s.length; j += 2) {
          var code = (s.charCodeAt(j) << 8) | s.charCodeAt(j + 1);
          txt += map[code] !== undefined ? map[code] : '';
        }
      }
      items.push({page: pageIdx, font: font ? font[1] : '', x: tm ? +tm[1] : 0, y: tm ? +tm[2] : 0, text: offersVisualToLogical_(txt)});
    }
  });
  return items;
}

// Strings are stored in visual order; reverse Hebrew text and keep LTR runs intact.
function offersVisualToLogical_(s) {
  if (!/[\u0590-\u05FF]/.test(s)) return s;
  var mirror = {'(': ')', ')': '(', '[': ']', ']': '[', '<': '>', '>': '<'};
  var segs = s.match(/[A-Za-z0-9](?:[^\u0590-\u05FF]*[A-Za-z0-9])?|[^A-Za-z0-9]+|[A-Za-z0-9]/g) || [];
  return segs.reverse().map(function (g) {
    if (/^[A-Za-z0-9]/.test(g)) return g;
    return g.split('').reverse().map(function (c) { return mirror[c] || c; }).join('');
  }).join('');
}

// Extract {serial, customer, name, date, total, notes} from a quote PDF
function offersParsePdf_(bytes) {
  var items = offersPdfItems_(bytes), r = {serial: '', customer: '', name: '', date: '', total: '', notes: ''};
  items.forEach(function (it) { it.text = it.text.replace(/\s+/g, ' ').trim(); });
  function after(i) { var n = items[i + 1]; return n && n.page === items[i].page ? n.text : ''; }
  var totalIt = null, notesIdx = -1;
  for (var i = 0; i < items.length; i++) {
    var t = items[i].text, m;
    if (!r.customer && /^קוד לקוח/.test(t) && (m = /^(\d+)$/.exec(after(i)))) r.customer = m[1];
    if (!r.serial && /^הצעת מחיר מס/.test(t) && (m = /^(\d+)$/.exec(after(i)))) r.serial = m[1];
    if (!r.date && /^תאריך ?:/.test(t) && (m = /^(\d\d)\/(\d\d)\/(\d\d)$/.exec(after(i)))) r.date = '20' + m[3] + '-' + m[2] + '-' + m[1];
    if (!r.name && /^לכבוד/.test(t)) r.name = after(i);
    if (t === 'סה"כ לתשלום') totalIt = items[i];
    if (/^הערות:?$/.test(t)) notesIdx = i;
  }
  if (totalIt) {
    var best = null;
    items.forEach(function (it) {
      if (it.page === totalIt.page && it.x < totalIt.x && Math.abs(it.y - totalIt.y) < 4 && /^-?[\d,]+(\.\d+)?-? ?₪$/.test(it.text)) {
        if (!best || it.x < best.x) best = it;
      }
    });
    if (best) r.total = best.text.replace(/[^\d.,-]/g, '');
  }
  if (notesIdx > -1) {
    var h = items[notesIdx], parts = [];
    for (var j = notesIdx + 1; j < items.length; j++) {
      var it = items[j];
      if (it.page !== h.page || /^_{5,}/.test(it.text) || /^אישור המזמין/.test(it.text)) break;
      if (it.font === h.font && it.y > h.y && it.text) parts.push(it);
    }
    parts.sort(function (a, b) { return Math.abs(a.y - b.y) > 2 ? a.y - b.y : b.x - a.x; });
    r.notes = parts.map(function (p) { return p.text; }).join(' ').substring(0, 120);
  }
  return r;
}
