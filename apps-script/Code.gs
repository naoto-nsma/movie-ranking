/**
 * 寧維の映画ランキング — サーバー側（Google Apps Script）
 * 画面は GitHub Pages、データの保存はこのスクリプト（スプレッドシート＋ドライブ）が担当します。
 * 使い方：スプレッドシート →「拡張機能」→「Apps Script」に貼り付け、
 * 最初に一度だけ setup を実行してから、ウェブアプリとしてデプロイします。
 */

var SHEET_DEFS = {
  movies: {
    name: '映画',
    keys: ['id', 'status', 'title', 'year', 'poster', 'summary', 'wiki', 'sonScore', 'papaScore', 'order',
      'sonRadar', 'papaRadar', 'tags', 'sonComment', 'papaComment', 'created', 'updated'],
    heads: ['id', '状態', '題名', '公開年', 'ポスターURL', 'あらすじ', 'WikipediaURL', '寧維の点数', 'パパの点数', '並び順',
      '寧維レーダー', 'パパレーダー', '気持ちタグ', '寧維の感想', 'パパの感想', '登録日時', '更新日時']
  },
  viewings: {
    name: '観た記録',
    keys: ['id', 'movieId', 'date', 'place', 'theater', 'memo', 'created'],
    heads: ['id', '映画id', '観た日', '場所', '映画館名', 'メモ', '登録日時']
  },
  photos: {
    name: '写真',
    keys: ['id', 'movieId', 'fileId', 'caption', 'by', 'created'],
    heads: ['id', '映画id', 'ファイルID', '説明', '登録者', '登録日時']
  }
};
var SETTINGS_SHEET = '設定';
var SETTING_LABELS = { pass: '合言葉', childName: '子どもの名前', birthday: '子どもの誕生日', folderId: '写真フォルダID' };
var MOVIE_EDITABLE = ['status', 'title', 'year', 'poster', 'summary', 'wiki', 'sonScore', 'papaScore', 'sonRadar', 'papaRadar',
  'tags', 'sonComment', 'papaComment'];

/* ---------- 最初に一度だけ実行 ---------- */
function setup() {
  var already = readSettings_();
  if (already.pass && already.folderId) {
    Logger.log('セットアップはもう終わっています。');
    return;
  }
  var ss = SpreadsheetApp.getActive();
  Object.keys(SHEET_DEFS).forEach(function (k) {
    var d = SHEET_DEFS[k];
    var sh = ss.getSheetByName(d.name) || ss.insertSheet(d.name);
    sh.getRange(1, 1, sh.getMaxRows(), d.heads.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, d.heads.length).setValues([d.heads]).setFontWeight('bold').setBackground('#f3e4c6');
    sh.setFrozenRows(1);
  });
  var st = ss.getSheetByName(SETTINGS_SHEET) || ss.insertSheet(SETTINGS_SHEET);
  st.getRange('A:B').setNumberFormat('@');
  if (st.getLastRow() < 1) {
    st.getRange(1, 1, 1, 2).setValues([['項目', '値']]).setFontWeight('bold').setBackground('#f3e4c6');
  }
  var cur = readSettings_();
  var want = { pass: cur.pass || '', childName: cur.childName || '寧維', birthday: cur.birthday || '', folderId: cur.folderId || '' };
  if (!want.folderId) {
    want.folderId = DriveApp.createFolder('寧維の映画ランキング_写真').getId();
  }
  writeSettings_(want);
  var def = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  SpreadsheetApp.getUi && Logger.log('セットアップ完了。「設定」シートの「合言葉」に好きな言葉を入れてください。');
}

/* ---------- GitHub の画面から呼ばれる入口 ---------- */
function doGet() {
  return json_({ ok: true, app: '映画ランキング', note: '画面は GitHub Pages で開いてください' });
}

function doPost(e) {
  var req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'リクエストが読めませんでした' }); }
  return json_(api(req));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 画面から呼ばれる窓口 ---------- */
function api(req) {
  try {
    req = req || {};
    var s = readSettings_();
    if (!s.pass) return { ok: false, error: 'NOPASS' };
    var passKey = hash_(s.pass);
    if (req.action === 'login') {
      var cache = CacheService.getScriptCache();
      var fails = Number(cache.get('passFails') || 0);
      if (fails >= 10) return { ok: false, error: 'LOCKED' };
      if (String(req.pass || '') !== String(s.pass)) {
        cache.put('passFails', String(fails + 1), 600);
        Utilities.sleep(1000);
        return { ok: false, error: 'PASS' };
      }
      return { ok: true, data: { token: issueToken_(passKey) } };
    }
    if (!validToken_(req.token, passKey)) return { ok: false, error: 'PASS' };
    if (!Object.prototype.hasOwnProperty.call(ACTIONS, req.action)) throw new Error('不明な操作です: ' + req.action);
    var fn = ACTIONS[req.action];
    return { ok: true, data: fn(req.payload || {}, s) };
  } catch (e) {
    return { ok: false, error: String((e && e.message) || e) };
  }
}

var ACTIONS = {
  init: function (p, s) {
    return {
      settings: { childName: s.childName || '寧維', birthday: s.birthday || '' },
      movies: readAll_('movies').map(fixMovie_),
      viewings: readAll_('viewings'),
      photos: readAll_('photos')
    };
  },

  searchWiki: function (p) {
    var q = String(p.q || '').trim();
    if (!q) return [];
    return searchWikipedia_(q);
  },

  addMovie: function (p) {
    return withLock_(function () {
      var now = stamp_();
      var m = {
        id: newId_(), status: p.status === '観たい' ? '観たい' : '観た', title: clip_(p.title, 200),
        year: clip_(p.year, 10), poster: safeUrl_(p.poster), summary: clip_(p.summary, 2000), wiki: safeUrl_(p.wiki),
        sonScore: '', papaScore: '', order: '', sonRadar: '', papaRadar: '', tags: '[]',
        sonComment: '', papaComment: '', created: now, updated: now
      };
      if (!m.title) throw new Error('題名がありません');
      appendRow_('movies', m);
      var v = null;
      if (m.status === '観た' && p.viewing) v = addViewingRow_(m.id, p.viewing);
      return { movie: fixMovie_(m), viewing: v };
    });
  },

  updateMovie: function (p) {
    return withLock_(function () {
      var f = {};
      MOVIE_EDITABLE.forEach(function (k) {
        if (p.fields && Object.prototype.hasOwnProperty.call(p.fields, k)) f[k] = normField_(k, p.fields[k]);
      });
      if (Object.prototype.hasOwnProperty.call(f, 'title') && !f.title) delete f.title;
      if (Object.prototype.hasOwnProperty.call(f, 'year') && f.year && !/^\d{4}$/.test(f.year)) delete f.year;
      f.updated = stamp_();
      var m = updateRow_('movies', p.id, f);
      if (!m) throw new Error('映画が見つかりません');
      return fixMovie_(m);
    });
  },

  deleteMovie: function (p) {
    return withLock_(function () {
      readAll_('photos').filter(function (x) { return x.movieId === p.id; }).forEach(function (x) {
        try { DriveApp.getFileById(x.fileId).setTrashed(true); } catch (e) { }
        deleteRow_('photos', x.id);
      });
      readAll_('viewings').filter(function (x) { return x.movieId === p.id; }).forEach(function (x) { deleteRow_('viewings', x.id); });
      deleteRow_('movies', p.id);
      return true;
    });
  },

  addViewing: function (p) {
    return withLock_(function () { return addViewingRow_(p.movieId, p); });
  },

  markWatched: function (p) {
    return withLock_(function () {
      var v = addViewingRow_(p.movieId, p);
      var m = updateRow_('movies', p.movieId, { status: '観た', updated: stamp_() });
      return { viewing: v, movie: fixMovie_(m) };
    });
  },

  updateViewing: function (p) {
    return withLock_(function () {
      var place = ['映画館', '家', '配信', 'その他'].indexOf(p.place) >= 0 ? p.place : 'その他';
      var v = updateRow_('viewings', p.id, { date: normDate_(p.date), place: place, theater: place === '映画館' ? clip_(p.theater, 60) : '' });
      if (!v) throw new Error('記録が見つかりません');
      return v;
    });
  },

  deleteViewing: function (p) {
    return withLock_(function () { deleteRow_('viewings', p.id); return true; });
  },

  uploadPhoto: function (p, s) {
    if (findRow_('movies', p.movieId) < 0) throw new Error('映画が見つかりません');
    var b64 = String(p.data || '').replace(/^data:[^,]+,/, '');
    if (!b64) throw new Error('写真のデータがありません');
    var bytes = Utilities.base64Decode(b64);
    if (bytes.length > 8 * 1024 * 1024) throw new Error('写真が大きすぎます');
    var folder = DriveApp.getFolderById(s.folderId);
    var file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', 'movie_' + p.movieId + '_' + Date.now() + '.jpg'));
    return withLock_(function () {
      var row = { id: newId_(), movieId: String(p.movieId), fileId: file.getId(), caption: clip_(p.caption, 100), by: clip_(p.by, 20), created: stamp_() };
      appendRow_('photos', row);
      return row;
    });
  },

  getPhoto: function (p) {
    var ok = readAll_('photos').some(function (x) { return x.fileId === p.fileId; });
    if (!ok) throw new Error('写真が見つかりません');
    var blob = DriveApp.getFileById(p.fileId).getBlob();
    return 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  },

  deletePhoto: function (p) {
    return withLock_(function () {
      var row = readAll_('photos').filter(function (x) { return x.id === p.id; })[0];
      if (row) {
        try { DriveApp.getFileById(row.fileId).setTrashed(true); } catch (e) { }
        deleteRow_('photos', row.id);
      }
      return true;
    });
  },

  reorder: function (p) {
    return withLock_(function () {
      (p.ids || []).forEach(function (id, i) { updateRow_('movies', id, { order: String(i + 1) }); });
      return true;
    });
  },

  saveSettings: function (p) {
    return withLock_(function () {
      var cur = readSettings_();
      if (p.birthday !== undefined) cur.birthday = /^\d{4}-\d{2}-\d{2}$/.test(p.birthday) ? p.birthday : '';
      if (p.childName) cur.childName = clip_(p.childName, 20);
      writeSettings_(cur);
      return { childName: cur.childName, birthday: cur.birthday };
    });
  }
};

/* ---------- Wikipedia ---------- */
function searchWikipedia_(q) {
  var url = 'https://ja.wikipedia.org/w/api.php?action=query&format=json&formatversion=2&generator=search&gsrlimit=8' +
    '&gsrsearch=' + encodeURIComponent(q + ' 映画') +
    '&prop=extracts|pageimages|description|langlinks&exintro=1&explaintext=1&exsentences=3&exlimit=max' +
    '&piprop=thumbnail&pithumbsize=500&pilicense=any&lllang=en&lllimit=max';
  var res = fetchJson_(url);
  if (!res) throw new Error('Wikipediaにつながりませんでした。少し待ってからもう一度探してください');
  var pages = (res && res.query && res.query.pages) || [];
  pages.sort(function (a, b) { return (a.index || 0) - (b.index || 0); });
  var list = pages.map(function (pg) {
    var desc = pg.description || '';
    var ext = pg.extract || '';
    var ym = (desc + ' ' + ext).match(/(18|19|20)\d{2}(?=年)/);
    var en = (pg.langlinks && pg.langlinks[0] && (pg.langlinks[0].title || pg.langlinks[0]['*'])) || '';
    return {
      title: pg.title, desc: desc, summary: ext, year: ym ? ym[0] : '',
      poster: (pg.thumbnail && pg.thumbnail.source) || '', enTitle: en,
      wiki: 'https://ja.wikipedia.org/wiki/' + encodeURIComponent(pg.title)
    };
  });
  // 英語版のポスター画像（日本語版には無いことが多い）
  var ens = list.filter(function (x) { return x.enTitle; }).map(function (x) { return x.enTitle; });
  if (ens.length) {
    var eurl = 'https://en.wikipedia.org/w/api.php?action=query&format=json&formatversion=2&prop=pageimages' +
      '&piprop=thumbnail&pithumbsize=500&pilicense=any&titles=' + encodeURIComponent(ens.join('|'));
    var er = fetchJson_(eurl);
    var map = {};
    ((er && er.query && er.query.pages) || []).forEach(function (pg) {
      if (pg.thumbnail && pg.thumbnail.source) map[pg.title] = pg.thumbnail.source;
    });
    var norm = {};
    ((er && er.query && er.query.normalized) || []).forEach(function (n) { norm[n.from] = n.to; });
    list.forEach(function (x) {
      var t = norm[x.enTitle] || x.enTitle;
      if (map[t]) x.poster = map[t];
    });
  }
  list.forEach(function (x) { delete x.enTitle; });
  return list;
}

function fetchJson_(url) {
  try {
    var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'FamilyMovieRanking/1.0 (Google Apps Script)' } });
    if (r.getResponseCode() !== 200) return null;
    return JSON.parse(r.getContentText());
  } catch (e) { return null; }
}

/* ---------- 共通の部品 ---------- */
function sheet_(k) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_DEFS[k].name);
  if (!sh) throw new Error('「' + SHEET_DEFS[k].name + '」シートがありません。setup を実行してください');
  return sh;
}

function readAll_(k) {
  var d = SHEET_DEFS[k], sh = sheet_(k), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, d.keys.length).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { var o = {}; d.keys.forEach(function (key, i) { o[key] = r[i]; }); return o; });
}

function appendRow_(k, obj) {
  var d = SHEET_DEFS[k], sh = sheet_(k);
  var row = d.keys.map(function (key) { return cell_(obj[key]); });
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}

function findRow_(k, id) {
  var sh = sheet_(k), n = sh.getLastRow() - 1;
  if (n < 1 || !id) return -1;
  var ids = sh.getRange(2, 1, n, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 2;
  return -1;
}

function updateRow_(k, id, fields) {
  var d = SHEET_DEFS[k], sh = sheet_(k), r = findRow_(k, id);
  if (r < 0) return null;
  var rng = sh.getRange(r, 1, 1, d.keys.length);
  var vals = rng.getDisplayValues()[0];
  d.keys.forEach(function (key, i) { if (Object.prototype.hasOwnProperty.call(fields, key)) vals[i] = String(fields[key]); });
  rng.setNumberFormat('@').setValues([vals.map(cell_)]);
  var o = {}; d.keys.forEach(function (key, i) { o[key] = vals[i]; });
  return o;
}

function deleteRow_(k, id) {
  var r = findRow_(k, id);
  if (r > 0) sheet_(k).deleteRow(r);
}

function addViewingRow_(movieId, p) {
  if (findRow_('movies', movieId) < 0) throw new Error('映画が見つかりません');
  var date = normDate_(p.date);
  var place = ['映画館', '家', '配信', 'その他'].indexOf(p.place) >= 0 ? p.place : 'その他';
  var v = { id: newId_(), movieId: String(movieId), date: date, place: place, theater: place === '映画館' ? clip_(p.theater, 60) : '', memo: clip_(p.memo, 200), created: stamp_() };
  appendRow_('viewings', v);
  return v;
}

function normDate_(d) {
  if (d === '') return '';
  d = String(d === undefined || d === null ? '' : d);
  if (/^\d{4}-\d{2}-\d{2}$/.test(d) || /^\d{4}$/.test(d)) return d;
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}

function normField_(k, v) {
  if (k === 'sonScore' || k === 'papaScore') {
    if (v === '' || v === null || v === undefined) return '';
    var n = Math.round(Number(v) * 10) / 10;
    if (isNaN(n)) return '';
    return Math.min(10, Math.max(1, n)).toFixed(1);
  }
  if (k === 'sonRadar' || k === 'papaRadar') {
    if (!Array.isArray(v) || !v.length) return '';
    return JSON.stringify([0, 1, 2, 3, 4, 5, 6, 7].map(function (i) { var n = Math.round(Number(v[i]) * 10) / 10; return isNaN(n) ? 7 : Math.min(10, Math.max(1, n)); }));
  }
  if (k === 'tags') return JSON.stringify((Array.isArray(v) ? v : []).slice(0, 20).map(function (t) { return clip_(t, 20); }));
  if (k === 'status') return v === '観たい' ? '観たい' : '観た';
  if (k === 'poster' || k === 'wiki') return safeUrl_(v);
  if (k === 'summary') return clip_(v, 2000);
  if (k === 'sonComment' || k === 'papaComment') return clip_(v, 3000);
  return clip_(v, 200);
}

function fixMovie_(m) {
  var o = {};
  Object.keys(m).forEach(function (k) { o[k] = m[k]; });
  o.sonScore = m.sonScore === '' ? null : Number(m.sonScore);
  o.papaScore = m.papaScore === '' ? null : Number(m.papaScore);
  o.order = m.order === '' ? null : Number(m.order);
  o.sonRadar = parseJson_(m.sonRadar, null);
  o.papaRadar = parseJson_(m.papaRadar, null);
  o.tags = parseJson_(m.tags, []);
  return o;
}

function readSettings_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  var rev = {};
  Object.keys(SETTING_LABELS).forEach(function (k) { rev[SETTING_LABELS[k]] = k; });
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) { if (rev[r[0]]) out[rev[r[0]]] = String(r[1]).trim(); });
  if (out.birthday) {
    var b = out.birthday.match(/^(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})/);
    out.birthday = b ? b[1] + '-' + ('0' + b[2]).slice(-2) + '-' + ('0' + b[3]).slice(-2) : '';
  }
  return out;
}

function writeSettings_(obj) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET);
  var labels = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
  Object.keys(SETTING_LABELS).forEach(function (k) {
    var i = labels.indexOf(SETTING_LABELS[k]);
    var row = i >= 0 ? i + 2 : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[SETTING_LABELS[k], obj[k] || '']]);
    if (i < 0) labels.push(SETTING_LABELS[k]);
  });
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function parseJson_(s, def) { try { return s ? JSON.parse(s) : def; } catch (e) { return def; } }
function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function stamp_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'); }
function clip_(v, n) { return String(v === undefined || v === null ? '' : v).slice(0, n); }
function safeUrl_(u) { u = String(u || ''); return /^https:\/\/[^\s'"()<>\\]+$/.test(u) ? u.slice(0, 1000) : ''; }
function cell_(v) {
  v = v === undefined || v === null ? '' : String(v);
  return /^=/.test(v) ? "'" + v : v;
}

/* ---------- 端末ごとの合い鍵（合言葉を変えると全員ログアウト） ---------- */
function hash_(v) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(v), Utilities.Charset.UTF_8));
}
function issueToken_(passKey) {
  var props = PropertiesService.getScriptProperties();
  var list = parseJson_(props.getProperty('tokens'), []).filter(function (x) { return x.p === passKey; });
  var t = Utilities.getUuid() + Utilities.getUuid();
  list.push({ t: hash_(t), p: passKey });
  if (list.length > 50) list = list.slice(-50);
  props.setProperty('tokens', JSON.stringify(list));
  return t;
}
function validToken_(t, passKey) {
  if (!t) return false;
  var h = hash_(t);
  return parseJson_(PropertiesService.getScriptProperties().getProperty('tokens'), []).some(function (x) { return x.t === h && x.p === passKey; });
}
