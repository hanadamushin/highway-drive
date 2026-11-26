/**
 * highway-drive 実験データの受け口（Google スプレッドシートに紐づけて使う Apps Script）
 *
 * アプリ（index.html）から POST された JSON を、ID ごとに 1 行として記録する。
 * 同じ ID が再送されたら上書きするので、通信の再試行で重複しても安全。
 *
 * セットアップ手順は SETUP.md を参照。
 */

const TOKEN = 'highway-drive-2026';   // index.html の EXP_CFG.TOKEN と同じ文字列にする
const TZ = 'Asia/Tokyo';

const SHEETS = {
  participants: ['participant_id', 'nickname', 'age', 'usual_latency', 'registered_at', 'received_at'],
  sessions: ['session_id', 'participant_id', 'nickname', 'condition', 'start', 'sleepiness', 'time', 'weather', 'radio',
             'timer_min', 'speed', 'device', 'end', 'end_reason', 'duration_min', 'last_interaction_min', 'zones', 'received_at'],
  surveys: ['session_id', 'participant_id', 'condition', 'asleep', 'latency', 'last_scene', 'vs_usual', 'comment',
            'answered_at', 'received_at'],
};
const TIME_KEYS = ['registered_at', 'start', 'end', 'answered_at'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const msg = JSON.parse(e.postData.contents);
    if (msg.token !== TOKEN) return json_({ ok: false, error: 'bad token' });
    const d = msg.data || {};
    d.received_at = new Date().toISOString();
    if (msg.type === 'register') upsert_('participants', 'participant_id', d);
    else if (msg.type === 'session_start' || msg.type === 'session_end') upsert_('sessions', 'session_id', d);
    else if (msg.type === 'survey') upsert_('surveys', 'session_id', d);
    else return json_({ ok: false, error: 'unknown type' });
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ブラウザで URL を開いたときの動作確認用
function doGet() {
  return json_({ ok: true, app: 'highway-drive' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function cell_(key, v) {
  if (v === undefined || v === null) return '';
  if (TIME_KEYS.indexOf(key) >= 0 && v) return Utilities.formatDate(new Date(v), TZ, 'yyyy-MM-dd HH:mm:ss');
  if (key === 'received_at') return Utilities.formatDate(new Date(v), TZ, 'yyyy-MM-dd HH:mm:ss');
  if (key === 'zones' && Array.isArray(v)) return v.map(function (z) { return z[0] + '分:' + z[1]; }).join(' / ');
  if (typeof v === 'object') return JSON.stringify(v);
  return v;
}

// ID の行があれば、送られてきた項目だけ上書き。なければ追加
function upsert_(name, key, d) {
  const sh = sheet_(name), cols = SHEETS[name];
  const last = sh.getLastRow();
  let row = 0;
  if (last >= 2) {
    const hit = sh.getRange(2, 1, last - 1, 1).createTextFinder(String(d[key])).matchEntireCell(true).findNext();
    if (hit) row = hit.getRow();
  }
  if (row) {
    const cur = sh.getRange(row, 1, 1, cols.length).getValues()[0];
    const vals = cols.map(function (c, i) { return d[c] !== undefined && d[c] !== null && d[c] !== '' ? cell_(c, d[c]) : cur[i]; });
    sh.getRange(row, 1, 1, cols.length).setValues([vals]);
  } else {
    sh.appendRow(cols.map(function (c) { return cell_(c, d[c]); }));
  }
}

// ===== 集計（メニュー「実験」→「集計を更新」） =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu('実験').addItem('集計を更新', 'makeSummary').addToUi();
}

// 体感の寝つき時間を分に置き換える（区間の中央値。「寝つけなかった」は集計から除外）
const LATENCY_MIN = { lt5: 2.5, '5to15': 10, '15to30': 22.5, '30to60': 45, '60plus': 75 };

function makeSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const surveys = rows_(sheet_('surveys')), sessions = rows_(sheet_('sessions')), people = rows_(sheet_('participants'));
  const nick = {};
  people.forEach(function (p) { nick[p.participant_id] = p.nickname; });
  const sleepiness = {};
  sessions.forEach(function (s) { sleepiness[s.session_id] = Number(s.sleepiness) || null; });

  // 参加者 × 条件ごとに集計
  const agg = {};
  surveys.forEach(function (r) {
    const k = r.participant_id + '|' + r.condition;
    const a = agg[k] || (agg[k] = { pid: r.participant_id, cond: r.condition, n: 0, yes: 0, lat: [], vs: [], sleepy: [] });
    a.n++;
    if (r.asleep === 'yes') a.yes++;
    if (LATENCY_MIN[r.latency] !== undefined) a.lat.push(LATENCY_MIN[r.latency]);
    if (r.vs_usual !== '') a.vs.push(Number(r.vs_usual));
    if (sleepiness[r.session_id]) a.sleepy.push(sleepiness[r.session_id]);
  });

  const out = [['参加者ID', 'ニックネーム', '条件', '回数', '寝落ちできた率', '寝つき時間の中央値(分)', '普段比の平均(1-5)', '開始時の眠気の平均(1-5)']];
  Object.keys(agg).sort().forEach(function (k) {
    const a = agg[k];
    out.push([a.pid, nick[a.pid] || '', a.cond === 'still' ? '静止画' : 'ドライブ', a.n,
              a.n ? a.yes / a.n : '', median_(a.lat), mean_(a.vs), mean_(a.sleepy)]);
  });

  // 条件全体
  out.push([], ['条件全体', '', '条件', '回数', '寝落ちできた率', '寝つき時間の中央値(分)', '普段比の平均(1-5)', '開始時の眠気の平均(1-5)']);
  ['drive', 'still'].forEach(function (c) {
    const rs = surveys.filter(function (r) { return r.condition === c; });
    const lat = rs.map(function (r) { return LATENCY_MIN[r.latency]; }).filter(function (v) { return v !== undefined; });
    out.push(['', '', c === 'still' ? '静止画' : 'ドライブ', rs.length,
              rs.length ? rs.filter(function (r) { return r.asleep === 'yes'; }).length / rs.length : '',
              median_(lat), mean_(rs.map(function (r) { return Number(r.vs_usual); }).filter(function (v) { return v; })),
              mean_(rs.map(function (r) { return sleepiness[r.session_id]; }).filter(function (v) { return v; }))]);
  });

  let sh = ss.getSheetByName('summary');
  if (!sh) sh = ss.insertSheet('summary');
  sh.clear();
  const width = out[0].length;
  sh.getRange(1, 1, out.length, width).setValues(out.map(function (r) { while (r.length < width) r.push(''); return r; }));
  sh.getRange(1, 1, 1, width).setFontWeight('bold');
  sh.getRange(2, 5, out.length, 1).setNumberFormat('0%');
  sh.getRange(2, 6, out.length, 3).setNumberFormat('0.0');
  sh.autoResizeColumns(1, width);
}

function rows_(sh) {
  const v = sh.getDataRange().getValues(), head = v.shift();
  return v.map(function (r) { const o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o; });
}
function median_(a) {
  if (!a.length) return '';
  const s = a.slice().sort(function (x, y) { return x - y; }), m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}
function mean_(a) {
  if (!a.length) return '';
  return a.reduce(function (x, y) { return x + y; }, 0) / a.length;
}
