// gakko-calendar の GAS。時間割のスプレッドシートの「拡張機能 → Apps Script」に貼る。
// 合言葉（TOKEN）はスクリプトのプロパティに入れる（makeToken）。ここにも git にも書かない。
// カレンダー ID は「カレンダー」シートに置く。ここに書き込まない。

const TZ = 'Asia/Tokyo';
const MAX_WEEKS = 8;
const DAY = { '日': 0, '月': 1, '火': 2, '水': 3, '木': 4, '金': 5, '土': 6 };

function doGet(e) {
  const p = (e && e.parameter) || {};
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!token || p.token !== token) return json_({ error: 'unauthorized' });

  const weeks = Math.min(Math.max(parseInt(p.weeks, 10) || 3, 1), MAX_WEEKS);
  const start = p.start ? parseDate_(p.start) : sundayOf_(new Date());
  if (!start) return json_({ error: 'bad start' });

  const cache = CacheService.getScriptCache();
  const key = 'v3_' + fmt_(start, 'yyyyMMdd') + '_' + weeks + '_' + (cache.get('sleepRev') || '');
  const hit = p.fresh === '1' ? null : cache.get(key);
  if (hit) return text_(hit);

  const end = new Date(start);
  end.setDate(end.getDate() + weeks * 7);
  const warnings = [];
  const data = {
    generated: fmt_(new Date(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
    start: fmt_(start, 'yyyy-MM-dd'),
    days: weeks * 7,
    periods: readPeriods_(),
    meetings: readMeetings_(),
    timetable: readTimetable_(),
    events: readEvents_(start, end, warnings),
    sleep: readSleep_(start, end),
    warnings: warnings,
  };
  const out = JSON.stringify(data);
  if (out.length < 90000) cache.put(key, out, 300);
  return text_(out);
}

// 時程: 校時 / 開始 / 終了。その右に「考査 開始」「考査 終了」のような列の組を足すと、
// 学校の終日の予定にその言葉（考査）が入る日は、その時刻を使う
function readPeriods_() {
  const all = sheet_('時程').getDataRange().getDisplayValues();
  const head = all[0] || [];
  const alts = {};
  head.forEach((h, c) => {
    const m = String(h).trim().match(/^(\S+)[ 　]+(開始|終了)$/);
    if (!m || c < 3) return;
    alts[m[1]] = alts[m[1]] || {};
    alts[m[1]][m[2] === '開始' ? 's' : 'e'] = c;
  });
  return all.slice(1)
    .filter(r => r[0])
    .map(r => {
      const p = { name: r[0], start: r[1], end: r[2] };
      Object.keys(alts).forEach(k => {
        const a = alts[k];
        const st = a.s != null ? r[a.s] : '', en = a.e != null ? r[a.e] : '';
        if (st || en) { p.alt = p.alt || {}; p.alt[k] = { start: st, end: en }; }
      });
      return p;
    });
}

// 会議: 名前 / 開始 / 終了。シートが無ければ空
function readMeetings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('会議');
  if (!sh) return [];
  return sh.getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0] && r[1])
    .map(r => ({ name: String(r[0]).trim(), start: r[1], end: r[2] }));
}

function readTimetable_() {
  const rows = sheet_('時間割').getDataRange().getDisplayValues();
  const head = rows[0];
  const list = [];
  rows.slice(1).forEach(r => {
    for (let c = 1; c < head.length; c++) {
      const v = (r[c] || '').trim();
      if (!v || !(head[c] in DAY)) continue;
      const m = v.match(/^(\S+)[ 　](.+)$/);
      list.push({
        day: DAY[head[c]],
        period: r[0],
        cls: m ? m[1] : '',
        subject: m ? m[2] : v,
      });
    }
  });
  return list;
}

function readEvents_(start, end, warnings) {
  const rows = sheet_('カレンダー').getDataRange().getDisplayValues().slice(1);
  const list = [];
  rows.forEach(r => {
    const [id, label, mode] = r;
    if (!id) return;
    const cal = CalendarApp.getCalendarById(id);
    if (!cal) { warnings.push('読めないカレンダー: ' + label); return; }
    cal.getEvents(start, end).forEach(ev => {
      try {
        if (ev.getMyStatus() === CalendarApp.GuestStatus.NO) return;
      } catch (err) {}
      const allDay = ev.isAllDayEvent();
      list.push({
        cal: label,
        title: mode === '予定あり' ? '予定あり' : ev.getTitle(),
        allDay: allDay,
        start: allDay ? fmt_(ev.getAllDayStartDate(), 'yyyy-MM-dd')
                      : fmt_(ev.getStartTime(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
        end: allDay ? fmt_(ev.getAllDayEndDate(), 'yyyy-MM-dd')
                    : fmt_(ev.getEndTime(), "yyyy-MM-dd'T'HH:mm:ssXXX"),
      });
    });
  });
  return list;
}

// 睡眠: iPhone のショートカットから受け取る。body は JSON で { token, sleep }。
// sleep は 1 行に 1 つ「開始|終了|値」。Apple Watch は一晩を細かく分けて記録するので、ここで一晩にまとめる
const SLEEP_HEAD = ['起きた日', '寝た時刻', '起きた時刻', '睡眠（分）'];
const SLEEP_GAP = 120; // これより長く（分）空いたら、別の睡眠（昼寝など）とみなす

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: 'JSON が読めません' }); }
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!token || !p || p.token !== token) return json_({ error: 'unauthorized' });
  const got = parseSleep_(p.sleep);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (got.nights.length) saveSleep_(got.nights);
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().put('sleepRev', String(Date.now()), 21600);
  const last = got.nights[got.nights.length - 1];
  return json_({
    message: last ? `睡眠 ${got.nights.length} 回分を受け取りました。最後は ${fmt_(last.start, 'M/d H:mm')}〜${fmt_(last.end, 'M/d H:mm')}` : '睡眠の記録がありませんでした',
    lines: got.lines, unreadable: got.bad, values: got.values,
  });
}

function parseSleep_(text) {
  const lines = String(Array.isArray(text) ? text.join('\n') : text || '').split(/\r?\n/).filter(x => x.trim());
  const spans = [], values = {};
  let bad = 0;
  lines.forEach(line => {
    const c = line.split('|').map(x => x.trim());
    const s = parseTime_(c[0]), e = parseTime_(c[1]), v = c[2] || '';
    values[v] = (values[v] || 0) + 1;
    if (!s || !e || e <= s) { bad++; return; }
    if (/ベッド|bed|覚醒|awake|目覚め|起きて/i.test(v)) return; // 寝ていない時間
    spans.push([+s, +e]);
  });
  spans.sort((a, b) => a[0] - b[0]);
  // 重なり（Apple Watch とほかのアプリが同じ夜を記録したとき）は 1 回だけ数える
  const nights = [];
  spans.forEach(([s, e]) => {
    const n = nights[nights.length - 1];
    if (!n || s - n.end > SLEEP_GAP * 60000) { nights.push({ start: s, end: e, ms: e - s }); return; }
    n.ms += Math.max(0, e - Math.max(s, n.end));
    n.end = Math.max(n.end, e);
  });
  return {
    lines: lines.length, bad: bad, values: values,
    nights: nights.map(n => ({ start: new Date(n.start), end: new Date(n.end), min: Math.round(n.ms / 60000) })),
  };
}

// 2026-12-27T06:20:00+09:00 / 2026/12/27 6:20 / 2026年12月27日 午前6:20
function parseTime_(s) {
  const m = /(\d{4})\D+(\d{1,2})\D+(\d{1,2})\D+(\d{1,2}):(\d{2})/.exec(s || '');
  if (!m) return null;
  let h = +m[4];
  if (/午後|PM/i.test(s) && h < 12) h += 12;
  if (/午前|AM/i.test(s) && h === 12) h = 0;
  return new Date(+m[1], +m[2] - 1, +m[3], h, +m[5]);
}

// 前に入れた行と時間が重なるときは、睡眠の長いほうを残す（送る期間の端で切れた夜に、短く書き換えられないように）
function saveSleep_(nights) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('睡眠') || ss.insertSheet('睡眠');
  let rows = sleepRows_(sh);
  nights.forEach(n => {
    const same = rows.filter(r => r.start < n.end && r.end > n.start);
    if (same.reduce((a, r) => a + r.min, 0) > n.min) return;
    rows = rows.filter(r => !same.includes(r)).concat(n);
  });
  rows.sort((a, b) => a.start - b.start);
  sh.getRange(1, 1, 1, 4).setValues([SLEEP_HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);
  const old = sh.getLastRow() - 1;
  sh.getRange(2, 1, rows.length, 4).setValues(rows.map(r => [new Date(r.end.getFullYear(), r.end.getMonth(), r.end.getDate()), r.start, r.end, r.min]));
  if (old > rows.length) sh.getRange(rows.length + 2, 1, old - rows.length, 4).clearContent();
  sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd');
  sh.getRange(2, 2, rows.length, 2).setNumberFormat('yyyy/mm/dd h:mm');
}

function sleepRows_(sh) {
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[1] instanceof Date && r[2] instanceof Date)
    .map(r => ({ start: r[1], end: r[2], min: Number(r[3]) || 0 }));
}

function readSleep_(start, end) {
  const sh = SpreadsheetApp.getActive().getSheetByName('睡眠');
  if (!sh) return [];
  return sleepRows_(sh).filter(r => r.end >= start && r.end < end)
    .map(r => ({ start: fmt_(r.start, "yyyy-MM-dd'T'HH:mm:ssXXX"), end: fmt_(r.end, "yyyy-MM-dd'T'HH:mm:ssXXX"), min: r.min }));
}

function makeToken() {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('TOKEN', t);
  console.log('合言葉: ' + t);
}

function testRun() {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  const data = JSON.parse(doGet({ parameter: { token: token, fresh: '1' } }).getContent());
  if (data.error) { console.log('エラー: ' + data.error); return; }
  console.log(`${data.start} から ${data.days} 日 / 時程 ${data.periods.length} 行（別の時程: ${[...new Set(data.periods.flatMap(p => Object.keys(p.alt || {})))].join('・') || 'なし'}） / 会議 ${data.meetings.length} 件 / 時間割 ${data.timetable.length} コマ / 予定 ${data.events.length} 件 / 睡眠 ${data.sleep.length} 件`);
  if (data.warnings.length) console.log('注意: ' + data.warnings.join(' / '));
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('シートが無い: ' + name);
  return sh;
}
function sundayOf_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() - d.getDay()); }
function parseDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f); }
function json_(o) { return text_(JSON.stringify(o)); }
function text_(s) { return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON); }
