// Node harness: loads code.gs with in-memory fakes of the Apps Script services and
// checks the hour rules, calendar handling, saving, and monthly report flow.
//   node test/run-tests.js [project-dir]
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const dir = process.argv[2] || path.join(__dirname, '..');

// ---------- fakes ----------
const calls = { merges: [], mails: [], fetches: [], files: [] };

function rangeProxy(target) {
  return new Proxy(target, {
    get(t, prop) {
      if (prop in t) return t[prop];
      return () => rangeProxy(t); // 格式設定一律接受並回傳自己
    },
  });
}
class Range {
  constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr: nr || 1, nc: nc || 1 }); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = [];
      for (let j = 0; j < this.nc; j++) row.push(this.sheet.get(this.r + i, this.c + j));
      out.push(row);
    }
    return out;
  }
  setValues(v) {
    assert.strictEqual(v.length, this.nr, `setValues rows on ${this.sheet.name}`);
    v.forEach((row, i) => {
      assert.strictEqual(row.length, this.nc, `setValues cols on ${this.sheet.name}`);
      row.forEach((val, j) => this.sheet.set(this.r + i, this.c + j, val));
    });
    return rangeProxy(this);
  }
  getValue() { return this.sheet.get(this.r, this.c); }
  setValue(v) { this.sheet.set(this.r, this.c, v); return rangeProxy(this); }
  sort(col) {
    const rows = this.getValues();
    const k = col - this.c;
    rows.sort((a, b) => String(a[k]).localeCompare(String(b[k])));
    rows.forEach((row, i) => row.forEach((v, j) => this.sheet.set(this.r + i, this.c + j, v)));
    return rangeProxy(this);
  }
  merge() { calls.merges.push([this.sheet.name, this.r, this.c, this.nr, this.nc]); return rangeProxy(this); }
}
let nextGid = 100;
class Sheet {
  constructor(name) { this.name = name; this.cells = []; this.gid = nextGid++; }
  get(r, c) { const row = this.cells[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined ? '' : v; }
  set(r, c, v) { while (this.cells.length < r) this.cells.push([]); this.cells[r - 1][c - 1] = v; }
  getRange(r, c, nr, nc) {
    if (typeof r === 'string') return rangeProxy(new Range(this, 1, 1, 1, 1));
    assert.ok(r >= 1 && c >= 1 && (nr === undefined || nr >= 1) && (nc === undefined || nc >= 1), `bad range on ${this.name}: ${r},${c},${nr},${nc}`);
    return rangeProxy(new Range(this, r, c, nr, nc));
  }
  getLastRow() {
    for (let i = this.cells.length; i >= 1; i--) {
      if ((this.cells[i - 1] || []).some((v) => v !== '' && v !== undefined)) return i;
    }
    return 0;
  }
  getMaxRows() { return Math.max(this.cells.length, 1000); }
  appendRow(row) { const r = this.getLastRow(); this.cells.length = Math.max(this.cells.length, r); this.cells[r] = row.slice(); }
  deleteRow(r) { this.cells.splice(r - 1, 1); }
  clear() { this.cells = []; calls.merges = calls.merges.filter((m) => m[0] !== this.name); }
  getSheetId() { return this.gid; }
}
for (const m of ['setFrozenRows', 'insertRowsAfter', 'setColumnWidth', 'setRowHeights', 'setRowHeight']) Sheet.prototype[m] = function () { return this; };

function makeEnv(today) {
  calls.merges = []; calls.mails = []; calls.fetches = []; calls.files = [];
  const sheets = {};
  const ss = {
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n) => (sheets[n] = new Sheet(n)),
    getId: () => 'SSID',
  };
  const props = {};
  const session = { user: '', owner: 'admin@school.tw' };
  const fmt = (d, tz, pattern) => {
    assert.strictEqual(tz, 'Asia/Taipei');
    const t = new Date(d.getTime() + 8 * 3600 * 1000);
    const p = (n) => String(n).padStart(2, '0');
    return pattern
      .replace('yyyy', t.getUTCFullYear()).replace('MM', p(t.getUTCMonth() + 1)).replace('dd', p(t.getUTCDate()))
      .replace('HH', p(t.getUTCHours())).replace('mm', p(t.getUTCMinutes())).replace('ss', p(t.getUTCSeconds()));
  };
  const blob = (name) => ({ name, setName(n) { this.name = n; return this; }, getBytes: () => [37, 80, 68, 70] });
  const folder = { createFile: (b) => { calls.files.push(b.name); return { getUrl: () => 'https://drive/' + b.name }; }, getId: () => 'FOLDER', getUrl: () => 'https://drive/folder' };
  const ctx = {
    console,
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush() {} },
    Utilities: { formatDate: fmt, base64Encode: (bytes) => Buffer.from(bytes).toString('base64') },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
    MailApp: { sendEmail: (o) => calls.mails.push(o) },
    UrlFetchApp: { fetch: (url) => { calls.fetches.push(url); return { getResponseCode: () => 200, getBlob: () => blob('export.pdf') }; } },
    ScriptApp: { getOAuthToken: () => 'TOKEN' },
    DriveApp: {
      getFolderById: () => folder,
      getFileById: () => ({ getParents: () => ({ hasNext: () => true, next: () => ({ createFolder: () => folder }) }) }),
      getRootFolder: () => ({ createFolder: () => folder }),
    },
    HtmlService: {},
    Session: {
      getActiveUser: () => ({ getEmail: () => session.user }),
      getEffectiveUser: () => ({ getEmail: () => session.owner }),
    },
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(dir, 'code.gs'), 'utf8'), ctx, { filename: 'code.gs' });
  ctx.todayStr_ = () => today;
  ctx.setupSheets_();
  // 每人一個帳號：p2@school.tw、p3@…（列號），大小寫混雜測試正規化
  const roster = sheets['人員名單'];
  for (let r = 2; r <= roster.getLastRow(); r++) roster.set(r, 5, (r === 2 ? ' P2@School.tw ' : 'p' + r + '@school.tw'));
  /** 以名單上某人的帳號登入；傳 Email 則直接用該帳號 */
  const as = (who) => {
    if (who.includes('@')) { session.user = who; return; }
    for (let r = 2; r <= roster.getLastRow(); r++) if (roster.get(r, 3) === who) { session.user = 'p' + r + '@school.tw'; return; }
    throw new Error('no such person ' + who);
  };
  return { ctx, sheets, props, session, as };
}

// ---------- tests ----------
const tests = [];
const test = (name, fn) => tests.push({ name, fn });
const plain = (o) => JSON.parse(JSON.stringify(o));

test('月結時數無條件捨去', () => {
  const { ctx } = makeEnv('2027-03-31');
  assert.strictEqual(ctx.creditedHours_(0), 0);
  assert.strictEqual(ctx.creditedHours_(0.5), 0);
  assert.strictEqual(ctx.creditedHours_(1.5), 1);
  assert.strictEqual(ctx.creditedHours_(7), 7);
  assert.strictEqual(ctx.dayHours_([true, false, true]), 1);
});

test('學年度：8 月換學年', () => {
  const { ctx } = makeEnv('2027-03-31');
  assert.strictEqual(ctx.academicYear_(2026, 12), 115);
  assert.strictEqual(ctx.academicYear_(2027, 2), 115);
  assert.strictEqual(ctx.academicYear_(2027, 8), 116);
});

test('月曆：週末、官方假日、補班', () => {
  const { ctx, sheets } = makeEnv('2027-04-30');
  const days = plain(ctx.monthDays_('2027-04', ctx.readCalendar_()));
  assert.strictEqual(days.length, 30);
  const d = (n) => days[n - 1];
  assert.deepStrictEqual([d(1).working, d(3).working, d(5).working, d(6).working, d(7).working], [true, false, false, false, true]);
  assert.strictEqual(d(3).label, '例假日');
  assert.strictEqual(d(4).label, '例假日、兒童節');
  assert.strictEqual(d(5).label, '清明節');
  assert.strictEqual(d(6).label, '兒童節補假');
  assert.strictEqual(d(1).weekday, '四');
  // 補班的星期六算上班日
  sheets['行事曆'].set(20, 1, '2027-04-10'); sheets['行事曆'].set(20, 2, '補班'); sheets['行事曆'].set(20, 3, '補班日');
  const days2 = ctx.monthDays_('2027-04', ctx.readCalendar_());
  assert.strictEqual(days2[9].working, true);
  assert.strictEqual(days2[9].label, '');
  // 日期被試算表轉成 Date 也讀得到
  sheets['行事曆'].set(21, 1, new Date(Date.UTC(2027, 3, 13, 16))); // 台北 4/14 00:00
  sheets['行事曆'].set(21, 2, '放假'); sheets['行事曆'].set(21, 3, '校慶補假');
  assert.strictEqual(ctx.readCalendar_()['2027-04-14'].name, '校慶補假');
});

test('更新行事曆：刪舊範本、補官方假日、保留自訂', () => {
  const { ctx, sheets } = makeEnv('2027-03-31');
  const cal = sheets['行事曆'];
  cal.cells = [['日期', '類型', '名稱', '備註'],
    ['2027-02-27', '放假', '和平紀念日', '範本'],
    ['2027-03-01', '放假', '和平紀念日補假', '範本'],
    ['2027-04-14', '放假', '校慶補假', ''],
    ['2027-10-11', '補班', '自訂', '']];
  const r = plain(ctx.syncCalendar_());
  assert.strictEqual(r.removed, 2);
  const c = ctx.readCalendar_();
  assert.ok(!c['2027-02-27']);
  assert.strictEqual(c['2027-03-01'].name, '和平紀念日補假');
  assert.strictEqual(c['2027-04-14'].name, '校慶補假');
  assert.strictEqual(c['2027-10-11'].name, '自訂'); // 已存在的日期不覆蓋
  assert.strictEqual(r.added, 25 - 1); // DEFAULT_CALENDAR 25 天，10/11 已有自訂列
  assert.strictEqual(r.total, 25 + 1); // 加上校慶補假
  const dates = cal.cells.slice(1).map((row) => row[0]);
  assert.deepStrictEqual(dates, dates.slice().sort());
  assert.strictEqual(plain(ctx.syncCalendar_()).added, 0); // 重複執行不會重複新增
});

test('初始化：21 人、五處室，不重複填入，新增帳號欄', () => {
  const { ctx, sheets } = makeEnv('2027-03-31');
  const names = ctx.readRoster_().map((p) => p.dept);
  assert.strictEqual(names.length, 21);
  assert.deepStrictEqual([...new Set(names)], ['教務處', '學務處', '總務處', '輔導室', '幼兒園']);
  assert.ok(ctx.readRoster_().some((p) => p.title === '護理師' && p.name === '護理師（待填）'));
  assert.ok(ctx.readRoster_().some((p) => p.title === '幹事' && p.dept === '總務處'));
  assert.strictEqual(sheets['人員名單'].get(1, 5), '帳號');
  // 舊版只有四欄標題：重新初始化會補上「帳號」
  sheets['人員名單'].set(1, 5, '');
  ctx.setupSheets_();
  assert.strictEqual(sheets['人員名單'].get(1, 5), '帳號');
  assert.strictEqual(ctx.readRoster_().length, 21);
});

test('登入身分：帳號對應本人、人事主任可檢視、其他人被拒', () => {
  const { ctx, sheets, props, as } = makeEnv('2027-03-31');
  // Email 不分大小寫、去空白
  as('p2@school.tw');
  let boot = plain(ctx.apiBootstrap());
  assert.deepStrictEqual(boot.me, { dept: '教務處', title: '教務主任', name: '教務主任（待填）' });
  assert.strictEqual(boot.viewer, false);
  assert.ok(!('departments' in boot));
  assert.ok(!JSON.stringify(boot).includes('p3@'), '不外流其他人的帳號');
  // 不帶參數 = 自己
  assert.strictEqual(plain(ctx.apiGetMonth('', '', '2027-03')).person.name, '教務主任（待填）');
  assert.strictEqual(plain(ctx.apiGetMonth('', '', '2027-03')).editable, true);
  // 不能看別人、不能存別人、不能替別人產生月表、不能看總表
  assert.throws(() => ctx.apiGetMonth('教務處', '教學組長（待填）', '2027-03'), /只能查看自己/);
  assert.throws(() => ctx.apiSaveMonth({ dept: '教務處', name: '教學組長（待填）', ym: '2027-03', days: [] }), /只能登記自己/);
  assert.throws(() => ctx.apiGenerateReport('教務處', '教學組長（待填）', '2027-03'), /只能登記自己/);
  assert.throws(() => ctx.apiSummary('2027-03'), /只有人事主任/);

  // 不在名單的帳號
  as('stranger@school.tw');
  boot = plain(ctx.apiBootstrap());
  assert.strictEqual(boot.me, null);
  assert.throws(() => ctx.apiSaveMonth({ ym: '2027-03', days: [] }), /不在人員名單/);
  assert.throws(() => ctx.apiGetMonth('', '', '2027-03'), /不在人員名單/);

  // 人事主任（不在名單）：可看所有人、唯讀
  props.PERSONNEL_EMAIL = 'HR@school.tw';
  as('hr@school.tw');
  boot = plain(ctx.apiBootstrap());
  assert.strictEqual(boot.viewer, true);
  assert.strictEqual(boot.me, null);
  const other = plain(ctx.apiGetMonth('教務處', '教學組長（待填）', '2027-03'));
  assert.strictEqual(other.editable, false);
  assert.throws(() => ctx.apiSaveMonth({ dept: '教務處', name: '教學組長（待填）', ym: '2027-03', days: [] }), /不在人員名單/);

  // 部署者與 VIEWER_EMAILS 也能檢視
  as('admin@school.tw');
  assert.strictEqual(plain(ctx.apiBootstrap()).viewer, true);
  props.VIEWER_EMAILS = 'a@school.tw, b@school.tw';
  as('b@school.tw');
  assert.strictEqual(plain(ctx.apiBootstrap()).viewer, true);

  // 名單只填帳號名稱 → 自動補學校網域
  sheets['人員名單'].set(4, 5, 'Teacher4');
  as('teacher4@mail.lres.tc.edu.tw');
  assert.strictEqual(plain(ctx.apiBootstrap()).me.name, sheets['人員名單'].get(4, 3));

  // 同一帳號對應兩人 → 拒絕
  sheets['人員名單'].set(3, 5, 'p2@school.tw');
  as('p2@school.tw');
  assert.throws(() => ctx.apiBootstrap(), /對應到多人/);

  // 停用的人不能登入登記
  sheets['人員名單'].set(3, 5, 'p3@school.tw');
  sheets['人員名單'].set(2, 4, '停用');
  assert.strictEqual(plain(ctx.apiBootstrap()).me, null);
  assert.throws(() => ctx.apiSaveMonth({ ym: '2027-03', days: [] }), /不在人員名單/);
});

test('管理者代理：替任何人儲存、產生月表，紀錄操作者；人事主任仍唯讀', () => {
  const { ctx, sheets, props, as } = makeEnv('2027-03-10');
  props.PERSONNEL_EMAIL = 'hr@school.tw';
  as('admin@school.tw'); // 部署者
  let boot = plain(ctx.apiBootstrap());
  assert.deepStrictEqual([boot.admin, boot.viewer, boot.me], [true, true, null]);
  const m = plain(ctx.apiGetMonth('總務處', '幹事（待填）', '2027-03'));
  assert.deepStrictEqual([m.editable, m.proxy], [true, true]);
  ctx.apiSaveMonth({ dept: '總務處', name: '幹事（待填）', ym: '2027-03', days: [{ date: '2027-03-02', slots: [true, true, false] }] });
  const rec = sheets['延長服務紀錄'];
  assert.deepStrictEqual(rec.cells[1].slice(1, 4), ['總務處', '幹事', '幹事（待填）']);
  assert.strictEqual(rec.cells[1][10], 'admin@school.tw');
  assert.strictEqual(rec.get(1, 11), '操作者');
  const r = plain(ctx.apiGenerateReport('總務處', '幹事（待填）', '2027-03'));
  assert.ok(r.fileName.includes('幹事（待填）'));
  assert.ok(calls.mails[0].htmlBody.includes('管理者 admin@school.tw 代為產生'));
  assert.strictEqual(sheets['月表紀錄'].get(2, 10), 'admin@school.tw');
  // 管理者仍不能替名單外的人登記
  assert.throws(() => ctx.apiSaveMonth({ dept: '總務處', name: '不存在', ym: '2027-03', days: [] }), /找不到/);
  // 驗證規則照常（假日、未來日期）
  assert.throws(() => ctx.apiSaveMonth({ dept: '總務處', name: '幹事（待填）', ym: '2027-03', days: [{ date: '2027-03-01', slots: [true, false, false] }] }), /和平紀念日補假/);

  // ADMIN_EMAILS 也是管理者
  props.ADMIN_EMAILS = 'dev@school.tw';
  as('dev@school.tw');
  assert.strictEqual(plain(ctx.apiBootstrap()).admin, true);

  // 人事主任：可看不可改
  as('hr@school.tw');
  boot = plain(ctx.apiBootstrap());
  assert.deepStrictEqual([boot.admin, boot.viewer], [false, true]);
  assert.strictEqual(plain(ctx.apiGetMonth('總務處', '幹事（待填）', '2027-03')).editable, false);
  assert.throws(() => ctx.apiSaveMonth({ dept: '總務處', name: '幹事（待填）', ym: '2027-03', days: [] }), /不在人員名單/);

  // 本人登記：操作者「本人」
  as('幹事（待填）');
  ctx.apiSaveMonth({ ym: '2027-03', days: [{ date: '2027-03-03', none: true }] });
  assert.strictEqual(rec.cells[2][10], '本人');
  assert.strictEqual(plain(ctx.apiGetMonth('', '', '2027-03')).proxy, false);
});

test('人事主任總表：每人月合計、未填帳號、已產生月表', () => {
  const { ctx, props, as } = makeEnv('2027-03-10');
  as('資訊組長（待填）');
  ctx.apiSaveMonth({ ym: '2027-03', days: [
    { date: '2027-03-02', slots: [true, true, true] }, { date: '2027-03-03', slots: [false, false, true] },
  ] });
  ctx.apiGenerateReport('', '', '2027-03');
  as('事務組長（待填）');
  ctx.apiSaveMonth({ ym: '2027-03', days: [{ date: '2027-03-04', none: true }] });
  props.PERSONNEL_EMAIL = 'hr@school.tw';
  as('hr@school.tw');
  const sum = plain(ctx.apiSummary('2027-03'));
  assert.strictEqual(sum.people.length, 21);
  const it = sum.people.find((p) => p.name === '資訊組長（待填）');
  assert.deepStrictEqual([it.raw, it.credited, it.filledDays, it.pastWorkingDays, it.hasAccount], [2, 2, 2, 7, true]);
  assert.ok(it.reportAt);
  const ga = sum.people.find((p) => p.name === '事務組長（待填）');
  assert.deepStrictEqual([ga.raw, ga.credited, ga.filledDays, ga.reportAt], [0, 0, 1, '']);
  assert.ok(!JSON.stringify(sum).includes('@'), '總表不含帳號');
});

test('儲存、更新、清除與合計', () => {
  const { ctx, sheets, as } = makeEnv('2027-03-10');
  as('資訊組長（待填）');
  const save = (days) => plain(ctx.apiSaveMonth({ dept: '教務處', name: '資訊組長（待填）', ym: '2027-03', days }));
  let m = save([
    { date: '2027-03-02', slots: [true, true, true], none: false },
    { date: '2027-03-03', slots: [false, false, true], none: false },
    { date: '2027-03-04', slots: [false, false, false], none: true },
  ]);
  assert.deepStrictEqual(m.totals, { raw: 2, credited: 2, filledDays: 3, workingDays: 22 });
  const rec = sheets['延長服務紀錄'];
  assert.strictEqual(rec.getLastRow(), 4);
  assert.deepStrictEqual(rec.cells[1].slice(0, 9), ['2027-03-02', '教務處', '資訊組長', '資訊組長（待填）', 'V', 'V', 'V', '', 1.5]);

  // 修改 3/3、清除 3/4，3/2 不變
  m = save([
    { date: '2027-03-02', slots: [true, true, true], none: false },
    { date: '2027-03-03', slots: [true, false, true], none: false },
    { date: '2027-03-04', slots: [false, false, false], none: false },
  ]);
  assert.strictEqual(rec.getLastRow(), 3);
  assert.deepStrictEqual(m.totals, { raw: 2.5, credited: 2, filledDays: 2, workingDays: 22 });
  const d3 = m.days.find((d) => d.date === '2027-03-03');
  assert.deepStrictEqual(d3.slots, [true, false, true]);

  // 別人的資料互不影響
  as('事務組長（待填）');
  ctx.apiSaveMonth({ ym: '2027-03', days: [{ date: '2027-03-02', slots: [true, false, false] }] });
  assert.strictEqual(plain(ctx.apiGetMonth('', '', '2027-03')).totals.raw, 0.5);
  as('資訊組長（待填）');
  assert.strictEqual(plain(ctx.apiGetMonth('', '', '2027-03')).totals.raw, 2.5);
});

test('拒絕：假日、未來日期、時段與未延長同時勾、跨月', () => {
  const { ctx, as } = makeEnv('2027-03-10');
  as('訓育組長（待填）');
  const save = (day) => () => ctx.apiSaveMonth({ dept: '學務處', name: '訓育組長（待填）', ym: '2027-03', days: [day] });
  assert.throws(save({ date: '2027-03-01', slots: [true, false, false] }), /和平紀念日補假/);
  assert.throws(save({ date: '2027-03-06', slots: [true, false, false] }), /例假日/);
  assert.throws(save({ date: '2027-03-11', slots: [true, false, false] }), /還沒到/);
  assert.throws(save({ date: '2027-03-09', slots: [true, false, false], none: true }), /不能同時/);
  assert.throws(save({ date: '2027-04-01', slots: [true, false, false] }), /不在/);
  assert.throws(() => ctx.apiSaveMonth({ dept: '學務處', name: '不存在', ym: '2027-03', days: [] }), /只能登記自己/);
  // 未來日期全空白可以（網頁會送整個月）
  ctx.apiSaveMonth({ dept: '學務處', name: '訓育組長（待填）', ym: '2027-03', days: [{ date: '2027-03-20', slots: [false, false, false] }] });
});

test('月表版面：連續假日合併、合計列、勾選符號', () => {
  const { ctx } = makeEnv('2027-04-30');
  const person = { dept: '輔導室', title: '輔導組長', name: '輔導組長（待填）' };
  const days = ctx.monthDays_('2027-04', ctx.readCalendar_());
  const entries = { '2027-04-01': { slots: [true, false, true], none: false }, '2027-04-02': { slots: [false, false, false], none: true } };
  const L = plain(ctx.buildReportLayout_(person, '2027-04', days, entries));
  assert.ok(L.values[0][0].startsWith('臺中市北區立人國小115學年度行政人員每日延長服務時間登記表（116年4月）'));
  assert.ok(L.values[1][0].includes('輔導室') && L.values[1][0].includes('輔導組長（待填）'));
  assert.deepStrictEqual(L.dayRows, [4, 33]);
  assert.deepStrictEqual(L.values[3], ['4月1日(四)', '☑07:31-08:00', '☐12:01-12:30', '☑16:31-17:00', '☐本日未延長服務', 1]);
  assert.strictEqual(L.values[4][4], '☑本日未延長服務');
  assert.strictEqual(L.values[4][5], 0);
  // 4/3～4/6 連續放假合併成一格，名稱依序串接
  assert.strictEqual(L.values[5][1], '例假日、兒童節、清明節、兒童節補假');
  assert.ok(L.merges.some((m) => m[0] === 6 && m[1] === 2 && m[2] === 4 && m[3] === 5));
  // 4/30 單日假
  assert.strictEqual(L.values[32][1], '勞動節補假');
  assert.deepStrictEqual(L.values[L.totalRow - 1].slice(1, 4), ['合計時數：', 1, '小時（原始 1 小時，未滿 1 小時不計）']);
  assert.strictEqual(L.values.length, L.notesFrom - 1 + 6);
  L.values.forEach((r) => assert.strictEqual(r.length, 6));
});

test('產生月表：PDF 匯出、存檔、寄信、紀錄', () => {
  const { ctx, sheets, props, as } = makeEnv('2027-03-31');
  as('教保組長（待填）');
  ctx.apiSaveMonth({ dept: '幼兒園', name: '教保組長（待填）', ym: '2027-03', days: [
    { date: '2027-03-02', slots: [true, true, true] }, { date: '2027-03-03', slots: [true, false, false] },
  ] });
  // 未設定 Email：不寄信
  let r = plain(ctx.apiGenerateReport('幼兒園', '教保組長（待填）', '2027-03'));
  assert.strictEqual(r.emailedTo, '');
  assert.strictEqual(calls.mails.length, 0);
  assert.strictEqual(r.fileName, '116年3月 延長服務時數登記表 幼兒園 教保組長 教保組長（待填）.pdf');
  assert.strictEqual(r.base64, Buffer.from([37, 80, 68, 70]).toString('base64'));
  assert.deepStrictEqual(r.totals, { raw: 2, credited: 2, filledDays: 2, workingDays: 22 });
  assert.ok(calls.fetches[0].includes('/d/SSID/export?format=pdf'));
  assert.ok(calls.fetches[0].includes('gid=' + sheets['列印暫存'].gid));
  assert.strictEqual(sheets['列印暫存'].get(1, 1).slice(-8), '（116年3月）');

  // 設定 Email 後寄出，附件為 PDF
  props.PERSONNEL_EMAIL = 'hr@example.edu.tw';
  r = plain(ctx.apiGenerateReport('幼兒園', '教保組長（待填）', '2027-03'));
  assert.strictEqual(r.emailedTo, 'hr@example.edu.tw');
  assert.strictEqual(calls.mails.length, 1);
  assert.strictEqual(calls.mails[0].to, 'hr@example.edu.tw');
  assert.ok(calls.mails[0].subject.includes('116年3月 幼兒園 教保組長 教保組長（待填）'));
  assert.ok(calls.mails[0].htmlBody.includes('計入 <b>2</b> 小時'));
  assert.strictEqual(calls.mails[0].attachments[0].name, r.fileName);

  const log = sheets['月表紀錄'];
  assert.strictEqual(log.getLastRow(), 3);
  assert.strictEqual(log.get(2, 9), '（未設定，未寄送）');
  assert.strictEqual(log.get(3, 9), 'hr@example.edu.tw');
  const last = plain(ctx.apiGetMonth('幼兒園', '教保組長（待填）', '2027-03')).lastReport;
  assert.strictEqual(last.emailedTo, 'hr@example.edu.tw');
  assert.strictEqual(last.credited, 2);

  // 第二次產生時列印暫存會先清空，合併儲存格不累積
  const printMerges = calls.merges.filter((m) => m[0] === '列印暫存');
  const firstLayout = ctx.buildReportLayout_({ dept: '幼兒園', title: '教保組長', name: '教保組長（待填）' }, '2027-03',
    ctx.monthDays_('2027-03', ctx.readCalendar_()), ctx.readEntries_('幼兒園', '教保組長（待填）', '2027-03'));
  assert.strictEqual(printMerges.length, firstLayout.merges.length);
});

test('index.html 呼叫的 API 都存在', () => {
  const { ctx } = makeEnv('2027-03-31');
  const html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');
  const names = [...html.matchAll(/call\('(\w+)'/g)].map((m) => m[1]);
  assert.ok(names.length >= 4);
  names.forEach((n) => assert.strictEqual(typeof ctx[n], 'function', n));
});

let failed = 0;
for (const t of tests) {
  try { t.fn(); console.log('ok   ' + t.name); }
  catch (e) { failed++; console.log('FAIL ' + t.name + '\n     ' + (e.stack || e).toString().split('\n').slice(0, 3).join('\n     ')); }
}
console.log(`\n${tests.length - failed}/${tests.length} passed`);
process.exit(failed ? 1 : 0);
