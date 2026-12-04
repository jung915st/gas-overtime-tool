/**
 * 行政人員延長服務時數登記（Google Apps Script 網頁應用程式，綁定在登記試算表上）
 *
 * 分頁：
 *   人員名單      處室、職稱、姓名、啟用（V 或空白=啟用；填「停用」則不能登入登記）、帳號（學校 Email）
 *   行事曆        日期、類型（放假／補班）、名稱、備註
 *   延長服務紀錄  每人每日一列
 *   月表紀錄      每次產生月表的紀錄
 *   列印暫存      產生 PDF 用，每次覆寫，請勿手動編輯
 */

const APP_VERSION = '1.3.1';

// ---------- 設定 ----------
const SCHOOL_TITLE = '臺中市北區立人國小';
const DEPARTMENTS = ['教務處', '學務處', '總務處', '輔導室', '幼兒園'];
const TZ = 'Asia/Taipei';
/** 人員名單只填帳號名稱（沒有 @）時自動補上的學校網域 */
const SCHOOL_DOMAIN = 'mail.lres.tc.edu.tw';
const SLOTS = ['07:31-08:00', '12:01-12:30', '16:31-17:00'];
const SLOT_HOURS = 0.5;
const PDF_FONT = 'Noto Serif TC'; // Google 試算表沒有標楷體，用最接近的明體
/** 人事主任 Email：先用指令碼屬性 PERSONNEL_EMAIL（選單可設定），沒有才用這個常數。空白則不寄信。 */
const PERSONNEL_EMAIL_DEFAULT = '';
/** 月表 PDF 存放資料夾：指令碼屬性 REPORT_FOLDER_ID；沒有就在試算表同層自動建立。 */
const REPORT_FOLDER_NAME = '延長服務時數登記表';

const SHEET = {
  ROSTER: '人員名單',
  CALENDAR: '行事曆',
  RECORDS: '延長服務紀錄',
  REPORTS: '月表紀錄',
  PRINT: '列印暫存',
};
const HEADERS = {
  ROSTER: ['處室', '職稱', '姓名', '啟用', '帳號'],
  CALENDAR: ['日期', '類型', '名稱', '備註'],
  RECORDS: ['日期', '處室', '職稱', '姓名'].concat(SLOTS, ['本日未延長服務', '時數', '更新時間', '操作者']),
  REPORTS: ['產生時間', '月份', '處室', '職稱', '姓名', '原始時數', '計入時數', 'PDF', '寄送對象', '操作者'],
};

/** 預設職缺：五處室的主任與組長，另含學務處護理師、總務處幹事。
 *  姓名不放在原始碼（repo 公開）；初始化後在「人員名單」分頁把「（待填）」改成實際姓名。 */
const DEFAULT_ROSTER = [
  ['教務處', '教務主任', '教務主任（待填）'],
  ['教務處', '教學組長', '教學組長（待填）'],
  ['教務處', '註冊組長', '註冊組長（待填）'],
  ['教務處', '設備組長', '設備組長（待填）'],
  ['教務處', '資訊組長', '資訊組長（待填）'],
  ['學務處', '學務主任', '學務主任（待填）'],
  ['學務處', '生教組長', '生教組長（待填）'],
  ['學務處', '訓育組長', '訓育組長（待填）'],
  ['學務處', '體育組長', '體育組長（待填）'],
  ['學務處', '衛生組長', '衛生組長（待填）'],
  ['學務處', '護理師', '護理師（待填）'],
  ['總務處', '總務主任', '總務主任（待填）'],
  ['總務處', '事務組長', '事務組長（待填）'],
  ['總務處', '出納組長', '出納組長（待填）'],
  ['總務處', '文書組長', '文書組長（待填）'],
  ['總務處', '幹事', '幹事（待填）'],
  ['輔導室', '輔導主任', '輔導主任（待填）'],
  ['輔導室', '輔導組長', '輔導組長（待填）'],
  ['輔導室', '資料組長', '資料組長（待填）'],
  ['幼兒園', '幼兒園主任', '幼兒園主任（待填）'],
  ['幼兒園', '教保組長', '教保組長（待填）'],
];

/** 預設行事曆，依行政院人事行政總處公告的辦公日曆表（116 年無補行上班日）。
 *  週末本來就是例假日，列出來只是讓月表顯示節日名稱。學校另有調整（校慶補假等）請直接加在「行事曆」分頁。 */
const CALENDAR_SOURCE = '人事總處116年辦公日曆表';
const DEFAULT_CALENDAR = [
  ['2026-12-25', '放假', '行憲紀念日', '人事總處115年辦公日曆表'],
  ['2027-01-01', '放假', '開國紀念日', CALENDAR_SOURCE],
  ['2027-02-04', '放假', '除夕前一日', CALENDAR_SOURCE],
  ['2027-02-05', '放假', '除夕', CALENDAR_SOURCE],
  ['2027-02-06', '放假', '春節', CALENDAR_SOURCE],
  ['2027-02-07', '放假', '春節', CALENDAR_SOURCE],
  ['2027-02-08', '放假', '春節', CALENDAR_SOURCE],
  ['2027-02-09', '放假', '春節補假', CALENDAR_SOURCE],
  ['2027-02-10', '放假', '春節補假', CALENDAR_SOURCE],
  ['2027-02-28', '放假', '和平紀念日', CALENDAR_SOURCE],
  ['2027-03-01', '放假', '和平紀念日補假', CALENDAR_SOURCE],
  ['2027-04-04', '放假', '兒童節', CALENDAR_SOURCE],
  ['2027-04-05', '放假', '清明節', CALENDAR_SOURCE],
  ['2027-04-06', '放假', '兒童節補假', CALENDAR_SOURCE],
  ['2027-04-30', '放假', '勞動節補假', CALENDAR_SOURCE],
  ['2027-05-01', '放假', '勞動節', CALENDAR_SOURCE],
  ['2027-06-09', '放假', '端午節', CALENDAR_SOURCE],
  ['2027-09-15', '放假', '中秋節', CALENDAR_SOURCE],
  ['2027-09-28', '放假', '教師節', CALENDAR_SOURCE],
  ['2027-10-10', '放假', '國慶日', CALENDAR_SOURCE],
  ['2027-10-11', '放假', '國慶日補假', CALENDAR_SOURCE],
  ['2027-10-25', '放假', '臺灣光復暨金門古寧頭大捷紀念日', CALENDAR_SOURCE],
  ['2027-12-24', '放假', '行憲紀念日補假', CALENDAR_SOURCE],
  ['2027-12-25', '放假', '行憲紀念日', CALENDAR_SOURCE],
  ['2027-12-31', '放假', '開國紀念日補假', CALENDAR_SOURCE],
];

const REPORT_NOTES = [
  '1.請核實簽名確認，請單位主管核章確認出勤狀況。',
  '2.每月結束後，請於次月10日前送人事室登錄時數。',
  '3.加班餘數合併計算至「時」，並按月結算，經合併後未滿1小時之餘數，不再計算。',
  '4.上班時間:上午8:00~12:00、下午:12:30~16:30。',
  '5.如個人業務需求須加班，請採「線上加班」。加班必須填寫「線上加班請示單」+線上簽到、簽退，其資料才能入檔，每月至多20小時。',
  '6.延長服務時數，登錄請假類別為「值班補休」。',
];

const WEEKDAYS = ['日', '一', '二', '三', '四', '五', '六'];

// ---------- 網頁 ----------
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('行政人員延長服務時數登記')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('延長服務登記')
    .addItem('初始化分頁（名單、行事曆）', 'menuSetup')
    .addItem('更新行事曆（官方辦公日曆）', 'menuSyncCalendar')
    .addItem('設定人事主任 Email', 'menuSetPersonnelEmail')
    .addItem('檢查設定', 'menuCheck')
    .addToUi();
}

// ---------- 純函式（測試直接呼叫） ----------
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }

/** 'yyyy-MM' → {y, m} */
function parseYm_(ym) {
  const m = /^(\d{4})-(\d{2})$/.exec(String(ym || ''));
  if (!m) throw new Error('月份格式錯誤：' + ym);
  const y = Number(m[1]); const mo = Number(m[2]);
  if (mo < 1 || mo > 12) throw new Error('月份格式錯誤：' + ym);
  return { y: y, m: mo };
}

/** 儲存格的日期（Date 或文字）→ 'yyyy-MM-dd'；無法辨識回傳 '' */
function normDate_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim();
  const m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s);
  return m ? m[1] + '-' + pad2_(Number(m[2])) + '-' + pad2_(Number(m[3])) : '';
}

/** 學年度：8 月起算新學年 */
function academicYear_(y, m) { return (m >= 8 ? y : y - 1) - 1911; }

/** 月結：原始時數無條件捨去到整數小時 */
function creditedHours_(raw) { return Math.floor(raw + 1e-9); }

function dayHours_(slots) {
  return slots.reduce(function (s, v) { return s + (v ? SLOT_HOURS : 0); }, 0);
}

/**
 * 一個月的每日狀態。calendar: { 'yyyy-MM-dd': {type:'放假'|'補班', name} }
 * 回傳 [{date, day, weekday, working, label}]
 */
function monthDays_(ym, calendar) {
  const p = parseYm_(ym);
  const last = new Date(Date.UTC(p.y, p.m, 0)).getUTCDate();
  const out = [];
  for (let d = 1; d <= last; d++) {
    const date = p.y + '-' + pad2_(p.m) + '-' + pad2_(d);
    const wd = new Date(Date.UTC(p.y, p.m - 1, d)).getUTCDay();
    const cal = calendar[date];
    let working = wd !== 0 && wd !== 6;
    let label = working ? '' : '例假日';
    if (cal && cal.type === '補班') { working = true; label = ''; }
    else if (cal && cal.type === '放假') {
      working = false;
      label = label ? label + '、' + cal.name : cal.name;
      if (!cal.name) label = '放假';
    }
    out.push({ date: date, day: d, weekday: WEEKDAYS[wd], working: working, label: label });
  }
  return out;
}

/** 合計：entries = { date: {slots:[bool×3], none:bool} } */
function monthTotals_(days, entries) {
  let raw = 0; let filled = 0; let working = 0;
  days.forEach(function (d) {
    if (!d.working) return;
    working++;
    const e = entries[d.date];
    if (!e) return;
    const h = dayHours_(e.slots);
    raw += h;
    if (h > 0 || e.none) filled++;
  });
  return { raw: raw, credited: creditedHours_(raw), filledDays: filled, workingDays: working };
}

/**
 * 月表版面（A～F 六欄）。回傳 { values: 2D, merges: [[r,c,nr,nc]], dayRows:[first,last], totalRow, notesFrom }
 * 列號從 1 起算，對應試算表列。
 */
function buildReportLayout_(person, ym, days, entries) {
  const p = parseYm_(ym);
  const totals = monthTotals_(days, entries);
  const values = []; const merges = [];
  const row = function (cells) { while (cells.length < 6) cells.push(''); values.push(cells); return values.length; };
  const box = function (on, text) { return (on ? '☑' : '☐') + text; };

  const r1 = row([SCHOOL_TITLE + academicYear_(p.y, p.m) + '學年度行政人員每日延長服務時間登記表（' + (p.y - 1911) + '年' + p.m + '月）']);
  merges.push([r1, 1, 1, 6]);
  const r2 = row(['處室：' + person.dept + '　職稱：' + person.title + '　姓名：' + person.name, '', '', '申請人（職章）：']);
  merges.push([r2, 1, 1, 3], [r2, 4, 1, 3]);
  const r3 = row(['日  期', '延長服務情形(請打V)', '', '', '', '每日時數']);
  merges.push([r3, 2, 1, 4]);

  const firstDay = values.length + 1;
  let i = 0;
  while (i < days.length) {
    const d = days[i];
    const dateLabel = p.m + '月' + d.day + '日(' + d.weekday + ')';
    if (!d.working) {
      // 連續的非上班日合併成一格，標籤去重後以「、」相接
      let j = i; const labels = [];
      while (j < days.length && !days[j].working) {
        days[j].label.split('、').forEach(function (l) { if (l && labels.indexOf(l) < 0) labels.push(l); });
        j++;
      }
      const start = values.length + 1;
      for (let k = i; k < j; k++) {
        row([p.m + '月' + days[k].day + '日(' + days[k].weekday + ')', k === i ? labels.join('、') : '']);
      }
      merges.push([start, 2, j - i, 5]);
      i = j;
      continue;
    }
    const e = entries[d.date];
    const slots = e ? e.slots : [false, false, false];
    const none = e ? !!e.none : false;
    const h = e ? dayHours_(slots) : 0;
    const shown = e && (h > 0 || none) ? h : '';
    row([dateLabel, box(slots[0], SLOTS[0]), box(slots[1], SLOTS[1]), box(slots[2], SLOTS[2]), box(none, '本日未延長服務'), shown]);
    i++;
  }
  const lastDay = values.length;

  const rt = row(['', '合計時數：', totals.credited, '小時（原始 ' + totals.raw + ' 小時，未滿 1 小時不計）', '', '']);
  merges.push([rt, 4, 1, 3]);
  const rs = row(['申請人（親自簽名）：', '', '單位主管：', '', '校長：', '']);
  merges.push([rs, 1, 1, 2], [rs, 3, 1, 2], [rs, 5, 1, 2]);
  const rp = row(['人事室登記：']);
  merges.push([rp, 1, 1, 6]);
  const notesFrom = values.length + 1;
  REPORT_NOTES.forEach(function (n) { const r = row([n]); merges.push([r, 1, 1, 6]); });

  return { values: values, merges: merges, dayRows: [firstDay, lastDay], totalRow: rt, signRow: rs, notesFrom: notesFrom, totals: totals };
}

// ---------- 試算表存取 ----------
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function dataRows_(sh, width) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];
}

function normEmail_(v) { return String(v || '').trim().toLowerCase(); }

/** 名單的帳號欄：只填帳號名稱時補上學校網域。 */
function rosterEmail_(v) {
  const e = normEmail_(v);
  return e && e.indexOf('@') < 0 ? e + '@' + SCHOOL_DOMAIN : e;
}

function readRoster_() {
  return dataRows_(sheet_(SHEET.ROSTER, HEADERS.ROSTER), 5)
    .map(function (r) {
      return { dept: String(r[0]).trim(), title: String(r[1]).trim(), name: String(r[2]).trim(),
        active: String(r[3]).trim() !== '停用', email: rosterEmail_(r[4]) };
    })
    .filter(function (p) { return p.dept && p.name && p.active; });
}

/** 對外只回傳處室、職稱、姓名（不帶 Email）。 */
function publicPerson_(p) { return { dept: p.dept, title: p.title, name: p.name }; }

// ---------- 登入身分 ----------
/** 網頁以部署者身分執行、限學校網域存取，同網域可取得登入者 Email。 */
function currentEmail_() { return normEmail_(Session.getActiveUser().getEmail()); }

/** 可檢視全部人員的帳號：人事主任 Email、指令碼屬性 VIEWER_EMAILS（逗號分隔）、部署者本人。 */
function viewerEmails_() {
  const extra = String(PropertiesService.getScriptProperties().getProperty('VIEWER_EMAILS') || '').split(/[,;\s]+/);
  return [personnelEmail_(), normEmail_(Session.getEffectiveUser().getEmail())].concat(extra)
    .map(normEmail_).filter(Boolean);
}

/** 管理者（除錯用，可代替任何人登記、產生月表）：部署者本人與指令碼屬性 ADMIN_EMAILS（逗號分隔）。 */
function adminEmails_() {
  const extra = String(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS') || '').split(/[,;\s]+/);
  return [normEmail_(Session.getEffectiveUser().getEmail())].concat(extra).map(normEmail_).filter(Boolean);
}

/** 目前登入者：{ email, me: 名單中對應的人或 null, viewer: 是否可檢視全部, admin: 是否可代理 } */
function whoami_() {
  const email = currentEmail_();
  if (!email) throw new Error('讀不到登入帳號。請用學校 Google 帳號登入後重新整理。');
  const mine = readRoster_().filter(function (p) { return p.email === email; });
  if (mine.length > 1) throw new Error('帳號 ' + email + ' 在人員名單中對應到多人，請洽人事室修正。');
  const admin = adminEmails_().indexOf(email) >= 0;
  return { email: email, me: mine[0] || null, viewer: admin || viewerEmails_().indexOf(email) >= 0, admin: admin };
}

/** 本人才能登記／產生月表（管理者可代理任何人）。dept、name 有帶時必須就是本人。 */
function requireSelf_(dept, name) {
  const w = whoami_();
  if (w.admin && dept && name && !(w.me && w.me.dept === dept && w.me.name === name)) return findPerson_(dept, name);
  if (!w.me) throw new Error('帳號 ' + w.email + ' 不在人員名單中，無法登記。請洽人事室在「人員名單」填入帳號。');
  if ((dept && dept !== w.me.dept) || (name && name !== w.me.name)) throw new Error('只能登記自己的時數。');
  return w.me;
}

/** 寫入紀錄的「操作者」：本人填「本人」，管理者代理填管理者帳號。 */
function operatorLabel_(person) {
  const w = whoami_();
  return w.me && w.me.dept === person.dept && w.me.name === person.name ? '本人' : w.email;
}

/** 讀取某人的月資料：本人或檢視者。 */
function requireReadable_(dept, name) {
  const w = whoami_();
  if (!dept && !name) {
    if (!w.me) throw new Error('帳號 ' + w.email + ' 不在人員名單中。');
    return w.me;
  }
  if (w.me && w.me.dept === dept && w.me.name === name) return w.me;
  if (!w.viewer) throw new Error('只能查看自己的時數。');
  return findPerson_(dept, name);
}

function findPerson_(dept, name) {
  const p = readRoster_().filter(function (x) { return x.dept === dept && x.name === name; })[0];
  if (!p) throw new Error('名單中找不到 ' + dept + ' ' + name + '，請洽管理者。');
  return p;
}

function readCalendar_() {
  const cal = {};
  dataRows_(sheet_(SHEET.CALENDAR, HEADERS.CALENDAR), 3).forEach(function (r) {
    const d = normDate_(r[0]);
    const type = String(r[1]).trim() === '補班' ? '補班' : '放假';
    if (d) cal[d] = { type: type, name: String(r[2]).trim() };
  });
  return cal;
}

/** 讀某人某月的紀錄 → { date: {slots, none, row} } */
function readEntries_(dept, name, ym) {
  const out = {};
  dataRows_(sheet_(SHEET.RECORDS, HEADERS.RECORDS), HEADERS.RECORDS.length).forEach(function (r, i) {
    const d = normDate_(r[0]);
    if (!d || d.slice(0, 7) !== ym || String(r[1]).trim() !== dept || String(r[3]).trim() !== name) return;
    out[d] = { slots: [isMark_(r[4]), isMark_(r[5]), isMark_(r[6])], none: isMark_(r[7]), row: i + 2 };
  });
  return out;
}

function isMark_(v) { return v === true || /^[vV✓☑1]$/.test(String(v).trim()); }

function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

// ---------- 網頁呼叫的 API ----------
function apiBootstrap() {
  const w = whoami_();
  const out = { version: APP_VERSION, today: todayStr_(), slots: SLOTS, slotHours: SLOT_HOURS,
    email: w.email, me: w.me ? publicPerson_(w.me) : null, viewer: w.viewer, admin: w.admin };
  return out;
}

function apiGetMonth(dept, name, ym) {
  const person = requireReadable_(dept, name);
  return monthView_(person, ym);
}

function monthView_(person, ym) {
  parseYm_(ym);
  const days = monthDays_(ym, readCalendar_());
  const entries = readEntries_(person.dept, person.name, ym);
  const w = whoami_();
  return {
    person: publicPerson_(person),
    editable: w.admin || !!(w.me && w.me.dept === person.dept && w.me.name === person.name),
    proxy: !(w.me && w.me.dept === person.dept && w.me.name === person.name),
    ym: ym,
    today: todayStr_(),
    days: days.map(function (d) {
      const e = entries[d.date];
      return Object.assign({}, d, { slots: e ? e.slots : [false, false, false], none: e ? e.none : false });
    }),
    totals: monthTotals_(days, entries),
    lastReport: lastReport_(person.dept, person.name, ym),
  };
}

/** 人事主任檢視：某月所有人員的時數（唯讀）。 */
function apiSummary(ym) {
  const w = whoami_();
  if (!w.viewer) throw new Error('只有人事主任可以查看所有人員的時數。');
  parseYm_(ym);
  const days = monthDays_(ym, readCalendar_());
  const today = todayStr_();
  const pastWorking = days.filter(function (d) { return d.working && d.date <= today; }).length;
  const all = {};
  dataRows_(sheet_(SHEET.RECORDS, HEADERS.RECORDS), HEADERS.RECORDS.length).forEach(function (r) {
    const d = normDate_(r[0]);
    if (!d || d.slice(0, 7) !== ym) return;
    const k = String(r[1]).trim() + '|' + String(r[3]).trim();
    (all[k] = all[k] || {})[d] = { slots: [isMark_(r[4]), isMark_(r[5]), isMark_(r[6])], none: isMark_(r[7]) };
  });
  const people = readRoster_().map(function (p) {
    const t = monthTotals_(days, all[p.dept + '|' + p.name] || {});
    const rep = lastReport_(p.dept, p.name, ym);
    return Object.assign(publicPerson_(p), {
      raw: t.raw, credited: t.credited, filledDays: t.filledDays, pastWorkingDays: pastWorking,
      hasAccount: !!p.email, reportAt: rep ? rep.at : '',
    });
  });
  return { ym: ym, people: people };
}

/**
 * 儲存一個月的勾選。payload = {dept, name, ym, days:[{date, slots:[bool×3], none:bool}]}
 * 只接受該月、上班日、今天以前的日期；全空白的日子會刪除舊紀錄。
 */
function apiSaveMonth(payload) {
  const person = requireSelf_(payload.dept, payload.name);
  const ym = payload.ym;
  const days = monthDays_(ym, readCalendar_());
  const byDate = {};
  days.forEach(function (d) { byDate[d.date] = d; });
  const today = todayStr_();

  const incoming = {};
  (payload.days || []).forEach(function (x) {
    const d = byDate[x.date];
    if (!d) throw new Error('日期不在 ' + ym + '：' + x.date);
    const slots = [0, 1, 2].map(function (k) { return !!(x.slots && x.slots[k]); });
    const none = !!x.none;
    const any = none || slots.some(Boolean);
    if (any && !d.working) throw new Error(x.date + ' 是' + d.label + '，不能登記。');
    if (any && x.date > today) throw new Error(x.date + ' 還沒到，不能預先登記。');
    if (none && slots.some(Boolean)) throw new Error(x.date + ' 不能同時勾時段與「本日未延長服務」。');
    incoming[x.date] = { slots: slots, none: none, any: any };
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET.RECORDS, HEADERS.RECORDS);
    const existing = readEntries_(person.dept, person.name, ym);
    const operator = operatorLabel_(person);
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const toDelete = []; const toAppend = [];
    Object.keys(incoming).sort().forEach(function (date) {
      const x = incoming[date]; const old = existing[date];
      if (!x.any) { if (old) toDelete.push(old.row); return; }
      if (old && old.none === x.none && old.slots.every(function (v, k) { return v === x.slots[k]; })) return;
      const rowVals = [date, person.dept, person.title, person.name]
        .concat(x.slots.map(function (v) { return v ? 'V' : ''; }), [x.none ? 'V' : '', dayHours_(x.slots), now, operator]);
      if (old) sh.getRange(old.row, 1, 1, rowVals.length).setValues([rowVals]);
      else toAppend.push(rowVals);
    });
    toDelete.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    if (toAppend.length) {
      const start = sh.getLastRow() + 1;
      sh.getRange(start, 1, toAppend.length, 1).setNumberFormat('@');
      sh.getRange(start, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
    }
  } finally {
    lock.releaseLock();
  }
  return monthView_(person, ym);
}

/** 產生月表 PDF、存到雲端資料夾、寄給人事主任。回傳 PDF（base64）供網頁下載。 */
function apiGenerateReport(dept, name, ym) {
  const person = requireSelf_(dept, name);
  const days = monthDays_(ym, readCalendar_());
  const entries = readEntries_(person.dept, person.name, ym);
  const layout = buildReportLayout_(person, ym, days, entries);
  const p = parseYm_(ym);
  const fileName = (p.y - 1911) + '年' + p.m + '月 延長服務時數登記表 ' + person.dept + ' ' + person.title + ' ' + person.name + '.pdf';

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let blob;
  try {
    const sh = writePrintSheet_(layout);
    blob = exportSheetPdf_(sh).setName(fileName);
  } finally {
    lock.releaseLock();
  }

  const file = reportFolder_().createFile(blob);
  const operator = operatorLabel_(person);
  const to = personnelEmail_();
  if (to) {
    MailApp.sendEmail({
      to: to,
      subject: '【延長服務時數】' + (p.y - 1911) + '年' + p.m + '月 ' + person.dept + ' ' + person.title + ' ' + person.name,
      htmlBody:
        '人事主任您好：<br><br>' +
        person.dept + ' ' + person.title + ' ' + person.name + ' 已產生 ' + (p.y - 1911) + ' 年 ' + p.m + ' 月延長服務時數登記表。<br>' +
        '原始時數 ' + layout.totals.raw + ' 小時，計入 <b>' + layout.totals.credited + '</b> 小時' +
        '（已填 ' + layout.totals.filledDays + '／' + layout.totals.workingDays + ' 個上班日）。<br>' +
        '紙本將由當事人列印、簽名並經單位主管核章後送人事室。<br>' +
        (operator === '本人' ? '' : '<b>此表由管理者 ' + operator + ' 代為產生。</b><br>') +
        '<br>（本信由延長服務時數登記系統自動寄出）',
      attachments: [blob],
      name: '延長服務時數登記',
    });
  }
  sheet_(SHEET.REPORTS, HEADERS.REPORTS).appendRow([
    Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), ym, person.dept, person.title, person.name,
    layout.totals.raw, layout.totals.credited, file.getUrl(), to || '（未設定，未寄送）', operator,
  ]);
  return {
    fileName: fileName,
    base64: Utilities.base64Encode(blob.getBytes()),
    emailedTo: to || '',
    totals: layout.totals,
  };
}

function lastReport_(dept, name, ym) {
  const rows = dataRows_(sheet_(SHEET.REPORTS, HEADERS.REPORTS), HEADERS.REPORTS.length);
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const rowYm = isDate_(r[1]) ? Utilities.formatDate(r[1], TZ, 'yyyy-MM') : String(r[1]).trim();
    if (rowYm === ym && r[2] === dept && r[4] === name) {
      return { at: isDate_(r[0]) ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0]), credited: r[6], emailedTo: r[8] };
    }
  }
  return null;
}

// ---------- PDF ----------
function writePrintSheet_(layout) {
  const sh = sheet_(SHEET.PRINT);
  const rows = layout.values.length;
  if (sh.getMaxRows() > 0) sh.getRange(1, 1, sh.getMaxRows(), 6).breakApart();
  sh.clear();
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());

  const all = sh.getRange(1, 1, rows, 6);
  all.setValues(layout.values)
    .setFontFamily(PDF_FONT).setFontSize(11)
    .setVerticalAlignment('middle').setHorizontalAlignment('center');
  layout.merges.forEach(function (m) { sh.getRange(m[0], m[1], m[2], m[3]).merge(); });

  [12, 17, 17, 17, 20, 11].forEach(function (w, i) { sh.setColumnWidth(i + 1, w * 7.5); });
  sh.setRowHeights(1, rows, 22);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold').setWrap(true);
  sh.setRowHeight(1, 44);
  sh.getRange(2, 1, 1, 6).setHorizontalAlignment('left');
  sh.setRowHeight(2, 36);
  sh.getRange(3, 1, 1, 6).setFontWeight('bold');

  const tableRows = layout.signRow - 2; // 標題列 3 到簽名列
  sh.getRange(3, 1, tableRows, 6).setBorder(true, true, true, true, true, true);
  sh.getRange(layout.totalRow, 2, 1, 2).setFontWeight('bold');
  sh.getRange(layout.signRow, 1, 1, 6).setHorizontalAlignment('left').setVerticalAlignment('top');
  sh.setRowHeight(layout.signRow, 48);
  sh.getRange(layout.signRow + 1, 1, 1, 6).setHorizontalAlignment('left');
  sh.setRowHeight(layout.signRow + 1, 36);
  sh.getRange(layout.notesFrom, 1, REPORT_NOTES.length, 6)
    .setHorizontalAlignment('left').setFontSize(9).setWrap(true);
  sh.setRowHeights(layout.notesFrom, REPORT_NOTES.length, 18);
  SpreadsheetApp.flush();
  return sh;
}

function exportSheetPdf_(sh) {
  const ss = ss_();
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf' +
    '&gid=' + sh.getSheetId() + '&size=A4&portrait=true&scale=4&gridlines=false' +
    '&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false&horizontal_alignment=CENTER' +
    '&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5';
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('PDF 產生失敗（' + res.getResponseCode() + '），請稍後再試。');
  return res.getBlob();
}

function reportFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('REPORT_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 資料夾被刪，重建 */ }
  }
  const parents = DriveApp.getFileById(ss_().getId()).getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const folder = parent.createFolder(REPORT_FOLDER_NAME);
  props.setProperty('REPORT_FOLDER_ID', folder.getId());
  return folder;
}

function personnelEmail_() {
  const v = PropertiesService.getScriptProperties().getProperty('PERSONNEL_EMAIL');
  return String(v || PERSONNEL_EMAIL_DEFAULT || '').trim();
}

/** 舊版分頁補上新增的標題欄（只補空白的標題格）。 */
function ensureHeader_(sh, headers) {
  headers.forEach(function (h, i) {
    const c = sh.getRange(1, i + 1);
    if (String(c.getValue()).trim() === '') c.setValue(h);
  });
}

// ---------- 選單 ----------
/** 建立缺少的分頁；名單與行事曆只在空白時填入預設值，不覆蓋已編輯的內容。 */
function setupSheets_() {
  const roster = sheet_(SHEET.ROSTER, HEADERS.ROSTER);
  if (String(roster.getRange(1, 5).getValue()).trim() === '') roster.getRange(1, 5).setValue(HEADERS.ROSTER[4]); // v1.2 新增「帳號」欄
  if (roster.getLastRow() <= 1) {
    roster.getRange(2, 1, DEFAULT_ROSTER.length, 5)
      .setValues(DEFAULT_ROSTER.map(function (r) { return r.concat(['V', '']); }));
  }
  const cal = sheet_(SHEET.CALENDAR, HEADERS.CALENDAR);
  if (cal.getLastRow() <= 1) {
    cal.getRange(2, 1, DEFAULT_CALENDAR.length, 1).setNumberFormat('@');
    cal.getRange(2, 1, DEFAULT_CALENDAR.length, 4).setValues(DEFAULT_CALENDAR);
  }
  const rec = sheet_(SHEET.RECORDS, HEADERS.RECORDS);
  ensureHeader_(rec, HEADERS.RECORDS);
  ensureHeader_(sheet_(SHEET.REPORTS, HEADERS.REPORTS), HEADERS.REPORTS);
  rec.getRange('A:A').setNumberFormat('@');
  sheet_(SHEET.REPORTS, HEADERS.REPORTS);
  sheet_(SHEET.PRINT);
  return { roster: roster.getLastRow() - 1, calendar: cal.getLastRow() - 1 };
}

function menuSetup() {
  const r = setupSheets_();
  SpreadsheetApp.getUi().alert('已建立分頁。\n人員名單 ' + r.roster + ' 人、行事曆 ' + r.calendar + ' 天。\n請到「行事曆」補上春節等其他假日與補班日。');
}

/**
 * 把 DEFAULT_CALENDAR 合併進「行事曆」分頁：刪除舊版範本列（備註為「範本」），
 * 補上缺少的日期；已存在的日期（含自己加的校內假日、補班）不動。
 */
function syncCalendar_() {
  const cal = sheet_(SHEET.CALENDAR, HEADERS.CALENDAR);
  let removed = 0;
  for (let r = cal.getLastRow(); r >= 2; r--) {
    if (String(cal.getRange(r, 4).getValue()).trim() === '範本') { cal.deleteRow(r); removed++; }
  }
  const have = readCalendar_();
  const add = DEFAULT_CALENDAR.filter(function (row) { return !have[row[0]]; });
  if (add.length) {
    const start = cal.getLastRow() + 1;
    cal.getRange(start, 1, add.length, 1).setNumberFormat('@');
    cal.getRange(start, 1, add.length, 4).setValues(add);
  }
  const n = cal.getLastRow() - 1;
  if (n > 1) cal.getRange(2, 1, n, 4).sort(1);
  return { removed: removed, added: add.length, total: n };
}

function menuSyncCalendar() {
  const r = syncCalendar_();
  SpreadsheetApp.getUi().alert('行事曆已更新（' + CALENDAR_SOURCE + '）。\n刪除舊範本 ' + r.removed + ' 列、新增 ' + r.added + ' 天，共 ' + r.total + ' 天。\n已存在的日期沒有更動。');
}

function menuSetPersonnelEmail() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('人事主任 Email', '目前：' + (personnelEmail_() || '（未設定）') + '\n輸入新的 Email（留空則不寄信）：', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const v = res.getResponseText().trim();
  if (v && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v)) { ui.alert('Email 格式不正確：' + v); return; }
  PropertiesService.getScriptProperties().setProperty('PERSONNEL_EMAIL', v);
  ui.alert(v ? '已設定為 ' + v : '已清除，產生月表時不會寄信。');
}

function menuCheck() {
  const roster = readRoster_();
  const unknown = roster.filter(function (p) { return DEPARTMENTS.indexOf(p.dept) < 0; });
  const noAccount = roster.filter(function (p) { return !p.email; });
  const seen = {}; const dup = [];
  roster.forEach(function (p) { if (p.email) { if (seen[p.email]) dup.push(p.email); seen[p.email] = 1; } });
  SpreadsheetApp.getUi().alert(
    '版本 ' + APP_VERSION + '\n' +
    '名單 ' + roster.length + ' 人' + (unknown.length ? '（處室不在清單中：' + unknown.map(function (p) { return p.name; }).join('、') + '）' : '') + '\n' +
    '未填帳號：' + (noAccount.length ? noAccount.map(function (p) { return p.name; }).join('、') : '無') + '\n' +
    (dup.length ? '帳號重複：' + dup.join('、') + '\n' : '') +
    '可檢視全部：' + viewerEmails_().join('、') + '\n' +
    '管理者（可代理登記）：' + adminEmails_().join('、') + '\n' +
    '行事曆 ' + Object.keys(readCalendar_()).length + ' 天\n' +
    '人事主任 Email：' + (personnelEmail_() || '（未設定，不寄信）') + '\n' +
    '月表資料夾：' + reportFolder_().getUrl());
}
