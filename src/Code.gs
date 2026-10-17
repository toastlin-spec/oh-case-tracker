/**
 * ============================================================================
 *  職災案件追蹤與關懷及復工甘特圖 — Code.gs（Google Apps Script 後端）
 * ----------------------------------------------------------------------------
 *  使用者角色：職業護理師／職業安全衛生管理員／主管
 *  主要功能：
 *    1. 依角色過濾與遮蔽資料，轉為 Frappe Gantt 0.6.1 任務格式
 *    2. 甘特圖拖曳、面板編輯即時反寫試算表（LockService + 以 ID 定位 + 異動紀錄）
 *    3. 新增案件自動產生預設階段、護理師新增關懷紀錄
 *    4. 每週依角色寄送去識別化的執行進度 Email
 *
 *  建議以「容器繫結」方式建立：在試算表中選「擴充功能 → Apps Script」，
 *  再貼上本檔案、Index.html 與 appsscript.json。
 * ============================================================================
 */

/* ============================== 一、系統設定 ============================== */

const CONFIG = {
  /** 留空＝使用繫結的試算表；若為獨立專案，請填入試算表 ID */
  SPREADSHEET_ID: '',
  TZ: 'Asia/Taipei',
  APP_TITLE: '職災案件追蹤與關懷及復工甘特圖',
  /** Email 內的系統連結；留空則自動取用目前部署的網址 */
  WEBAPP_URL: '',
  /** 新增案件時「結案審核」的預設負責人；留空則取權限表中第一位主管 */
  DEFAULT_MANAGER_EMAIL: '',
  /** 這些網域的收件人不寄信（測試資料使用 example.com） */
  SKIP_EMAIL_DOMAINS: ['example.com'],
  MAIL_SENDER_NAME: '職災案件追蹤系統',
  /** 主管週報列出「逾期超過 N 天」的項目 */
  MANAGER_OVERDUE_DAYS: 7,
  LOCK_TIMEOUT_MS: 10000,
  /** 單次批次更新上限（拖曳連動多個階段時使用） */
  MAX_BATCH: 50,
  /** 這兩個階段完成時，會自動回填案件主檔的復工日期／結案日期 */
  RETURN_PHASE_NAME: '適性配工/復工',
  CLOSE_PHASE_NAME: '結案審核',
};

const SHEETS = {
  CASES: '案件主檔',
  PHASES: '階段時程表',
  CARE: '關懷紀錄',
  USERS: '權限設定',
  NOTIFY_SETTINGS: '通知設定',
  NOTIFY_LOG: '通知紀錄',
  AUDIT: '異動紀錄',
};

/* 欄位名稱常數（欄位比對時會忽略空白，欄位順序可自由調整） */
const C = {
  ID: '案件編號', NAME: '罹災者姓名', EMP: '員工編號', DEPT: '部門/站點',
  DATE: '事故日期', TYPE: '災害類型', PART: '傷害部位', SEVERITY: '嚴重程度',
  REPORT8H: '是否須 8 小時內通報', NURSE: '負責護理師 Email', OSH: '負責管理員 Email',
  STATUS: '案件狀態', RETURN: '復工日期', CLOSED: '結案日期',
};
const P = {
  ID: '階段ID', CASE: '案件編號', NAME: '階段名稱', CAT: '階段類別', ROLE: '負責角色',
  OWNER: '負責人 Email', START: '計畫開始', END: '計畫結束', ACTUAL: '實際完成日',
  PROGRESS: '完成率', DEPS: '前置階段ID', NOTE: '備註',
};
const R = { ID: '紀錄ID', CASE: '案件編號', DATE: '日期', METHOD: '方式', SUMMARY: '內容摘要', BY: '紀錄人' };
const U = { EMAIL: 'Email', NAME: '姓名', ROLE: '角色' };
const NS = { WEEKDAY: '寄送星期', TIME: '寄送時間', SEND_EMPTY: '無待辦是否寄送', CC: '副本收件人', ENABLED: '是否啟用' };
const NL = { TIME: '寄送時間', TO: '收件人', ROLE: '角色', COUNT: '項目數', RESULT: '結果' };
const A = { TIME: '時間', BY: '操作者', PHASE: '階段ID', FIELD: '欄位', OLD: '舊值', NEW: '新值' };

const HEADERS = {
  [SHEETS.CASES]: Object.values(C),
  [SHEETS.PHASES]: Object.values(P),
  [SHEETS.CARE]: Object.values(R),
  [SHEETS.USERS]: Object.values(U),
  [SHEETS.NOTIFY_SETTINGS]: Object.values(NS),
  [SHEETS.NOTIFY_LOG]: Object.values(NL),
  [SHEETS.AUDIT]: Object.values(A),
};

const ROLES = { NURSE: '職業護理師', OSH: '職業安全衛生管理員', MANAGER: '主管' };

/** 階段類別 → 前端 CSS class（甘特圖上色用） */
const CATEGORY_CLASS = {
  '通報': 'cat-report', '調查': 'cat-investigate', '醫療': 'cat-medical', '關懷': 'cat-care',
  '復工': 'cat-return', '改善': 'cat-improve', '審核': 'cat-review',
};
const CATEGORIES = Object.keys(CATEGORY_CLASS);

/** 各角色可編輯的階段類別（後端權限的唯一依據） */
const ROLE_EDIT_CATEGORIES = {
  [ROLES.NURSE]: ['醫療', '關懷', '復工'],
  [ROLES.OSH]: ['通報', '調查', '改善'],
  [ROLES.MANAGER]: ['審核'],
};
const ROLE_CAN_CREATE = [ROLES.NURSE, ROLES.OSH];

/** 健康資訊：僅職業護理師可見 */
const HEALTH_CASE_FIELDS = [C.PART, C.SEVERITY];
const HEALTH_NOTE_CATEGORIES = ['醫療', '關懷', '復工'];

const CASE_STATUS = ['進行中', '復工追蹤中', '暫停', '已結案'];
const STATUS_CLOSED = '已結案';
const CARE_METHODS = ['電訪', '面訪', '視訊'];
const INJURY_TYPES = ['跌倒', '滾落', '墜落', '被夾/被捲', '切/割/擦傷', '物體飛落', '衝撞', '被撞', '交通事故', '感電', '與高溫接觸', '其他'];

/**
 * 預設階段範本：start / end 為相對「事故日期」的天數（end 為含當日的結束日）
 * deps 以 key 表示前置階段，產生案件時會轉為實際階段ID。
 */
const PHASE_TEMPLATE = [
  { key: 'report',      name: '事故通報',           category: '通報', role: ROLES.OSH,     start: 0,  end: 0,  deps: [] },
  { key: 'investigate', name: '事故調查與原因分析', category: '調查', role: ROLES.OSH,     start: 0,  end: 6,  deps: ['report'] },
  { key: 'medical',     name: '就醫/醫療期',        category: '醫療', role: ROLES.NURSE,   start: 0,  end: 13, deps: ['report'] },
  { key: 'care',        name: '關懷訪視',           category: '關懷', role: ROLES.NURSE,   start: 1,  end: 27, deps: ['report'] },
  { key: 'assess',      name: '復工評估',           category: '復工', role: ROLES.NURSE,   start: 14, end: 20, deps: ['medical'] },
  { key: 'return',      name: '適性配工/復工',      category: '復工', role: ROLES.NURSE,   start: 21, end: 27, deps: ['assess'] },
  { key: 'followup',    name: '復工後追蹤',         category: '復工', role: ROLES.NURSE,   start: 28, end: 57, deps: ['return'] },
  { key: 'improve',     name: '改善措施完成',       category: '改善', role: ROLES.OSH,     start: 7,  end: 29, deps: ['investigate'] },
  { key: 'close',       name: '結案審核',           category: '審核', role: ROLES.MANAGER, start: 58, end: 64, deps: ['followup', 'improve'] },
];

/* ============================== 二、Web App 入口 ============================== */

function doGet(e) {
  const params = (e && e.parameter) || {};
  const user = getCurrentUser_();
  if (!user.authorized) return renderNoAccess_(user.email);

  const t = HtmlService.createTemplateFromFile('Index');
  t.bootJson = safeJson_({
    dept: String(params.dept || ''),
    status: String(params.status || ''),
    appTitle: CONFIG.APP_TITLE,
  });
  return t.evaluate()
    .setTitle(CONFIG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // 允許嵌入 Google Sites
}

function renderNoAccess_(email) {
  const who = email
    ? `目前登入帳號 <b>${escapeHtml_(email)}</b> 未列於「權限設定」工作表。`
    : '系統無法辨識您的登入帳號（可能未登入，或使用組織網域以外的帳號）。';
  const html = `<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8">
    <style>body{font-family:"Noto Sans TC",system-ui,sans-serif;background:#f8fafc;color:#334155;display:flex;
    align-items:center;justify-content:center;min-height:100vh;margin:0}
    .box{background:#fff;border:1px solid #e2e8f0;border-radius:16px;padding:32px 36px;max-width:440px;
    box-shadow:0 10px 30px rgba(15,23,42,.06)}h1{font-size:20px;margin:0 0 12px;color:#b45309}
    p{line-height:1.7;margin:6px 0}</style></head><body><div class="box">
    <h1>無存取權限</h1><p>${who}</p><p>如需使用「${escapeHtml_(CONFIG.APP_TITLE)}」，請洽系統管理者將您的 Email 與角色加入權限設定。</p>
    </div></body></html>`;
  return HtmlService.createHtmlOutput(html).setTitle('無存取權限')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================== 三、使用者與權限 ============================== */

/** 前端呼叫：取得目前使用者資訊 */
function getCurrentUser() {
  const u = requireUser_();
  return userPublic_(u);
}

function getCurrentUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) return { email: '', authorized: false };
  const users = getUsersMap_();
  const u = users[email];
  if (!u || !ROLE_EDIT_CATEGORIES[u.role]) return { email, authorized: false };
  return Object.assign({ authorized: true }, u);
}

function requireUser_() {
  const u = getCurrentUser_();
  if (!u.authorized) throw new Error('無存取權限：您的帳號未列於權限設定。');
  return u;
}

function userPublic_(u) {
  return {
    email: u.email,
    name: u.name,
    role: u.role,
    canCreate: ROLE_CAN_CREATE.indexOf(u.role) >= 0,
    canSeeHealth: u.role === ROLES.NURSE,
    canAddCare: u.role === ROLES.NURSE,
    editableCategories: ROLE_EDIT_CATEGORIES[u.role] || [],
    deidForced: u.role === ROLES.MANAGER,
  };
}

/** Email（小寫）→ { email, name, role } */
function getUsersMap_() {
  const t = readTable_(SHEETS.USERS);
  const map = {};
  t.rows.forEach(r => {
    const email = str_(r[U.EMAIL]).toLowerCase();
    if (!email) return;
    map[email] = { email, name: str_(r[U.NAME]) || email.split('@')[0], role: str_(r[U.ROLE]) };
  });
  return map;
}

function canEditCategory_(user, category) {
  return (ROLE_EDIT_CATEGORIES[user.role] || []).indexOf(category) >= 0;
}

/* ============================== 四、前端 API：讀取 ============================== */

/**
 * 取得甘特圖資料
 * @param {{dept?:string,status?:string,owner?:string,overdueOnly?:boolean,deid?:boolean}} filters
 */
function getCases(filters) {
  const user = requireUser_();
  filters = filters || {};
  const deid = user.role === ROLES.MANAGER ? true : filters.deid !== false;
  const ctx = buildContext_(user, deid);

  const cases = readTable_(SHEETS.CASES).rows.filter(c => str_(c[C.ID]));
  const phases = readTable_(SHEETS.PHASES).rows.filter(p => str_(p[P.ID]));

  // 篩選選項（以全部案件產生）
  const depts = uniqSorted_(cases.map(c => str_(c[C.DEPT])));
  const statuses = uniq_(CASE_STATUS.concat(cases.map(c => str_(c[C.STATUS]))));

  // 部門／狀態篩選 → 摘要指標與甘特圖共用此範圍
  const dept = str_(filters.dept);
  const status = str_(filters.status);
  const scoped = cases.filter(c =>
    (!dept || str_(c[C.DEPT]) === dept) && (!status || str_(c[C.STATUS]) === status));
  const caseMap = {};
  scoped.forEach(c => { caseMap[str_(c[C.ID])] = c; });

  const views = phases
    .filter(p => caseMap[str_(p[P.CASE])])
    .map(p => buildPhaseView_(p, caseMap[str_(p[P.CASE])], ctx));

  const summary = buildSummary_(scoped, views, ctx);

  // 負責人與逾期篩選（僅影響甘特圖列）
  const owner = str_(filters.owner).toLowerCase();
  let rows = views.filter(v => (!owner || v.ownerEmail === owner) && (!filters.overdueOnly || v.overdueDays > 0));

  // 排序：未結案在前、已結案在後 → 案件編號 → 計畫開始 → 試算表列序
  const closedRank = v => (v.caseStatus === STATUS_CLOSED ? 1 : 0);
  rows.sort((a, b) =>
    closedRank(a) - closedRank(b) || a.caseId.localeCompare(b.caseId) ||
    (a.start || '9999').localeCompare(b.start || '9999') || a._row - b._row);

  const unscheduled = rows.filter(v => !v.start && !v.end).length;
  rows = rows.filter(v => v.start || v.end);
  const visibleIds = {};
  rows.forEach(v => { visibleIds[v.id] = true; });

  const tasks = rows.map(v => toGanttTask_(v, visibleIds));

  const owners = Object.keys(ctx.users).map(k => ctx.users[k])
    .filter(u => ROLE_EDIT_CATEGORIES[u.role])
    .map(u => ({ email: u.email, name: u.name, role: u.role }));

  return {
    user: userPublic_(user),
    deid,
    tasks,
    summary,
    caseCount: uniq_(rows.map(v => v.caseId)).length,
    unscheduled,
    options: {
      depts, statuses, owners,
      categories: CATEGORIES,
      injuryTypes: INJURY_TYPES,
      careMethods: CARE_METHODS,
      nurses: owners.filter(o => o.role === ROLES.NURSE),
      oshs: owners.filter(o => o.role === ROLES.OSH),
    },
    today: ctx.todayStr,
    generatedAt: Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd HH:mm'),
  };
}

/** 取得單一案件明細（含所有階段與關懷紀錄，依角色遮蔽） */
function getCaseDetail(caseId, deid) {
  const user = requireUser_();
  const effDeid = user.role === ROLES.MANAGER ? true : deid !== false;
  const ctx = buildContext_(user, effDeid);
  const id = str_(caseId);

  const c = readTable_(SHEETS.CASES).rows.find(r => str_(r[C.ID]) === id);
  if (!c) throw new Error(`找不到案件「${id}」，資料可能已被刪除，請重新整理。`);

  const phases = readTable_(SHEETS.PHASES).rows
    .filter(p => str_(p[P.CASE]) === id && str_(p[P.ID]))
    .map(p => buildPhaseView_(p, c, ctx))
    .sort((a, b) => (a.start || '9999').localeCompare(b.start || '9999') || a._row - b._row)
    .map(stripPrivate_);

  const care = readTable_(SHEETS.CARE).rows
    .filter(r => str_(r[R.CASE]) === id)
    .map(r => ({
      id: str_(r[R.ID]),
      date: fmt_(toDate_(r[R.DATE])),
      method: str_(r[R.METHOD]),
      summary: ctx.canSeeHealth ? str_(r[R.SUMMARY]) : null,
      by: str_(r[R.BY]),
    }))
    .sort((a, b) => b.date.localeCompare(a.date));

  return {
    case: buildCaseView_(c, ctx),
    phases,
    careRecords: care,
    healthMasked: !ctx.canSeeHealth,
    canAddCare: user.role === ROLES.NURSE,
    deid: effDeid,
  };
}

/* ============================== 五、前端 API：寫入 ============================== */

/**
 * 更新單一階段（甘特圖拖曳、Drawer 編輯）
 * 參數傳 null 表示「不變更」；actualDate 傳空字串表示清除實際完成日。
 */
function updatePhase(phaseId, newStart, newEnd, progress, note, actualDate) {
  return updatePhasesBatch([{ phaseId, start: newStart, end: newEnd, progress, note, actualDate }]);
}

/**
 * 批次更新階段（前端會把短時間內的多筆拖曳變更合併送出）。
 * 全部通過權限與資料檢查才寫入，任何一筆失敗則整批不寫入。
 */
function updatePhasesBatch(changes) {
  const user = requireUser_();
  if (!Array.isArray(changes) || !changes.length) throw new Error('沒有要更新的資料。');
  if (changes.length > CONFIG.MAX_BATCH) throw new Error(`單次最多更新 ${CONFIG.MAX_BATCH} 個階段。`);

  return withLock_(() => {
    const t = readTable_(SHEETS.PHASES);
    const ci = name => t.col[normKey_(name)];
    const index = {};
    for (let r = 1; r < t.values.length; r++) {
      const id = str_(t.values[r][ci(P.ID)]);
      if (id) index[id] = r;
    }
    const today = today_();
    const denied = [];
    const plans = [];

    // 1) 驗證全部變更
    changes.forEach(ch => {
      const pid = str_(ch && ch.phaseId);
      const r = index[pid];
      if (r === undefined) throw new Error(`找不到階段「${pid}」，資料可能已被刪除，請重新整理。`);
      const row = t.values[r].slice();
      const cat = str_(row[ci(P.CAT)]);
      const name = str_(row[ci(P.NAME)]);
      if (!canEditCategory_(user, cat)) { denied.push(`${name}（${cat}）`); return; }

      const old = {
        start: toDate_(row[ci(P.START)]), end: toDate_(row[ci(P.END)]),
        actual: toDate_(row[ci(P.ACTUAL)]), progress: parseProgress_(row[ci(P.PROGRESS)]),
        note: str_(row[ci(P.NOTE)]),
      };
      const next = Object.assign({}, old);

      if (isProvided_(ch.start)) next.start = requireDate_(ch.start, '計畫開始');
      if (isProvided_(ch.end)) next.end = requireDate_(ch.end, '計畫結束');
      if (next.start && next.end && next.end < next.start) throw new Error(`「${name}」的計畫結束日不可早於開始日。`);
      if (isProvided_(ch.progress)) {
        const n = Number(ch.progress);
        if (!isFinite(n)) throw new Error(`「${name}」的完成率格式錯誤。`);
        next.progress = Math.max(0, Math.min(100, Math.round(n)));
      }
      if (ch.note !== null && ch.note !== undefined) {
        const s = String(ch.note);
        if (s.length > 1000) throw new Error(`「${name}」的備註超過 1000 字。`);
        next.note = s.trim();
      }
      const actualGiven = ch.actualDate !== null && ch.actualDate !== undefined;
      if (actualGiven) next.actual = ch.actualDate === '' ? null : requireDate_(ch.actualDate, '實際完成日');

      // 完成率與實際完成日連動規則：
      //  填了實際完成日 → 完成率 100；完成率改為 100 且無實際完成日 → 帶入今天；
      //  完成率改為未滿 100（且未同時指定實際完成日）→ 清除實際完成日
      const progressGiven = isProvided_(ch.progress);
      if (actualGiven && next.actual) next.progress = 100;
      else if (progressGiven && next.progress >= 100 && !next.actual) next.actual = today;
      else if (progressGiven && next.progress < 100 && !actualGiven) next.actual = null;

      plans.push({ r, row, pid, name, cat, caseId: str_(row[ci(P.CASE)]), old, next });
    });

    if (denied.length) {
      throw new Error(`您的角色（${user.role}）無權編輯以下階段：${denied.join('、')}。` +
        (changes.length > 1 ? '本次批次更新已全部取消。' : ''));
    }

    // 2) 比對舊值、組成寫入資料
    const now = new Date();
    const audits = [];
    const fieldMap = [
      ['start', P.START, 'date'], ['end', P.END, 'date'], ['actual', P.ACTUAL, 'date'],
      ['progress', P.PROGRESS, 'num'], ['note', P.NOTE, 'text'],
    ];
    const written = [];
    plans.forEach(pl => {
      let changed = false;
      fieldMap.forEach(([k, header, type]) => {
        const ov = displayVal_(pl.old[k], type);
        const nv = displayVal_(pl.next[k], type);
        if (ov === nv) return;
        changed = true;
        pl.row[ci(header)] = type === 'date' ? (pl.next[k] || '') : pl.next[k];
        const masked = header === P.NOTE && HEALTH_NOTE_CATEGORIES.indexOf(pl.cat) >= 0;
        audits.push(auditRow_(now, user, pl.pid, header, masked ? '（健康資訊不記錄）' : ov, masked ? '（已修改）' : nv));
      });
      if (changed) {
        t.sheet.getRange(pl.r + 1, 1, 1, pl.row.length).setValues([pl.row]);
        written.push(pl);
      }
    });

    // 3) 連動案件主檔（復工日期、結案日期、案件狀態）
    const caseAudits = syncCaseFromPhases_(written, user, now);
    appendAudits_(audits.concat(caseAudits));

    return {
      ok: true,
      updated: written.length,
      fields: audits.length,
      caseUpdates: caseAudits.length,
      message: written.length ? `已更新 ${written.length} 個階段` : '資料未變更',
    };
  });
}

/** 新增關懷紀錄（僅限職業護理師） */
function addCareRecord(caseId, record) {
  const user = requireUser_();
  if (user.role !== ROLES.NURSE) throw new Error('僅職業護理師可新增關懷紀錄。');
  record = record || {};
  const id = str_(caseId);
  const method = str_(record.method);
  const summary = str_(record.summary);
  const date = isProvided_(record.date) ? requireDate_(record.date, '日期') : today_();
  if (CARE_METHODS.indexOf(method) < 0) throw new Error(`方式須為：${CARE_METHODS.join('／')}`);
  if (!summary) throw new Error('請填寫內容摘要。');
  if (summary.length > 2000) throw new Error('內容摘要超過 2000 字。');

  return withLock_(() => {
    const exists = readTable_(SHEETS.CASES).rows.some(r => str_(r[C.ID]) === id);
    if (!exists) throw new Error(`找不到案件「${id}」。`);
    const t = readTable_(SHEETS.CARE);
    const recId = nextSeqId_(t.rows.map(r => str_(r[R.ID])), `${id}-R`, 2);
    appendObjects_(t, [{
      [R.ID]: recId, [R.CASE]: id, [R.DATE]: date, [R.METHOD]: method,
      [R.SUMMARY]: summary, [R.BY]: user.name,
    }]);
    appendAudits_([auditRow_(new Date(), user, id, '關懷紀錄', '', `新增 ${recId}`)]);
    return { ok: true, id: recId, message: '已新增關懷紀錄' };
  });
}

/** 新增案件並依範本自動產生階段（職業護理師、職安管理員） */
function createCase(caseData) {
  const user = requireUser_();
  if (ROLE_CAN_CREATE.indexOf(user.role) < 0) throw new Error('您的角色無權新增案件。');
  return withLock_(() => {
    const users = getUsersMap_();
    const caseT = readTable_(SHEETS.CASES);
    const phaseT = readTable_(SHEETS.PHASES);
    const built = buildNewCase_(caseData || {}, user, users, caseT.rows.map(r => str_(r[C.ID])));
    appendObjects_(caseT, [built.caseObj]);
    appendObjects_(phaseT, built.phaseObjs);
    appendAudits_([auditRow_(new Date(), user, built.caseId, '案件', '', `新增案件（${built.phaseObjs.length} 個階段）`)]);
    return { ok: true, caseId: built.caseId, message: `已建立案件 ${built.caseId}` };
  });
}

/* ============================== 六、資料轉換 ============================== */

function buildContext_(user, deid) {
  const today = today_();
  const week = weekRange_(today);
  return {
    user,
    deid,
    canSeeHealth: user.role === ROLES.NURSE,
    users: getUsersMap_(),
    today,
    todayStr: fmt_(today),
    weekStart: week.start,
    weekEnd: week.end,
  };
}

function buildPhaseView_(p, c, ctx) {
  const start = toDate_(p[P.START]);
  const end = toDate_(p[P.END]);
  const actual = toDate_(p[P.ACTUAL]);
  const progress = parseProgress_(p[P.PROGRESS]);
  const category = str_(p[P.CAT]);
  const caseClosed = str_(c[C.STATUS]) === STATUS_CLOSED;
  const done = progress >= 100 || !!actual;
  const overdueDays = (!done && !caseClosed && end && end < ctx.today) ? dayDiff_(ctx.today, end) : 0;
  const dueThisWeek = !done && !caseClosed && !!end && end >= ctx.weekStart && end <= ctx.weekEnd;
  const ownerEmail = str_(p[P.OWNER]).toLowerCase();
  const owner = ctx.users[ownerEmail];
  const healthNote = HEALTH_NOTE_CATEGORIES.indexOf(category) >= 0 && !ctx.canSeeHealth;
  const rawName = str_(c[C.NAME]);

  return {
    _row: p._row,
    id: str_(p[P.ID]),
    caseId: str_(p[P.CASE]),
    caseStatus: str_(c[C.STATUS]),
    dept: str_(c[C.DEPT]),
    personName: ctx.deid ? maskName_(rawName) : rawName,
    personMasked: maskName_(rawName),
    phaseName: str_(p[P.NAME]),
    category,
    role: str_(p[P.ROLE]),
    ownerEmail,
    ownerName: owner ? owner.name : (ownerEmail ? ownerEmail.split('@')[0] : '未指派'),
    start: fmt_(start),
    end: fmt_(end),
    actual: fmt_(actual),
    progress,
    done,
    overdueDays,
    dueThisWeek,
    deps: str_(p[P.DEPS]).split(/[,，、\s]+/).map(s => s.trim()).filter(Boolean),
    note: healthNote ? null : str_(p[P.NOTE]),
    noteMasked: healthNote,
    canEdit: canEditCategory_(ctx.user, category),
  };
}

function stripPrivate_(v) {
  const o = Object.assign({}, v);
  delete o._row;
  return o;
}

function toGanttTask_(v, visibleIds) {
  let start = v.start || v.end;
  let end = v.end || v.start;
  if (end < start) end = start;
  const cls = [CATEGORY_CLASS[v.category] || 'cat-other'];
  if (v.overdueDays > 0) cls.push('is-overdue');
  if (v.done) cls.push('is-done');
  if (!v.canEdit) cls.push('is-readonly');
  if (v.caseStatus === STATUS_CLOSED) cls.push('is-closed');
  const meta = stripPrivate_(v);
  delete meta.note; // 備註不放在甘特圖資料中，於 Drawer 另行讀取
  return {
    id: v.id,
    name: `${v.caseId} ${v.personName}｜${v.phaseName}`,
    start,
    end,
    progress: v.progress,
    dependencies: v.deps.filter(d => visibleIds[d]),
    custom_class: cls.join(' '),
    meta,
  };
}

function buildCaseView_(c, ctx) {
  const name = str_(c[C.NAME]);
  const accident = toDate_(c[C.DATE]);
  const ret = toDate_(c[C.RETURN]);
  const nurse = str_(c[C.NURSE]).toLowerCase();
  const osh = str_(c[C.OSH]).toLowerCase();
  const nameOf = e => (ctx.users[e] ? ctx.users[e].name : (e ? e.split('@')[0] : '未指派'));
  return {
    id: str_(c[C.ID]),
    name: ctx.deid ? maskName_(name) : name,
    empNo: ctx.deid ? (str_(c[C.EMP]) ? '●●●●' : '') : str_(c[C.EMP]),
    dept: str_(c[C.DEPT]),
    accidentDate: fmt_(accident),
    injuryType: str_(c[C.TYPE]),
    injuryPart: ctx.canSeeHealth ? str_(c[C.PART]) : null,
    severity: ctx.canSeeHealth ? str_(c[C.SEVERITY]) : null,
    report8h: str_(c[C.REPORT8H]),
    nurseEmail: nurse, nurseName: nameOf(nurse),
    oshEmail: osh, oshName: nameOf(osh),
    status: str_(c[C.STATUS]),
    returnDate: fmt_(ret),
    closedDate: fmt_(toDate_(c[C.CLOSED])),
    returnDays: accident && ret ? dayDiff_(ret, accident) : null,
  };
}

function buildSummary_(cases, views, ctx) {
  const active = cases.filter(c => str_(c[C.STATUS]) !== STATUS_CLOSED).length;
  const overdue = views.filter(v => v.overdueDays > 0).length;
  const due = views.filter(v => v.dueThisWeek).length;
  const returnDays = cases
    .map(c => { const a = toDate_(c[C.DATE]); const r = toDate_(c[C.RETURN]); return a && r ? dayDiff_(r, a) : null; })
    .filter(n => n !== null && n >= 0);
  const avg = returnDays.length ? Math.round(returnDays.reduce((s, n) => s + n, 0) / returnDays.length * 10) / 10 : null;
  const month = ctx.todayStr.slice(0, 7);
  const closedThisMonth = cases.filter(c => fmt_(toDate_(c[C.CLOSED])).slice(0, 7) === month).length;
  return {
    activeCases: active,
    overduePhases: overdue,
    dueThisWeek: due,
    avgReturnDays: avg,
    avgReturnSample: returnDays.length,
    closedThisMonth,
  };
}

/** 依完成的「適性配工/復工」「結案審核」階段回填案件主檔 */
function syncCaseFromPhases_(written, user, now) {
  const relevant = written.filter(pl =>
    pl.name === CONFIG.RETURN_PHASE_NAME || pl.name === CONFIG.CLOSE_PHASE_NAME || pl.cat === '審核');
  if (!relevant.length) return [];
  const t = readTable_(SHEETS.CASES);
  const ci = name => t.col[normKey_(name)];
  const audits = [];
  const dirty = {};

  relevant.forEach(pl => {
    const r = t.values.findIndex((row, i) => i > 0 && str_(row[ci(C.ID)]) === pl.caseId);
    if (r < 0) return;
    const row = t.values[r];
    const set = (header, value) => {
      const ov = displayVal_(header === C.STATUS ? str_(row[ci(header)]) : toDate_(row[ci(header)]), header === C.STATUS ? 'text' : 'date');
      const nv = displayVal_(value, header === C.STATUS ? 'text' : 'date');
      if (ov === nv) return;
      row[ci(header)] = value || '';
      dirty[r] = true;
      audits.push(auditRow_(now, user, pl.pid, `案件主檔/${header}`, ov, nv));
    };
    const status = str_(row[ci(C.STATUS)]);

    if (pl.name === CONFIG.RETURN_PHASE_NAME) {
      if (pl.next.actual && !toDate_(row[ci(C.RETURN)])) {
        set(C.RETURN, pl.next.actual);
        if (status === '進行中') set(C.STATUS, '復工追蹤中');
      }
    } else { // 結案審核
      if (pl.next.actual) {
        set(C.CLOSED, pl.next.actual);
        set(C.STATUS, STATUS_CLOSED);
      } else if (status === STATUS_CLOSED) {
        set(C.CLOSED, null);
        set(C.STATUS, toDate_(row[ci(C.RETURN)]) ? '復工追蹤中' : '進行中');
      }
    }
  });

  Object.keys(dirty).forEach(r => {
    const i = Number(r);
    t.sheet.getRange(i + 1, 1, 1, t.values[i].length).setValues([t.values[i]]);
  });
  return audits;
}

/** 依範本組出新案件與其階段（不寫入，供 createCase 與 seedDemoData 共用） */
function buildNewCase_(d, user, users, existingIds) {
  const name = str_(d.name);
  const dept = str_(d.dept);
  if (!name) throw new Error('請填寫罹災者姓名。');
  if (!dept) throw new Error('請填寫部門/站點。');
  const accident = requireDate_(d.accidentDate, '事故日期');
  if (accident > addDays_(today_(), 1)) throw new Error('事故日期不可晚於今天。');

  const list = Object.keys(users).map(k => users[k]);
  const pick = (given, role) => {
    const g = str_(given).toLowerCase();
    if (g) {
      if (!users[g] || users[g].role !== role) throw new Error(`${g} 不是權限表中的${role}。`);
      return g;
    }
    if (user && user.role === role) return user.email;
    const first = list.find(u => u.role === role);
    return first ? first.email : '';
  };
  const nurseEmail = pick(d.nurseEmail, ROLES.NURSE);
  const oshEmail = pick(d.oshEmail, ROLES.OSH);
  const mgr = str_(CONFIG.DEFAULT_MANAGER_EMAIL).toLowerCase() ||
    ((list.find(u => u.role === ROLES.MANAGER) || {}).email || '');

  const year = Utilities.formatDate(accident, CONFIG.TZ, 'yyyy');
  const caseId = nextSeqId_(existingIds, `OC-${year}-`, 3);
  const canHealth = !user || user.role === ROLES.NURSE;

  const caseObj = {
    [C.ID]: caseId, [C.NAME]: name, [C.EMP]: str_(d.empNo), [C.DEPT]: dept, [C.DATE]: accident,
    [C.TYPE]: str_(d.injuryType),
    [C.PART]: canHealth ? str_(d.injuryPart) : '',
    [C.SEVERITY]: canHealth ? str_(d.severity) : '',
    [C.REPORT8H]: str_(d.report8h) === '是' ? '是' : '否',
    [C.NURSE]: nurseEmail, [C.OSH]: oshEmail, [C.STATUS]: '進行中', [C.RETURN]: '', [C.CLOSED]: '',
  };

  const idOf = {};
  PHASE_TEMPLATE.forEach((tp, i) => { idOf[tp.key] = `${caseId}-P${String(i + 1).padStart(2, '0')}`; });
  const ownerByRole = { [ROLES.NURSE]: nurseEmail, [ROLES.OSH]: oshEmail, [ROLES.MANAGER]: mgr };
  const phaseObjs = PHASE_TEMPLATE.map(tp => ({
    _key: tp.key,
    [P.ID]: idOf[tp.key], [P.CASE]: caseId, [P.NAME]: tp.name, [P.CAT]: tp.category, [P.ROLE]: tp.role,
    [P.OWNER]: ownerByRole[tp.role] || '',
    [P.START]: addDays_(accident, tp.start), [P.END]: addDays_(accident, tp.end),
    [P.ACTUAL]: '', [P.PROGRESS]: 0, [P.DEPS]: tp.deps.map(k => idOf[k]).join(','), [P.NOTE]: '',
  }));
  return { caseId, caseObj, phaseObjs };
}

/* ============================== 七、每週自動 Email ============================== */

/** 由時間觸發器每週執行：依角色寄送去識別化的執行進度 */
function sendWeeklyDigest() {
  const settings = getNotifySettings_();
  if (!settings.enabled) {
    appendNotifyLog_([[new Date(), '-', '-', 0, '通知設定未啟用，略過']]);
    return '通知設定未啟用，未寄送。';
  }
  const mails = buildDigestMails_();
  const sendable = mails.filter(m => m.count > 0 || settings.sendEmpty);
  const need = sendable.length * (1 + settings.cc.length);
  const quota = MailApp.getRemainingDailyQuota();
  const logs = [];
  const now = new Date();

  if (quota < need) {
    logs.push([now, '-', '-', 0, `今日寄信配額不足（剩餘 ${quota}，需要 ${need}），全部未寄送`]);
    appendNotifyLog_(logs);
    throw new Error(`今日寄信配額不足（剩餘 ${quota}，需要 ${need}）。`);
  }

  mails.forEach(m => {
    if (m.count === 0 && !settings.sendEmpty) {
      logs.push([now, m.to, m.role, 0, '無待辦，依設定略過']);
      return;
    }
    try {
      const opt = { to: m.to, subject: m.subject, htmlBody: m.html, name: CONFIG.MAIL_SENDER_NAME };
      const cc = settings.cc.filter(e => e !== m.to);
      if (cc.length) opt.cc = cc.join(',');
      MailApp.sendEmail(opt);
      logs.push([now, m.to, m.role, m.count, '已寄送']);
    } catch (err) {
      logs.push([now, m.to, m.role, m.count, `失敗：${err.message}`]);
    }
  });
  appendNotifyLog_(logs);
  return `週報處理完成：寄出 ${logs.filter(l => l[4] === '已寄送').length} 封，詳見「通知紀錄」。`;
}

/** 將各角色的週報內容全部寄給自己預覽（不寄給其他人、不寫通知紀錄） */
function sendDigestPreviewToMe() {
  const me = Session.getEffectiveUser().getEmail();
  const mails = buildDigestMails_({ includeSkipped: true });
  if (!mails.length) return '權限設定中沒有可產生週報的人員。';
  // 每個角色只預覽一封，避免灌爆信箱
  const seen = {};
  const picked = mails.filter(m => (seen[m.role] ? false : (seen[m.role] = true)));
  picked.forEach(m => MailApp.sendEmail({
    to: me, subject: `【預覽：${m.toName}】${m.subject}`, htmlBody: m.html, name: CONFIG.MAIL_SENDER_NAME,
  }));
  return `已寄出 ${picked.length} 封預覽信到 ${me}（每個角色一封）。`;
}

/** 建立／重建每週觸發器（依「通知設定」的寄送星期與時間） */
function setupWeeklyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendWeeklyDigest')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const s = getNotifySettings_();
  if (!s.enabled) return '「通知設定」未啟用，已移除既有排程。';
  ScriptApp.newTrigger('sendWeeklyDigest')
    .timeBased()
    .onWeekDay(s.weekDay)
    .atHour(s.hour)
    .nearMinute(s.minute)
    .inTimezone(CONFIG.TZ)
    .create();
  return `已設定每週${s.weekDayLabel} ${pad2_(s.hour)}:${pad2_(s.minute)}（台北時間，前後約 15 分鐘）自動寄送週報。`;
}

function buildDigestMails_(opts) {
  opts = opts || {};
  const users = getUsersMap_();
  const today = today_();
  const week = weekRange_(today);
  const last7 = addDays_(today, -7);
  const cases = readTable_(SHEETS.CASES).rows.filter(c => str_(c[C.ID]));
  const caseMap = {};
  cases.forEach(c => { caseMap[str_(c[C.ID])] = c; });
  const mgrUser = { role: ROLES.MANAGER, email: '' };
  const ctx = { user: mgrUser, deid: true, canSeeHealth: false, users, today, todayStr: fmt_(today), weekStart: week.start, weekEnd: week.end };
  const views = readTable_(SHEETS.PHASES).rows
    .filter(p => str_(p[P.ID]) && caseMap[str_(p[P.CASE])])
    .map(p => buildPhaseView_(p, caseMap[str_(p[P.CASE])], ctx));
  const openViews = views.filter(v => v.caseStatus !== STATUS_CLOSED && !v.done);
  const summary = buildSummary_(cases, views, ctx);
  const range = `${fmtCn_(week.start)}～${fmtCn_(week.end)}`;
  const url = getWebAppUrl_();
  const skip = CONFIG.SKIP_EMAIL_DOMAINS.map(d => '@' + d.toLowerCase());

  const mails = [];
  Object.keys(users).forEach(email => {
    const u = users[email];
    if (!ROLE_EDIT_CATEGORIES[u.role] || !isEmail_(email)) return;
    if (!opts.includeSkipped && skip.some(d => email.endsWith(d))) return;

    let sections = [];
    if (u.role === ROLES.NURSE) {
      const mine = openViews.filter(v => {
        const c = caseMap[v.caseId];
        return HEALTH_NOTE_CATEGORIES.indexOf(v.category) >= 0 &&
          (v.ownerEmail === email || str_(c[C.NURSE]).toLowerCase() === email);
      });
      sections = [
        { title: '逾期項目', rows: mine.filter(v => v.overdueDays > 0), danger: true },
        { title: '本週待辦（關懷、復工評估與追蹤）', rows: mine.filter(v => v.overdueDays === 0 && v.start && v.start <= fmt_(week.end)) },
      ];
    } else if (u.role === ROLES.OSH) {
      sections = [
        { title: '逾期階段（全部案件）', rows: openViews.filter(v => v.overdueDays > 0), danger: true },
        { title: '本週到期項目', rows: openViews.filter(v => v.dueThisWeek && v.overdueDays === 0) },
        { title: '未完成改善措施', rows: openViews.filter(v => v.category === '改善') },
      ];
    } else if (u.role === ROLES.MANAGER) {
      const closed = cases.filter(c => {
        const d = toDate_(c[C.CLOSED]);
        return d && d >= last7 && d <= today;
      });
      sections = [
        { title: `逾期超過 ${CONFIG.MANAGER_OVERDUE_DAYS} 天的項目`, rows: openViews.filter(v => v.overdueDays > CONFIG.MANAGER_OVERDUE_DAYS), danger: true },
        { title: '近 7 天結案清單', closedCases: closed.map(c => buildCaseView_(c, ctx)) },
      ];
    }
    const count = sections.reduce((s, sec) => s + (sec.rows ? sec.rows.length : sec.closedCases.length), 0);
    const overdueCount = (sections[0].rows || []).length;
    mails.push({
      to: email,
      toName: u.name,
      role: u.role,
      count,
      subject: `【職災追蹤週報】${u.role}｜${range}｜${count ? `逾期 ${overdueCount} 項・共 ${count} 項` : '本週無待辦'}`,
      html: renderDigestHtml_(u, sections, u.role === ROLES.MANAGER ? summary : null, range, url, count),
    });
  });
  return mails;
}

function renderDigestHtml_(u, sections, summary, range, url, count) {
  const th = 'padding:8px 10px;background:#fffbeb;color:#92400e;font-size:12px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap';
  const td = 'padding:8px 10px;font-size:13px;color:#334155;border-bottom:1px solid #f1f5f9';
  const phaseTable = (rows, danger) => {
    if (!rows.length) return '<p style="margin:6px 0 0;color:#64748b;font-size:13px">無</p>';
    const body = rows.map(v => {
      const od = v.overdueDays > 0;
      const bg = od ? 'background:#fef2f2;' : '';
      return `<tr style="${bg}"><td style="${td}">${escapeHtml_(v.caseId)}</td><td style="${td}">${escapeHtml_(v.dept)}</td>
        <td style="${td}">${escapeHtml_(v.personMasked)}</td><td style="${td}">${escapeHtml_(v.phaseName)}</td>
        <td style="${td}">${escapeHtml_(v.ownerName)}</td><td style="${td};white-space:nowrap">${escapeHtml_(v.end)}</td>
        <td style="${td};${od ? 'color:#dc2626;font-weight:700' : ''}">${od ? v.overdueDays + ' 天' : '—'}</td>
        <td style="${td}">${v.progress}%</td></tr>`;
    }).join('');
    return `<table style="width:100%;border-collapse:collapse;margin-top:6px;border:1px solid ${danger ? '#fecaca' : '#f1f5f9'}">
      <tr><th style="${th}">案件編號</th><th style="${th}">部門/站點</th><th style="${th}">罹災者</th><th style="${th}">階段</th>
      <th style="${th}">負責人</th><th style="${th}">計畫結束</th><th style="${th}">逾期</th><th style="${th}">完成率</th></tr>${body}</table>`;
  };
  const closedTable = list => {
    if (!list.length) return '<p style="margin:6px 0 0;color:#64748b;font-size:13px">無</p>';
    const body = list.map(c => `<tr><td style="${td}">${escapeHtml_(c.id)}</td><td style="${td}">${escapeHtml_(c.dept)}</td>
      <td style="${td}">${escapeHtml_(c.name)}</td><td style="${td}">${escapeHtml_(c.accidentDate)}</td>
      <td style="${td}">${escapeHtml_(c.closedDate)}</td><td style="${td}">${c.returnDays === null ? '—' : c.returnDays + ' 天'}</td></tr>`).join('');
    return `<table style="width:100%;border-collapse:collapse;margin-top:6px;border:1px solid #f1f5f9">
      <tr><th style="${th}">案件編號</th><th style="${th}">部門/站點</th><th style="${th}">罹災者</th><th style="${th}">事故日期</th>
      <th style="${th}">結案日期</th><th style="${th}">復工天數</th></tr>${body}</table>`;
  };
  const kpi = summary ? (() => {
    const cell = (label, val, color) => `<td style="padding:12px;border:1px solid #f1f5f9;text-align:center;width:20%">
      <div style="font-size:12px;color:#64748b">${label}</div><div style="font-size:22px;font-weight:700;color:${color || '#0f172a'}">${val}</div></td>`;
    return `<table style="width:100%;border-collapse:collapse;margin:4px 0 18px"><tr>
      ${cell('進行中案件', summary.activeCases + ' 件')}
      ${cell('逾期階段', summary.overduePhases + ' 項', summary.overduePhases ? '#dc2626' : null)}
      ${cell('本週到期', summary.dueThisWeek + ' 項', '#c2410c')}
      ${cell('平均復工天數', summary.avgReturnDays === null ? '—' : summary.avgReturnDays + ' 天')}
      ${cell('本月結案', summary.closedThisMonth + ' 件')}</tr></table>`;
  })() : '';
  const secHtml = sections.map(s => `<h3 style="margin:18px 0 4px;font-size:15px;color:${s.danger ? '#b91c1c' : '#0f172a'}">
      ${escapeHtml_(s.title)}（${s.rows ? s.rows.length : s.closedCases.length}）</h3>
      ${s.rows ? phaseTable(s.rows, s.danger) : closedTable(s.closedCases)}`).join('');
  const empty = count === 0
    ? '<p style="padding:14px 16px;background:#f0fdf4;color:#166534;border-radius:10px;font-size:14px">本週無待辦或逾期項目。</p>' : '';
  const btn = url ? `<p style="margin:24px 0 8px"><a href="${escapeHtml_(url)}" style="display:inline-block;background:#f59e0b;color:#fff;
      text-decoration:none;padding:10px 18px;border-radius:8px;font-weight:700">開啟甘特圖</a></p>` : '';

  return `<div style="font-family:'Noto Sans TC','Microsoft JhengHei',Arial,sans-serif;max-width:860px;margin:0 auto;color:#334155">
    <div style="background:linear-gradient(90deg,#f59e0b,#f97316);color:#fff;padding:18px 22px;border-radius:12px 12px 0 0">
      <div style="font-size:12px;opacity:.9">${escapeHtml_(CONFIG.APP_TITLE)}</div>
      <div style="font-size:19px;font-weight:700;margin-top:4px">每週執行進度通知</div>
      <div style="font-size:13px;margin-top:4px">統計區間：${escapeHtml_(range)}</div></div>
    <div style="border:1px solid #e2e8f0;border-top:none;padding:18px 22px;border-radius:0 0 12px 12px">
      <p style="margin:0 0 12px;font-size:14px">${escapeHtml_(u.name)}（${escapeHtml_(u.role)}）您好，以下為本週需留意的項目：</p>
      ${kpi}${empty}${count ? secHtml : (summary ? secHtml : '')}${btn}
      <p style="margin-top:22px;font-size:12px;color:#94a3b8;line-height:1.7">本信件內容已去識別化，不含診斷、傷病細節等健康資訊；詳細內容請登入系統查看。<br>
      此信件由系統自動寄送，請勿直接回覆。</p></div></div>`;
}

function getNotifySettings_() {
  const t = readTable_(SHEETS.NOTIFY_SETTINGS);
  const r = t.rows[0] || {};
  const wd = parseWeekday_(r[NS.WEEKDAY]);
  const tm = parseTime_(r[NS.TIME]);
  return {
    weekDay: wd.weekDay,
    weekDayLabel: wd.label,
    hour: tm.hour,
    minute: tm.minute,
    sendEmpty: parseYes_(r[NS.SEND_EMPTY], false),
    cc: str_(r[NS.CC]).split(/[,;，；\s]+/).map(s => s.trim().toLowerCase()).filter(isEmail_),
    enabled: parseYes_(r[NS.ENABLED], true),
  };
}

function getWebAppUrl_() {
  if (CONFIG.WEBAPP_URL) return CONFIG.WEBAPP_URL;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function appendNotifyLog_(rows) {
  if (!rows.length) return;
  const t = readTable_(SHEETS.NOTIFY_LOG);
  appendObjects_(t, rows.map(r => ({ [NL.TIME]: r[0], [NL.TO]: r[1], [NL.ROLE]: r[2], [NL.COUNT]: r[3], [NL.RESULT]: r[4] })));
}

/* ============================== 八、試算表選單與初始化 ============================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('職災甘特圖')
    .addItem('① 初始化／檢查工作表', 'menuSetupSheets')
    .addItem('② 產生測試資料', 'menuSeedDemoData')
    .addItem('③ 套用每週通知排程', 'menuSetupWeeklyTrigger')
    .addSeparator()
    .addItem('寄送週報預覽給我', 'menuSendPreview')
    .addItem('立即寄送正式週報', 'menuSendDigestNow')
    .addToUi();
}

function menuSetupSheets() { menuRun_(setupSheets); }
function menuSeedDemoData() { menuRun_(seedDemoData); }
function menuSetupWeeklyTrigger() { menuRun_(setupWeeklyTrigger); }
function menuSendPreview() { menuRun_(sendDigestPreviewToMe); }
function menuSendDigestNow() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('確認寄送', '將依「權限設定」寄送正式週報給所有人員，確定要寄送嗎？', ui.ButtonSet.OK_CANCEL);
  if (ok === ui.Button.OK) menuRun_(sendWeeklyDigest);
}
function menuRun_(fn) {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('完成', String(fn() || '已完成'), ui.ButtonSet.OK); } catch (err) { ui.alert('發生錯誤', err.message, ui.ButtonSet.OK); }
}

/** 建立缺少的工作表與欄位（不會刪除或覆蓋既有資料），並設定格式與下拉選單 */
function setupSheets() {
  const ss = getSS_();
  ss.setSpreadsheetTimeZone(CONFIG.TZ);
  const created = [];
  const added = [];

  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); created.push(name); }
    const want = HEADERS[name];
    const lastCol = sh.getLastColumn();
    const have = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => normKey_(h)) : [];
    const missing = want.filter(h => have.indexOf(normKey_(h)) < 0);
    if (missing.length) {
      const startCol = have.filter(h => h).length ? lastCol + 1 : 1;
      sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
      if (have.filter(h => h).length) added.push(`${name}：${missing.join('、')}`);
    }
    const width = sh.getLastColumn();
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#fef3c7').setFontColor('#78350f');
    formatSheet_(sh, name);
  });

  // 通知設定預設值
  const ns = ss.getSheetByName(SHEETS.NOTIFY_SETTINGS);
  if (ns.getLastRow() < 2) {
    const t = readTable_(SHEETS.NOTIFY_SETTINGS);
    ns.getRange(2, t.col[normKey_(NS.TIME)] + 1).setNumberFormat('@');
    appendObjects_(t, [{ [NS.WEEKDAY]: '星期一', [NS.TIME]: '08:00', [NS.SEND_EMPTY]: '否', [NS.CC]: '', [NS.ENABLED]: '是' }]);
  }
  // 權限設定若為空，先加入目前操作者
  const us = ss.getSheetByName(SHEETS.USERS);
  if (us.getLastRow() < 2) {
    const me = Session.getEffectiveUser().getEmail();
    appendObjects_(readTable_(SHEETS.USERS), [{ [U.EMAIL]: me, [U.NAME]: me.split('@')[0], [U.ROLE]: ROLES.OSH }]);
  }

  const msgs = ['工作表檢查完成。'];
  if (created.length) msgs.push(`新建：${created.join('、')}`);
  if (added.length) msgs.push(`補上欄位：${added.join('；')}`);
  msgs.push('請確認「權限設定」中的 Email、姓名與角色。');
  return msgs.join('\n');
}

function formatSheet_(sh, name) {
  const t = readTable_(name);
  const rows = Math.max(sh.getMaxRows() - 1, 1);
  const colRange = header => sh.getRange(2, t.col[normKey_(header)] + 1, rows, 1);
  const list = (header, items, allowOther) => colRange(header).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(items, true).setAllowInvalid(!!allowOther).build());
  const dateCols = {
    [SHEETS.CASES]: [C.DATE, C.RETURN, C.CLOSED],
    [SHEETS.PHASES]: [P.START, P.END, P.ACTUAL],
    [SHEETS.CARE]: [R.DATE],
    [SHEETS.NOTIFY_LOG]: [],
    [SHEETS.AUDIT]: [],
  };
  (dateCols[name] || []).forEach(h => colRange(h).setNumberFormat('yyyy-mm-dd'));

  if (name === SHEETS.CASES) {
    list(C.STATUS, CASE_STATUS);
    list(C.REPORT8H, ['是', '否']);
    list(C.TYPE, INJURY_TYPES, true); // 允許輸入清單以外的災害類型（僅提示）
  } else if (name === SHEETS.PHASES) {
    list(P.CAT, CATEGORIES);
    list(P.ROLE, Object.values(ROLES));
    colRange(P.PROGRESS).setNumberFormat('0');
  } else if (name === SHEETS.CARE) {
    list(R.METHOD, CARE_METHODS);
  } else if (name === SHEETS.USERS) {
    list(U.ROLE, Object.values(ROLES));
  } else if (name === SHEETS.NOTIFY_SETTINGS) {
    list(NS.WEEKDAY, ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日']);
    list(NS.SEND_EMPTY, ['是', '否']);
    list(NS.ENABLED, ['是', '否']);
  } else if (name === SHEETS.NOTIFY_LOG) {
    colRange(NL.TIME).setNumberFormat('yyyy-mm-dd hh:mm');
  } else if (name === SHEETS.AUDIT) {
    colRange(A.TIME).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
}

/**
 * 產生測試資料（僅在「案件主檔」沒有資料時執行，不會覆蓋正式資料）
 * 測試人員使用 example.com 網域，週報不會寄給他們。
 */
function seedDemoData() {
  setupSheets();
  const caseT = readTable_(SHEETS.CASES);
  if (caseT.rows.length) throw new Error('「案件主檔」已有資料，為避免混入正式資料，已停止產生測試資料。');

  return withLock_(() => {
    const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    const userT = readTable_(SHEETS.USERS);
    const existing = userT.rows.map(r => str_(r[U.EMAIL]).toLowerCase());
    const demoUsers = [
      { email: 'nurse.demo@example.com', name: '陳護理師', role: ROLES.NURSE },
      { email: 'osh.demo@example.com', name: '吳管理員', role: ROLES.OSH },
      { email: 'manager.demo@example.com', name: '李經理', role: ROLES.MANAGER },
    ].filter(u => existing.indexOf(u.email) < 0);
    if (me && existing.indexOf(me) < 0) demoUsers.unshift({ email: me, name: me.split('@')[0], role: ROLES.OSH });
    appendObjects_(userT, demoUsers.map(u => ({ [U.EMAIL]: u.email, [U.NAME]: u.name, [U.ROLE]: u.role })));

    const users = getUsersMap_();
    const T = today_();
    const D = n => addDays_(T, n);
    const demos = [
      { name: '王小明', empNo: 'E10231', dept: '台中文心站', ago: 70, injuryType: '跌倒', injuryPart: '右腳踝', severity: '中度', report8h: '否',
        done: ['report', 'investigate', 'medical', 'care', 'assess', 'return', 'followup', 'improve', 'close'], closeOn: -3 },
      { name: '陳美玲', empNo: 'E20877', dept: '運輸部-台中車隊', ago: 35, injuryType: '被夾/被捲', injuryPart: '左手食指', severity: '重度', report8h: '是',
        done: ['report', 'investigate', 'medical', 'care', 'assess', 'return'], partial: { followup: 25, improve: 60 } },
      { name: '林志豪', empNo: 'E10566', dept: '彰化中山站', ago: 16, injuryType: '切/割/擦傷', injuryPart: '右手掌', severity: '輕度', report8h: '否',
        done: ['report', 'investigate', 'medical'], partial: { care: 50, assess: 30, improve: 20 } },
      { name: '張家瑋', empNo: 'E30112', dept: '運輸部-台中車隊', ago: 3, injuryType: '交通事故', injuryPart: '頸部', severity: '中度', report8h: '是',
        done: ['report'], partial: { investigate: 40, medical: 20, care: 10 } },
      { name: '黃淑芬', empNo: 'E40021', dept: '總公司行政部', ago: 25, injuryType: '跌倒', injuryPart: '腰部', severity: '輕度', report8h: '否',
        done: ['report', 'medical'], partial: { investigate: 70, care: 40, assess: 50 } },
    ];
    const nurse = 'nurse.demo@example.com';
    const caseObjs = [];
    const phaseObjs = [];
    const careObjs = [];
    const ids = [];

    demos.forEach(d => {
      const built = buildNewCase_({
        name: d.name, empNo: d.empNo, dept: d.dept, accidentDate: fmt_(D(-d.ago)), injuryType: d.injuryType,
        injuryPart: d.injuryPart, severity: d.severity, report8h: d.report8h, nurseEmail: nurse,
        oshEmail: me && users[me] && users[me].role === ROLES.OSH ? me : 'osh.demo@example.com',
      }, null, users, ids);
      ids.push(built.caseId);
      built.phaseObjs.forEach(p => {
        if (d.done.indexOf(p._key) >= 0) {
          p[P.PROGRESS] = 100;
          p[P.ACTUAL] = p._key === 'close' && d.closeOn !== undefined ? D(d.closeOn) : p[P.END];
          if (p._key === 'close' && d.closeOn !== undefined) { p[P.START] = D(d.closeOn - 4); p[P.END] = D(d.closeOn); }
        } else if (d.partial && d.partial[p._key] !== undefined) {
          p[P.PROGRESS] = d.partial[p._key];
        }
        if (p._key === 'return' && d.done.indexOf('return') >= 0) built.caseObj[C.RETURN] = p[P.ACTUAL];
        if (p._key === 'close' && d.done.indexOf('close') >= 0) built.caseObj[C.CLOSED] = p[P.ACTUAL];
      });
      if (built.caseObj[C.CLOSED]) built.caseObj[C.STATUS] = STATUS_CLOSED;
      else if (built.caseObj[C.RETURN]) built.caseObj[C.STATUS] = '復工追蹤中';
      caseObjs.push(built.caseObj);
      phaseObjs.push.apply(phaseObjs, built.phaseObjs);

      const visits = Math.min(3, Math.floor(d.ago / 6));
      for (let i = 0; i < visits; i++) {
        careObjs.push({
          [R.ID]: `${built.caseId}-R${pad2_(i + 1)}`, [R.CASE]: built.caseId, [R.DATE]: D(-d.ago + 2 + i * 6),
          [R.METHOD]: CARE_METHODS[i % 3], [R.SUMMARY]: `（測試資料）第 ${i + 1} 次關懷：傷口與疼痛狀況、休養情形與復工意願。`,
          [R.BY]: '陳護理師',
        });
      }
    });

    appendObjects_(readTable_(SHEETS.CASES), caseObjs);
    appendObjects_(readTable_(SHEETS.PHASES), phaseObjs);
    appendObjects_(readTable_(SHEETS.CARE), careObjs);
    return `已建立 ${caseObjs.length} 件測試案件、${phaseObjs.length} 個階段、${careObjs.length} 筆關懷紀錄。\n` +
      '測試人員使用 example.com 網域，不會收到週報。要切換檢視角色，請修改「權限設定」中您自己的角色。';
  });
}

/* ============================== 九、共用工具 ============================== */

function getSS_() {
  return CONFIG.SPREADSHEET_ID ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function normKey_(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ''); }
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function pad2_(n) { return String(n).padStart(2, '0'); }
function uniq_(arr) { return arr.filter((v, i) => v && arr.indexOf(v) === i); }
function uniqSorted_(arr) { return uniq_(arr).sort((a, b) => a.localeCompare(b, 'zh-Hant')); }
function isProvided_(v) { return v !== null && v !== undefined && v !== ''; }
function isEmail_(s) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(s || '')); }

/** 整表一次讀取，欄位以名稱定位（忽略空白） */
function readTable_(name) {
  const sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error(`找不到工作表「${name}」，請先在試算表選單執行「職災甘特圖 → 初始化／檢查工作表」。`);
  const values = sh.getLastRow() ? sh.getDataRange().getValues() : [[]];
  const headers = (values[0] || []).map(h => str_(h));
  const col = {};
  headers.forEach((h, i) => { if (h && col[normKey_(h)] === undefined) col[normKey_(h)] = i; });
  const want = HEADERS[name] || [];
  const missing = want.filter(h => col[normKey_(h)] === undefined);
  if (missing.length) throw new Error(`工作表「${name}」缺少欄位：${missing.join('、')}。請執行「初始化／檢查工作表」。`);
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (row.every(v => v === '' || v === null)) continue;
    const obj = { _row: r + 1 };
    want.forEach(h => { obj[h] = row[col[normKey_(h)]]; });
    rows.push(obj);
  }
  return { sheet: sh, headers, col, values, rows };
}

/** 以欄位名稱組成整列後批次寫入 */
function appendObjects_(t, objs) {
  if (!objs.length) return;
  const width = Math.max(t.headers.length, 1);
  const data = objs.map(o => {
    const row = new Array(width).fill('');
    Object.keys(o).forEach(k => {
      const i = t.col[normKey_(k)];
      if (i !== undefined) row[i] = o[k] === null || o[k] === undefined ? '' : o[k];
    });
    return row;
  });
  const start = t.sheet.getLastRow() + 1;
  t.sheet.getRange(start, 1, data.length, width).setValues(data);
}

function auditRow_(time, user, phaseId, field, oldV, newV) {
  return { [A.TIME]: time, [A.BY]: `${user.name}（${user.email}）`, [A.PHASE]: phaseId, [A.FIELD]: field, [A.OLD]: oldV, [A.NEW]: newV };
}
function appendAudits_(rows) {
  if (rows.length) appendObjects_(readTable_(SHEETS.AUDIT), rows);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) throw new Error('系統忙碌中（其他人正在更新資料），請稍後再試。');
  try { return fn(); } finally { lock.releaseLock(); }
}

/** 產生流水號：prefix + 補零序號（以既有最大值 +1） */
function nextSeqId_(ids, prefix, digits) {
  let max = 0;
  ids.forEach(id => {
    if (id && id.indexOf(prefix) === 0) {
      const n = parseInt(id.slice(prefix.length), 10);
      if (!isNaN(n) && n > max) max = n;
    }
  });
  return prefix + String(max + 1).padStart(digits, '0');
}

/* ---------- 日期：一律以 Asia/Taipei 的「日期」處理，回傳前端為 yyyy-MM-dd 字串 ---------- */

function fmt_(d) { return d ? Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd') : ''; }
function fmtCn_(d) {
  const w = ['日', '一', '二', '三', '四', '五', '六'][Number(Utilities.formatDate(d, CONFIG.TZ, 'u')) % 7];
  return `${Utilities.formatDate(d, CONFIG.TZ, 'yyyy/MM/dd')}（${w}）`;
}

/** 'yyyy-MM-dd' 或 'yyyy/M/d'（可帶時間）→ 台北時區當日 00:00 的 Date */
function parseDateStr_(s) {
  const m = String(s).trim().match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (!m) return null;
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  const dt = new Date(y, mo - 1, d); // appsscript.json timeZone = Asia/Taipei
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
  return dt;
}

/** 儲存格值 → 當日 00:00 的 Date（空白回傳 null） */
function toDate_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? null : parseDateStr_(fmt_(v));
  }
  return parseDateStr_(v);
}

function requireDate_(v, label) {
  const d = toDate_(v);
  if (!d) throw new Error(`${label}格式錯誤（應為 yyyy-MM-dd）：${v}`);
  return d;
}

function today_() { return parseDateStr_(Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd')); }
function addDays_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function dayDiff_(a, b) { return Math.round((a.getTime() - b.getTime()) / 86400000); }

/** 本週（週一～週日） */
function weekRange_(d) {
  const dow = Number(Utilities.formatDate(d, CONFIG.TZ, 'u')); // 1=週一 … 7=週日
  const start = addDays_(d, 1 - dow);
  return { start, end: addDays_(start, 6) };
}

function parseProgress_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  let n = typeof v === 'number' ? v : parseFloat(String(v).replace('%', ''));
  if (!isFinite(n)) return 0;
  if (typeof v === 'number' && n > 0 && n < 1) n = n * 100; // 百分比格式儲存格
  return Math.max(0, Math.min(100, Math.round(n)));
}

function displayVal_(v, type) {
  if (type === 'date') return v ? fmt_(v) : '';
  if (type === 'num') return v === null || v === undefined ? '' : String(v);
  return str_(v);
}

function parseYes_(v, dflt) {
  if (v === true || v === false) return v;
  const s = str_(v).toUpperCase();
  if (!s) return dflt;
  return ['是', 'Y', 'YES', 'TRUE', '1', '啟用', 'V'].indexOf(s) >= 0;
}

function parseWeekday_(v) {
  const labels = ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日'];
  const days = [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY, ScriptApp.WeekDay.WEDNESDAY,
    ScriptApp.WeekDay.THURSDAY, ScriptApp.WeekDay.FRIDAY, ScriptApp.WeekDay.SATURDAY, ScriptApp.WeekDay.SUNDAY];
  const s = str_(v).toUpperCase();
  const keys = [['一', 'MON', '1'], ['二', 'TUE', '2'], ['三', 'WED', '3'], ['四', 'THU', '4'], ['五', 'FRI', '5'], ['六', 'SAT', '6'], ['日', '天', 'SUN', '7', '0']];
  let i = keys.findIndex(ks => ks.some(k => s === k || s.endsWith(k) || s.indexOf(k) === 0 && k.length > 1));
  if (i < 0) i = 0;
  return { weekDay: days[i], label: labels[i] };
}

function parseTime_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return { hour: Number(Utilities.formatDate(v, CONFIG.TZ, 'H')), minute: Number(Utilities.formatDate(v, CONFIG.TZ, 'm')) };
  }
  const m = str_(v).match(/^(\d{1,2})(?::(\d{1,2}))?/);
  if (!m) return { hour: 8, minute: 0 };
  return { hour: Math.min(23, Number(m[1])), minute: Math.min(59, Number(m[2] || 0)) };
}

/* ---------- 去識別化與安全輸出 ---------- */

/** 王小明 → 王○明；王明 → 王○；歐陽小明 → 歐○○明 */
function maskName_(name) {
  const chars = Array.from(str_(name));
  if (chars.length <= 1) return chars.join('');
  if (chars.length === 2) return chars[0] + '○';
  return chars[0] + '○'.repeat(chars.length - 2) + chars[chars.length - 1];
}

function escapeHtml_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/** 安全地把 JSON 嵌入 <script>（避免 </script> 注入） */
function safeJson_(o) {
  return JSON.stringify(o)
    .replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
}
