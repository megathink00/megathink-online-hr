// ============================================================================
// Megathink Online HR — 前端（獨立版，靜態網站）
// ============================================================================
// 全部數據經 Apps Script 後端（window.MEGATHINK_CONFIG.APPS_SCRIPT_URL）攞，
// 唔可以直接讀 Drive。正式計數以後端為準；app/payroll.js 只做前端預覽。
//
// 安全守則（寫死喺呢度，唔可以繞過）：
//   - 登入憑證（Google 電郵＋App 用戶名／密碼）只存喺呢個分頁嘅記憶體
//     （session 物件），閂咗分頁就冇咗；唔寫入 localStorage／sessionStorage／cookie。
//   - 呢個檔案入面唔可以有任何密鑰、密碼、雜湊、老師個人資料
//     （身份證／銀行戶口／地址／出生日期）。
//   - 糧單畫面只可以顯示課程名／節數／時數／該科總額／總報酬；
//     每堂學費、手續費、淨學費、分成、身份證、MPF、銀行戶口
//     絕對唔可以出現喺糧單頁（HR 計數明細頁先可以睇，董事唔可以睇）。
//   - 角色隱藏喺前端做，後端亦會拒絕；前端唔可以漏。
//   - 後端未部署／未設定嗰陣，登入掣唔可以撳，唔可以假裝登入到。
// ============================================================================
'use strict';

/* global XLSX */

(function () {

// ---------------------------------------------------------------------------
// §0. 設定
// ---------------------------------------------------------------------------
var cfg = window.MEGATHINK_CONFIG || {};
var APPS_SCRIPT_URL = cfg.APPS_SCRIPT_URL || '';
var OAUTH_CLIENT_ID = cfg.OAUTH_CLIENT_ID || '';
var DRIVE_FOLDER_ID = cfg.DRIVE_FOLDER_ID || '1obVQeayqGcehZLrSW7-qnnztw_436esH';
var SCHOOL = cfg.SCHOOL || 'Think.Math Group Limited';
var SCHOOL_PHONE = cfg.SCHOOL_PHONE || '31089955';

// 未填真實值（仲係 PASTE_YOUR_...）或者 config.js 根本唔存在 → 未設定。
var CONFIGURED = APPS_SCRIPT_URL
  && APPS_SCRIPT_URL.indexOf('PASTE_YOUR') === -1
  && APPS_SCRIPT_URL.indexOf('script.google.com') !== -1;
var GIS_CONFIGURED = OAUTH_CLIENT_ID
  && OAUTH_CLIENT_ID.indexOf('PASTE_YOUR') === -1
  && OAUTH_CLIENT_ID.indexOf('.apps.googleusercontent.com') !== -1;

// 登入狀態（只存記憶體，唔持久化）。
var session = {
  googleEmail: '',
  username: '',
  displayName: '',
  role: '',           // 'HR' | 'director'
  password: ''        // 每次 API 呼叫都要帶；只存記憶體，登出即清。
};

// ---------------------------------------------------------------------------
// §1. 工具
// ---------------------------------------------------------------------------
function $(id) { return document.getElementById(id); }
function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
function fmt(n, dp) {
  if (n == null || isNaN(n)) return '—';
  return Number(n).toLocaleString('en-HK', {
    minimumFractionDigits: (dp == null ? 0 : dp),
    maximumFractionDigits: (dp == null ? 0 : dp)
  });
}
function money(n) { return '$' + fmt(n, 0); }
function money1(n) { return '$' + fmt(n, 1); }
function money2(n) { return '$' + fmt(n, 2); }
function todayMonth() {
  var d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}
function monthLabel(m) {
  if (!m) return '';
  var p = m.split('-');
  return p[0] + ' 年 ' + parseInt(p[1], 10) + ' 月';
}
function isValidMonth(s) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(s || ''); }
function setStatus(id, text) { var el = $(id); if (el) el.textContent = text; }
function download(filename, text, mime) {
  var blob = new Blob([text], { type: mime || 'text/plain;charset=utf-8' });
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
}
function toCsv(rows) {
  // rows: array of arrays；自動加 BOM，等 Excel 開到中文。
  var out = rows.map(function (r) {
    return r.map(function (c) {
      var s = String(c == null ? '' : c);
      return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\r\n');
  return '\ufeff' + out;
}
// 由後端回嘅月檔行攞小計（新檔用 subtotal1dp，舊檔用 subtotal1）。
function lineSubtotal(line) {
  if (line.subtotal1dp != null) return line.subtotal1dp;
  if (line.subtotal1 != null) return line.subtotal1;
  return null;
}

// ---------------------------------------------------------------------------
// §2. API 客戶端 — 唯一同後端溝通嘅地方
// ---------------------------------------------------------------------------
// 每個請求都係 POST JSON 去 APPS_SCRIPT_URL，body 入面有 action
// 加埋 googleEmail／username／password（兩重登入憑證）。
// 回應：{ok:true, ...} 或者 {ok:false, error, message}。
function api(action, extra) {
  if (!CONFIGURED) {
    return Promise.reject(new Error('後端未設定：請先完成部署，填好 config.js 嘅 APPS_SCRIPT_URL。'));
  }
  var body = {
    action: action,
    googleEmail: session.googleEmail,
    username: session.username,
    password: session.password
  };
  if (extra) {
    for (var k in extra) {
      if (Object.prototype.hasOwnProperty.call(extra, k)) body[k] = extra[k];
    }
  }
  return fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body)
  }).then(function (resp) {
    if (!resp.ok) throw new Error('後端 HTTP ' + resp.status + '，請稍後再試。');
    return resp.json();
  }).then(function (data) {
    if (!data || typeof data !== 'object') throw new Error('後端回應格式唔啱。');
    if (!data.ok) {
      var err = new Error(data.message || ('後端拒絕：' + (data.error || 'unknown')));
      err.code = data.error || 'backend-error';
      err.data = data;
      throw err;
    }
    return data;
  }).catch(function (e) {
    if (e && e.message && e.message.indexOf('Failed to fetch') !== -1) {
      throw new Error('連唔到後端：請檢查網絡／APPS_SCRIPT_URL 係咪啱，後端係咪部署好。');
    }
    throw e;
  });
}

// 唔使登入都可以攞嘅後端狀態（doGet）。
function backendStatus() {
  if (!CONFIGURED) return Promise.resolve({ status: 'not-configured' });
  return fetch(APPS_SCRIPT_URL, { method: 'GET' })
    .then(function (r) { return r.json(); })
    .catch(function () { return { status: 'unreachable' }; });
}

// ---------------------------------------------------------------------------
// §3. 登入 — 兩重把關
// ---------------------------------------------------------------------------
// 第一重：Google Identity Services (GIS)。攞到 ID token 之後，
// 喺瀏覽器解開 JWT 攞電郵（只係為咗話俾後端知邊個 Google 帳號；
// 真正把關係後端 allow-list ＋ Session 交叉檢查，唔係靠前端）。
var googleReady = false;

function decodeJwtEmail(token) {
  try {
    var parts = token.split('.');
    if (parts.length !== 3) return '';
    var payload = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    while (payload.length % 4) payload += '=';
    var obj = JSON.parse(atob(payload));
    return (obj.email || '').trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

function loadGis() {
  if (!GIS_CONFIGURED) return;
  if (window.google && window.google.accounts) { initGis(); return; }
  var s = document.createElement('script');
  s.src = 'https://accounts.google.com/gsi/client';
  s.async = true;
  s.defer = true;
  s.onload = initGis;
  s.onerror = function () {
    setStatus('google-status', '狀態：Google 登入載入失敗（網絡問題），請檢查網絡後重新整理。');
  };
  document.head.appendChild(s);
}

function initGis() {
  if (!window.google || !window.google.accounts) return;
  googleReady = true;
  try {
    window.google.accounts.id.initialize({
      client_id: OAUTH_CLIENT_ID,
      callback: onGoogleCredential,
      auto_select: false,
      cancel_on_tap_outside: true
    });
    window.google.accounts.id.renderButton($('google-btn'), {
      type: 'standard', theme: 'outline', size: 'large',
      text: 'signin_with', shape: 'rectangular', logo_alignment: 'left'
    });
    setStatus('google-status', '狀態：請撳「Sign in with Google」，揀 megathink00 分享咗俾佢嘅 Google 帳號。');
  } catch (e) {
    setStatus('google-status', '狀態：Google 登入初始化失敗：' + e.message);
  }
}

function onGoogleCredential(resp) {
  var email = decodeJwtEmail(resp && resp.credential ? resp.credential : '');
  if (!email) {
    setStatus('google-status', '狀態：Google 登入攞唔到電郵，請再試一次。');
    return;
  }
  session.googleEmail = email;
  $('google-email').textContent = email;
  $('google-email-line').hidden = false;
  setStatus('google-status', '狀態：Google 登入完成。請繼續第二重 App 登入。');
  $('username').disabled = false;
  $('password').disabled = false;
  $('app-signin').disabled = false;
  setStatus('app-status', '狀態：請輸入 App 用戶名＋密碼。');
  $('username').focus();
}

function googleSignOut() {
  session.googleEmail = '';
  $('google-email-line').hidden = true;
  setStatus('google-status', '狀態：已登出 Google。請重新用 Google 帳號登入。');
  $('username').disabled = true;
  $('password').disabled = true;
  $('app-signin').disabled = true;
  setStatus('app-status', '狀態：請先完成第一重 Google 登入。');
  if (window.google && window.google.accounts) {
    try { window.google.accounts.id.disableAutoSelect(); } catch (e) {}
  }
}

// 第二重：App 登入（用戶名＋密碼）→ 後端驗證加鹽雜湊，決定角色。
function appSignIn() {
  var username = $('username').value.trim();
  var password = $('password').value;
  if (!session.googleEmail) {
    setStatus('app-status', '請先完成第一重 Google 登入。');
    return;
  }
  if (!username || !password) {
    setStatus('app-status', '請輸入 App 用戶名同密碼。');
    return;
  }
  setStatus('app-status', '登入緊…');
  $('app-signin').disabled = true;
  // login action 本身都要過兩重檢查（Google 電郵 allow-list ＋ App 密碼）。
  fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({
      action: 'login',
      googleEmail: session.googleEmail,
      username: username,
      password: password
    })
  }).then(function (r) { return r.json(); })
    .then(function (data) {
      if (!data || !data.ok) {
        throw new Error((data && data.message) || '登入失敗。');
      }
      session.username = data.username;
      session.displayName = data.displayName || data.username;
      session.role = data.role; // 'HR' | 'director'
      session.password = password;
      $('password').value = '';
      enterApp();
    })
    .catch(function (e) {
      setStatus('app-status', '登入失敗：' + e.message);
      $('app-signin').disabled = false;
    });
}

function logout() {
  session.googleEmail = '';
  session.username = '';
  session.displayName = '';
  session.role = '';
  session.password = '';
  $('username').value = '';
  $('password').value = '';
  $('username').disabled = true;
  $('password').disabled = true;
  $('app-signin').disabled = true;
  $('google-email-line').hidden = true;
  setStatus('google-status', '狀態：未登入 Google。');
  setStatus('app-status', '狀態：請先完成第一重 Google 登入。');
  $('app-shell').hidden = true;
  $('view-login').hidden = false;
  if (window.google && window.google.accounts) {
    try { window.google.accounts.id.disableAutoSelect(); } catch (e) {}
  }
}

// ---------------------------------------------------------------------------
// §4. 選單同角色守則
// ---------------------------------------------------------------------------
// 董事只可以睇：每月總覽、糧單、年度薪金總表 & IR56M。
// HR 睇晒。前端按角色隱藏；後端亦會拒絕 HR 專用 action。
var NAV = [
  { id: 'month', label: '每月總覽', roles: ['HR', 'director'] },
  { id: 'payslips', label: '糧單', roles: ['HR', 'director'] },
  { id: 'cg', label: 'CG & DRAWING', roles: ['HR'] },
  { id: 'upload', label: '上傳上堂記錄', roles: ['HR'] },
  { id: 'annual', label: '年度薪金總表 & IR56M', roles: ['HR', 'director'] },
  { id: 'teachers', label: '全部老師資料', roles: ['HR'] },
  { id: 'contracts', label: '出合約', roles: ['HR'] },
  { id: 'courses', label: '其他課程', roles: ['HR'] },
  { id: 'settings', label: '設定', roles: ['HR'] }
];

var currentView = 'month';

function enterApp() {
  $('view-login').hidden = true;
  $('app-shell').hidden = false;
  $('user-line').textContent = session.displayName + '（' + session.username + '）';
  var badge = $('role-badge');
  badge.textContent = session.role === 'HR' ? 'HR' : '董事';
  badge.className = 'badge ' + (session.role === 'HR' ? 'hr' : 'director');
  renderNav();
  showView('month');
}

function renderNav() {
  var nav = $('main-nav');
  nav.innerHTML = '';
  NAV.forEach(function (item) {
    if (item.roles.indexOf(session.role) === -1) return; // 角色唔啱，唔顯示
    var b = document.createElement('button');
    b.type = 'button';
    b.className = 'nav-btn' + (currentView === item.id ? ' active' : '');
    b.textContent = item.label;
    b.addEventListener('click', function () { showView(item.id); });
    nav.appendChild(b);
  });
}

// 守衛：唔啱角色就唔渲染嗰頁（就算直接呼叫 showView 都一樣）。
function canView(viewId) {
  for (var i = 0; i < NAV.length; i++) {
    if (NAV[i].id === viewId) return NAV[i].roles.indexOf(session.role) !== -1;
  }
  return false;
}

function showView(viewId) {
  if (!canView(viewId)) {
    renderView('denied');
    return;
  }
  currentView = viewId;
  renderNav();
  renderView(viewId);
}

function viewEl(html) {
  var v = $('view');
  v.innerHTML = html;
  return v;
}
function viewError(msg) {
  return '<div class="alert error"><strong>出錯：</strong>' + esc(msg) + '</div>';
}
function viewLoading(text) {
  return '<p class="status">' + esc(text || '載入緊…') + '</p>';
}

// ---------------------------------------------------------------------------
// §5. 頁面路由
// ---------------------------------------------------------------------------
function renderView(viewId) {
  if (viewId === 'denied') {
    viewEl('<h2>冇權限</h2>' + viewError('呢頁只限 HR 使用。董事只可以睇每月總覽、糧單、年度薪金總表 & IR56M。'));
    return;
  }
  var fn = {
    month: renderMonth,
    payslips: renderPayslips,
    cg: renderCg,
    upload: renderUpload,
    annual: renderAnnual,
    teachers: renderTeachers,
    contracts: renderContracts,
    courses: renderCourses,
    settings: renderSettings
  }[viewId];
  if (fn) fn();
}

// 月份選擇器（預設今個月）。每次轉月份就重新攞數據。
function monthPickerHtml(current) {
  return '<label class="month-picker">月份 <input type="month" id="month-input" value="' +
    esc(current || todayMonth()) + '"></label> ' +
    '<button type="button" id="month-load" class="btn">載入</button> ' +
    '<span class="status" id="month-hint"></span>';
}

// ---------------------------------------------------------------------------
// §6. 每月總覽 — getMonth ＋ calcMonth ＋ lockMonth／unlockMonth
// ---------------------------------------------------------------------------
var monthCache = { month: '', data: null };

function renderMonth() {
  var v = viewEl(
    '<h2>每月總覽</h2>' +
    '<p class="note">每月開新月份，唔覆蓋舊月。支薪期：嗰個月 1 號至月尾；出糧日：下個月 7 號。</p>' +
    monthPickerHtml(monthCache.month || todayMonth()) +
    '<div id="month-body">' + viewLoading() + '</div>'
  );
  var loadBtn = $('month-load');
  function load() {
    var m = $('month-input').value;
    if (!isValidMonth(m)) { $('month-body').innerHTML = viewError('月份格式唔啱。'); return; }
    loadMonth(m);
  }
  loadBtn.addEventListener('click', load);
  $('month-input').addEventListener('change', load);
  load();
}

function loadMonth(month) {
  var body = $('month-body');
  if (!body) return;
  body.innerHTML = viewLoading('載入 ' + monthLabel(month) + '…');
  api('getMonth', { month: month }).then(function (data) {
    monthCache = { month: month, data: data };
    renderMonthBody(data);
  }).catch(function (e) {
    monthCache = { month: month, data: null };
    if (e.code === 'month-not-found') {
      body.innerHTML =
        '<div class="alert warn"><strong>' + esc(monthLabel(month)) + ' 未有課堂紀錄。</strong>' +
        '<p>請先去「上傳上堂記錄」上傳 TP 匯出／EnrollmentDetail_Report。</p></div>';
    } else {
      body.innerHTML = viewError(e.message);
    }
  });
}

function renderMonthBody(data) {
  var body = $('month-body');
  if (!body) return;
  var isHr = session.role === 'HR';
  var locked = !!data.locked;
  var html = '';
  html += '<div class="month-summary">';
  html += '<p><strong>' + esc(monthLabel(data.month)) + '</strong>　';
  html += locked
    ? '<span class="badge locked">已鎖定</span> <span class="status">已完成計糧，唔俾新增、改、刪課堂紀錄。要改請用「重開月份（解鎖）」，改動會留記錄。</span>'
    : '<span class="badge draft">草稿</span>';
  html += '</p>';
  html += '<p>支薪期：' + esc((data.payPeriod && data.payPeriod.start) || '') + ' 至 ' +
    esc((data.payPeriod && data.payPeriod.end) || '') + '　出糧日：' +
    esc((data.payPeriod && data.payPeriod.payDay) || '') + '</p>';
  html += '<p>全月總數：<strong>' + money(data.grandTotal) + '</strong>　有薪堂數：<strong>' +
    fmt(data.validLessons) + ' 堂</strong>　';
  html += data.threeWayOk
    ? '<span class="badge ok">核對通過</span>'
    : '<span class="badge bad">有紅燈（' + fmt(data.redCount) + '）</span>';
  if (data.yellowCount) html += '　<span class="badge warn">黃燈 ' + fmt(data.yellowCount) + ' 項</span>';
  html += '</p>';
  if (data.issues && data.issues.length) {
    html += '<ul class="issues">';
    data.issues.forEach(function (it) {
      html += '<li class="' + esc(it.level || 'yellow') + '">' + esc(it.message || '') +
        (it.tutorName ? '（' + esc(it.tutorName) + '）' : '') + '</li>';
    });
    html += '</ul>';
  }
  html += '</div>';

  // 每位老師總數（董事版得總數＋糧單安全行；HR 版有埋明細）。
  var tutors = data.tutors || [];
  html += '<table class="tbl"><thead><tr><th>老師</th><th>總報酬</th>' +
    (isHr ? '<th>數學累計</th><th>年度（網上）</th>' : '') +
    '<th></th></tr></thead><tbody>';
  tutors.forEach(function (t) {
    html += '<tr><td>' + esc(t.formalName) + '</td><td class="num">' + money(t.totalInt) + '</td>';
    if (isHr) {
      html += '<td class="num">' + fmt(t.mathsCount || 0) + ' 堂' +
        (t.mathsRate ? '（' + Math.round((t.mathsRate || 0) * 100) + '%）' : '') + '</td>';
      html += '<td class="num">' + money(t.annualAmount) + '</td>';
    }
    html += '<td><button type="button" class="linkbtn" data-payslip="' + esc(t.formalName) + '">睇糧單</button></td></tr>';
  });
  html += '</tbody></table>';
  if (data.zeroPayslipTutors && data.zeroPayslipTutors.length) {
    html += '<p class="note">$0 糧單老師（今個月冇堂，照出 $0 糧單）：' +
      data.zeroPayslipTutors.map(esc).join('、') + '</p>';
  }

  // HR 專用：計糧預覽／寫入、鎖定／解鎖、計數明細。
  if (isHr) {
    html += '<div class="actions"><h3>計糧</h3>' +
      '<button type="button" id="calc-preview" class="btn">計糧預覽（只列差異，唔寫入）</button> ' +
      '<button type="button" id="calc-apply" class="btn primary">重計並寫入</button> ' +
      (locked
        ? '<button type="button" id="month-unlock" class="btn danger">重開月份（解鎖）</button>'
        : '<button type="button" id="month-lock" class="btn">完成計糧（鎖定）</button>') +
      '<div id="calc-result" class="status"></div></div>';
    html += '<div class="actions"><h3>HR 計數明細（只限 HR，董事睇唔到）</h3>' +
      '<p class="note">呢度先可以睇每堂學費、手續費、淨學費、分成。呢啲資料絕對唔可以出現喺老師糧單。</p>' +
      '<button type="button" id="detail-toggle" class="btn">顯示／收起計數明細</button> ' +
      '<button type="button" id="detail-csv" class="btn">匯出 Excel（CSV）</button>' +
      '<div id="detail-body" hidden></div></div>';
  }

  body.innerHTML = html;
  body.querySelectorAll('[data-payslip]').forEach(function (b) {
    b.addEventListener('click', function () {
      showView('payslips');
      setTimeout(function () { loadPayslip(b.getAttribute('data-payslip')); }, 0);
    });
  });
  if (isHr) {
    $('calc-preview').addEventListener('click', function () { runCalc(data.month, true); });
    $('calc-apply').addEventListener('click', function () {
      if (!confirm('重計並寫入 ' + monthLabel(data.month) + '？寫入後年度表會按來源規則更新（12 月起自動入年度；11 月及之前要另外批先入年度）。')) return;
      runCalc(data.month, false);
    });
    var lockBtn = $('month-lock');
    if (lockBtn) lockBtn.addEventListener('click', function () {
      if (!confirm('完成計糧並鎖定 ' + monthLabel(data.month) + '？鎖定後唔俾新增、改、刪課堂紀錄。')) return;
      api('lockMonth', { month: data.month }).then(function () { loadMonth(data.month); })
        .catch(function (e) { alert('鎖定失敗：' + e.message); });
    });
    var unlockBtn = $('month-unlock');
    if (unlockBtn) unlockBtn.addEventListener('click', function () {
      if (!confirm('重開月份（解鎖）' + monthLabel(data.month) + '？解鎖會留記錄，解鎖後唔會自動重計，請先用計糧預覽睇差異清單。')) return;
      api('unlockMonth', { month: data.month }).then(function () { loadMonth(data.month); })
        .catch(function (e) { alert('解鎖失敗：' + e.message); });
    });
    $('detail-toggle').addEventListener('click', function () {
      var d = $('detail-body');
      d.hidden = !d.hidden;
      if (!d.hidden) renderHrDetail(d, data);
    });
    $('detail-csv').addEventListener('click', function () { exportHrDetailCsv(data); });
  }
}

function runCalc(month, preview) {
  var res = $('calc-result');
  if (res) res.textContent = preview ? '預覽緊…' : '重計緊…';
  api('calcMonth', { month: month, preview: preview }).then(function (data) {
    var html = '';
    if (preview) {
      html += '<p>預覽：舊全月 ' + money(data.oldGrandTotal) + ' → 新全月 ' + money(data.newGrandTotal) + '。' + esc(data.annualNote || '') + '</p>';
    } else {
      html += '<p>已寫入：全月 ' + money(data.grandTotal) + '，有薪 ' + fmt(data.validLessons) + ' 堂。' + esc(data.annualNote || '') + '</p>';
    }
    if (data.diffs && data.diffs.length) {
      html += '<table class="tbl"><thead><tr><th>老師</th><th>舊總數</th><th>新總數</th><th>差額</th><th>備註</th></tr></thead><tbody>';
      data.diffs.forEach(function (d) {
        html += '<tr><td>' + esc(d.tutor) + '</td><td class="num">' +
          (d.oldTotal != null ? money(d.oldTotal) : '—') + '</td><td class="num">' +
          (d.newTotal != null ? money(d.newTotal) : '—') + '</td><td class="num">' +
          (d.diff != null ? money(d.diff) : '—') + '</td><td>' +
          esc(d.message || (d.missingRule ? '有課程搵唔到分成規則' : '')) + '</td></tr>';
      });
      html += '</tbody></table>';
    } else {
      html += '<p>零差異。</p>';
    }
    if (res) res.innerHTML = html;
    if (!preview) loadMonth(month);
  }).catch(function (e) {
    if (res) res.innerHTML = viewError(e.message);
  });
}

// HR 計數明細表：每堂學費、手續費、淨學費、分成、該科總額（只限 HR）。
function renderHrDetail(container, data) {
  var rows = [['老師', '課程', '每堂學費', '套票堂數', '堂數', '每堂手續費', '淨學費／堂', '分成／計法', '該科總額']];
  var html = '<table class="tbl small"><thead><tr>' +
    rows[0].map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') +
    '</tr></thead><tbody>';
  (data.tutors || []).forEach(function (t) {
    (t.lines || []).forEach(function (l) {
      var method = '';
      if (l.kind === 'sanko-fixed' || l.kind === 'sanko-fixed-300') {
        // Sanko 固定費率由老師記錄 fixedLessonRate 決定（預設 $300）；舊檔 kind 係 sanko-fixed-300、無 fixedRate 欄位，預設 $300。
        var sankoRate = (l.fixedRate != null) ? l.fixedRate : 300;
        method = 'Sanko 固定 $' + fmt(sankoRate) + '／堂';
      }
      else if (l.kind === 'fixed-amount') {
        var perLesson = (lineSubtotal(l) != null && l.lessons) ? lineSubtotal(l) / l.lessons : null;
        method = '固定 $' + (perLesson != null ? fmt(perLesson, 1) : '—') + '／堂';
      } else if (l.kind === 'hourly') method = '時薪 $' + fmt(l.hourlyRate) + '／小時';
      else if (l.splitUsed != null) method = (l.kind === 'progressive' ? '數學累進 ' : '固定分成 ') + Math.round(l.splitUsed * 100) + '%';
      else if (l.kind === 'missing-rule') method = '搵唔到規則';
      else if (l.rateLabel) method = l.rateLabel;
      else method = (l.kind || '');
      html += '<tr><td>' + esc(t.formalName) + '</td><td>' + esc(l.course) + '</td>' +
        '<td class="num">' + (l.feePerLesson != null ? money(l.feePerLesson) : '—') + '</td>' +
        '<td class="num">' + fmt(l.packageLessons) + '</td>' +
        '<td class="num">' + fmt(l.lessons) + (l.hours ? '（' + fmt(l.hours, 2) + ' 小時）' : '') + '</td>' +
        '<td class="num">' + (l.chargePerLesson != null ? money2(l.chargePerLesson) : '—') + '</td>' +
        '<td class="num">' + (l.netPerLesson != null ? money2(l.netPerLesson) : '—') + '</td>' +
        '<td>' + esc(method) + '</td>' +
        '<td class="num">' + money1(lineSubtotal(l)) + '</td></tr>';
    });
  });
  html += '</tbody></table>';
  container.innerHTML = html;
}

function exportHrDetailCsv(data) {
  var rows = [['老師', '課程', '每堂學費', '套票堂數', '堂數', '時數', '每堂手續費', '淨學費／堂', '分成', '計法', '該科總額']];
  (data.tutors || []).forEach(function (t) {
    (t.lines || []).forEach(function (l) {
      rows.push([
        t.formalName, l.course, l.feePerLesson, l.packageLessons, l.lessons, l.hours || 0,
        l.chargePerLesson, l.netPerLesson, l.splitUsed, l.kind, lineSubtotal(l)
      ]);
    });
  });
  download(data.month + '_HR計數明細.csv', toCsv(rows), 'text/csv;charset=utf-8');
}

// ---------------------------------------------------------------------------
// §7. 糧單頁 — payslip action（安全版：只可以有課程名／節數／該科總額／總報酬）
// ---------------------------------------------------------------------------
var payslipCache = { month: '', teacher: '', data: null };

function renderPayslips() {
  var v = viewEl(
    '<h2>糧單</h2>' +
    '<p class="note">糧單只列課程名（入面已有 HKD／堂）、節數、該科總額、總報酬。<strong>唔會顯示</strong>每堂學費、手續費、淨學費、分成、身份證、MPF、銀行戶口。</p>' +
    monthPickerHtml(monthCache.month || todayMonth()) +
    '<p><label>老師 <select id="payslip-teacher"><option value="">— 請先載入月份，再揀老師 —</option></select></label> ' +
    '<button type="button" id="payslip-load" class="btn">睇糧單</button></p>' +
    '<div id="payslip-body"></div>'
  );
  $('month-load').addEventListener('click', function () {
    var m = $('month-input').value;
    if (!isValidMonth(m)) { $('payslip-body').innerHTML = viewError('月份格式唔啱。'); return; }
    loadPayslipTeachers(m);
  });
  $('month-input').addEventListener('change', function () {
    var m = $('month-input').value;
    if (isValidMonth(m)) loadPayslipTeachers(m);
  });
  $('payslip-load').addEventListener('click', function () {
    var t = $('payslip-teacher').value;
    if (t) loadPayslip(t);
  });
  loadPayslipTeachers($('month-input').value);
}

function loadPayslipTeachers(month) {
  var sel = $('payslip-teacher');
  var body = $('payslip-body');
  if (body) body.innerHTML = viewLoading('載入老師名單…');
  // 用 getMonth 攞老師名單（董事版只回總數＋安全行，夠用）。
  api('getMonth', { month: month }).then(function (data) {
    monthCache.month = month;
    var names = (data.tutors || []).map(function (t) { return t.formalName; });
    (data.zeroPayslipTutors || []).forEach(function (n) {
      if (names.indexOf(n) === -1) names.push(n);
    });
    names.sort();
    sel.innerHTML = names.length
      ? names.map(function (n) { return '<option value="' + esc(n) + '">' + esc(n) + '</option>'; }).join('')
      : '<option value="">呢個月未有老師</option>';
    if (body) body.innerHTML = '<p class="status">請揀老師，再撳「睇糧單」。' +
      (data.locked ? '呢個月已鎖定。' : '') + '</p>';
  }).catch(function (e) {
    if (e.code === 'month-not-found') {
      sel.innerHTML = '<option value="">— 未有課堂紀錄 —</option>';
      if (body) body.innerHTML = '<div class="alert warn"><strong>' + esc(monthLabel(month)) + ' 未有課堂紀錄。</strong><p>請先去「上傳上堂記錄」上傳報表。</p></div>';
    } else if (body) {
      body.innerHTML = viewError(e.message);
    }
  });
}

function loadPayslip(teacher) {
  var month = $('month-input') ? $('month-input').value : monthCache.month;
  var body = $('payslip-body');
  if (!month || !isValidMonth(month)) { if (body) body.innerHTML = viewError('月份格式唔啱。'); return; }
  if (body) body.innerHTML = viewLoading('載入 ' + teacher + ' ' + monthLabel(month) + ' 糧單…');
  api('payslip', { month: month, teacher: teacher }).then(function (data) {
    payslipCache = { month: month, teacher: teacher, data: data };
    renderPayslipBody(data);
  }).catch(function (e) {
    if (body) body.innerHTML = viewError(e.message);
  });
}

function renderPayslipBody(data) {
  var body = $('payslip-body');
  if (!body) return;
  var lines = data.lines || [];
  var html = '<div class="payslip" id="payslip-doc">';
  html += '<div class="payslip-head"><img class="logo small" src="logo.png" alt="MEGA THINK" width="96" height="73">' +
    '<div><h3>支付員工薪金單據</h3><p>' + esc(data.company || SCHOOL) + '　電話 ' + esc(data.phone || SCHOOL_PHONE) + '</p></div></div>';
  html += '<table class="payslip-meta"><tbody>' +
    '<tr><th>員工姓名</th><td>' + esc(data.teacher) + '</td><th>職位</th><td>' + esc(data.position || '') + '</td></tr>' +
    '<tr><th>支薪期</th><td>' + esc((data.payPeriod && data.payPeriod.start) || '') + ' 至 ' +
    esc((data.payPeriod && data.payPeriod.end) || '') + '</td><th>入職日期</th><td>' +
    esc(data.joinDate || '') + '</td></tr>' +
    '<tr><th>出糧日期</th><td>' + esc((data.payPeriod && data.payPeriod.payDay) || '') + '</td><th>狀態</th><td>' +
    (data.locked ? '已鎖定' : '草稿') + '</td></tr>' +
    '</tbody></table>';
  html += '<table class="tbl"><thead><tr><th>課程</th><th>節數</th><th>時數</th><th>該科總額</th></tr></thead><tbody>';
  if (!lines.length) {
    html += '<tr><td colspan="4">今個月冇堂，$0 糧單。</td></tr>';
  }
  lines.forEach(function (l) {
    html += '<tr><td>' + esc(l.course) + '</td><td class="num">' + fmt(l.lessons) + '</td>' +
      '<td class="num">' + (l.hours ? fmt(l.hours, 2) : '—') + '</td>' +
      '<td class="num">' + money1(l.subtotal1dp) + '</td></tr>';
  });
  html += '</tbody><tfoot><tr><th colspan="3">總報酬</th><th class="num">' + money(data.totalInt) + '</th></tr></tfoot></table>';
  html += '<p class="note">Gross Wages：' + money(data.totalInt) + '　Nett Wages：' + money(data.totalInt) +
    '（Gross = Nett）。檔名：' + esc(data.fileName || '') + '</p>';
  html += '</div>';
  html += '<div class="actions">' +
    '<button type="button" id="payslip-print" class="btn primary">列印／存 PDF</button> ';
  if (session.role === 'HR') {
    html += '<label class="file-label">上傳糧單 PDF 去 Drive <input type="file" id="payslip-pdf" accept="application/pdf"></label> ' +
      '<span class="status" id="payslip-upload-status"></span>';
  }
  html += '</div>';
  body.innerHTML = html;
  $('payslip-print').addEventListener('click', function () {
    var pa = $('print-area');
    pa.innerHTML = $('payslip-doc').outerHTML;
    pa.hidden = false;
    document.body.classList.add('printing');
    window.print();
    setTimeout(function () {
      document.body.classList.remove('printing');
      pa.hidden = true;
      pa.innerHTML = '';
    }, 500);
  });
  var pdfInput = $('payslip-pdf');
  if (pdfInput) {
    pdfInput.addEventListener('change', function () {
      var f = pdfInput.files && pdfInput.files[0];
      if (!f) return;
      var st = $('payslip-upload-status');
      if (st) st.textContent = '上傳緊…';
      readFileAsBase64(f).then(function (b64) {
        return api('uploadPayslipPdf', { month: data.month, teacher: data.teacher, contentBase64: b64 });
      }).then(function (res) {
        if (st) st.textContent = '已上傳：' + res.fileName;
      }).catch(function (e) {
        if (st) st.textContent = '上傳失敗：' + e.message;
      });
    });
  }
}

function readFileAsBase64(file) {
  return new Promise(function (resolve, reject) {
    var r = new FileReader();
    r.onload = function () {
      var s = String(r.result || '');
      var idx = s.indexOf('base64,');
      resolve(idx !== -1 ? s.substring(idx + 7) : s);
    };
    r.onerror = function () { reject(new Error('讀唔到檔案。')); };
    r.readAsDataURL(file);
  });
}

// ---------------------------------------------------------------------------
// §8. CG & DRAWING 頁（只限 HR）— getCg ＋ upload（cg／drawing）
// ---------------------------------------------------------------------------
function renderCg() {
  var v = viewEl(
    '<h2>CG & DRAWING</h2>' +
    '<p class="note">只限 HR 睇。CG 同 DRAWING 係兩個獨立項目，分開計、分開行，唔混埋一齊。計入全年總數，唔出糧單。CG 行用「CG」，DRAWING 行用「Jenny Yeung」。</p>' +
    monthPickerHtml(todayMonth()) +
    '<div id="cg-body">' + viewLoading() + '</div>'
  );
  function load() {
    var m = $('month-input').value;
    if (isValidMonth(m)) loadCg(m);
  }
  $('month-load').addEventListener('click', load);
  $('month-input').addEventListener('change', load);
  load();
}

function loadCg(month) {
  var body = $('cg-body');
  if (!body) return;
  body.innerHTML = viewLoading('載入 ' + monthLabel(month) + ' CG & DRAWING…');
  api('getCg', { month: month }).then(function (data) {
    renderCgBody(data);
  }).catch(function (e) {
    body.innerHTML = viewError(e.message);
  });
}

function renderCgBody(data) {
  var body = $('cg-body');
  if (!body) return;
  var html = '';
  var recs = data.records || [];
  if (!recs.length) {
    html += '<div class="alert warn"><strong>' + esc(monthLabel(data.month)) + ' 未有 CG／DRAWING 紀錄。</strong>' +
      '<p>請去「上傳上堂記錄」上傳 EnrollmentDetail_Report（CG／DRAWING）。</p></div>';
  }
  html += '<table class="tbl"><thead><tr><th>項目</th><th>人次</th><th>學生學費</th><th>分成</th>' +
    '<th>老師金額</th><th>扣堂</th><th>來源</th><th>警告</th></tr></thead><tbody>';
  recs.forEach(function (r) {
    var amt = r.authoritativeAmount != null ? r.authoritativeAmount : r.teacherAmount;
    html += '<tr><td>' + esc(r.project === 'CG' ? 'CG' : 'DRAWING（Jenny Yeung）') + '</td>' +
      '<td class="num">' + fmt(r.presentCount) + '</td>' +
      '<td class="num">' + money2(r.studentFees) + '</td>' +
      '<td class="num">' + Math.round((r.teacherSplit || 0) * 100) + '%</td>' +
      '<td class="num"><strong>' + money2(amt) + '</strong></td>' +
      '<td class="num">' + fmt(r.deductionLessons || 0) + ' 堂</td>' +
      '<td>' + esc(r.authoritativeSource === 'invoice' ? '發票' + (r.invoiceNumber ? ' ' + r.invoiceNumber : '') : 'Enrollment（未有發票）') + '</td>' +
      '<td>' + (r.warning ? '<span class="badge bad">' + esc(r.warning) + '</span>' : '—') + '</td></tr>';
  });
  html += '</tbody></table>';

  // 學費表（可改；撳「儲存學費表」即刻寫入數據庫，下次上傳 CG 報表直接用新價計）。
  var fees = data.courseFees || [];
  html += '<div class="actions"><h3>學費表（CG）</h3>' +
    '<p class="note">學費可以改（例如 Chi Regular $340 → $320）。撳「儲存學費表」即刻寫入數據庫，下次上傳 CG 報表嗰陣直接用新價計，唔使再靠上傳嗰陣先改。</p>' +
    '<table class="tbl small"><thead><tr><th>課程</th><th>每堂學費</th><th>備註</th></tr></thead><tbody>';
  fees.forEach(function (f, i) {
    html += '<tr><td>' + esc(f.courseName) + '</td>' +
      '<td><input type="number" min="0" step="1" class="fee-input" data-fee-idx="' + i + '" value="' + esc(f.fee) + '"></td>' +
      '<td>' + esc(f.note || '') + '</td></tr>';
  });
  html += '</tbody></table>' +
    '<button type="button" id="cg-fee-save" class="btn primary">儲存學費表</button> ' +
    '<button type="button" id="cg-fee-export" class="btn">匯出學費表（CSV）</button> ' +
    '<span class="status" id="cg-fee-status"></span></div>';

  body.innerHTML = html;
  var saveBtn = $('cg-fee-save');
  if (saveBtn) saveBtn.addEventListener('click', function () {
    var st = $('cg-fee-status');
    var newFees = {};
    var bad = null;
    fees.forEach(function (f, i) {
      var inp = document.querySelector('[data-fee-idx="' + i + '"]');
      var v = inp ? Number(inp.value) : f.fee;
      if (!isFinite(v) || v <= 0) bad = f.courseName;
      else newFees[f.courseName] = v;
    });
    if (bad) { if (st) st.textContent = '儲存失敗：課程「' + bad + '」嘅學費要係正數。'; return; }
    if (st) st.textContent = '儲存緊…';
    api('setCgFees', { fees: newFees }).then(function (res) {
      if (st) st.textContent = '已儲存學費表：' + (res.changed || []).join('；') + '。下次上傳 CG 報表會用新價。';
      renderCg();
    }).catch(function (e) {
      if (st) st.textContent = '儲存失敗：' + e.message;
    });
  });
  var expBtn = $('cg-fee-export');
  if (expBtn) expBtn.addEventListener('click', function () {
    var rows = [['課程', '每堂學費', '備註']];
    fees.forEach(function (f, i) {
      var inp = document.querySelector('[data-fee-idx="' + i + '"]');
      rows.push([f.courseName, inp ? inp.value : f.fee, f.note || '']);
    });
    download(data.month + '_CG學費表.csv', toCsv(rows), 'text/csv;charset=utf-8');
  });
}

// ---------------------------------------------------------------------------
// §9. 上傳上堂記錄頁（只限 HR）— upload action
//     前端先將試算表解析做行，後端逐行驗證＋計數。逐行計，唔跟報表尾行總數。
//     TP 假行（公式複製）同空白行由前端解析嗰陣排除。
// ---------------------------------------------------------------------------
var uploadState = { source: 'tp', month: '', parsed: null, cgFees: [], cgProject: 'CG' };

function renderUpload() {
  var v = viewEl(
    '<h2>每月上傳上堂記錄</h2>' +
    '<p class="note">每月開新月份，唔覆蓋上個月。請揀月份、揀來源、上傳報表；先預覽，核對好先提交。後端會逐行驗證：日期唔啱月份即成批停；課程／導師唔夾成批停；搵唔到分成規則成批停。</p>' +
    monthPickerHtml(todayMonth()) +
    '<p><label>來源 <select id="upload-source">' +
    '<option value="tp">TP 匯出（網上課程）</option>' +
    '<option value="enrollment">EnrollmentDetail_Report（實體／其他）</option>' +
    '<option value="cg">CG／DRAWING EnrollmentDetail_Report</option>' +
    '</select></label> ' +
    '<span id="cg-project-wrap" hidden><label>項目 <select id="cg-project">' +
    '<option value="CG">CG（60%）</option><option value="DRAWING">DRAWING — Jenny Yeung（65%）</option>' +
    '</select></label></span></p>' +
    '<p><label class="file-label">選擇檔案（.xlsx／.xls／.csv）<input type="file" id="upload-file" accept=".xlsx,.xls,.csv"></label> ' +
    '<span class="status" id="upload-file-status"></span></p>' +
    '<div id="upload-preview"></div>' +
    '<div id="upload-result"></div>'
  );
  $('month-input').value = todayMonth();
  var srcSel = $('upload-source');
  srcSel.addEventListener('change', function () {
    uploadState.source = srcSel.value;
    $('cg-project-wrap').hidden = srcSel.value !== 'cg';
    $('upload-preview').innerHTML = '';
    $('upload-result').innerHTML = '';
  });
  $('cg-project').addEventListener('change', function () {
    uploadState.cgProject = $('cg-project').value;
  });
  $('upload-file').addEventListener('change', function () {
    var f = $('upload-file').files && $('upload-file').files[0];
    if (f) parseUploadFile(f);
  });
}

function xlsxAvailable() {
  return typeof XLSX !== 'undefined' && XLSX && XLSX.read;
}

// ---- 檔案讀取：XLSX（SheetJS）或 CSV（原生）----
function parseUploadFile(file) {
  var month = $('month-input').value;
  if (!isValidMonth(month)) { $('upload-file-status').textContent = '請先揀啱月份。'; return; }
  uploadState.month = month;
  var st = $('upload-file-status');
  st.textContent = '讀緊檔案…';
  var name = (file.name || '').toLowerCase();
  if (/\.csv$/i.test(name)) {
    var r = new FileReader();
    r.onload = function () { handleParsedText(String(r.result || ''), month); };
    r.onerror = function () { st.textContent = '讀唔到檔案。'; };
    r.readAsText(file);
    return;
  }
  if (!xlsxAvailable()) {
    st.textContent = '試算表解析器（SheetJS）載入唔到（網絡問題）。請將檔案轉做 CSV 再上傳，或者檢查網絡後重新整理。';
    return;
  }
  var r2 = new FileReader();
  r2.onload = function () {
    try {
      var wb = XLSX.read(r2.result, { type: 'array', cellDates: true });
      handleWorkbook(wb, month);
    } catch (e) {
      st.textContent = '解析失敗：' + e.message + '。請確認係試算表檔案（.xlsx／.xls）。';
    }
  };
  r2.onerror = function () { st.textContent = '讀唔到檔案。'; };
  r2.readAsArrayBuffer(file);
}

function handleWorkbook(wb, month) {
  var source = uploadState.source;
  // TP：用「TP Student」表；Enrollment／CG：用第一張有數據嘅表（通常係 EnrollmentDetail_Report）。
  var sheetName = null;
  if (source === 'tp') {
    sheetName = wb.SheetNames.filter(function (n) { return /tp\s*student/i.test(n); })[0]
      || wb.SheetNames[0];
  } else {
    sheetName = wb.SheetNames.filter(function (n) { return /enrollment/i.test(n); })[0]
      || wb.SheetNames[0];
  }
  var ws = wb.Sheets[sheetName];
  var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
  if (source === 'cg') parseCgSheet(aoa, month);
  else if (source === 'tp') parseTpSheet(aoa, month);
  else parseEnrollmentSheet(aoa, month);
}

function handleParsedText(text, month) {
  var aoa = parseCsv(text);
  if (uploadState.source === 'cg') parseCgSheet(aoa, month);
  else if (uploadState.source === 'tp') parseTpSheet(aoa, month);
  else parseEnrollmentSheet(aoa, month);
}

// 簡單 CSV 解析（支援引號）。
function parseCsv(text) {
  var rows = [];
  var cur = [''], inQ = false, field = '';
  var lines = text.split(/\r\n|\n|\r/);
  lines.forEach(function (line) {
    var row = [];
    var f = '';
    var q = false;
    for (var i = 0; i < line.length; i++) {
      var c = line[i];
      if (q) {
        if (c === '"') {
          if (line[i + 1] === '"') { f += '"'; i++; } else { q = false; }
        } else { f += c; }
      } else if (c === '"') { q = true; }
      else if (c === ',') { row.push(f); f = ''; }
      else { f += c; }
    }
    row.push(f);
    if (row.length === 1 && row[0] === '') return;
    rows.push(row);
  });
  return rows;
}

// ---- 日期解析 ----
var MONTH_ABBR = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
function pad2(n) { return String(n).padStart(2, '0'); }
function parseAnyDate(v, yearHint) {
  if (v == null || v === '') return null;
  if (v instanceof Date && !isNaN(v)) {
    return v.getFullYear() + '-' + pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
  }
  if (typeof v === 'number' && v > 20000 && v < 60000) {
    // Excel 序列日期
    var d = new Date(Math.round((v - 25569) * 86400 * 1000));
    if (!isNaN(d)) return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
    return null;
  }
  var s = String(v).trim();
  var m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + pad2(m[2]) + '-' + pad2(m[3]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return m[3] + '-' + pad2(m[2]) + '-' + pad2(m[1]); // DD/MM/YYYY（香港格式）
  if ((m = s.match(/^(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})/))) {
    var mo = MONTH_ABBR[m[2].substring(0, 3).toLowerCase()];
    if (mo) return m[3] + '-' + pad2(mo) + '-' + pad2(m[1]);
  }
  if ((m = s.match(/([A-Za-z]{3,9})\s+(\d{1,2})(?:,)?\s+(\d{4})/))) {
    var mo2 = MONTH_ABBR[m[1].substring(0, 3).toLowerCase()];
    if (mo2) return m[3] + '-' + pad2(mo2) + '-' + pad2(m[2]);
  }
  return null;
}
// TP 日期格式「Sun Nov 01」：用所選月份嘅年份。
function parseTpDate(v, month) {
  if (v == null || v === '') return null;
  var iso = parseAnyDate(v);
  if (iso) return iso;
  var s = String(v).trim();
  var m = s.match(/([A-Za-z]{3,9})\s+(\d{1,2})/);
  if (m) {
    var mo = MONTH_ABBR[m[1].substring(0, 3).toLowerCase()];
    if (mo) return month.substring(0, 4) + '-' + pad2(mo) + '-' + pad2(m[2]);
  }
  return null;
}

// ---- TP 解析 ----
// TP Student 表：Date／Time／Event／Tutor。
// Event 例：「Maths-001-(P1 - P6)-12 lessons-HKD250/lesson (Lia Li)」、
// 「Availability」、「Trial Class ... (學生名)」。
function parseTpSheet(aoa, month) {
  var st = $('upload-file-status');
  var headerIdx = -1, col = { date: 0, time: 1, event: 2, tutor: 3 };
  for (var i = 0; i < Math.min(aoa.length, 10); i++) {
    var row = aoa[i] || [];
    for (var j = 0; j < row.length; j++) {
      var h = String(row[j] || '').trim().toLowerCase();
      if (h === 'date') col.date = j;
      if (h === 'time') col.time = j;
      if (h === 'event') col.event = j;
      if (h.indexOf('tutor') === 0) col.tutor = j;
    }
    if (String(row[col.date] || '').trim().toLowerCase() === 'date') { headerIdx = i; break; }
  }
  if (headerIdx === -1) {
    st.textContent = '搵唔到 TP Student 表頭（Date／Time／Event／Tutor）。請確認上傳嘅係 TP 匯出。';
    return;
  }
  var rows = [];
  var seen = {};
  var counts = { total: 0, blank: 0, duplicate: 0, paid: 0, trial: 0, availability: 0 };
  for (var r = headerIdx + 1; r < aoa.length; r++) {
    var row = aoa[r] || [];
    var dateRaw = row[col.date];
    var time = String(row[col.time] || '').trim();
    var event = String(row[col.event] || '').trim();
    var tutor = String(row[col.tutor] || '').trim();
    if (!dateRaw && !event && !tutor) { counts.blank++; continue; }
    var date = parseTpDate(dateRaw, month);
    if (!date) continue; // 冇日期嘅行（例如公式複製行嘅殘留）唔計
    counts.total++;
    var status = 'paid';
    var course = '';
    var student = '';
    if (/availability/i.test(event)) {
      status = 'availability';
    } else if (/trial/i.test(event)) {
      status = 'trial';
    }
    if (status === 'paid' || status === 'trial') {
      var pm = event.match(/^(.*?)\s*\(([^()]*)\)\s*$/);
      if (pm) { course = pm[1].trim(); student = pm[2].trim(); }
      else { course = event; student = ''; }
    } else {
      course = event;
    }
    if (status === 'paid' && (!course || !student)) continue;
    // 重複行：日期＋時間＋課程＋學生四樣完全相同先算重複（前端排除假行）。
    var dupKey = (date + '|' + time + '|' + course.toLowerCase() + '|' + student.toLowerCase());
    if (seen[dupKey]) { counts.duplicate++; continue; }
    seen[dupKey] = true;
    var feeInfo = parseCourseFee(course);
    rows.push({
      date: date, time: time, course: course, student: student, tutor: tutor,
      status: status, feePerLesson: feeInfo.fee, packageLessons: feeInfo.pkg
    });
    if (status === 'paid') counts.paid++;
    else if (status === 'trial') counts.trial++;
    else counts.availability++;
  }
  uploadState.parsed = { kind: 'tp', rows: rows, counts: counts };
  st.textContent = '解析完成：' + counts.total + ' 行（已排除空白 ' + counts.blank + '、重複 ' + counts.duplicate + '）。';
  renderUploadPreview();
}

// 由課程名抽學費同套票堂數：「HKD250/lesson」→ 250；「12 lessons」→ 12。
// 冇「N lessons」嗰啲（例如 Mock）當 1 堂套票。
function parseCourseFee(course) {
  var fee = null, pkg = 1;
  var fm = String(course || '').match(/HKD\s*(\d+(?:\.\d+)?)\s*\/\s*lesson/i);
  if (fm) fee = parseFloat(fm[1]);
  var pm = String(course || '').match(/(\d+)\s*lessons?\b/i);
  if (pm) pkg = parseInt(pm[1], 10);
  return { fee: fee, pkg: pkg };
}

// ---- Enrollment 解析 ----
// EnrollmentDetail_Report：Customer Name／Course Code／Date／Start／End／
// Staff／Attendance／Paid Amount（欄名可能有少少出入，用關鍵字配對）。
function parseEnrollmentSheet(aoa, month) {
  var st = $('upload-file-status');
  var headerIdx = -1, col = {};
  for (var i = 0; i < Math.min(aoa.length, 15); i++) {
    var row = aoa[i] || [];
    var found = 0;
    row.forEach(function (cell, j) {
      var h = String(cell || '').trim().toLowerCase();
      if (!h) return;
      // 注意次序：先配 course（「Course Name」都含 name，唔可以先配 name）。
      if (/course/.test(h) && col.courseCode == null) { col.courseCode = j; found++; }
      else if (/customer|student/.test(h) && col.student == null) { col.student = j; found++; }
      else if (h === 'name' && col.student == null) { col.student = j; found++; }
      else if (/^date/.test(h) && col.date == null) { col.date = j; found++; }
      else if (/start/.test(h) && col.startTime == null) { col.startTime = j; found++; }
      else if (/end/.test(h) && col.endTime == null) { col.endTime = j; found++; }
      else if (/staff|tutor|teacher/.test(h) && col.staff == null) { col.staff = j; found++; }
      else if (/attend/.test(h) && col.attendance == null) { col.attendance = j; found++; }
      else if (/paid|amount|fee/.test(h) && col.paidAmount == null) { col.paidAmount = j; found++; }
      else if (/grade|year/.test(h) && col.grade == null) { col.grade = j; found++; }
    });
    if (found >= 3 && col.date != null) { headerIdx = i; break; }
  }
  if (headerIdx === -1 || col.date == null) {
    st.textContent = '搵唔到 Enrollment 報表頭（要有 Date／Course／Staff 等欄）。請確認上傳嘅係 EnrollmentDetail_Report。';
    return;
  }
  var rows = [];
  var counts = { total: 0, blank: 0, present: 0, notPresent: 0 };
  for (var r = headerIdx + 1; r < aoa.length; r++) {
    var row = aoa[r] || [];
    var date = parseAnyDate(row[col.date]);
    var courseCode = String(row[col.courseCode] || '').trim();
    var student = String(row[col.student] || '').trim();
    var staff = String(row[col.staff] || '').trim();
    var attendance = String(row[col.attendance] || '').trim();
    if (!date && !courseCode && !student) { counts.blank++; continue; }
    if (!date || !courseCode || !student) continue; // 空白行／小計行排除
    counts.total++;
    if (attendance === 'Present') counts.present++; else counts.notPresent++;
    var startTime = col.startTime != null ? String(row[col.startTime] || '').trim() : '';
    var endTime = col.endTime != null ? String(row[col.endTime] || '').trim() : '';
    // 有啲報表 Start-End 寫埋同一格（例如「10:00-11:15」）。
    if (!endTime && startTime && startTime.indexOf('-') !== -1) {
      var parts = startTime.split('-');
      startTime = parts[0].trim();
      endTime = parts[1].trim();
    }
    rows.push({
      date: date, startTime: startTime, endTime: endTime, courseCode: courseCode,
      student: student, staff: staff, attendance: attendance,
      paidAmount: (col.paidAmount != null && row[col.paidAmount] !== '')
        ? Number(String(row[col.paidAmount]).replace(/[^0-9.]/g, '')) || null : null,
      grade: col.grade != null ? String(row[col.grade] || '').trim() : null
    });
  }
  uploadState.parsed = { kind: 'enrollment', rows: rows, counts: counts };
  st.textContent = '解析完成：' + counts.total + ' 行（Present ' + counts.present + '、其他 ' + counts.notPresent + '、空白 ' + counts.blank + '）。';
  renderUploadPreview();
}

// ---- CG／DRAWING 解析 ----
// 將 Enrollment 報表按課程分組，計 Present 人次；學費由學費表攞（可改）。
function parseCgSheet(aoa, month) {
  var st = $('upload-file-status');
  // 先攞學費表（getCg），再解析報表。
  api('getCg', { month: month }).then(function (cg) {
    uploadState.cgFees = cg.courseFees || [];
    parseCgRows(aoa, month);
  }).catch(function (e) {
    st.textContent = '攞學費表失敗：' + e.message;
  });
}

function parseCgRows(aoa, month) {
  var st = $('upload-file-status');
  // 用返 Enrollment 解析嘅欄位配對。
  var headerIdx = -1, col = {};
  for (var i = 0; i < Math.min(aoa.length, 15); i++) {
    var row = aoa[i] || [];
    var found = 0;
    row.forEach(function (cell, j) {
      var h = String(cell || '').trim().toLowerCase();
      if (!h) return;
      if (/course/.test(h) && col.courseCode == null) { col.courseCode = j; found++; }
      else if (/^date/.test(h) && col.date == null) { col.date = j; found++; }
      else if (/staff|tutor|teacher/.test(h) && col.staff == null) { col.staff = j; found++; }
      else if (/attend/.test(h) && col.attendance == null) { col.attendance = j; found++; }
    });
    if (found >= 2 && col.date != null) { headerIdx = i; break; }
  }
  if (headerIdx === -1) {
    st.textContent = '搵唔到 CG 報表頭（要有 Date／Course／Staff／Attendance）。';
    return;
  }
  var groups = {};
  var order = [];
  var counts = { total: 0, present: 0 };
  for (var r = headerIdx + 1; r < aoa.length; r++) {
    var row = aoa[r] || [];
    var date = parseAnyDate(row[col.date]);
    var course = String(row[col.courseCode] || '').trim();
    var attendance = String(row[col.attendance] || '').trim();
    if (!date || !course) continue;
    counts.total++;
    if (attendance !== 'Present') continue;
    counts.present++;
    if (!groups[course]) { groups[course] = { course: course, present: 0 }; order.push(course); }
    groups[course].present += 1;
  }
  // 學費：由學費表配對課程名，配對唔到就留空等 HR 填。
  var feeByCourse = {};
  uploadState.cgFees.forEach(function (f) { feeByCourse[String(f.courseName).toLowerCase()] = f.fee; });
  var courses = order.map(function (c) {
    return { course: c, fee: feeByCourse[c.toLowerCase()] != null ? feeByCourse[c.toLowerCase()] : null, present: groups[c].present, deduct: 0 };
  });
  uploadState.parsed = { kind: 'cg', courses: courses, counts: counts, reportMonth: month };
  st.textContent = '解析完成：' + counts.total + ' 行，Present ' + counts.present + ' 人次，分 ' + courses.length + ' 個課程。請核對學費同扣堂，撳提交。';
  renderUploadPreview();
}

// ---- 上傳預覽＋提交 ----
function renderUploadPreview() {
  var p = uploadState.parsed;
  var box = $('upload-preview');
  if (!box || !p) return;
  var html = '';
  if (p.kind === 'tp') {
    var c = p.counts;
    html += '<h3>預覽 — TP（網上課程）</h3>' +
      '<p>總行 ' + c.total + '（有薪 ' + c.paid + '、試堂 ' + c.trial + '、Availability ' + c.availability +
      '；已排除空白 ' + c.blank + '、重複 ' + c.duplicate + '）。試堂／Availability／IT Support／Curtis／App Test 由後端排除，會計入排除數。</p>';
    html += '<table class="tbl small"><thead><tr><th>日期</th><th>時間</th><th>課程</th><th>學生</th><th>導師</th><th>狀態</th><th>學費／堂</th><th>套票</th></tr></thead><tbody>';
    p.rows.slice(0, 50).forEach(function (r) {
      html += '<tr><td>' + esc(r.date) + '</td><td>' + esc(r.time) + '</td><td>' + esc(r.course) + '</td>' +
        '<td>' + esc(r.student) + '</td><td>' + esc(r.tutor) + '</td><td>' + esc(r.status) + '</td>' +
        '<td class="num">' + (r.feePerLesson != null ? money(r.feePerLesson) : '—') + '</td>' +
        '<td class="num">' + fmt(r.packageLessons) + '</td></tr>';
    });
    html += '</tbody></table>';
    if (p.rows.length > 50) html += '<p class="status">只顯示頭 50 行，總共 ' + p.rows.length + ' 行會一齊提交。</p>';
  } else if (p.kind === 'enrollment') {
    var c2 = p.counts;
    html += '<h3>預覽 — EnrollmentDetail_Report（實體）</h3>' +
      '<p>總行 ' + c2.total + '（Present ' + c2.present + '、其他 ' + c2.notPresent + '、空白 ' + c2.blank + '）。只計 Attendance = Present；CG Tutor 行會提示去 CG 頁入。</p>';
    html += '<table class="tbl small"><thead><tr><th>日期</th><th>課程</th><th>學生</th><th>Staff</th><th>時間</th><th>Attendance</th><th>已付金額</th></tr></thead><tbody>';
    p.rows.slice(0, 50).forEach(function (r) {
      html += '<tr><td>' + esc(r.date) + '</td><td>' + esc(r.courseCode) + '</td><td>' + esc(r.student) + '</td>' +
        '<td>' + esc(r.staff) + '</td><td>' + esc(r.startTime) + '–' + esc(r.endTime) + '</td>' +
        '<td>' + esc(r.attendance) + '</td><td class="num">' + (r.paidAmount != null ? money(r.paidAmount) : '—') + '</td></tr>';
    });
    html += '</tbody></table>';
    if (p.rows.length > 50) html += '<p class="status">只顯示頭 50 行，總共 ' + p.rows.length + ' 行會一齊提交。</p>';
  } else if (p.kind === 'cg') {
    var split = uploadState.cgProject === 'CG' ? 0.60 : 0.65;
    var teacherName = uploadState.cgProject === 'CG' ? 'CG' : 'Jenny Yeung';
    html += '<h3>預覽 — ' + esc(uploadState.cgProject) + '（' + esc(teacherName) + '，' + Math.round(split * 100) + '%）</h3>' +
      '<p>逐行計，唔跟報表尾行總數。學費可以改；扣堂請喺每行填要扣幾多堂（0 即唔扣）。</p>';
    html += '<table class="tbl small"><thead><tr><th>課程</th><th>每堂學費</th><th>Present 人次</th><th>扣堂</th><th>學生學費（扣後）</th><th>老師金額</th></tr></thead><tbody>';
    p.courses.forEach(function (cs, i) {
      var kept = Math.max(0, (cs.present || 0) - (cs.deduct || 0));
      var fees = (cs.fee || 0) * kept;
      var teacherAmt = split === 0.60
        ? (window.MEGATHINK_PAYROLL ? MEGATHINK_PAYROLL.cgFromEnrollment(fees) : Math.round(fees * 0.60 * 100) / 100)
        : (window.MEGATHINK_PAYROLL ? MEGATHINK_PAYROLL.drawingFromEnrollment(fees) : Math.round(fees * 0.65 * 100) / 100);
      html += '<tr><td>' + esc(cs.course) + '</td>' +
        '<td><input type="number" min="0" step="1" class="cg-fee" data-cg-idx="' + i + '" value="' + (cs.fee == null ? '' : esc(cs.fee)) + '" placeholder="請填學費"></td>' +
        '<td class="num">' + fmt(cs.present) + '</td>' +
        '<td><input type="number" min="0" max="' + fmt(cs.present) + '" step="1" class="cg-deduct" data-cg-idx="' + i + '" value="' + fmt(cs.deduct || 0) + '"></td>' +
        '<td class="num" data-cg-fees="' + i + '">' + money2(fees) + '</td>' +
        '<td class="num" data-cg-teacher="' + i + '">' + money2(teacherAmt) + '</td></tr>';
    });
    html += '</tbody></table>';
    html += '<p class="status" id="cg-preview-total"></p>';
    html += '<p class="note">注意：CG 以 Wing Man 發票為準。如果 Enrollment 計出嚟同發票唔同，提交後會出紅色警告，顯示兩邊數字，以發票為準。</p>';
  }
  html += '<div class="actions"><button type="button" id="upload-submit" class="btn primary">提交上傳</button> ' +
    '<span class="status" id="upload-submit-status"></span></div>';
  box.innerHTML = html;
  // CG：改學費／扣堂即時重計預覽。
  if (p.kind === 'cg') {
    var recalc = function () {
      var split2 = uploadState.cgProject === 'CG' ? 0.60 : 0.65;
      var totalFees = 0, totalTeacher = 0, totalKept = 0, totalDeduct = 0;
      p.courses.forEach(function (cs, i) {
        var feeEl = document.querySelector('[data-cg-idx="' + i + '"].cg-fee');
        var dedEl = document.querySelector('[data-cg-idx="' + i + '"].cg-deduct');
        if (feeEl) cs.fee = feeEl.value === '' ? null : Number(feeEl.value);
        if (dedEl) cs.deduct = Math.max(0, Number(dedEl.value) || 0);
        var kept = Math.max(0, (cs.present || 0) - (cs.deduct || 0));
        var fees = (cs.fee || 0) * kept;
        var teacherAmt = split2 === 0.60
          ? (window.MEGATHINK_PAYROLL ? MEGATHINK_PAYROLL.cgFromEnrollment(fees) : Math.round(fees * 0.60 * 100) / 100)
          : (window.MEGATHINK_PAYROLL ? MEGATHINK_PAYROLL.drawingFromEnrollment(fees) : Math.round(fees * 0.65 * 100) / 100);
        totalFees += fees; totalTeacher += teacherAmt; totalKept += kept; totalDeduct += (cs.deduct || 0);
        var fEl = document.querySelector('[data-cg-fees="' + i + '"]');
        var tEl = document.querySelector('[data-cg-teacher="' + i + '"]');
        if (fEl) fEl.textContent = money2(fees);
        if (tEl) tEl.textContent = money2(teacherAmt);
      });
      var tot = $('cg-preview-total');
      if (tot) tot.textContent = '預覽總計：' + totalKept + ' 人次（扣 ' + totalDeduct + ' 堂）、學生學費 ' + money2(totalFees) + '、老師 ' + money2(totalTeacher) + '。';
    };
    box.querySelectorAll('.cg-fee, .cg-deduct').forEach(function (el) {
      el.addEventListener('input', recalc);
    });
    recalc();
  }
  $('upload-submit').addEventListener('click', submitUpload);
}

function submitUpload() {
  var p = uploadState.parsed;
  var month = uploadState.month;
  var st = $('upload-submit-status');
  if (!p) { if (st) st.textContent = '請先上傳檔案並預覽。'; return; }
  if (st) st.textContent = '提交緊…';
  var body = { month: month, source: uploadState.source };
  if (p.kind === 'tp') {
    body.rows = p.rows;
  } else if (p.kind === 'enrollment') {
    body.rows = p.rows;
  } else if (p.kind === 'cg') {
    // 扣堂：將每課拆做兩行（留低嗰行＋扣起嗰行），扣起嗰行嘅 index 入 deductionRows。
    var rows = [];
    var deductionRows = [];
    var missingFee = [];
    p.courses.forEach(function (cs) {
      if (cs.fee == null) { missingFee.push(cs.course); return; }
      var kept = Math.max(0, (cs.present || 0) - (cs.deduct || 0));
      if (kept > 0) rows.push({ course: cs.course, fee: cs.fee, present: kept });
      if ((cs.deduct || 0) > 0) {
        deductionRows.push(rows.length);
        rows.push({ course: cs.course, fee: cs.fee, present: cs.deduct });
      }
    });
    if (missingFee.length) {
      if (st) st.textContent = '有課程未填學費：' + missingFee.join('、') + '。請填返先提交。';
      return;
    }
    body.source = uploadState.cgProject === 'CG' ? 'cg' : 'drawing';
    body.rows = rows;
    body.deductionRows = deductionRows;
    body.reportMonth = month;
  }
  api('upload', body).then(function (res) {
    var html = '<div class="alert ok"><strong>上傳成功。</strong>';
    if (res.source === 'tp') {
      html += '<p>有薪 ' + fmt(res.paidLessons) + ' 堂，全月 ' + money(res.grandTotal) + '，共 ' +
        fmt(res.tutorsCount) + ' 位老師有堂，$0 糧單 ' + fmt(res.zeroPayslipCount) + ' 位。</p>';
      if (res.excluded) {
        html += '<p>排除：試堂 ' + fmt(res.excluded.trial) + '、Availability ' + fmt(res.excluded.availability) +
          '、IT Support ' + fmt(res.excluded.itSupport) + '、Curtis ' + fmt(res.excluded.curtis) +
          '、App Test ' + fmt(res.excluded.test) + '、重複 ' + fmt(res.excluded.duplicate) + '。</p>';
      }
    } else if (res.source === 'enrollment') {
      html += '<p>實體 ' + money(res.inpersonTotal) + '，全月 ' + money(res.grandTotal) + '。</p>';
      if (res.skipped) html += '<p>唔計：非 Present ' + fmt(res.skipped.absent) + ' 行、CG Tutor 行 ' + fmt(res.skipped.cgTutor) + ' 行（請去 CG 頁入）。</p>';
    } else {
      html += '<p>' + esc(res.project) + '：' + fmt(res.presentCount) + ' 人次、學生 ' + money2(res.studentFees) +
        '、老師 ' + money2(res.teacherAmount) + '（扣 ' + fmt(res.deductedLessons) + ' 堂）。</p>';
      if (res.invoice) html += '<p>發票：' + esc(res.invoice.source) + ' ' + money2(res.invoice.amount) + '。</p>';
      if (res.warning) html += '<p><span class="badge bad">' + esc(res.warning) + '</span></p>';
    }
    if (res.issues && res.issues.length) {
      html += '<ul class="issues">' + res.issues.map(function (it) {
        return '<li class="' + esc(it.level || 'yellow') + '">' + esc(it.message || '') + '</li>';
      }).join('') + '</ul>';
    }
    html += '</div>';
    $('upload-result').innerHTML = html;
    if (st) st.textContent = '';
    // 上傳完去每月總覽睇結果。
    var goBtn = document.createElement('button');
    goBtn.type = 'button';
    goBtn.className = 'btn';
    goBtn.textContent = '去每月總覽睇結果';
    goBtn.addEventListener('click', function () { showView('month'); });
    $('upload-result').appendChild(goBtn);
  }).catch(function (e) {
    var html = '<div class="alert error"><strong>上傳停咗，未匯入任何嘢。</strong><p>' + esc(e.message) + '</p>';
    var d = e.data || {};
    if (d.badRows && d.badRows.length) {
      html += '<p>日期唔啱嘅行（頭 10 行）：</p><ul>' + d.badRows.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.date || '') + ' ' + esc(r.course || '') + ' ' + esc(r.student || '') + '</li>';
      }).join('') + '</ul>';
    }
    if (d.mismatches && d.mismatches.length) {
      html += '<p>課程／導師唔夾（頭 10 行）：</p><ul>' + d.mismatches.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.course || '') + '（導師 ' + esc(r.tutor || '') + '，課程名入面係 ' + (r.mentioned || []).join('、') + '）</li>';
      }).join('') + '</ul>';
    }
    if (d.missingRules && d.missingRules.length) {
      html += '<p>搵唔到分成規則（請 HR 按合約加入規則先再上傳）：</p><ul>' + d.missingRules.map(function (r) {
        return '<li>' + esc(r.tutor || '') + ' — ' + esc(r.course || '') +
          (r.feePerLesson != null ? '（$' + fmt(r.feePerLesson) + '／堂）' : '') + '</li>';
      }).join('') + '</ul>';
    }
    if (d.unresolved && d.unresolved.length) {
      html += '<p>導師唔喺名單：</p><ul>' + d.unresolved.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.tutor || '') + ' — ' + esc(r.course || '') + '</li>';
      }).join('') + '</ul>';
    }
    html += '</div>';
    $('upload-result').innerHTML = html;
    if (st) st.textContent = '';
  });
}

// ---------------------------------------------------------------------------
// §10. 年度薪金總表 & IR56M 頁 — annual action
//      全年總數只計 ONLINE＋CG＋DRAWING，實體唔計。DRAWING 行用「Jenny Yeung」。
// ---------------------------------------------------------------------------
var MONTH_KEYS = ['2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09',
  '2026-10', '2026-11', '2026-12', '2027-01', '2027-02', '2027-03'];

function renderAnnual() {
  var v = viewEl(
    '<h2>年度薪金總表 &amp; IR56M</h2>' +
    '<p class="note">全年總數只計 ONLINE＋CG＋DRAWING，實體唔計。2026 年 11 月及之前用舊 AUDIT 數；2026 年 12 月起用 App 計嘅數；舊數＋App 數唔可以喺同一個月相加。CG 以發票為準。</p>' +
    '<div id="annual-body">' + viewLoading() + '</div>'
  );
  api('annual', { year: '2026-27' }).then(function (data) {
    renderAnnualBody(data);
  }).catch(function (e) {
    $('annual-body').innerHTML = viewError(e.message);
  });
}

function renderAnnualBody(data) {
  var body = $('annual-body');
  if (!body) return;
  var months = (data.rows && data.rows.length && data.rows[0].months)
    ? Object.keys(data.rows[0].months).sort()
    : MONTH_KEYS;
  // 用返 MONTH_KEYS 次序（4 月至 3 月），唔用字母序。
  months = MONTH_KEYS.filter(function (m) { return months.indexOf(m) !== -1; });
  if (!months.length) months = MONTH_KEYS;
  var html = '';
  if (data.totalsMismatch) {
    html += '<div class="alert error"><strong>月總數校驗唔啱：</strong>行總和 $' + fmt(data.grandTotalCheck) +
      ' 唔等於年度總數 $' + fmt(data.grandTotal) + '，請 HR 核對。</div>';
  }
  html += '<p>全年總數：<strong>' + money(data.grandTotal) + '</strong>　' +
    '最高月份：' + esc(data.highestMonth || '—') + '（' + money((data.monthlyTotals || {})[data.highestMonth]) + '）　' +
    '最低月份：' + esc(data.lowestMonth || '—') + '（' + money((data.monthlyTotals || {})[data.lowestMonth]) + '）</p>';
  if (data.sourceRule) html += '<p class="note">' + esc(data.sourceRule) + '</p>';
  if (data.scope) html += '<p class="note">' + esc(data.scope) + '</p>';

  html += '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>老師／項目</th>';
  months.forEach(function (m) { html += '<th>' + esc(m) + '</th>'; });
  html += '<th>全年</th><th>上年度</th><th>差額</th><th>差額 %</th></tr></thead><tbody>';
  (data.rows || []).forEach(function (r) {
    html += '<tr><td>' + esc(r.teacher) + (r.isNew ? '（新）' : '') + '</td>';
    months.forEach(function (m) {
      var val = r.months ? r.months[m] : null;
      html += '<td class="num">' + (val ? money(val) : '—') + '</td>';
    });
    html += '<td class="num"><strong>' + money(r.total) + '</strong></td>';
    html += '<td class="num">' + (r.baselineTotal != null ? money(r.baselineTotal) : '—') + '</td>';
    html += '<td class="num">' + (r.diff != null ? money(r.diff) : '—') + '</td>';
    html += '<td class="num">' + (r.diffPct != null ? fmt(r.diffPct, 1) + '%' : '—') + '</td></tr>';
  });
  html += '</tbody><tfoot><tr><th>月總數</th>';
  months.forEach(function (m) {
    html += '<th class="num">' + money((data.monthlyTotals || {})[m]) + '</th>';
  });
  html += '<th class="num">' + money(data.grandTotal) + '</th><th colspan="3"></th></tr></tfoot></table></div>';

  // IR56M（唔係 IR56B）：只列出邊位欠邊啲欄位，唔顯示值。
  html += '<div class="actions"><h3>IR56M — 欠缺資料</h3>' +
    '<p class="note">IR56M 金額 = AUDIT 全年總數（整數）。僱主檔案號碼：' +
    (data.employerFileNoSet ? '已設定' : '未設定（到有糧單時再入公司設定）') + '。' +
    '每位老師性別／婚姻狀況／配偶資料到有糧單時再入；呢度只列出邊位欠邊啲欄位，唔顯示值。</p>';
  var missing = data.missingIr56m || [];
  if (!missing.length) {
    html += '<p>全部在職老師 IR56M 資料齊晒。</p>';
  } else {
    var fieldNames = {
      hkid: '身份證號碼', sex: '性別', maritalStatus: '婚姻狀況',
      spouseName: '配偶姓名', spouseId: '配偶身份證／護照號碼'
    };
    html += '<table class="tbl small"><thead><tr><th>老師</th><th>欠缺欄位</th></tr></thead><tbody>';
    missing.forEach(function (m) {
      html += '<tr><td>' + esc(m.teacher) + '</td><td>' +
        m.missing.map(function (f) { return esc(fieldNames[f] || f); }).join('、') + '</td></tr>';
    });
    html += '</tbody></table>';
    if (session.role === 'HR') {
      html += '<p class="note">請去「全部老師資料」撳入老師主檔補返（只限 HR）。</p>';
    }
  }
  html += '</div>';
  body.innerHTML = html;
}

// ---------------------------------------------------------------------------
// §11. 全部老師資料頁（只限 HR）— getTeachers ＋ getTeachersPrivate ＋ contracts
// ---------------------------------------------------------------------------
var teachersCache = null;
// Sanko 固定堂費即時值（由老師記錄 fixedLessonRate 讀，預設 $300；
// 出合約頁生成合約嗰陣用呢個數，唔寫死 $300。老師詳細頁改完費率會同步更新呢度。）
var sankoRateLive = 300;

function renderTeachers() {
  var v = viewEl(
    '<h2>全部老師資料</h2>' +
    '<p class="note">只限 HR 睇。全部老師一頁睇晒；撳入去睇詳細＋合約＋敏感資料。離職老師唔計薪、唔出糧單，歷史糧單保留。</p>' +
    '<p><input type="search" id="teacher-search" placeholder="搜尋老師名／科目／別名…" class="search"> ' +
    '<select id="teacher-filter"><option value="">全部狀態</option><option value="active">在職</option><option value="resigned">已離職</option></select></p>' +
    '<div id="teachers-body">' + viewLoading() + '</div>' +
    '<div id="teacher-detail"></div>'
  );
  $('teacher-search').addEventListener('input', filterTeachers);
  $('teacher-filter').addEventListener('change', filterTeachers);
  api('getTeachers', {}).then(function (data) {
    teachersCache = data;
    renderTeachersBody(data.teachers || []);
  }).catch(function (e) {
    $('teachers-body').innerHTML = viewError(e.message);
  });
}

function filterTeachers() {
  if (!teachersCache) return;
  var q = ($('teacher-search').value || '').trim().toLowerCase();
  var f = $('teacher-filter').value;
  var list = (teachersCache.teachers || []).filter(function (t) {
    if (f && t.status !== f) return false;
    if (!q) return true;
    var hay = [t.payslipName, t.chineseName, (t.subjects || []).join(' '), (t.aliases || []).join(' ')]
      .join(' ').toLowerCase();
    return hay.indexOf(q) !== -1;
  });
  renderTeachersBody(list);
}

function renderTeachersBody(list) {
  var body = $('teachers-body');
  if (!body) return;
  var html = '<table class="tbl"><thead><tr><th>老師</th><th>職位</th><th>科目</th>' +
    '<th>分成／時薪</th><th>入職</th><th>聯絡</th><th>戶口名</th><th>狀態</th><th></th></tr></thead><tbody>';
  list.forEach(function (t) {
    html += '<tr><td>' + esc(t.payslipName) + (t.chineseName ? '<br><span class="muted">' + esc(t.chineseName) + '</span>' : '') + '</td>' +
      '<td>' + esc(t.position || '') + '</td>' +
      '<td>' + esc((t.subjects || []).join('、')) + '</td>' +
      '<td>' + esc(t.contractDefaultSplit != null ? '合約預設 ' + Math.round(t.contractDefaultSplit * 100) + '%' : '按課程規則') + '</td>' +
      '<td>' + esc(t.joinDate || '') + '</td>' +
      '<td class="muted">撳入睇</td>' +
      '<td class="muted">撳入睇</td>' +
      '<td>' + (t.status === 'active' ? '<span class="badge ok">在職</span>' : '<span class="badge bad">已離職</span>') + '</td>' +
      '<td><button type="button" class="linkbtn" data-teacher-id="' + esc(t.id) + '">詳細</button></td></tr>';
  });
  html += '</tbody></table>';
  html += '<p class="status">共 ' + list.length + ' 位老師。聯絡同戶口名只喺詳細頁顯示（HR 先睇到）。</p>';
  body.innerHTML = html;
  body.querySelectorAll('[data-teacher-id]').forEach(function (b) {
    b.addEventListener('click', function () { loadTeacherDetail(b.getAttribute('data-teacher-id')); });
  });
}

function loadTeacherDetail(teacherId) {
  var t = null;
  (teachersCache.teachers || []).forEach(function (x) { if (x.id === teacherId) t = x; });
  var box = $('teacher-detail');
  if (!t || !box) return;
  box.innerHTML = viewLoading('載入 ' + t.payslipName + ' 詳細資料…');
  var privP = api('getTeachersPrivate', { teacherId: teacherId }).catch(function () { return { records: [] }; });
  var contractsP = api('contracts', { op: 'list', teacher: t.payslipName }).catch(function () { return { files: [], contracts: [] }; });
  Promise.all([privP, contractsP]).then(function (res) {
    renderTeacherDetail(t, (res[0].records || [])[0] || {}, res[1]);
  }).catch(function (e) {
    box.innerHTML = viewError(e.message);
  });
}

var PRIVATE_FIELD_LABELS = {
  hkid: '身份證號碼', bankAccountName: '戶口名', bankAccountNumber: '出糧戶口號碼',
  address: '地址', dateOfBirth: '出生日期', email: '電郵', phone: '電話',
  sex: '性別（M／F）', maritalStatus: '婚姻狀況（1 未婚／喪偶／離婚／分居；2 已婚）',
  spouseName: '配偶姓名', spouseId: '配偶身份證／護照號碼'
};

function renderTeacherDetail(t, priv, contractsRes) {
  var box = $('teacher-detail');
  if (!box) return;
  var html = '<div class="detail-card"><h3>' + esc(t.payslipName) + '　' +
    (t.status === 'active' ? '<span class="badge ok">在職</span>' : '<span class="badge bad">已離職</span>') + '</h3>';
  html += '<p>職位：' + esc(t.position || '') + '　科目：' + esc((t.subjects || []).join('、')) +
    '　入職：' + esc(t.joinDate || '') + '　別名：' + esc((t.aliases || []).join('、') || '—') + '</p>';
  if (t.notes) html += '<p class="note">備註：' + esc(t.notes) + '</p>';

  // 離職開關：撳落去即刻經後端 setTeacherStatus 改狀態，成功先轉。
  html += '<p><strong>標記離職／恢復在職：</strong> ' +
    (t.status === 'active' ? '而家係在職。' : '而家係已離職（唔計薪、唔出糧單，歷史糧單保留）。') +
    '<br><button type="button" id="teacher-status-toggle" class="btn">' +
    (t.status === 'active' ? '標記離職' : '恢復在職') + '</button> ' +
    '<span class="status" id="teacher-status"></span></p>';

  // 固定堂費：有 fixedLessonRate 嘅老師先顯示（而家得 Sanko Tsang $300）。
  // HR 專用（呢頁本身只限 HR，董事入唔到）。改完只影響之後計嘅月份。
  if (t.fixedLessonRate != null) {
    var curRate = Number(t.fixedLessonRate);
    html += '<p><strong>固定堂費（網上）：</strong> <span id="teacher-rate-current">而家 $' + curRate + '／堂。</span>' +
      '<br><label>新費率 $ <input type="number" id="teacher-rate-input" min="1" step="1" value="' + curRate + '" style="width:6em"></label>／堂 ' +
      '<button type="button" id="teacher-rate-save" class="btn">儲存費率</button> ' +
      '<span class="status" id="teacher-rate-status"></span>' +
      '<br><span class="note">改完只影響之後計嘅月份（下次計糧／上傳嗰陣用新費率）；已鎖定／已入表嘅月份唔會自動重計，要重開月份再重計。Sanko 網上所有堂一律用呢個費率，唔扣手續費，唔計入數學累計。</span></p>';
  }

  // 敏感資料（只限 HR；後端經 PRIVATE_FOLDER_ID 讀，董事永遠收唔到）。
  html += '<h4>敏感資料（只限 HR，唔會顯示俾董事）</h4>' +
    '<p class="note">身份證、銀行戶口、地址、出生日期等個人資料絕對唔可以俾第二個系統／其他人；呢度只係 HR 人手核對後逐位填。</p>';
  html += '<table class="tbl small"><tbody>';
  Object.keys(PRIVATE_FIELD_LABELS).forEach(function (f) {
    var val = priv[f];
    html += '<tr><th>' + esc(PRIVATE_FIELD_LABELS[f]) + '</th><td>' +
      '<input type="' + (f === 'hkid' || f === 'bankAccountNumber' || f === 'spouseId' ? 'password' : 'text') +
      '" data-priv-field="' + esc(f) + '" value="' + esc(val == null ? '' : val) + '" placeholder="未填">' +
      (val ? ' <span class="muted">已填</span>' : ' <span class="muted">未填</span>') + '</td></tr>';
  });
  html += '</tbody></table>' +
    '<button type="button" id="priv-save" class="btn">儲存敏感資料</button> ' +
    '<span class="status" id="priv-save-status"></span>';

  // 合約正本。
  var files = contractsRes.files || [];
  var metas = contractsRes.contracts || t.contracts || [];
  html += '<h4>合約檔案（正本）</h4>';
  if (!files.length && !metas.length) html += '<p class="status">未有合約檔案。</p>';
  if (metas.length) {
    html += '<table class="tbl small"><thead><tr><th>生效日期</th><th>渠道</th><th>備註</th></tr></thead><tbody>';
    metas.forEach(function (c) {
      html += '<tr><td>' + esc(c.effectiveDate || '') + '</td><td>' + esc(c.channel || '') + '</td><td>' + esc(c.note || '') + '</td></tr>';
    });
    html += '</tbody></table>';
  }
  if (files.length) {
    html += '<ul>' + files.map(function (f) {
      return '<li>' + esc(f.fileName) + '（' + esc(f.mimeType || '') + '，' + fmt(f.size) + ' bytes）' +
        ' <button type="button" class="linkbtn" data-contract-download="' + esc(f.fileId) + '">下載</button>' +
        ' <button type="button" class="linkbtn" data-contract-delete="' + esc(f.fileId) + '">刪除</button></li>';
    }).join('') + '</ul>';
  }
  html += '<p><label class="file-label">上傳合約正本（PDF／Word／相片）<input type="file" id="contract-upload" accept=".pdf,.doc,.docx,.jpg,.jpeg,.png"></label> ' +
    '<label>生效日期 <input type="date" id="contract-effective"></label> ' +
    '<label>渠道 <select id="contract-channel"><option value="online">網上</option><option value="inperson">實體</option><option value="fixed">固定項目</option></select></label> ' +
    '<span class="status" id="contract-upload-status"></span></p>' +
    '<p class="note">上傳相片唔會自動讀出資料：身份證、銀行戶口、MPF 一律唔會由上傳檔案抽出；科目／分成等資料由 HR 喺介面人手核對後先寫入。</p>';

  // 抄分成：去「其他課程」加規則（嗰頁撳「寫入規則檔」即刻寫入）。
  html += '<p><button type="button" class="btn" id="copy-split-btn">抄返其他老師嘅分成（去「其他課程」加規則）</button></p>';
  html += '</div>';
  box.innerHTML = html;

  $('priv-save').addEventListener('click', function () {
    var fields = {};
    box.querySelectorAll('[data-priv-field]').forEach(function (inp) {
      fields[inp.getAttribute('data-priv-field')] = inp.value;
    });
    var st = $('priv-save-status');
    if (st) st.textContent = '儲存緊…';
    api('saveTeachersPrivate', { teacherId: t.id, fields: fields }).then(function (res) {
      if (st) st.textContent = '已儲存欄位：' + (res.updatedFields || []).join('、') + '（值唔記入改動記錄）。';
    }).catch(function (e) {
      if (st) st.textContent = '儲存失敗：' + e.message;
    });
  });

  var statusBtn = $('teacher-status-toggle');
  if (statusBtn) statusBtn.addEventListener('click', function () {
    var newStatus = t.status === 'active' ? 'resigned' : 'active';
    if (!confirm(newStatus === 'resigned'
      ? '確定將 ' + t.payslipName + ' 標記為已離職？之後唔會計薪、唔出糧單（歷史糧單保留）。'
      : '確定將 ' + t.payslipName + ' 恢復為在職？')) return;
    var st = $('teacher-status');
    if (st) st.textContent = '改緊狀態…';
    api('setTeacherStatus', { tutorId: t.id, status: newStatus }).then(function (res) {
      if (st) st.textContent = '已改為' + (res.status === 'active' ? '在職' : '已離職') + '。';
      (teachersCache.teachers || []).forEach(function (x) { if (x.id === t.id) x.status = res.status; });
      t.status = res.status;
      loadTeacherDetail(t.id);
      filterTeachers();
    }).catch(function (e) {
      if (st) st.textContent = '改狀態失敗：' + e.message;
    });
  });

  // 固定堂費儲存：撳落去即刻經後端 setTeacherRate 改費率，成功先更新畫面。
  var rateSaveBtn = $('teacher-rate-save');
  if (rateSaveBtn) rateSaveBtn.addEventListener('click', function () {
    var inp = $('teacher-rate-input');
    var val = inp ? Number(inp.value) : NaN;
    var st = $('teacher-rate-status');
    if (!isFinite(val) || val <= 0) {
      if (st) st.textContent = '費率要係正數（例如 300）。';
      return;
    }
    if (val === Number(t.fixedLessonRate)) {
      if (st) st.textContent = '費率無變，唔使儲存。';
      return;
    }
    if (!confirm('確定將 ' + t.payslipName + ' 嘅固定堂費由 $' + t.fixedLessonRate + ' 改為 $' + val +
      '／堂？只影響之後計嘅月份，已鎖定／已入表嘅月份唔會自動重計。')) return;
    if (st) st.textContent = '儲存緊…';
    api('setTeacherRate', { tutorId: t.id, fixedLessonRate: val }).then(function (res) {
      if (st) st.textContent = '已儲存：固定堂費 $' + res.fixedLessonRate + '／堂' +
        (res.rulesSynced ? '（同步更新 ' + res.rulesSynced + ' 條固定金額規則）' : '') + '。只影響之後計嘅月份。';
      var cur = $('teacher-rate-current');
      if (cur) cur.textContent = '而家 $' + res.fixedLessonRate + '／堂。';
      (teachersCache.teachers || []).forEach(function (x) { if (x.id === t.id) x.fixedLessonRate = res.fixedLessonRate; });
      t.fixedLessonRate = res.fixedLessonRate;
      if (t.payslipName === 'Sanko Tsang' || t.id === 'sanko-tsang') sankoRateLive = res.fixedLessonRate;
    }).catch(function (e) {
      if (st) st.textContent = '儲存失敗：' + e.message;
    });
  });

  var cu = $('contract-upload');
  if (cu) cu.addEventListener('change', function () {
    var f = cu.files && cu.files[0];
    if (!f) return;
    var st = $('contract-upload-status');
    if (st) st.textContent = '上傳緊…';
    readFileAsBase64(f).then(function (b64) {
      return api('contracts', {
        op: 'upload', teacher: t.payslipName, fileName: f.name,
        mimeType: f.type || 'application/octet-stream', contentBase64: b64,
        channel: $('contract-channel').value,
        effectiveDate: $('contract-effective').value || null
      });
    }).then(function () {
      if (st) st.textContent = '已上傳。';
      loadTeacherDetail(t.id);
    }).catch(function (e) {
      if (st) st.textContent = '上傳失敗：' + e.message;
    });
  });
  box.querySelectorAll('[data-contract-download]').forEach(function (b) {
    b.addEventListener('click', function () {
      api('contracts', { op: 'download', teacher: t.payslipName, fileId: b.getAttribute('data-contract-download') })
        .then(function (res) { window.open(res.downloadUrl, '_blank'); })
        .catch(function (e) { alert('下載失敗：' + e.message); });
    });
  });
  box.querySelectorAll('[data-contract-delete]').forEach(function (b) {
    b.addEventListener('click', function () {
      if (!confirm('刪除呢份合約正本？')) return;
      api('contracts', { op: 'delete', teacher: t.payslipName, fileId: b.getAttribute('data-contract-delete') })
        .then(function () { loadTeacherDetail(t.id); })
        .catch(function (e) { alert('刪除失敗：' + e.message); });
    });
  });
  var csb = $('copy-split-btn');
  if (csb) csb.addEventListener('click', function () { showView('courses'); });
}

// ---------------------------------------------------------------------------
// §12. 出合約頁（只限 HR）— contracts action ＋ 前端合約生成
//      上傳身份證相唔會自動讀出資料；身份證、銀行戶口、MPF 一律唔抽出、
//      唔喺畫面顯示。合約生成只用 HR 人手入嘅資料。
// ---------------------------------------------------------------------------
var CONTRACT_SUBJECTS = [
  '小學數學', '中學數學', '小學中文', '中學中文', '小學英文', '中學英文',
  '小學科學', '中學科學', '化學', '生物', '物理', '人文', '常識', '其他'
];

function renderContracts() {
  var v = viewEl(
    '<h2>出合約</h2>' +
    '<p class="note">HR 影身份證上傳或人手入資料、入出糧戶口號碼同戶口名、揀科目，App 按科目計法自動出合約。範本：Think.Math Group Limited，Director Leung Charn Pong Edward，3 頁，第 3 節按科目計法。</p>' +
    '<p class="note"><strong>唔會做的事：</strong>上傳嘅身份證相唔會自動讀出姓名／身份證號碼／銀行戶口／MPF；呢頁唔會顯示身份證號碼、銀行戶口號碼、MPF。銀行戶口號碼只係用嚟寫入合約文件本身，輸入嗰陣會遮住，唔會喺畫面其他地方顯示。</p>' +
    '<div class="form-grid">' +
    '<label>老師姓名 <input id="ct-teacher" type="text" placeholder="例如：陳大文"></label>' +
    '<label>身份證上英文名 <input id="ct-idname" type="text" placeholder="合約上嘅英文全名"></label>' +
    '<label>生效日期 <input id="ct-effective" type="date"></label>' +
    '<label>渠道 <select id="ct-channel"><option value="online">網上</option><option value="inperson">實體</option></select></label>' +
    '<label>戶口名 <input id="ct-bankname" type="text" placeholder="出糧戶口名"></label>' +
    '<label>出糧戶口號碼 <input id="ct-bankno" type="password" autocomplete="off" placeholder="輸入後會遮住，唔會顯示"></label>' +
    '</div>' +
    '<h3>科目及計法（每科揀一種）</h3>' +
    '<div id="ct-subjects"></div>' +
    '<p><button type="button" id="ct-add-subject" class="btn">加一科</button></p>' +
    '<p><button type="button" id="ct-generate" class="btn primary">生成合約（預覽）</button> ' +
    '<span class="status" id="ct-status"></span></p>' +
    '<div id="ct-preview"></div>'
  );
  var subjBox = $('ct-subjects');
  function subjectRow() {
    var div = document.createElement('div');
    div.className = 'subject-row';
    div.innerHTML =
      '<select class="ct-subject">' + CONTRACT_SUBJECTS.map(function (s) {
        return '<option value="' + esc(s) + '">' + esc(s) + '</option>';
      }).join('') + '</select> ' +
      '<select class="ct-method">' +
      '<option value="progressive">小學數學累進（≤15 堂 50%、16–35 堂 55%、≥36 堂 60%）</option>' +
      '<option value="fixed60">固定分成 60%</option>' +
      '<option value="fixed70">固定分成 70%</option>' +
      '<option value="hourly">時薪制（請喺備註寫時薪）</option>' +
      '<option value="fixedamount">固定每堂（請喺備註寫金額）</option>' +
      '</select> ' +
      '<input type="text" class="ct-note" placeholder="備註（例如時薪／固定金額／年級）"> ' +
      '<button type="button" class="linkbtn ct-remove">刪除呢科</button>';
    div.querySelector('.ct-remove').addEventListener('click', function () { div.remove(); });
    return div;
  }
  subjBox.appendChild(subjectRow());
  $('ct-add-subject').addEventListener('click', function () { subjBox.appendChild(subjectRow()); });
  $('ct-generate').addEventListener('click', generateContract);
  // Sanko 固定堂費讀即時值（出合約頁係 HR 專用，getTeachers 一定攞到；攞唔到就用預設 $300）。
  api('getTeachers', {}).then(function (data) {
    (data.teachers || []).forEach(function (x) {
      if ((x.payslipName === 'Sanko Tsang' || x.id === 'sanko-tsang') && x.fixedLessonRate != null) {
        sankoRateLive = Number(x.fixedLessonRate);
      }
    });
    if (!teachersCache) teachersCache = data;
  }).catch(function () { /* 攞唔到就用預設 $300 */ });
}

function generateContract() {
  var teacher = $('ct-teacher').value.trim();
  var idname = $('ct-idname').value.trim();
  var effective = $('ct-effective').value;
  var channel = $('ct-channel').value;
  var bankName = $('ct-bankname').value.trim();
  var bankNo = $('ct-bankno').value; // 只用嚟寫入合約文件，唔喺畫面顯示
  var st = $('ct-status');
  if (!teacher) { if (st) st.textContent = '請填老師姓名。'; return; }
  var subjects = [];
  document.querySelectorAll('.subject-row').forEach(function (row) {
    var s = row.querySelector('.ct-subject').value;
    var m = row.querySelector('.ct-method').value;
    var n = row.querySelector('.ct-note').value.trim();
    subjects.push({ subject: s, method: m, note: n });
  });
  if (!subjects.length) { if (st) st.textContent = '請加最少一科。'; return; }
  var methodText = {
    progressive: '小學數學累進分成：每月累計 ≤15 堂，老師 50%；16–35 堂，老師 55%；≥36 堂，老師 60%。',
    fixed60: '固定分成：老師 60%，公司 40%。',
    fixed70: '固定分成：老師 70%，公司 30%。',
    hourly: '時薪制（見備註）。',
    fixedamount: '固定每堂金額（見備註）。'
  };
  var today = new Date();
  var todayStr = today.getFullYear() + ' 年 ' + (today.getMonth() + 1) + ' 月 ' + today.getDate() + ' 日';
  var html = '<div class="contract-doc" id="contract-doc">';
  html += '<h3>自僱導師合約（Self-Employed Tutor Contract）</h3>';
  html += '<p>Think.Math Group Limited（「公司」）與 ' + esc(teacher) +
    (idname ? '（' + esc(idname) + '）' : '') + '（「導師」）訂立本合約，生效日期 ' +
    esc(effective || '（未填）') + '，渠道：' + esc(channel === 'online' ? '網上課程' : '實體課程') + '。</p>';
  html += '<h4>1. 職責</h4><p>導師按公司安排授課，使用自備教材（如合約另有註明除外），按出席計酬。</p>';
  html += '<h4>2. 支薪</h4><p>每月計糧一次，出糧日為下個月 7 號。出糧戶口名：' + esc(bankName || '（未填）') +
    '。戶口號碼已記錄喺合約文件，唔會喺 App 畫面顯示。</p>';
  html += '<h4>3. 各科計法</h4><table class="tbl small"><thead><tr><th>科目</th><th>計法</th><th>備註</th></tr></thead><tbody>';
  subjects.forEach(function (s) {
    html += '<tr><td>' + esc(s.subject) + '</td><td>' + esc(methodText[s.method] || s.method) + '</td><td>' + esc(s.note) + '</td></tr>';
  });
  html += '</tbody></table>';
  html += '<p>註：學費先扣信用卡手續費（每宗交易 3.4%＋$2.35，按實際收款計），再按上面分成計。Sanko Tsang 例外：網上所有堂一律固定 $' + sankoRateLive + '／堂，唔扣手續費，唔計入數學累計；學生 Curtis Kwok 嘅堂全部排除。</p>';
  html += '<h4>4. 其他</h4><p>導師為自僱人士，強積金自理（糧單不列 MPF）。本合約一式兩份，雙方各執一份。</p>';
  html += '<p>公司代表：Leung Charn Pong Edward（Director，Think.Math Group Limited）</p>';
  html += '<p>導師簽署：____________________　日期：' + esc(todayStr) + '</p>';
  html += '<p class="note">呢份係 App 生成嘅合約草稿，請 HR 核對後先列印／上傳做正本。銀行戶口號碼只會出現喺列印出嚟嘅文件，唔會喺 App 畫面顯示。</p>';
  html += '</div>';
  // 銀行戶口號碼只寫入列印文件，唔寫入畫面 HTML（避免喺 DOM 留低）。
  var preview = $('ct-preview');
  preview.innerHTML = html +
    '<div class="actions"><button type="button" id="ct-print" class="btn primary">列印／存 PDF</button> ' +
    '<button type="button" id="ct-upload" class="btn">上傳呢份合約做正本</button> ' +
    '<span class="status" id="ct-upload-status"></span></div>';
  if (st) st.textContent = '已生成預覽，請核對。';
  $('ct-print').addEventListener('click', function () {
    var pa = $('print-area');
    pa.innerHTML = $('contract-doc').outerHTML;
    pa.hidden = false;
    document.body.classList.add('printing');
    window.print();
    setTimeout(function () {
      document.body.classList.remove('printing');
      pa.hidden = true;
      pa.innerHTML = '';
    }, 500);
  });
  $('ct-upload').addEventListener('click', function () {
    var ust = $('ct-upload-status');
    if (ust) ust.textContent = '請先撳「列印／存 PDF」將合約存做 PDF，然後去「全部老師資料」撳入嗰位老師，喺「合約檔案（正本）」上傳嗰個 PDF。';
    showView('teachers');
  });
  // 將銀行戶口號碼寫入列印文件嘅隱藏欄（只喺列印嗰陣先出現喺紙上面，唔喺畫面顯示）。
  if (bankNo) {
    var doc = $('contract-doc');
    var p = document.createElement('p');
    p.className = 'print-only';
    p.textContent = '出糧戶口號碼（只印喺文件上）：' + bankNo;
    doc.appendChild(p);
  }
}

// ---------------------------------------------------------------------------
// §13. 其他課程頁（只限 HR）
//      (1) 登記新班（課程名、老師、計法），(2) 黃燈「無合約，人手確認」待辦，
//      (3) 撳「寫入規則檔」即刻經後端 upsertRule 寫入 split-rules.json，
//          即時顯示成功／失敗；(4) 匯出規則 JSON 做備份。
//      規則寫入數據庫之後，下個月上傳報表會自動用新規則計。
// ---------------------------------------------------------------------------
var pendingCourses = []; // 只存喺呢個分頁嘅記憶體，未寫入數據庫

// 將一筆待辦新班轉做後端 upsertRule 接受嘅規則物件（同匯出 JSON 用同一格式）。
function buildRuleFromPending(c) {
  var rule = {
    tutor: c.tutor, course: c.course,
    feePerLesson: c.fee, packageLessons: null,
    kind: c.method === 'split' ? 'fixed-split' : (c.method === 'hourly' ? 'hourly' : 'fixed-amount'),
    channel: 'online', effectiveFrom: todayMonth().substring(0, 7),
    hasContract: c.hasContract, countsTowardMaths: 0,
    note: '由 App「其他課程」登記' + (c.hasContract ? '' : '（無合約，人手確認）')
  };
  if (c.method === 'split') rule.fixedSplit = c.value / 100;
  if (c.method === 'hourly') rule.hourlyRate = c.value;
  if (c.method === 'fixed') rule.fixedAmount = c.value;
  return rule;
}

function renderCourses() {
  var v = viewEl(
    '<h2>其他課程</h2>' +
    '<p class="note">HR 隨時加新班（朗誦班、暑期班等），打課程名、老師、計法，打一次記住，下個月自動計。短期班可停用。</p>' +
    '<div class="form-grid">' +
    '<label>課程名 <input id="oc-course" type="text" placeholder="例如：朗誦班（P1–P3）"></label>' +
    '<label>老師 <input id="oc-teacher" type="text" placeholder="老師正式名"></label>' +
    '<label>計法 <select id="oc-method">' +
    '<option value="split">分 %（固定分成）</option>' +
    '<option value="hourly">時薪制</option>' +
    '<option value="fixed">固定每堂</option>' +
    '</select></label>' +
    '<label>數值 <input id="oc-value" type="number" min="0" step="1" placeholder="分 % 填 60／70；時薪／固定填金額"></label>' +
    '<label>每堂學費 <input id="oc-fee" type="number" min="0" step="1" placeholder="例如 380（唔填就由報表攞）"></label>' +
    '<label>有合約？ <select id="oc-contract"><option value="yes">有合約</option><option value="no">無合約</option></select></label>' +
    '</div>' +
    '<p><button type="button" id="oc-add" class="btn primary">加入待辦清單</button> ' +
    '<button type="button" id="oc-export" class="btn">匯出規則 JSON（俾後端管理員加入）</button> ' +
    '<span class="status" id="oc-status"></span></p>' +
    '<div id="oc-list"></div>'
  );
  $('oc-add').addEventListener('click', function () {
    var course = $('oc-course').value.trim();
    var teacher = $('oc-teacher').value.trim();
    var method = $('oc-method').value;
    var value = Number($('oc-value').value);
    var fee = $('oc-fee').value === '' ? null : Number($('oc-fee').value);
    var hasContract = $('oc-contract').value === 'yes';
    var st = $('oc-status');
    if (!course || !teacher || !value) { if (st) st.textContent = '請填課程名、老師、數值。'; return; }
    pendingCourses.push({
      course: course, tutor: teacher, method: method, value: value, fee: fee,
      hasContract: hasContract, confirmed: false, active: true,
      addedAt: new Date().toISOString().substring(0, 10)
    });
    $('oc-course').value = '';
    $('oc-teacher').value = '';
    $('oc-value').value = '';
    $('oc-fee').value = '';
    if (st) st.textContent = '已加入待辦清單（未寫入規則檔）。';
    renderPendingCourses();
  });
  $('oc-export').addEventListener('click', function () {
    var rules = pendingCourses.filter(function (c) { return c.active; }).map(buildRuleFromPending);
    download('split-rules-new-courses.json', JSON.stringify({ rules: rules }, null, 2), 'application/json');
    var st = $('oc-status');
    if (st) st.textContent = '已匯出 ' + rules.length + ' 條規則 JSON（備份用；正式寫入請撳每行嘅「寫入規則檔」）。';
  });
  renderPendingCourses();
}

function renderPendingCourses() {
  var box = $('oc-list');
  if (!box) return;
  if (!pendingCourses.length) {
    box.innerHTML = '<p class="status">未有待辦新班。</p>';
    return;
  }
  var html = '<table class="tbl"><thead><tr><th>課程</th><th>老師</th><th>計法</th><th>數值</th>' +
    '<th>學費／堂</th><th>合約</th><th>狀態</th><th></th></tr></thead><tbody>';
  pendingCourses.forEach(function (c, i) {
    var methodText = c.method === 'split' ? '固定分成 ' + c.value + '%'
      : c.method === 'hourly' ? '時薪 $' + c.value + '／小時' : '固定 $' + c.value + '／堂';
    html += '<tr><td>' + esc(c.course) + '</td><td>' + esc(c.tutor) + '</td><td>' + esc(methodText) + '</td>' +
      '<td class="num">' + fmt(c.value) + '</td>' +
      '<td class="num">' + (c.fee != null ? money(c.fee) : '—') + '</td>' +
      '<td>' + (c.hasContract ? '有合約' : '<span class="badge warn">無合約，人手確認</span>') + '</td>' +
      '<td>' + (c.confirmed ? '<span class="badge ok">已寫入規則檔' + (c.appRuleId != null ? '（appRuleId ' + c.appRuleId + '）' : '') + '</span>' : '<span class="badge warn">未寫入規則檔</span>') +
      (c.active ? '' : '（已停用）') + '</td>' +
      '<td>' +
      (!c.confirmed ? '<button type="button" class="linkbtn" data-oc-confirm="' + i + '">寫入規則檔</button> ' : '') +
      '<button type="button" class="linkbtn" data-oc-toggle="' + i + '">' + (c.active ? '停用' : '恢復') + '</button> ' +
      '<button type="button" class="linkbtn" data-oc-del="' + i + '">刪除</button></td></tr>';
  });
  html += '</tbody></table>';
  box.innerHTML = html;
  box.querySelectorAll('[data-oc-confirm]').forEach(function (b) {
    b.addEventListener('click', function () {
      var idx = Number(b.getAttribute('data-oc-confirm'));
      var c = pendingCourses[idx];
      var st = $('oc-status');
      if (st) st.textContent = '寫入規則檔緊…（' + c.course + ' × ' + c.tutor + '）';
      api('upsertRule', { rule: buildRuleFromPending(c) }).then(function (res) {
        c.confirmed = true;
        c.appRuleId = res.appRuleId;
        if (st) st.textContent = '已寫入規則檔：' + c.course + ' × ' + c.tutor + '（appRuleId ' + res.appRuleId + '）。下個月上傳報表會自動用新規則計。';
        renderPendingCourses();
      }).catch(function (e) {
        if (st) st.textContent = '寫入失敗：' + e.message + '（未寫入規則檔，請修正再試）。';
      });
    });
  });
  box.querySelectorAll('[data-oc-toggle]').forEach(function (b) {
    b.addEventListener('click', function () {
      var c = pendingCourses[Number(b.getAttribute('data-oc-toggle'))];
      c.active = !c.active;
      renderPendingCourses();
    });
  });
  box.querySelectorAll('[data-oc-del]').forEach(function (b) {
    b.addEventListener('click', function () {
      pendingCourses.splice(Number(b.getAttribute('data-oc-del')), 1);
      renderPendingCourses();
    });
  });
}

// ---------------------------------------------------------------------------
// §14. 設定頁（只限 HR）— 開戶口（createUser）＋ 改動記錄 ＋ 公司設定
// ---------------------------------------------------------------------------
function renderSettings() {
  var v = viewEl(
    '<h2>設定</h2>' +
    '<h3>登入帳號管理（開戶口）</h3>' +
    '<p class="note">幫新人開帳號（用戶名＋密碼）。密碼只存加鹽雜湊，唔存明文，唔會喺呢度顯示。</p>' +
    '<div class="form-grid">' +
    '<label>新用戶名 <input id="su-username" type="text" autocomplete="off"></label>' +
    '<label>新密碼（最少 4 位） <input id="su-password" type="password" autocomplete="new-password"></label>' +
    '<label>角色 <select id="su-role"><option value="HR">HR</option><option value="director">董事</option></select></label>' +
    '<label>Google 電郵（第一重登入用） <input id="su-email" type="email" placeholder="例如：xxx@gmail.com（可留空，之後補）"></label>' +
    '</div>' +
    '<p><button type="button" id="su-create" class="btn primary">開戶口</button> ' +
    '<span class="status" id="su-status"></span></p>' +
    '<h3>重設密碼</h3>' +
    '<p class="note">幫現有帳號重設密碼（新密碼只存加鹽雜湊，唔存明文；改動記錄只記邊個帳號重設咗，唔記密碼值）。</p>' +
    '<div class="form-grid">' +
    '<label>用戶名 <input id="rp-username" type="text" autocomplete="off" placeholder="例如：Biki"></label>' +
    '<label>新密碼（最少 4 位） <input id="rp-password" type="password" autocomplete="new-password"></label>' +
    '</div>' +
    '<p><button type="button" id="rp-reset" class="btn">重設密碼</button> ' +
    '<span class="status" id="rp-status"></span></p>' +
    '<h3>停用／啟用帳號</h3>' +
    '<p class="note">停用後該帳號登入會被拒。唔可以停用自己嘅帳號（全公司得一位 HR，停用自己就冇人可以再啟用返）。</p>' +
    '<div class="form-grid">' +
    '<label>用戶名 <input id="sa-username" type="text" autocomplete="off" placeholder="例如：Henry"></label>' +
    '</div>' +
    '<p><button type="button" id="sa-deactivate" class="btn">停用</button> ' +
    '<button type="button" id="sa-activate" class="btn">啟用</button> ' +
    '<span class="status" id="sa-status"></span></p>' +
    '<h3>公司設定</h3>' +
    '<div id="company-box">' + viewLoading() + '</div>' +
    '<h3>改動記錄（只限 HR）</h3>' +
    '<div id="changelog-box">' + viewLoading() + '</div>'
  );
  $('su-create').addEventListener('click', function () {
    var username = $('su-username').value.trim();
    var password = $('su-password').value;
    var role = $('su-role').value;
    var email = $('su-email').value.trim();
    var st = $('su-status');
    if (!username || !password) { if (st) st.textContent = '請輸入新用戶名同密碼。'; return; }
    if (st) st.textContent = '開緊戶口…';
    api('createUser', { newUsername: username, newPassword: password, role: role, googleEmail: email || '' })
      .then(function (res) {
        if (st) st.textContent = '已開戶口：' + res.username + '（' + res.role + '）。';
        $('su-username').value = '';
        $('su-password').value = '';
        $('su-email').value = '';
      })
      .catch(function (e) {
        if (st) st.textContent = '開戶口失敗：' + e.message;
      });
  });

  $('rp-reset').addEventListener('click', function () {
    var username = $('rp-username').value.trim();
    var password = $('rp-password').value;
    var st = $('rp-status');
    if (!username || !password) { if (st) st.textContent = '請輸入用戶名同新密碼。'; return; }
    if (st) st.textContent = '重設緊密碼…';
    api('resetPassword', { username: username, newPassword: password }).then(function (res) {
      if (st) st.textContent = '已重設密碼：' + res.username + '。';
      $('rp-username').value = '';
      $('rp-password').value = '';
    }).catch(function (e) {
      if (st) st.textContent = '重設失敗：' + e.message;
    });
  });

  function setUserActive(active) {
    var username = $('sa-username').value.trim();
    var st = $('sa-status');
    if (!username) { if (st) st.textContent = '請輸入用戶名。'; return; }
    if (st) st.textContent = active ? '啟用緊…' : '停用緊…';
    api('setUserActive', { username: username, active: active }).then(function (res) {
      if (st) st.textContent = res.username + (res.active ? ' 已啟用。' : ' 已停用（登入會被拒）。');
      $('sa-username').value = '';
    }).catch(function (e) {
      if (st) st.textContent = (active ? '啟用失敗：' : '停用失敗：') + e.message;
    });
  }
  $('sa-deactivate').addEventListener('click', function () { setUserActive(false); });
  $('sa-activate').addEventListener('click', function () { setUserActive(true); });
  // 公司設定：僱主檔案號碼由 Script Property 設定，App 冇 action 改佢；呢度只顯示狀態。
  api('annual', { year: '2026-27' }).then(function (data) {
    var box = $('company-box');
    if (!box) return;
    box.innerHTML = '<table class="tbl small"><tbody>' +
      '<tr><th>公司</th><td>' + esc(SCHOOL) + '</td></tr>' +
      '<tr><th>電話</th><td>' + esc(SCHOOL_PHONE) + '</td></tr>' +
      '<tr><th>Drive 資料夾</th><td>AI 糧單&amp; APP（ID ' + esc(DRIVE_FOLDER_ID) + '，擁有人 megathink00@gmail.com）</td></tr>' +
      '<tr><th>僱主檔案號碼（IR56M）</th><td>' + (data.employerFileNoSet ? '已設定' : '未設定') +
      '（到有糧單時再入；由部署嗰陣喺 Apps Script Script Property IR56M_EMPLOYER_FILE_NO 設定，App 冇得改）</td></tr>' +
      '</tbody></table>';
  }).catch(function (e) {
    var box = $('company-box');
    if (box) box.innerHTML = viewError(e.message);
  });
  api('getChangeLog', {}).then(function (data) {
    var box = $('changelog-box');
    if (!box) return;
    var entries = data.entries || [];
    if (!entries.length) {
      box.innerHTML = '<p class="status">未有改動記錄。</p>';
      return;
    }
    var html = '<table class="tbl small"><thead><tr><th>時間</th><th>動作</th><th>邊個</th><th>詳情</th></tr></thead><tbody>';
    entries.forEach(function (en) {
      html += '<tr><td>' + esc((en.at || '').replace('T', ' ').substring(0, 19)) + '</td>' +
        '<td>' + esc(en.action || '') + '</td><td>' + esc(en.by || '') + '</td><td>' + esc(en.detail || '') + '</td></tr>';
    });
    html += '</tbody></table><p class="status">共 ' + fmt(data.total) + ' 筆，顯示最新 ' + entries.length + ' 筆。</p>';
    box.innerHTML = html;
  }).catch(function (e) {
    var box = $('changelog-box');
    if (box) box.innerHTML = viewError(e.message);
  });
}

// ---------------------------------------------------------------------------
// §15. 初始化
// ---------------------------------------------------------------------------
function init() {
  // 未設定：顯示未設定提示，登入掣保持 disabled。
  if (!CONFIGURED) {
    $('not-configured').hidden = false;
    setStatus('google-status', '狀態：未設定 — 後端未部署。');
    setStatus('app-status', '狀態：未設定 — 後端未部署。');
    return;
  }
  $('not-configured').hidden = true;
  if (!GIS_CONFIGURED) {
    setStatus('google-status', '狀態：未設定 OAuth Client ID — 請先完成 Google Cloud／OAuth 設定（CHECKLIST #3），再填 config.js 嘅 OAUTH_CLIENT_ID。第一重 Google 登入暫時用唔到。');
  }
  loadGis();
  $('google-signout').addEventListener('click', googleSignOut);
  $('app-signin').addEventListener('click', appSignIn);
  $('password').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') appSignIn();
  });
  $('logout-btn').addEventListener('click', logout);
  // 後端狀態（唔使登入）：如果後端未設定，喺登入頁提示。
  backendStatus().then(function (s) {
    if (s && s.status === 'not-configured') {
      setStatus('google-status', '狀態：後端未設定（搵唔到指定 Drive 資料夾）。請先完成 CHECKLIST #1。');
    }
  });
}

document.addEventListener('DOMContentLoaded', init);
if (document.readyState !== 'loading') init();

})();
