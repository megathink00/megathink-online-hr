// ============================================================================
// Megathink Online HR — 前端（獨立版，靜態網站）
// ============================================================================
// 介面設計參考 Gemini 單頁版（Tailwind＋Lucide＋Chart.js）；全部數據經
// Apps Script 後端（window.MEGATHINK_CONFIG.APPS_SCRIPT_URL）攞，
// 唔可以直接讀 Drive。正式計數以後端為準；app/payroll.js 只做前端預覽。
//
// 安全守則（寫死喺呢度，唔可以繞過）：
//   - App 密碼只喺登入嗰下用，唔儲存；登入後後端發 session token（12 小時），
//     存 sessionStorage（閂分頁即清），重新整理／部署新版唔使再入密碼。
//   - 呢個檔案入面唔可以有任何密鑰、密碼、雜湊、老師個人資料
//     （身份證／銀行戶口／地址／出生日期）。
//   - 糧單畫面只可以顯示課程名／節數／時數／該科總額／總報酬；
//     每堂學費、手續費、淨學費、分成、身份證、MPF、銀行戶口
//     絕對唔可以出現喺糧單頁（HR 計數明細頁先可以睇，董事唔可以睇）。
//   - 角色隱藏喺前端做，後端亦會拒絕；前端唔可以漏。
//   - 後端未部署／未設定嗰陣，登入掣唔可以撳，唔可以假裝登入到。
//   - 計數規則：每科小計四捨五入至小數一位；糧單／年度總數四捨五入至整數。
//     唔可以逐科先取整再相加。稅表係 IR56M。
//     全年總數只計 ONLINE＋CG＋DRAWING，實體唔計。
// ============================================================================
'use strict';

/* global XLSX, Chart, lucide */

(function () {

// ---------------------------------------------------------------------------
// §0. 設定
// ---------------------------------------------------------------------------
var cfg = window.MEGATHINK_CONFIG || {};
var APPS_SCRIPT_URL = cfg.APPS_SCRIPT_URL || '';
var OAUTH_CLIENT_ID = cfg.OAUTH_CLIENT_ID || '';
var DRIVE_FOLDER_ID = cfg.DRIVE_FOLDER_ID || '1obVQeayqGcehZLrSW7-qnnztw_436esH';
var DRIVE_FOLDER_URL = cfg.DRIVE_FOLDER_URL || 'https://drive.google.com/drive/folders/1obVQeayqGcehZLrSW7-qnnztw_436esH';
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
  token: ''           // 後端 session token；存 sessionStorage，唔存密碼。
};
var SESSION_KEY = 'megathink-hr-session';
function saveSession() {
  try { sessionStorage.setItem(SESSION_KEY, JSON.stringify(session)); } catch (e) {}
}
function clearSavedSession() {
  try { sessionStorage.removeItem(SESSION_KEY); } catch (e) {}
}
function restoreSession() {
  try {
    var saved = JSON.parse(sessionStorage.getItem(SESSION_KEY) || 'null');
    if (saved && saved.token && saved.googleEmail && saved.username) {
      session = saved;
      return true;
    }
  } catch (e) {}
  return false;
}
// 真失效（後端明講 session-expired／missing-credentials／bad-login）先返登入表；
// 暫時連線失敗保留登入，顯示 retry，唔好淨紅字死頁。
function handleAuthError(e) {
  var code = e && e.code;
  if (code === 'session-expired' || code === 'missing-credentials' || code === 'bad-login' || code === 'account-inactive') {
    clearSavedSession();
    session = { googleEmail: session.googleEmail, username: '', displayName: '', role: '', token: '' };
    $('app-shell').hidden = true;
    $('view-login').hidden = false;
    if (session.googleEmail) {
      $('google-email').textContent = session.googleEmail;
      $('google-email-line').hidden = false;
      $('username').disabled = false;
      $('password').disabled = false;
      $('app-signin').disabled = false;
    }
    setStatus('app-status', '登入已失效，請重新輸入 App 用戶名同密碼。');
    return true;
  }
  return false;
}
function retryBoxHtml(msg) {
  return '<div class="bg-amber-50 border border-amber-200 text-amber-900 rounded-xl px-4 py-3 text-sm">' +
    '<strong>暫時連唔到後端，登入仍然有效。</strong> ' + esc(msg || '') +
    ' <button type="button" id="retry-load" class="ml-2 px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-lg">再試一次</button></div>';
}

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
function todayMonth(now) {
  var d = now || new Date();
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
function showToast(msg) {
  var el = $('toast');
  if (!el) return;
  $('toastMsg').textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(function () { el.classList.add('hidden'); }, 2800);
}
function refreshIcons() {
  if (window.lucide && window.lucide.createIcons) {
    try { window.lucide.createIcons(); } catch (e) {}
  }
}

// 課稅年度月份次序（4 月至 3 月）。
var MONTH_KEYS = ['2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09',
  '2026-10', '2026-11', '2026-12', '2027-01', '2027-02', '2027-03'];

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
  var body = { action: action };
  if (extra) {
    for (var k in extra) {
      if (Object.prototype.hasOwnProperty.call(extra, k)) body[k] = extra[k];
    }
  }
  // 憑證最後寫，extra 入面同名欄位（例如目標用戶名）唔可以覆寫登入憑證。
  body.googleEmail = session.googleEmail;
  body.username = session.username;
  body.sessionToken = session.token;
  // 2026-12-08 修：後端無回應嗰陣唔好無限等（畫面停喺「提交緊…」）。
  // 90 秒無回應就停低報錯，等 HR 知未入到、可以再試，唔使估。
  var controller = (typeof AbortController !== 'undefined') ? new AbortController() : null;
  var timer = controller ? setTimeout(function () { controller.abort(); }, 90000) : null;
  return fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body),
    signal: controller ? controller.signal : undefined
  }).then(function (resp) {
    if (timer) clearTimeout(timer);
    if (!resp.ok) { var httpErr = new Error('後端 HTTP ' + resp.status + '，請稍後再試。'); httpErr.code = 'network'; throw httpErr; }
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
    if (timer) clearTimeout(timer);
    if (e && e.name === 'AbortError') {
      var toErr = new Error('後端 90 秒無回應，今次未確認入到。登入仍然有效，請先睇下數據有冇更新，無先再提交一次。'); toErr.code = 'network'; throw toErr;
    }
    if (e && e.message && e.message.indexOf('Failed to fetch') !== -1) {
      var netErr = new Error('連唔到後端：請檢查網絡，登入仍然有效，可以再試。');
      netErr.code = 'network';
      throw netErr;
    }
    throw e;
  });
}

// 將檔案讀成 base64（唔連 data: 前綴），俾合約正本／糧單 PDF 上傳用。
// 2026-12-08 修：呢個函數之前漏咗定義，上傳一撳就出錯、畫面永遠停喺「上傳緊…」。
function readFileAsBase64(file) {
  return new Promise(function (resolve, reject) {
    var reader = new FileReader();
    reader.onload = function () {
      var result = String(reader.result || '');
      var comma = result.indexOf(',');
      resolve(comma >= 0 ? result.slice(comma + 1) : result);
    };
    reader.onerror = function () {
      reject(new Error('讀唔到檔案，請再揀一次。'));
    };
    reader.readAsDataURL(file);
  });
}

// ---- 合約自動讀取（2026-12-09 用戶要求新增）----
// PDF 用 pdf.js 讀文字、Word (.docx) 用 mammoth、相片用 Tesseract OCR。
// 只抽科目／分成／時薪／固定金額／生效日期；身份證、銀行戶口、MPF、
// 地址、電話、電郵一律唔抽、唔顯示、唔儲存。
function extractContractText(file) {
  var name = String(file.name || '').toLowerCase();
  if (/\.pdf$/.test(name)) {
    if (!window.pdfjsLib) return Promise.reject(new Error('PDF 讀取工具載入唔到'));
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
    return file.arrayBuffer().then(function (buf) {
      return window.pdfjsLib.getDocument({ data: buf }).promise;
    }).then(function (pdf) {
      var pages = [];
      var chain = Promise.resolve();
      for (var i = 1; i <= pdf.numPages; i++) {
        (function (pageNo) {
          chain = chain.then(function () {
            return pdf.getPage(pageNo).then(function (page) {
              return page.getTextContent();
            }).then(function (tc) {
              pages.push(tc.items.map(function (it) { return it.str; }).join('\n'));
            });
          });
        })(i);
      }
      return chain.then(function () { return pages.join('\n'); });
    });
  }
  if (/\.docx$/.test(name)) {
    if (!window.mammoth) return Promise.reject(new Error('Word 讀取工具載入唔到'));
    return file.arrayBuffer().then(function (buf) {
      return window.mammoth.extractRawText({ arrayBuffer: buf });
    }).then(function (res) { return res.value || ''; });
  }
  if (/\.(jpg|jpeg|png)$/.test(name)) {
    if (!window.Tesseract) return Promise.reject(new Error('OCR 工具載入唔到'));
    return window.Tesseract.recognize(file, 'eng+chi_tra').then(function (res) {
      return (res && res.data && res.data.text) || '';
    });
  }
  return Promise.reject(new Error('只支援 PDF／Word (.docx)／相片合約'));
}

function parseContractText(text) {
  var raw = String(text || '');
  var lines = [];
  var seen = {};
  function add(line) {
    line = String(line || '').replace(/\s+/g, ' ').trim();
    if (!line || seen[line]) return;
    if (/id\/passport|identity|hkid|bank|account no|mpf|address|telephone|phone|email/i.test(line)) return;
    seen[line] = true;
    lines.push(line);
  }
  // 生效日期
  var effectiveDate = null;
  var dm = raw.match(/(?:with effect from|commence on|effective from)\s*(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/i);
  if (dm) {
    effectiveDate = dm[3] + '-' + String(dm[2]).padStart(2, '0') + '-' + String(dm[1]).padStart(2, '0');
  } else {
    var months = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06', jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12' };
    var dm2 = raw.match(/(\d{1,2})(?:st|nd|rd|th)?\s+day of\s+_?([A-Za-z]{3,9})\.?_?\s+(\d{4})/i);
    if (dm2 && months[dm2[2].slice(0, 3).toLowerCase()]) {
      effectiveDate = dm2[3] + '-' + months[dm2[2].slice(0, 3).toLowerCase()] + '-' + String(dm2[1]).padStart(2, '0');
    }
  }
  // 科目
  var subjectWords = ['Maths', 'Math', 'Chinese', 'English', 'Science', 'Humanities', 'Physics', 'Chemistry', 'Biology', 'Economics', 'General Studies'];
  var subjects = [];
  subjectWords.forEach(function (w) {
    if (new RegExp('\\b' + w + '\\b', 'i').test(raw) && subjects.indexOf(w === 'Math' ? 'Maths' : w) === -1) {
      subjects.push(w === 'Math' ? 'Maths' : w);
    }
  });
  // 逐行搵分成比例，連埋上一行科目做上下文
  var rawLines = raw.split(/\n+/).map(function (s) { return s.replace(/\s+/g, ' ').trim(); }).filter(Boolean);
  var context = '';
  rawLines.forEach(function (line) {
    if (/primary|secondary|s1|s2|s3|s4|s5|s6|math|chinese|english|science|humanities|physics|chemistry|biology/i.test(line) &&
        line.length < 90 && !/ratio|split|attendances|below|above/i.test(line)) {
      context = line.replace(/[●•\-–—:：]+$/g, '').trim();
    }
    var tier = line.match(/for\s+(\d+)\s+attendances?\s+or\s+below\s*[:：]?\s*(\d{1,3})\s*\/\s*(\d{1,3})/i);
    var tier2 = line.match(/for\s+(\d+)\s+to\s+(\d+)\s+attendances?\s*[:：]?\s*(\d{1,3})\s*\/\s*(\d{1,3})/i);
    var tier3 = line.match(/for\s+(\d+)\s+attendances?\s+or\s+above\s*[:：]?\s*(\d{1,3})\s*\/\s*(\d{1,3})/i);
    if (tier) { add((context ? context + '：' : '') + '每月出席 ≤' + tier[1] + ' 堂，老師 ' + tier[3] + '%（公司 ' + tier[2] + '%）'); return; }
    if (tier2) { add((context ? context + '：' : '') + '每月出席 ' + tier2[1] + '–' + tier2[2] + ' 堂，老師 ' + tier2[4] + '%（公司 ' + tier2[3] + '%）'); return; }
    if (tier3) { add((context ? context + '：' : '') + '每月出席 ≥' + tier3[1] + ' 堂，老師 ' + tier3[3] + '%（公司 ' + tier3[2] + '%）'); return; }
    var ratio = line.match(/(\d{1,3})\s*\/\s*(\d{1,3})\s+ratio/i) || line.match(/split[^0-9]*(\d{1,3})\s*\/\s*(\d{1,3})/i);
    if (ratio && Number(ratio[1]) + Number(ratio[2]) === 100) {
      add((context ? context + '：' : '') + '固定分成老師 ' + ratio[2] + '%（公司 ' + ratio[1] + '%）');
      return;
    }
    var pct = line.match(/(?:tutor|teacher)[^0-9%]{0,30}(\d{1,3})\s*%/i);
    if (pct && Number(pct[1]) > 0 && Number(pct[1]) < 100) {
      add((context ? context + '：' : '') + '老師 ' + pct[1] + '%');
    }
  });
  // 時薪／固定金額
  var hourly = raw.match(/\$\s?(\d+(?:\.\d+)?)\s*(?:\/|per\s+)(?:hour|小時)/i);
  if (hourly) add('時薪 $' + hourly[1] + '／小時');
  var fixedLesson = raw.match(/\$\s?(\d+(?:\.\d+)?)\s*(?:\/|per\s+)(?:lesson|堂)/i);
  if (fixedLesson) add('固定 $' + fixedLesson[1] + '／堂');
  if (!lines.length) add('（自動讀取搵唔到分成比例，請人手填返合約分成）');
  return { effectiveDate: effectiveDate, subjects: subjects, lines: lines };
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
  setStatus('google-status', '狀態：已登入 Google。');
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
      session.token = data.sessionToken || '';
      saveSession();
      $('password').value = '';
      enterApp();
    })
    .catch(function (e) {
      setStatus('app-status', '登入失敗：' + e.message);
      $('app-signin').disabled = false;
    });
}

function logout() {
  clearSavedSession();
  session.googleEmail = '';
  session.username = '';
  session.displayName = '';
  session.role = '';
  session.token = '';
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
  monthCache = { month: '', data: null };
  state.monthData = null;
  if (window.google && window.google.accounts) {
    try { window.google.accounts.id.disableAutoSelect(); } catch (e) {}
  }
}

// ---------------------------------------------------------------------------
// §4. 狀態、分頁、角色守則
// ---------------------------------------------------------------------------
// 董事只可以睇：每月總覽（總覽與匯入）、糧單、年度薪金總表 & IR56M。
// HR 睇晒。前端按角色隱藏；後端亦會拒絕 HR 專用 action。
var NAV = [
  { id: 'dashboard', roles: ['HR', 'director'] },
  { id: 'audit', roles: ['HR'] },
  { id: 'tutors', roles: ['HR'] },
  { id: 'payslips', roles: ['HR', 'director'] },
  { id: 'annual', roles: ['HR', 'director'] },
  { id: 'automation', roles: ['HR'] },
  { id: 'cg', roles: ['HR'] },
  { id: 'claims', roles: ['HR', 'director'] },
  { id: 'contracts', roles: ['HR'] },
  { id: 'courses', roles: ['HR'] },
  { id: 'settings', roles: ['HR'] }
];

var state = {
  activeTab: 'dashboard',
  payPeriod: '',        // 而家揀緊嘅月份（YYYY-MM）
  defaultMonth: '',     // 最近有數據嘅月份（登入嗰陣探測）
  monthData: null,      // 最後一次 getMonth 結果
  monthMonth: '',
  annualData: null,
  teachersData: null,
  cgData: null,
  changeLog: null,
  selectedPayslipTutor: '',
  payslipBatchMonth: '',
  payslipBatchSelected: [],
  auditFilter: 'all',
  ledgerTutorFilter: 'ALL'
};

var monthCache = { month: '', data: null };
var payslipCache = { month: '', teacher: '', data: null };
var teachersCache = null;
// Sanko 固定堂費即時值（由老師記錄 fixedLessonRate 讀，預設 $300；
// 出合約頁生成合約嗰陣用呢個數，唔寫死 $300。老師詳細頁改完費率會同步更新呢度。）
var sankoRateLive = 300;
var payrollChartInstance = null;

function canView(viewId) {
  for (var i = 0; i < NAV.length; i++) {
    if (NAV[i].id === viewId) return NAV[i].roles.indexOf(session.role) !== -1;
  }
  return false;
}

// 探測最近有數據嘅月份：由今個月開始，向前試最多 8 個月，
// 第一個 getMonth 成功嘅就係預設月份（唔係今日月份——12 月未有數據）。
function probeMonths() {
  var months = [];
  var d = new Date();
  for (var i = 0; i < 8; i++) {
    var y = d.getFullYear(), m = d.getMonth() + 1 - i;
    while (m <= 0) { m += 12; y -= 1; }
    months.push(y + '-' + String(m).padStart(2, '0'));
  }
  var chain = Promise.resolve(null);
  months.forEach(function (m) {
    chain = chain.then(function (found) {
      if (found) return found;
      return api('getMonth', { month: m }).then(function () { return m; })
        .catch(function () { return null; });
    });
  });
  return chain.then(function (found) { return found || todayMonth(); });
}

function enterApp() {
  $('view-login').hidden = true;
  $('app-shell').hidden = false;
  $('user-line').textContent = session.displayName + '（' + session.username + '）';
  var badge = $('role-badge');
  badge.textContent = session.role === 'HR' ? 'HR' : '董事';
  badge.className = 'badge ' + (session.role === 'HR' ? 'hr' : 'director');
  // 董事隱藏 HR 專用分頁（後端亦會拒絕）。
  document.querySelectorAll('#main-nav [data-role="HR"]').forEach(function (b) {
    b.style.display = session.role === 'HR' ? '' : 'none';
  });
  refreshIcons();
  // Edward 待批紅點（建議2）
  api('claims', { op: 'get' }).then(function (res) {
    var badge = $('claimsBadge');
    if (badge && res.pendingApprovalCount > 0) {
      badge.hidden = false; badge.textContent = res.pendingApprovalCount;
    }
  }).catch(function () {});
  // 預設月份自動用當月份（今日年月），唔寫死、唔用最近有數據月份。
  // 最近有數據月份只作「未有紀錄」頁嘅跳轉掣，唔覆寫已揀月份。
  state.payPeriod = todayMonth();
  $('payPeriodInput').value = state.payPeriod;
  switchTab('dashboard');
  probeMonths().then(function (m) {
    state.defaultMonth = m;
    if (state.payPeriod === todayMonth() && state.activeTab === 'dashboard') switchTab('dashboard');
  });
}

function switchTab(tabName) {
  if (!canView(tabName)) tabName = 'dashboard';
  state.activeTab = tabName;
  document.querySelectorAll('section[id^="tab-"]').forEach(function (sec) { sec.classList.add('hidden'); });
  var target = $('tab-' + tabName);
  if (target) target.classList.remove('hidden');
  document.querySelectorAll('.tab-btn').forEach(function (b) {
    b.classList.toggle('active', b.getAttribute('data-tab') === tabName);
  });
  var fn = {
    dashboard: renderDashboard,
    audit: renderAudit,
    tutors: renderTutors,
    payslips: renderPayslips,
    annual: renderAnnual,
    automation: renderAutomation,
    cg: renderCg,
    claims: renderClaims,
    contracts: renderContracts,
    courses: renderCourses,
    settings: renderSettings
  }[tabName];
  if (fn) fn();
  refreshIcons();
}

// 舊 code 叫 showView；新版即係 switchTab。
function showView(viewId) { switchTab(viewId); }

function tabEl(name) { return $('tab-' + name); }
// 將 HTML 寫入而家開緊嘅分頁（兼容舊 render 函數嘅寫法）。
function viewEl(html) {
  var s = tabEl(state.activeTab);
  if (s) s.innerHTML = html;
  return s;
}
function viewError(msg) {
  return '<div class="bg-rose-50 border border-rose-200 text-rose-800 rounded-xl px-4 py-3 text-sm"><strong>出錯：</strong>' + esc(msg) + '</div>';
}
function viewLoading(text) {
  return '<p class="text-sm text-slate-500">' + esc(text || '載入緊…') + '</p>';
}

// ---------------------------------------------------------------------------
// §5. 共用：攞月份數據（有 cache）＋核對徽章
// ---------------------------------------------------------------------------
function loadMonthData(month, force) {
  if (!force && monthCache.month === month && monthCache.data) {
    return Promise.resolve(monthCache.data);
  }
  return api('getMonth', { month: month }).then(function (data) {
    monthCache = { month: month, data: data };
    state.monthData = data;
    state.monthMonth = month;
    updateAuditBadge(data);
    return data;
  });
}

function updateAuditBadge(data) {
  var b = $('auditBadge');
  if (!b) return;
  var red = (data && data.redCount) || 0;
  var yellow = (data && data.yellowCount) || 0;
  var n = red + yellow;
  b.textContent = n;
  b.className = 'ml-1 px-1.5 py-0.5 text-[11px] font-bold rounded-full ' +
    (red > 0 ? 'bg-rose-100 text-rose-700' : (n > 0 ? 'bg-amber-100 text-amber-700' : 'bg-emerald-100 text-emerald-700'));
}

// ---------------------------------------------------------------------------
// §6. 總覽與匯入（Dashboard）— getMonth ＋ 上傳 ＋ calcMonth ＋ 鎖定
// ---------------------------------------------------------------------------
// 由月檔行推斷計薪模式標籤（只用嚟顯示，唔影響計數）。
function lineModeLabel(l) {
  if (!l) return '—';
  var k = l.kind || '';
  if (k === 'sanko-fixed' || k === 'sanko-fixed-300') return 'Sanko 固定 $' + fmt(l.fixedRate != null ? l.fixedRate : 300) + '／堂';
  if (k === 'fixed-amount') return '固定每堂';
  if (k === 'hourly') return '時薪';
  if (k === 'progressive') return '數學累進';
  if (k === 'fixed-split') return '固定分成';
  if (k === 'missing-rule') return '搵唔到規則';
  if (k.indexOf('inperson') === 0) return '實體班';
  if (l.hours) return '實體班';
  return k || '—';
}
function tutorLessons(t) {
  var n = 0;
  (t.lines || []).forEach(function (l) { n += (l.lessons || 0); });
  return n;
}
function tutorSubtotal1dp(t) {
  var s = 0;
  (t.lines || []).forEach(function (l) {
    var v = lineSubtotal(l);
    if (v != null) s += v;
  });
  return Math.round(s * 10) / 10;
}
function tutorHasRed(t) {
  return (t.lines || []).some(function (l) { return l.kind === 'missing-rule'; });
}
function tutorModes(t) {
  var seen = {};
  var out = [];
  (t.lines || []).forEach(function (l) {
    var m = lineModeLabel(l);
    if (!seen[m]) { seen[m] = true; out.push(m); }
  });
  return out;
}

function renderDashboard() {
  var sec = tabEl('dashboard');
  if (!sec) return;
  var month = state.payPeriod || todayMonth();
  sec.innerHTML = viewLoading('載入 ' + monthLabel(month) + '…');
  loadMonthData(month).then(function (data) {
    renderDashboardBody(data);
  }).catch(function (e) {
    if (e.code === 'month-not-found') {
      var def = state.defaultMonth || '';
      sec.innerHTML =
        '<div class="bg-amber-50 border border-amber-200 rounded-2xl p-5 shadow-sm">' +
        '<h2 class="text-base font-bold text-amber-900">' + esc(monthLabel(month)) + ' 未有課堂紀錄。</h2>' +
        '<p class="text-sm text-amber-800 mt-1">呢個月未上傳過上堂記錄。請用上面嘅上傳欄上傳 TP 匯出／EnrollmentDetail_Report，或者轉去有數據嘅月份。</p>' +
        (def && def !== month
          ? '<p class="mt-3"><button type="button" id="goto-default-month" class="px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl">去最近有數據嘅月份（' + esc(monthLabel(def)) + '）</button></p>'
          : '') +
        '</div>';
      renderDashboardUploadBar();
      var gb = $('goto-default-month');
      if (gb) gb.addEventListener('click', function () {
        state.payPeriod = state.defaultMonth;
        $('payPeriodInput').value = state.defaultMonth;
        switchTab('dashboard');
      });
      refreshIcons();
    } else if (handleAuthError(e)) {
      return;
    } else if (e.code === 'network') {
      sec.innerHTML = retryBoxHtml(e.message);
      var rb = $('retry-load');
      if (rb) rb.addEventListener('click', renderDashboard);
    } else {
      sec.innerHTML = viewError(e.message);
    }
  });
}

// 上傳欄（只限 HR）：TP／Enrollment／CG 三種來源，先預覽，核對好先提交。
// 解析＋提交邏輯喺 §15（parseUploadFile／renderUploadPreview／submitUpload）。
function renderDashboardUploadBar() {
  var sec = tabEl('dashboard');
  if (!sec || session.role !== 'HR') return;
  var bar = document.createElement('div');
  bar.id = 'upload-bar';
  bar.innerHTML =
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<div class="flex flex-col lg:flex-row lg:items-center justify-between gap-4">' +
    '<div>' +
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2">' +
    '<i data-lucide="upload-cloud" class="w-5 h-5 text-indigo-600"></i> 每月上傳上堂記錄</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">每月開新月份，唔覆蓋上個月。同一位導師同時教網上及實體班會自動合併入同一張中文糧單。先預覽，核對好先提交。後端會逐行驗證：日期唔啱月份即成批停；課程／導師唔夾成批停；搵唔到分成規則成批停。</p>' +
    '</div>' +
    '<div class="flex flex-wrap items-center gap-2">' +
    '<select id="upload-source" class="px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white">' +
    '<option value="tp">TP 匯出（網上課程）</option>' +
    '<option value="enrollment">EnrollmentDetail_Report（實體／其他）</option>' +
    '<option value="cg">CG／DRAWING EnrollmentDetail_Report</option>' +
    '</select> ' +
    '<span id="cg-project-wrap" hidden><select id="cg-project" class="px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white">' +
    '<option value="CG">CG（60%）</option><option value="DRAWING">DRAWING — Jenny Yeung（65%）</option>' +
    '</select></span> ' +
    '<label for="upload-file" class="cursor-pointer inline-flex items-center gap-1.5 px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-medium rounded-xl shadow-sm transition">' +
    '<i data-lucide="file-up" class="w-4 h-4"></i> 上載報表 (.xlsx/.xls/.csv)</label>' +
    '<input id="upload-file" type="file" accept=".xlsx,.xls,.csv" class="hidden">' +
    '</div></div>' +
    '<div id="upload-file-status" class="mt-3 text-xs text-slate-500">未揀檔案。月份用上面導覽列嘅月份（而家：' + esc(monthLabel(state.payPeriod)) + '）。</div>' +
    '<div id="upload-preview"></div>' +
    '<div id="upload-result"></div>' +
    '</div>';
  sec.insertBefore(bar, sec.firstChild);
  uploadState.source = 'tp';
  uploadState.cgProject = 'CG';
  uploadState.month = state.payPeriod;
  $('upload-source').addEventListener('change', function () {
    uploadState.source = $('upload-source').value;
    $('cg-project-wrap').hidden = uploadState.source !== 'cg';
    $('upload-preview').innerHTML = '';
    $('upload-result').innerHTML = '';
  });
  $('cg-project').addEventListener('change', function () {
    uploadState.cgProject = $('cg-project').value;
  });
  $('upload-file').addEventListener('change', function () {
    var f = $('upload-file').files && $('upload-file').files[0];
    if (f) parseUploadFile(f);
    $('upload-file').value = '';
  });
  refreshIcons();
}


// ---- 核對警示處理 UI（總覽＋核對中心共用，HR 專用）----
function issueActionLabel(it) {
  if (it.type === 'missing-rule') return '加返規則';
  if (it.type === 'unknown-lesson') return '澄清';
  return '已處理／備註';
}
function issueFormHtml(it) {
  var id = esc(it.id);
  var html = '<div class="issue-form mt-2 bg-white border border-slate-200 rounded-lg p-3 space-y-2" data-issue-form="' + id + '" hidden>';
  if (it.type === 'missing-rule') {
    var rules = it.suggestedRules || [];
    if (!rules.length) html += '<p class="text-xs text-rose-700">搵唔到可預填嘅課程行，請去「導師合約與分成」按合約加規則，之後返嚟標記已處理。</p>';
    rules.forEach(function (r, i) {
      html += '<div class="grid grid-cols-1 sm:grid-cols-4 gap-2 text-xs" data-rule-row>' +
        '<label>課程<input data-r="course" value="' + esc(r.course) + '" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
        '<label>每堂學費<input data-r="fee" type="number" min="0" value="' + esc(r.feePerLesson != null ? r.feePerLesson : '') + '" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
        '<label>套票堂數<input data-r="pkg" type="number" min="1" value="' + esc(r.packageLessons != null ? r.packageLessons : '') + '" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
        '<label>分成 %<input data-r="split" type="number" min="1" max="100" value="' + esc(Math.round((r.fixedSplit || 0.6) * 100)) + '" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
        (r.existingRuleId != null ? '<span class="text-emerald-700">規則已入檔（appRuleId ' + esc(r.existingRuleId) + '），確認後重計清除警示。</span>' : '') +
        '<input type="hidden" data-r="existing" value="' + esc(r.existingRuleId != null ? r.existingRuleId : '') + '"></div>';
    });
  } else if (it.type === 'unknown-lesson') {
    var d = it.detail || {};
    html += '<p class="text-xs text-slate-600">嗰行資料：' + esc(d.source || 'TP Student') +
      (d.row ? ' 第 ' + esc(d.row) + ' 行' : '') + (d.when ? '（' + esc(d.when) + '）' : '') +
      (d.event ? '，Event=' + esc(d.event) : '') + '，老師 ' + esc(it.tutorName || '') + '。而家已排除唔計。</p>' +
      '<div class="flex flex-wrap gap-4 text-xs">' +
      '<label class="inline-flex items-center gap-1.5"><input type="radio" name="clarify-count-' + id + '" value="no" checked> 唔計（維持排除）</label>' +
      '<label class="inline-flex items-center gap-1.5"><input type="radio" name="clarify-count-' + id + '" value="yes"> 計呢堂</label></div>' +
      '<div class="grid grid-cols-1 sm:grid-cols-4 gap-2 text-xs">' +
      '<label>科目／課程名<input data-c="course" placeholder="計先要填全名" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
      '<label>每堂學費<input data-c="fee" type="number" min="0" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
      '<label>套票堂數<input data-c="pkg" type="number" min="1" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
      '<label>分成 %<input data-c="split" type="number" min="1" max="100" value="60" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label></div>';
  }
  html += '<label class="block text-xs">備註<input data-issue-note placeholder="處理決定／原因（會留記錄）" class="w-full px-2 py-1.5 border border-slate-300 rounded-lg"></label>' +
    '<div class="flex items-center gap-2"><button type="button" data-issue-submit="' + id + '" class="px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-medium rounded-lg">確認儲存</button>' +
    '<span class="text-xs text-rose-600" data-issue-status></span></div></div>';
  return html;
}
function issueItemHtml(it, isHr, locked) {
  var isRed = (it.level || 'yellow') === 'red';
  var resolved = it.status === 'resolved';
  var html = '<div class="px-3 py-2 rounded-lg ' + (resolved ? 'bg-emerald-50 text-emerald-900 border border-emerald-200' : (isRed ? 'bg-rose-50 text-rose-800 border border-rose-200' : 'bg-amber-50 text-amber-800 border border-amber-200')) + '">' +
    '<div class="flex flex-wrap items-center justify-between gap-2"><span>' +
    '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full ' + (resolved ? 'bg-emerald-100 text-emerald-700' : (isRed ? 'bg-rose-100 text-rose-700' : 'bg-amber-100 text-amber-700')) + '">' + (resolved ? '已處理' : (isRed ? '紅燈' : '黃燈')) + '</span> ' +
    esc(it.message || '') + (it.tutorName ? '（' + esc(it.tutorName) + '）' : '') + '</span>';
  if (isHr && !locked) {
    html += '<span class="flex items-center gap-1.5 shrink-0">';
    if (!resolved) html += '<button type="button" data-issue-toggle="' + esc(it.id) + '" class="px-3 py-1.5 bg-white border border-slate-300 hover:border-indigo-500 text-slate-800 text-xs font-medium rounded-lg">' + issueActionLabel(it) + '</button>';
    html += '<button type="button" data-issue-delete="' + esc(it.id) + '" class="px-3 py-1.5 bg-white border border-rose-300 hover:border-rose-500 text-rose-700 text-xs font-medium rounded-lg">刪除呢項警示</button></span>';
  } else if (locked && !resolved) {
    html += '<span class="text-[11px] text-slate-500">月份已鎖定，要改先解鎖</span>';
  }
  html += '</div>';
  if (resolved && it.resolution) {
    html += '<p class="text-[11px] mt-1 text-emerald-700">處理：' + esc(it.resolution.action || '') +
      (it.resolution.note ? '；' + esc(it.resolution.note) : '') +
      '（' + esc(it.resolution.by || '') + ' ' + esc(String(it.resolution.at || '').slice(0, 10)) + '）</p>';
  }
  if (isHr && !resolved && !locked) html += issueFormHtml(it);
  return html + '</div>';
}
function bindIssueActions(sec, data, rerender) {
  if (!sec || session.role !== 'HR') return;
  sec.querySelectorAll('[data-issue-delete]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var id = btn.getAttribute('data-issue-delete');
      var it = (data.issues || []).filter(function (x) { return x.id === id; })[0];
      if (!confirm('刪除呢項警示？\n\n' + ((it && it.message) || id) + '\n\n只刪警示，唔會改任何計糧數。刪除會留記錄（邊個幾時刪），刪後唔再出現。')) return;
      btn.disabled = true;
      api('deleteIssue', { month: data.month, issueId: id, deleteNote: '' }).then(function (res) {
        showToast('警示已刪除，計糧數不變，全月總數 ' + money(res.grandTotal) + '。');
        loadMonthData(data.month, true).then(rerender);
      }).catch(function (e) { btn.disabled = false; alert('刪除失敗：' + e.message); });
    });
  });
  sec.querySelectorAll('[data-issue-toggle]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var form = sec.querySelector('[data-issue-form="' + btn.getAttribute('data-issue-toggle') + '"]');
      if (form) form.hidden = !form.hidden;
    });
  });
  sec.querySelectorAll('[data-issue-submit]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var id = btn.getAttribute('data-issue-submit');
      var it = (data.issues || []).filter(function (x) { return x.id === id; })[0];
      var form = sec.querySelector('[data-issue-form="' + id + '"]');
      var status = form.querySelector('[data-issue-status]');
      var note = form.querySelector('[data-issue-note]').value.trim();
      var payload = { month: data.month, issueId: id, note: note };
      if (it.type === 'missing-rule') {
        payload.issueAction = 'add-rule';
        payload.rules = [];
        form.querySelectorAll('[data-rule-row]').forEach(function (row) {
          var existing = row.querySelector('[data-r="existing"]').value;
          payload.rules.push({
            tutor: it.tutorName,
            course: row.querySelector('[data-r="course"]').value.trim(),
            feePerLesson: Number(row.querySelector('[data-r="fee"]').value) || null,
            packageLessons: Number(row.querySelector('[data-r="pkg"]').value) || null,
            fixedSplit: Number(row.querySelector('[data-r="split"]').value) / 100,
            existingRuleId: existing === '' ? null : Number(existing)
          });
        });
        if (!payload.rules.length) { status.textContent = '冇可儲存嘅規則。'; return; }
      } else if (it.type === 'unknown-lesson') {
        var count = form.querySelector('input[name="clarify-count-' + id + '"]:checked').value === 'yes';
        payload.issueAction = 'clarify';
        payload.decision = { count: count,
          course: form.querySelector('[data-c="course"]').value.trim(),
          subject: form.querySelector('[data-c="course"]').value.trim(),
          feePerLesson: Number(form.querySelector('[data-c="fee"]').value) || null,
          packageLessons: Number(form.querySelector('[data-c="pkg"]').value) || null,
          fixedSplit: Number(form.querySelector('[data-c="split"]').value) / 100 };
        if (count && (!payload.decision.course || !payload.decision.feePerLesson)) {
          status.textContent = '計呢堂要填課程名同每堂學費，唔可以估。'; return;
        }
      } else {
        payload.issueAction = 'mark-resolved';
      }
      btn.disabled = true; status.textContent = '儲存緊…';
      api('resolveIssue', payload).then(function (res) {
        showToast('警示已處理，全月總數 ' + money(res.grandTotal) + '。');
        loadMonthData(data.month, true).then(rerender);
      }).catch(function (e) {
        btn.disabled = false; status.textContent = '儲存失敗：' + e.message;
      });
    });
  });
}


// ---- 成套優化試行：流程條＋統一問題中心（2026-11 先試）----
function workflowHtml(data) {
  var wf = data.workflow;
  if (!wf || !wf.steps) return '';
  var html = '<div class="mt-3 flex flex-wrap items-center gap-1.5 text-xs">';
  wf.steps.forEach(function (st, i) {
    if (i) html += '<span class="text-slate-300">→</span>';
    html += '<span title="' + esc(st.detail || '') + '" class="px-2.5 py-1 rounded-full font-medium ' +
      (st.done ? 'bg-emerald-100 text-emerald-800' : (wf.currentStep === st.key ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-500')) + '">' +
      (st.done ? '✓ ' : '') + esc(st.label) + '</span>';
  });
  html += '</div>';
  var cur = wf.steps.filter(function (st) { return st.key === wf.currentStep; })[0];
  if (cur && cur.detail) html += '<p class="text-xs text-amber-700 mt-1.5">' + esc(cur.detail) + '</p>';
  return html;
}
function issueCenterHtml(data, isHr) {
  var center = data.issueCenter;
  if (!center || !center.items) return '';
  var others = center.items.filter(function (i) { return i.source !== 'payroll'; });
  var html = '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<h3 class="text-sm font-bold text-slate-900">統一問題中心（試行）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">計糧／Claim／合約問題同一清單：共 ' + fmt(center.counts.total) +
    ' 項，未處理 ' + fmt(center.counts.open) + ' 項（紅 ' + fmt(center.counts.red) + '／黃 ' + fmt(center.counts.yellow) +
    '），已處理 ' + fmt(center.counts.resolved) + ' 項。每項都有處理動作，決定會留記錄。</p>';
  if (!others.length) html += '<p class="text-xs text-emerald-700 mt-2">Claim／合約暫時冇未處理問題。</p>';
  html += '<div class="mt-3 space-y-1 text-xs">';
  others.forEach(function (it) {
    var resolved = it.status === 'resolved';
    html += '<div class="px-3 py-2 rounded-lg ' + (resolved ? 'bg-emerald-50 text-emerald-900 border border-emerald-200' : 'bg-amber-50 text-amber-800 border border-amber-200') + '">' +
      '<div class="flex flex-wrap items-center justify-between gap-2"><span>' +
      '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-white/70">' + esc(it.id) + '</span> ' +
      '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-white/70">' + esc(it.source === 'claim' ? 'Claim' : '合約') + '</span> ' +
      esc(it.message || '') + (it.person ? '（' + esc(it.person) + '）' : '') +
      (it.impactAmount != null ? ' · 影響 ' + money2(it.impactAmount) : '') +
      ' · ' + esc(it.statusLabel || '') + '</span>';
    if (isHr && !resolved && it.type === 'missing-subject-rule' && it.prefill) {
      html += '<div class="flex flex-wrap items-center gap-2 mt-2">' +
        '<span class="text-xs font-semibold">入 ' + esc(it.prefill.subject || '') + ' 分成（老師 %）：</span>' +
        '<input type="number" min="1" max="100" step="1" placeholder="例如 70" data-subject-split="' + esc(it.id) + '" class="w-24 px-2 py-1.5 border border-slate-300 rounded-lg text-sm bg-white">' +
        '<button type="button" data-center-add-rule="' + esc(it.id) + '" class="px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-medium rounded-lg">儲存分成（即生效）</button>' +
        '<span class="text-[11px] text-slate-500">預填：' + esc(it.prefill.tutor) + '／' + esc(it.prefill.course) + '／$' + esc(it.prefill.feePerLesson) + '。唔會估比例，入幾多計幾多；儲存後再上傳嗰個月。</span></div>';
    }
    if (isHr && !data.locked) {
      html += '<span class="flex items-center gap-1.5 shrink-0">';
      if (!resolved) {
      if (it.action && it.action.tab) {
        html += '<button type="button" data-center-goto="' + esc(it.action.tab) + '" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-800 text-xs font-medium rounded-lg shrink-0">' + esc(it.action.label) + '</button>';
      } else {
        html += '<button type="button" data-center-resolve="' + esc(it.id) + '" class="px-3 py-1.5 bg-white border border-slate-300 text-slate-800 text-xs font-medium rounded-lg shrink-0">' + esc(it.action.label) + '</button>';
      }
      }
      html += '<button type="button" data-center-delete="' + esc(it.id) + '" class="px-3 py-1.5 bg-white border border-rose-300 hover:border-rose-500 text-rose-700 text-xs font-medium rounded-lg">刪除呢項警示</button></span>';
    }
    html += '</div>';
    if (resolved && it.resolution) {
      html += '<p class="text-[11px] mt-1 text-emerald-700">處理：' + esc(it.resolution.note || it.resolution.action || '') +
        '（' + esc(it.resolution.by || '') + ' ' + esc(String(it.resolution.at || '').slice(0, 10)) + '）</p>';
    }
    html += '</div>';
  });
  html += '</div></div>';
  return html;
}
function bindIssueCenter(sec, data) {
  if (!sec) return;
  sec.querySelectorAll('[data-center-delete]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var id = btn.getAttribute('data-center-delete');
      var it = ((data.issueCenter && data.issueCenter.items) || []).filter(function (x) { return x.id === id; })[0];
      if (!confirm('刪除呢項警示？\n\n' + ((it && it.message) || id) + '\n\n只刪警示，唔會改任何計糧數。刪除會留記錄（邊個幾時刪），刪後唔再出現。')) return;
      btn.disabled = true;
      api('deleteIssue', { month: data.month, issueId: id, deleteNote: '' }).then(function (res) {
        showToast('警示已刪除，計糧數不變，全月總數 ' + money(res.grandTotal) + '。');
        loadMonthData(data.month, true).then(renderDashboardBody);
      }).catch(function (e) { btn.disabled = false; alert('刪除失敗：' + e.message); });
    });
  });
  sec.querySelectorAll('[data-center-add-rule]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var id = btn.getAttribute('data-center-add-rule');
      var it = ((data.issueCenter && data.issueCenter.items) || []).filter(function (x) { return x.id === id; })[0];
      var inp = sec.querySelector('[data-subject-split="' + id + '"]');
      var pct = inp ? Number(inp.value) : NaN;
      if (!it || !it.prefill) return;
      if (!isFinite(pct) || pct <= 0 || pct > 100) { alert('請入分成 %（1–100），系統唔會估比例。'); return; }
      if (!confirm('確定儲存：' + it.prefill.tutor + ' ' + (it.prefill.subject || '') + ' 老師 ' + pct + '%（課程 ' + it.prefill.course + '，$' + it.prefill.feePerLesson + '／堂）？儲存即生效，之後再上傳嗰個月就計到。')) return;
      btn.disabled = true;
      api('upsertRule', { rule: { tutor: it.prefill.tutor, course: it.prefill.course,
        subject: it.prefill.subject, feePerLesson: it.prefill.feePerLesson,
        packageLessons: it.prefill.packageLessons || 1, kind: 'fixed-split',
        fixedSplit: pct / 100, channel: 'online', effectiveFrom: data.month,
        hasContract: true, countsTowardMaths: 0,
        note: 'HR 喺問題中心入 ' + (it.prefill.subject || '') + ' 分成' } })
      .then(function () {
        return api('resolveCenterIssue', { month: data.month, issueId: id,
          note: '已入 ' + (it.prefill.subject || '') + ' 分成 ' + pct + '%' }).catch(function () { return null; });
      }).then(function () {
        showToast('已儲存 ' + it.prefill.tutor + ' ' + (it.prefill.subject || '') + ' 分成 ' + pct + '%，即生效。請再上傳嗰個月報表。');
        loadMonthData(data.month, true).then(renderDashboardBody);
      }).catch(function (e) { btn.disabled = false; alert('儲存失敗：' + e.message); });
    });
  });
  sec.querySelectorAll('[data-center-goto]').forEach(function (btn) {
    btn.addEventListener('click', function () { switchTab(btn.getAttribute('data-center-goto')); });
  });
  sec.querySelectorAll('[data-center-resolve]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var note = prompt('處理備註（會留記錄，邊個幾時點解）：', '');
      if (note == null) return;
      btn.disabled = true;
      api('resolveCenterIssue', { month: data.month, issueId: btn.getAttribute('data-center-resolve'), note: note })
        .then(function () { loadMonthData(data.month, true).then(renderDashboardBody); })
        .catch(function (e) { btn.disabled = false; alert('儲存失敗：' + e.message); });
    });
  });
}

function renderDashboardBody(data) {
  var sec = tabEl('dashboard');
  if (!sec) return;
  var isHr = session.role === 'HR';
  var locked = !!data.locked;
  var tutors = data.tutors || [];
  var zeroTutors = data.zeroPayslipTutors || [];
  var redCount = data.redCount || 0;
  var yellowCount = data.yellowCount || 0;
  var paidTutors = tutors.filter(function (t) { return (t.totalInt || 0) > 0; }).length;

  var html = '';
  // 月份狀態
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">';
  html += '<div class="flex flex-wrap items-center justify-between gap-3">';
  html += '<div><h2 class="text-base font-bold text-slate-900">' + esc(monthLabel(data.month)) + '　' +
    (locked
      ? '<span class="badge locked">已鎖定</span> <span class="text-xs text-slate-500">已完成計糧，唔俾新增、改、刪課堂紀錄。要改請用「重開月份（解鎖）」，改動會留記錄。</span>'
      : '<span class="badge draft">草稿</span>') + '</h2>';
  html += '<p class="text-xs sm:text-sm text-slate-500 mt-1">支薪期：' + esc((data.payPeriod && data.payPeriod.start) || '') + ' 至 ' +
    esc((data.payPeriod && data.payPeriod.end) || '') + '　出糧日：' +
    esc((data.payPeriod && data.payPeriod.payDay) || '') + '　' +
    (data.threeWayOk
      ? '<span class="badge ok">核對通過</span>'
      : '<span class="badge bad">有紅燈（' + fmt(redCount) + '）</span>') +
    (yellowCount ? '　<span class="badge warn">黃燈 ' + fmt(yellowCount) + ' 項</span>' : '') + '</p></div>';
  html += '</div>';
  if (data.issues && data.issues.length) {
    html += '<div class="mt-3 space-y-1 text-xs">';
    data.issues.forEach(function (it) { html += issueItemHtml(it, isHr, locked); });
    html += '</div>';
  }
  html += workflowHtml(data);
  html += '</div>';
  html += issueCenterHtml(data, isHr);

  // KPI Cards
  html += '<div class="grid grid-cols-2 lg:grid-cols-4 gap-4">';
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm"><div class="text-xs font-medium text-slate-500">本月出糧總額（整數）</div>' +
    '<div class="text-2xl sm:text-3xl font-bold text-indigo-700 mt-1">' + money(data.grandTotal) + '</div>' +
    '<div class="text-xs text-slate-400 mt-1">每科小計 1 位小數相加，再四捨五入至整數</div></div>';
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm"><div class="text-xs font-medium text-slate-500">糧單人數（含 $0 糧單）</div>' +
    '<div class="text-2xl sm:text-3xl font-bold text-slate-900 mt-1">' + fmt(tutors.length + zeroTutors.length) + '</div>' +
    '<div class="text-xs text-slate-400 mt-1">有薪 ' + fmt(paidTutors) + ' 位 · $0 糧單 ' + fmt(zeroTutors.length) + ' 位</div></div>';
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm"><div class="text-xs font-medium text-slate-500">有效課堂（網上＋實體）</div>' +
    '<div class="text-2xl sm:text-3xl font-bold text-slate-900 mt-1">' + fmt(data.validLessons) + '</div>' +
    '<div class="text-xs text-slate-400 mt-1">有薪堂數；試堂／Availability／IT Support 已排除</div></div>';
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm"><div class="text-xs font-medium text-slate-500">自動核對警示</div>' +
    '<div class="text-2xl sm:text-3xl font-bold mt-1 ' + (redCount > 0 ? 'text-rose-600' : (yellowCount > 0 ? 'text-amber-600' : 'text-emerald-600')) + '">' + fmt(redCount + yellowCount) + '</div>' +
    '<div class="text-xs text-slate-400 mt-1">紅燈 ' + fmt(redCount) + ' 項 · 黃燈 ' + fmt(yellowCount) + ' 項</div></div>';
  html += '</div>';

  // Summary Table + Chart
  html += '<div class="grid grid-cols-1 lg:grid-cols-3 gap-6">';
  html += '<div class="lg:col-span-2 bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">';
  html += '<div class="px-5 py-4 border-b border-slate-100 flex items-center justify-between gap-2">' +
    '<h3 class="text-sm font-bold text-slate-900">每位導師本月合併薪金總覽（網上＋實體＋時薪＋固定）</h3>' +
    '<span class="text-xs text-slate-500">點擊導師直接預覽中文糧單</span></div>';
  html += '<div class="overflow-x-auto"><table class="w-full text-left border-collapse text-xs sm:text-sm"><thead>' +
    '<tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
    '<th class="py-3 px-4 font-semibold">正式糧單名</th>' +
    '<th class="py-3 px-3 font-semibold">計薪模式</th>' +
    '<th class="py-3 px-3 font-semibold text-right">節數</th>' +
    '<th class="py-3 px-3 font-semibold text-right">小計參考（1 位小數）</th>' +
    '<th class="py-3 px-4 font-semibold text-right">糧單整數 (HKD)</th>' +
    '<th class="py-3 px-3 font-semibold text-center">狀態</th></tr></thead><tbody>';
  tutors.forEach(function (t) {
    var modes = tutorModes(t);
    var modesHtml = modes.map(function (m) {
      return '<span class="inline-block px-2 py-0.5 text-[11px] rounded-md ' +
        (m === '實體班' ? 'bg-violet-100 text-violet-700' : (m === '搵唔到規則' ? 'bg-rose-100 text-rose-700' : 'bg-slate-100 text-slate-700')) +
        ' mr-1">' + esc(m) + '</span>';
    }).join('') || '<span class="text-slate-400 text-[11px]">本月無堂 ($0)</span>';
    var statusHtml = tutorHasRed(t)
      ? '<span class="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-rose-100 text-rose-700">紅燈</span>'
      : '<span class="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-emerald-100 text-emerald-700">已核對</span>';
    html += '<tr class="hover:bg-indigo-50/40 cursor-pointer transition border-b border-slate-100" data-open-payslip="' + esc(t.formalName) + '">' +
      '<td class="py-2.5 px-4 font-semibold text-slate-900">' + esc(t.formalName) + '</td>' +
      '<td class="py-2.5 px-3">' + modesHtml + '</td>' +
      '<td class="py-2.5 px-3 text-right font-medium text-slate-700">' + fmt(tutorLessons(t)) + '</td>' +
      '<td class="py-2.5 px-3 text-right text-slate-500">' + money1(tutorSubtotal1dp(t)) + '</td>' +
      '<td class="py-2.5 px-4 text-right font-bold ' + ((t.totalInt || 0) > 0 ? 'text-indigo-700' : 'text-slate-400') + '">' + money(t.totalInt) + '</td>' +
      '<td class="py-2.5 px-3 text-center">' + statusHtml + '</td></tr>';
  });
  if (zeroTutors.length) {
    zeroTutors.forEach(function (n) {
      html += '<tr class="border-b border-slate-100"><td class="py-2.5 px-4 font-semibold text-slate-900">' + esc(n) + '</td>' +
        '<td class="py-2.5 px-3"><span class="text-slate-400 text-[11px]">本月無堂 ($0)</span></td>' +
        '<td class="py-2.5 px-3 text-right font-medium text-slate-700">0</td>' +
        '<td class="py-2.5 px-3 text-right text-slate-500">$0.0</td>' +
        '<td class="py-2.5 px-4 text-right font-bold text-slate-400">$0</td>' +
        '<td class="py-2.5 px-3 text-center"><span class="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-emerald-100 text-emerald-700">已核對</span></td></tr>';
    });
  }
  html += '</tbody></table></div></div>';

  html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col">' +
    '<h3 class="text-sm font-bold text-slate-900 mb-3">各導師薪金分佈（HKD）</h3>' +
    '<div class="relative h-72 flex-1"><canvas id="payrollChart"></canvas></div>' +
    '<div class="mt-4 pt-3 border-t border-slate-100 text-xs text-slate-500 space-y-1">' +
    '<div class="flex justify-between"><span>三方對數驗證：</span><span class="font-semibold ' + (data.threeWayOk && redCount === 0 ? 'text-emerald-600' : 'text-rose-600') + '">' +
    (data.threeWayOk && redCount === 0 ? '三方 100% 吻合 ✓' : (redCount > 0 ? '尚有 ' + redCount + ' 項紅燈' : '吻合（含提醒）')) + '</span></div>' +
    '<div class="flex justify-between"><span>進位規則（已拍板）：</span><span class="font-medium text-slate-700">每科小計 1 位小數，總數整數</span></div>' +
    '<div class="flex justify-between"><span>發薪日：</span><span class="font-medium text-slate-700">次月 7 號</span></div>' +
    '</div></div>';
  html += '</div>';

  // HR 專用：計糧操作＋計數明細
  if (isHr) {
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900 mb-3">計糧操作</h3>' +
      '<div class="flex flex-wrap items-center gap-2">' +
      '<button type="button" id="calc-preview" class="px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">計糧預覽（只列差異，唔寫入）</button> ' +
      '<button type="button" id="calc-apply" class="px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">重計並寫入</button> ' +
      (locked
        ? '<button type="button" id="month-unlock" class="px-3.5 py-2 bg-rose-600 hover:bg-rose-700 text-white text-sm font-medium rounded-xl transition">重開月份（解鎖）</button>'
        : '<button type="button" id="month-lock" ' + (data.workflow && !data.workflow.canLock ? 'disabled title="問題未清零唔可以鎖定" class="px-3.5 py-2 bg-slate-300 text-slate-500 text-sm font-medium rounded-xl cursor-not-allowed"' : 'class="px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-medium rounded-xl transition"') + '>完成計糧（鎖定）</button>') +
      '</div><div id="calc-result" class="text-sm text-slate-600 mt-3"></div></div>';

    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900 mb-2">HR 計數明細（只限 HR，董事睇唔到）</h3>' +
      '<p class="text-xs text-slate-500 mb-3">呢度先可以睇每堂學費、手續費、淨學費、分成。呢啲資料絕對唔可以出現喺老師糧單。</p>' +
      '<div class="flex flex-wrap items-center gap-2">' +
      '<button type="button" id="detail-toggle" class="px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">顯示／收起計數明細</button> ' +
      '<button type="button" id="detail-csv" class="px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">匯出 Excel（CSV）</button></div>' +
      '<div id="detail-body" class="mt-3 overflow-x-auto" hidden></div></div>';
  }

  sec.innerHTML = html;
  bindIssueActions(sec, data, renderDashboardBody);
  bindIssueCenter(sec, data);
  renderDashboardUploadBar();

  sec.querySelectorAll('tr[data-open-payslip]').forEach(function (tr) {
    tr.addEventListener('click', function () {
      state.selectedPayslipTutor = tr.getAttribute('data-open-payslip');
      switchTab('payslips');
    });
  });

  // Chart.js bar chart（載入唔到就唔畫，唔阻其他嘢）。
  if (typeof Chart !== 'undefined') {
    var chartData = tutors.filter(function (t) { return (t.totalInt || 0) > 0; });
    var ctx = $('payrollChart');
    if (ctx) {
      if (payrollChartInstance) payrollChartInstance.destroy();
      payrollChartInstance = new Chart(ctx.getContext('2d'), {
        type: 'bar',
        data: {
          labels: chartData.map(function (s) { return s.formalName.split(' ')[0]; }),
          datasets: [{ label: '糧單整數 (HKD)', data: chartData.map(function (s) { return s.totalInt; }), backgroundColor: '#4f46e5', borderRadius: 6 }]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          plugins: { legend: { display: false } },
          scales: { y: { beginAtZero: true, ticks: { callback: function (v) { return '$' + v; } } }, x: { grid: { display: false } } }
        }
      });
    }
  }

  if (isHr) {
    $('calc-preview').addEventListener('click', function () { runCalc(data.month, true); });
    $('calc-apply').addEventListener('click', function () {
      if (!confirm('重計並寫入 ' + monthLabel(data.month) + '？寫入後年度表會按來源規則更新（12 月起自動入年度；11 月及之前要另外批先入年度）。')) return;
      runCalc(data.month, false);
    });
    var lockBtn = $('month-lock');
    if (lockBtn) lockBtn.addEventListener('click', function () {
      if (!confirm('完成計糧並鎖定 ' + monthLabel(data.month) + '？鎖定後唔俾新增、改、刪課堂紀錄。')) return;
      api('lockMonth', { month: data.month }).then(function () { loadMonthData(data.month, true).then(renderDashboardBody); })
        .catch(function (e) { alert('鎖定失敗：' + e.message); });
    });
    var unlockBtn = $('month-unlock');
    if (unlockBtn) unlockBtn.addEventListener('click', function () {
      if (!confirm('重開月份（解鎖）' + monthLabel(data.month) + '？解鎖會留記錄，解鎖後唔會自動重計，請先用計糧預覽睇差異清單。')) return;
      api('unlockMonth', { month: data.month }).then(function () { loadMonthData(data.month, true).then(renderDashboardBody); })
        .catch(function (e) { alert('解鎖失敗：' + e.message); });
    });
    $('detail-toggle').addEventListener('click', function () {
      var d = $('detail-body');
      d.hidden = !d.hidden;
      if (!d.hidden) renderHrDetail(d, data);
    });
    $('detail-csv').addEventListener('click', function () { exportHrDetailCsv(data); });
  }
  refreshIcons();
}

function runCalc(month, preview, confirmDiff) {
  var res = $('calc-result');
  if (res) res.textContent = preview ? '預覽緊…' : '重計緊…';
  api('calcMonth', { month: month, preview: preview, confirmDiff: !!confirmDiff }).then(function (data) {
    var html = '';
    if (preview) {
      html += '<p>預覽：舊全月 ' + money(data.oldGrandTotal) + ' → 新全月 ' + money(data.newGrandTotal) + '。' + esc(data.annualNote || '') + '</p>';
    } else {
      html += '<p>已寫入：全月 ' + money(data.grandTotal) + '，有薪 ' + fmt(data.validLessons) + ' 堂。' + esc(data.annualNote || '') + '</p>';
    }
    if (data.diffs && data.diffs.length) {
      html += '<div class="overflow-x-auto mt-2"><table class="w-full text-left border-collapse text-xs sm:text-sm"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200"><th class="py-2 px-3">老師</th><th class="py-2 px-3 text-right">舊總數</th><th class="py-2 px-3 text-right">新總數</th><th class="py-2 px-3 text-right">差額</th><th class="py-2 px-3">備註</th></tr></thead><tbody>';
      data.diffs.forEach(function (d) {
        html += '<tr class="border-b border-slate-100"><td class="py-2 px-3 font-medium">' + esc(d.tutor) + '</td><td class="py-2 px-3 text-right">' +
          (d.oldTotal != null ? money(d.oldTotal) : '—') + '</td><td class="py-2 px-3 text-right">' +
          (d.newTotal != null ? money(d.newTotal) : '—') + '</td><td class="py-2 px-3 text-right">' +
          (d.diff != null ? money(d.diff) : '—') + '</td><td class="py-2 px-3">' +
          esc(d.message || (d.missingRule ? '有課程搵唔到分成規則' : '')) + '</td></tr>';
      });
      html += '</tbody></table></div>';
    } else {
      html += '<p>零差異。</p>';
    }
    if (res) res.innerHTML = html;
    if (!preview) loadMonthData(month, true).then(renderDashboardBody);
  }).catch(function (e) {
    if (e.code === 'diff-confirm-required' && e.data) {
      var msg = '重計有銀碼差異：全月 ' + money(e.data.oldGrandTotal) + ' → ' + money(e.data.newGrandTotal) + '。\n' +
        (e.data.diffs || []).filter(function (d) { return d.diff; }).map(function (d) {
          return d.tutor + '：' + money(d.oldTotal) + ' → ' + money(d.newTotal) + '（差 ' + money(d.diff) + '）';
        }).join('\n') + '\n\n確認寫入？';
      if (confirm(msg)) { runCalc(month, false, true); return; }
      if (res) res.textContent = '已取消寫入，總數不變。';
      return;
    }
    if (res) res.innerHTML = viewError(e.message);
  });
}

// HR 計數明細表：每堂學費、手續費、淨學費、分成、該科總額（只限 HR）。
function renderHrDetail(container, data) {
  var html = '<table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
    ['老師', '課程', '每堂學費', '套票堂數', '堂數', '每堂手續費', '淨學費／堂', '分成／計法', '該科總額'].map(function (h) { return '<th class="py-2 px-2">' + h + '</th>'; }).join('') +
    '</tr></thead><tbody>';
  (data.tutors || []).forEach(function (t) {
    (t.lines || []).forEach(function (l) {
      var method = '';
      if (l.kind === 'sanko-fixed' || l.kind === 'sanko-fixed-300') {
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
      html += '<tr class="border-b border-slate-100"><td class="py-2 px-2">' + esc(t.formalName) + '</td><td class="py-2 px-2">' + esc(l.course) + '</td>' +
        '<td class="py-2 px-2 text-right">' + (l.feePerLesson != null ? money(l.feePerLesson) : '—') + '</td>' +
        '<td class="py-2 px-2 text-right">' + fmt(l.packageLessons) + '</td>' +
        '<td class="py-2 px-2 text-right">' + fmt(l.lessons) + (l.hours ? '（' + fmt(l.hours, 2) + ' 小時）' : '') + '</td>' +
        '<td class="py-2 px-2 text-right">' + (l.chargePerLesson != null ? money2(l.chargePerLesson) : '—') + '</td>' +
        '<td class="py-2 px-2 text-right">' + (l.netPerLesson != null ? money2(l.netPerLesson) : '—') + '</td>' +
        '<td class="py-2 px-2">' + esc(method) + '</td>' +
        '<td class="py-2 px-2 text-right font-medium">' + money1(lineSubtotal(l)) + '</td></tr>';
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
// §7. 匯出可修改 Excel＋AUDIT（導覽列按鈕）
//      數據來源全部係後端：annual action（年度表）＋而家月份嘅 getMonth。
//      唔用任何寫死喺前端嘅歷史數字。稅表係 IR56M。
// ---------------------------------------------------------------------------
function exportAuditExcel() {
  if (typeof XLSX === 'undefined') {
    showToast('試算表匯出器（SheetJS）載入唔到，請檢查網絡後再試。');
    return;
  }
  var month = state.payPeriod || todayMonth();
  var monthData = (monthCache.month === month) ? monthCache.data : null;
  var pAnnual = api('annual', { year: '2026-27' });
  var pMonth = monthData ? Promise.resolve(monthData) : loadMonthData(month).catch(function () { return null; });
  var pLog = api('getChangeLog', {}).catch(function () { return { entries: [] }; });
  Promise.all([pAnnual, pMonth, pLog]).then(function (res) {
    var annual = res[0], mData = res[1], log = res[2];
    var wb = XLSX.utils.book_new();

    // 年度表：老師／項目 × 月份（4 月至 3 月）＋全年（IR56M）。
    var auditAoa = [['導師／項目'].concat(MONTH_KEYS).concat(['全年 (IR56M)', '上年度', '差額', '差額 %'])];
    (annual.rows || []).forEach(function (r) {
      var row = [r.teacher];
      MONTH_KEYS.forEach(function (m) { row.push((r.months && r.months[m]) || 0); });
      row.push(r.total || 0, (r.baselineTotal != null ? r.baselineTotal : ''), (r.diff != null ? r.diff : ''), (r.diffPct != null ? r.diffPct : ''));
      auditAoa.push(row);
    });
    var totRow = ['單月總數'];
    MONTH_KEYS.forEach(function (m) { totRow.push((annual.monthlyTotals || {})[m] || 0); });
    totRow.push(annual.grandTotal || 0, '', '', '');
    auditAoa.push(totRow);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(auditAoa), '0426-27 薪金例表,AUDIT');

    // 月度總覽（而家月份）。
    if (mData) {
      var summaryRows = (mData.tutors || []).map(function (t) {
        var parts = (t.lines || []).map(function (l) {
          return l.course + ' x' + (l.lessons || 0) + ' = ' + money1(lineSubtotal(l));
        });
        return {
          'Tutor': t.formalName, 'Total Lessons': tutorLessons(t),
          'Subtotal 1dp (HKD)': tutorSubtotal1dp(t),
          'Payslip Rounded (HKD)': t.totalInt, 'Breakdown': parts.join('\n')
        };
      });
      summaryRows.push({ 'Tutor': '總計', 'Total Lessons': mData.validLessons, 'Subtotal 1dp (HKD)': '', 'Payslip Rounded (HKD)': mData.grandTotal, 'Breakdown': '' });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'AUDIT_Summary');
    }

    // 改數紀錄（Audit Trail）。
    var trailRows = (log.entries && log.entries.length ? log.entries : [{ at: '-', by: '-', action: '初始輸出', detail: '無手動改數' }])
      .map(function (en) { return { '時間': en.at || '', '動作': en.action || '', '邊個': en.by || '', '詳情': en.detail || '' }; });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(trailRows), 'Audit_Trail');

    XLSX.writeFile(wb, 'MegaThink_Payroll_AUDIT_' + month + '.xlsx');
    showToast('已匯出可修改 Excel（含 0426-27 AUDIT 及 Audit Trail）');
  }).catch(function (e) {
    showToast('匯出失敗：' + e.message);
  });
}

// ---------------------------------------------------------------------------
// §8. 自動核對中心（只限 HR）— 用 getMonth 嘅 issues＋計數明細
//      呢度係 HR 內部核對畫面，可以睇學費／手續費／分成；董事入唔到呢頁。
//      注意：逐行排除／手動改數冇後端 action（後端以月檔為準），
//      所以呢頁係唯讀核對；要改數請用總覽頁嘅「計糧預覽／重計並寫入」
//      或者重新上傳報表。
// ---------------------------------------------------------------------------
function renderAudit() {
  var sec = tabEl('audit');
  if (!sec) return;
  var month = state.payPeriod || todayMonth();
  sec.innerHTML = viewLoading('載入 ' + monthLabel(month) + ' 核對資料…');
  loadMonthData(month).then(function (data) {
    renderAuditBody(data);
  }).catch(function (e) {
    if (e.code === 'month-not-found') {
      sec.innerHTML = '<div class="bg-amber-50 border border-amber-200 rounded-2xl p-5 shadow-sm"><h2 class="text-base font-bold text-amber-900">' + esc(monthLabel(month)) + ' 未有課堂紀錄。</h2><p class="text-sm text-amber-800 mt-1">請先去「總覽與匯入」上傳報表。</p></div>';
    } else {
      sec.innerHTML = viewError(e.message);
    }
  });
}

function renderAuditBody(data) {
  var sec = tabEl('audit');
  if (!sec) return;
  var redCount = data.redCount || 0;
  var yellowCount = data.yellowCount || 0;
  var issues = data.issues || [];

  var html = '';
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">';
  html += '<div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3"><div>' +
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="shield-alert" class="w-5 h-5 text-rose-600"></i> 自動核對閘口（出糧前必檢）</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">自動排除 Availability、Trial Class、IT Support；搵唔到分成規則會成批停低；所有手動改數會自動寫入改數紀錄。</p></div></div>';
  html += '<div class="grid grid-cols-1 sm:grid-cols-3 gap-3 mt-4">';
  html += '<div class="p-3.5 rounded-xl border ' + (redCount === 0 ? 'bg-emerald-50 border-emerald-200' : 'bg-rose-50 border-rose-200') + '">' +
    '<div class="text-xs font-semibold ' + (redCount === 0 ? 'text-emerald-800' : 'text-rose-800') + '">1. 紅燈阻擋檢查</div>' +
    '<div class="text-xs mt-1 ' + (redCount === 0 ? 'text-emerald-700' : 'text-rose-700') + '">' + (redCount === 0 ? '所有有效堂數均無規則缺失，可以出糧。' : '尚有 ' + redCount + ' 項紅燈阻擋項目需處理。') + '</div></div>';
  html += '<div class="p-3.5 rounded-xl border bg-slate-50 border-slate-200">' +
    '<div class="text-xs font-semibold text-slate-800">2. 三方堂數與金額對數</div>' +
    '<div class="text-xs mt-1 text-slate-600">有效有薪 ' + fmt(data.validLessons) + ' 堂；全月總數 ' + money(data.grandTotal) + '；' + (data.threeWayOk ? '三方吻合。' : '三方未吻合，請核對。') + '</div></div>';
  html += '<div class="p-3.5 rounded-xl border ' + (yellowCount === 0 ? 'bg-emerald-50 border-emerald-200' : 'bg-amber-50 border-amber-200') + '">' +
    '<div class="text-xs font-semibold ' + (yellowCount === 0 ? 'text-emerald-800' : 'text-amber-800') + '">3. 黃燈提醒</div>' +
    '<div class="text-xs mt-1 ' + (yellowCount === 0 ? 'text-emerald-700' : 'text-amber-700') + '">' + (yellowCount === 0 ? '無黃燈提醒。' : '共有 ' + yellowCount + ' 項黃燈提醒（例如無合約課程、數學臨界點）。') + '</div></div>';
  html += '</div></div>';

  // Alerts list
  var filtered = issues.filter(function (a) {
    if (state.auditFilter === 'open') return a.status !== 'resolved';
    if (state.auditFilter === 'resolved') return a.status === 'resolved';
    return state.auditFilter === 'all' || (a.level || 'yellow') === state.auditFilter;
  });
  html += '<div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">' +
    '<div class="px-5 py-4 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">' +
    '<h3 class="text-sm font-bold text-slate-900">異常及需覆核項目明細</h3>' +
    '<div class="flex items-center gap-2 text-xs">' +
    '<button type="button" data-audit-filter="all" class="audit-filter-btn px-2.5 py-1 rounded-lg font-medium ' + (state.auditFilter === 'all' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-600') + '">全部</button>' +
    '<button type="button" data-audit-filter="red" class="audit-filter-btn px-2.5 py-1 rounded-lg font-medium ' + (state.auditFilter === 'red' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-600') + '">紅燈阻擋</button>' +
    '<button type="button" data-audit-filter="yellow" class="audit-filter-btn px-2.5 py-1 rounded-lg font-medium ' + (state.auditFilter === 'yellow' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-600') + '">黃燈提醒</button>' +
    '<button type="button" data-audit-filter="open" class="audit-filter-btn px-2.5 py-1 rounded-lg font-medium ' + (state.auditFilter === 'open' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-600') + '">未處理</button>' +
    '<button type="button" data-audit-filter="resolved" class="audit-filter-btn px-2.5 py-1 rounded-lg font-medium ' + (state.auditFilter === 'resolved' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-600') + '">已處理</button>' +
    '</div></div><div class="divide-y divide-slate-100">';
  if (!filtered.length) {
    html += '<div class="p-8 text-center text-sm text-emerald-600 font-medium">全部核對通過！Trial Class、Availability 與 IT Support 已自動排除，可以安心出糧單。</div>';
  } else {
    filtered.forEach(function (a) {
      html += '<div class="p-4 text-xs">' + issueItemHtml(a, session.role === 'HR', !!data.locked) + '</div>';
    });
  }
  html += '</div></div>';

  // Ledger：逐科計數核對明細（HR 內部，可睇學費／手續費／分成）。
  var tutorNames = (data.tutors || []).map(function (t) { return t.formalName; }).sort();
  html += '<div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">' +
    '<div class="px-5 py-4 border-b border-slate-100 flex flex-wrap items-center justify-between gap-3">' +
    '<h3 class="text-sm font-bold text-slate-900">逐科計數核對明細（網上＋實體班）</h3>' +
    '<select id="ledgerTutorFilter" class="px-3 py-1.5 text-xs sm:text-sm border border-slate-300 rounded-lg bg-white">' +
    '<option value="ALL">全部導師</option>' +
    tutorNames.map(function (n) { return '<option value="' + esc(n) + '"' + (n === state.ledgerTutorFilter ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join('') +
    '</select></div>' +
    '<div class="overflow-x-auto"><table class="w-full text-left border-collapse text-xs"><thead>' +
    '<tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
    '<th class="py-2.5 px-3">導師</th><th class="py-2.5 px-3">課程</th><th class="py-2.5 px-3">計法</th>' +
    '<th class="py-2.5 px-3 text-right">學費／淨額</th><th class="py-2.5 px-3 text-right">分成／時薪</th>' +
    '<th class="py-2.5 px-3 text-right">節數</th><th class="py-2.5 px-3 text-right">該科總額</th></tr></thead>' +
    '<tbody>';
  (data.tutors || []).forEach(function (t) {
    if (state.ledgerTutorFilter !== 'ALL' && t.formalName !== state.ledgerTutorFilter) return;
    (t.lines || []).forEach(function (l) {
      var isRed = l.kind === 'missing-rule';
      var method = '';
      if (l.kind === 'sanko-fixed' || l.kind === 'sanko-fixed-300') method = 'Sanko 固定 $' + fmt(l.fixedRate != null ? l.fixedRate : 300) + '／堂';
      else if (l.kind === 'fixed-amount') method = '固定每堂';
      else if (l.kind === 'hourly') method = '時薪 $' + fmt(l.hourlyRate) + '／小時';
      else if (l.splitUsed != null) method = (l.kind === 'progressive' ? '數學累進 ' : '固定分成 ') + Math.round(l.splitUsed * 100) + '%';
      else if (l.kind === 'missing-rule') method = '搵唔到規則';
      else if (l.rateLabel) method = l.rateLabel;
      else method = (l.kind || '');
      html += '<tr class="border-b border-slate-100 ' + (isRed ? 'bg-rose-50/70' : '') + '">' +
        '<td class="py-2.5 px-3 font-medium text-slate-800">' + esc(t.formalName) + '</td>' +
        '<td class="py-2.5 px-3 font-medium text-slate-800">' + esc(l.course) + '</td>' +
        '<td class="py-2.5 px-3"><span class="inline-block px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-medium">' + esc(lineModeLabel(l)) + '</span></td>' +
        '<td class="py-2.5 px-3 text-right whitespace-nowrap">' + (l.feePerLesson != null ? money(l.feePerLesson) + (l.netPerLesson != null ? ' → ' + money2(l.netPerLesson) : '') : '—') + '</td>' +
        '<td class="py-2.5 px-3 text-right whitespace-nowrap font-medium">' + esc(method) + '</td>' +
        '<td class="py-2.5 px-3 text-right">' + fmt(l.lessons) + (l.hours ? '（' + fmt(l.hours, 2) + ' 小時）' : '') + '</td>' +
        '<td class="py-2.5 px-3 text-right font-bold ' + (isRed ? 'text-rose-600' : 'text-indigo-700') + '">' + money1(lineSubtotal(l)) + '</td></tr>';
    });
  });
  html += '</tbody></table></div>';
  html += '<p class="px-5 py-3 text-xs text-slate-500">警示可以喺上面直接處理；要改其他數，請去「總覽與匯入」用「計糧預覽／重計並寫入」，或者重新上傳報表；所有改動會寫入改數紀錄。</p></div>';

  sec.innerHTML = html;
  bindIssueActions(sec, data, renderAuditBody);
  sec.querySelectorAll('.audit-filter-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      state.auditFilter = btn.getAttribute('data-audit-filter');
      renderAuditBody(data);
    });
  });
  $('ledgerTutorFilter').addEventListener('change', function (e) {
    state.ledgerTutorFilter = e.target.value;
    renderAuditBody(data);
  });
  refreshIcons();
}

// ---------------------------------------------------------------------------
// §9. 導師合約與分成（只限 HR）— getTeachers ＋ 詳細＋新增規則
// ---------------------------------------------------------------------------
var PRIVATE_FIELD_LABELS = {
  hkid: '身份證號碼', bankAccountName: '戶口名', bankAccountNumber: '出糧戶口號碼',
  address: '地址', dateOfBirth: '出生日期', email: '電郵', phone: '電話',
  sex: '性別（M／F）', maritalStatus: '婚姻狀況（1 未婚／喪偶／離婚／分居；2 已婚）',
  spouseName: '配偶姓名', spouseId: '配偶身份證／護照號碼'
};

function renderTutors() {
  var sec = tabEl('tutors');
  if (!sec) return;
  sec.innerHTML =
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col sm:flex-row sm:items-center justify-between gap-4">' +
    '<div><h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="user-cog" class="w-5 h-5 text-indigo-600"></i> 導師專屬合約與分成主檔（跟「導師 × 課程」，新老師必須以合約為準）</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">支援計法：數學累進分成、固定百分比、按年級時薪（Leo 制）、實體班（自備教材 60%／公司教材 $100/hr）、固定每堂（Sanko $300）、固定月薪。新增規則請按合約填寫；無合約嘅課程會顯示黃燈「無合約，人手確認」。</p></div>' +
    '<div class="flex flex-wrap items-center gap-2">' +
    '<button id="btnAddTeacher" type="button" class="inline-flex items-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-medium rounded-xl shadow-sm transition"><i data-lucide="user-plus" class="w-4 h-4"></i> 新增老師</button>' +
    '<button id="btnAddRule" type="button" class="inline-flex items-center gap-1.5 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition"><i data-lucide="user-plus" class="w-4 h-4"></i> 新增分成規則</button>' +
    '</div></div>' +
    // 新老師入職表格（員工 G，2026-12-07）：HR-only（tutors 頁本身只限 HR）。
    // 儲存分兩步：先 upsertTeacher 起老師記錄，再 saveTeachersPrivate 存私人資料
    // （戶口名／出糧戶口號碼用 password 遮住輸入；糧單絕對唔會顯示私人資料）。
    '<div id="add-teacher-form" class="hidden bg-white rounded-2xl border border-emerald-200 p-5 shadow-sm">' +
    '<h3 class="text-base font-bold text-slate-900">新增老師（入職）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">新增之後，記得再按合約喺「新增分成規則」加返佢嘅分成／時薪規則，否則上傳報表嗰陣會彈「搵唔到分成規則」。出糧戶口號碼只存喺老師私人資料，糧單絕對唔會顯示。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-3">' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">姓名（糧單名）*</label>' +
    '<input id="nt-name" type="text" placeholder="例如：Chan Tai Man" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">中文名</label>' +
    '<input id="nt-chinese" type="text" placeholder="可留空" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">職位</label>' +
    '<input id="nt-position" type="text" value="導師" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">科目（逗號分隔）</label>' +
    '<input id="nt-subjects" type="text" placeholder="例如：Maths、Chinese" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">入職日期</label>' +
    '<input id="nt-joindate" type="date" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">別名（逗號分隔，可留空）</label>' +
    '<input id="nt-aliases" type="text" placeholder="例如：CHAN TAI MAN" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">合約預設分成 %（可留空，例如 70 即老師 70%）</label>' +
    '<input id="nt-split" type="number" min="1" max="100" step="1" placeholder="例如：70" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">固定堂費 $／堂（可留空，例如 Sanko 制 300）</label>' +
    '<input id="nt-rate" type="number" min="1" step="1" placeholder="例如：300" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">每月固定薪金 $／月（可留空，例如 3000）</label>' +
    '<input id="nt-fixedsalary" type="number" min="1" step="1" placeholder="例如：3000" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">固定月薪模式</label>' +
    '<select id="nt-fixedmode" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white">' +
    '<option value="replace">代替堂費（成個月就係固定月薪）</option>' +
    '<option value="additional">堂費以外再加（底薪＋堂費）</option></select></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">固定月薪由邊個月起（可留空：有入職日期就用入職月，否則用今個月）</label>' +
    '<input id="nt-fixedfrom" type="month" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div class="sm:col-span-2"><label class="block text-xs font-semibold text-slate-700 mb-1">備註（可留空）</label>' +
    '<input id="nt-notes" type="text" placeholder="例如：合約生效日期、任教科目備註" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '</div>' +
    '<h4 class="text-sm font-bold text-slate-900 mt-4">私人資料（只限 HR，唔會顯示俾董事，糧單唔顯示）</h4>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-2">' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">戶口名</label>' +
    '<input id="nt-bankname" type="text" placeholder="出糧戶口名" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">出糧戶口號碼</label>' +
    '<input id="nt-bankno" type="password" placeholder="出糧戶口號碼" autocomplete="off" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">身份證號碼（選填）</label>' +
    '<input id="nt-hkid" type="password" placeholder="可留空，之後喺詳細頁補入" autocomplete="off" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">地址（選填）</label>' +
    '<input id="nt-address" type="text" placeholder="可留空" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">出生日期（選填）</label>' +
    '<input id="nt-dob" type="date" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">電郵（選填）</label>' +
    '<input id="nt-email" type="text" placeholder="可留空" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">電話（選填）</label>' +
    '<input id="nt-phone" type="text" placeholder="可留空" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '</div>' +
    '<div class="flex flex-wrap items-center gap-2 mt-4">' +
    '<button id="nt-save" type="button" class="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-medium rounded-xl shadow-sm transition">儲存新老師</button>' +
    '<button id="nt-cancel" type="button" class="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">取消</button>' +
    '<span class="text-xs font-medium text-slate-600" id="nt-status"></span></div></div>' +
    '<div class="flex items-center gap-3">' +
    '<div class="relative flex-1 max-w-md"><i data-lucide="search" class="w-4 h-4 text-slate-400 absolute left-3 top-2.5"></i>' +
    '<input id="tutorSearchInput" type="text" placeholder="搜尋導師名稱、別名或科目..." class="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500"></div>' +
    '<span id="tutorCountBadge" class="text-xs font-medium text-slate-500"></span></div>' +
    '<div id="tutorsGrid" class="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4"></div>' +
    '<div id="teacher-detail"></div>';
  $('tutorSearchInput').addEventListener('input', filterTeachers);
  $('btnAddRule').addEventListener('click', function () { openRuleModal(null); });
  $('btnAddTeacher').addEventListener('click', function () {
    var f = $('add-teacher-form');
    if (!f) return;
    f.classList.toggle('hidden');
    if (!f.classList.contains('hidden')) {
      var st = $('nt-status');
      if (st) st.textContent = '';
      f.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  });
  $('nt-save').addEventListener('click', saveNewTeacher);
  $('nt-cancel').addEventListener('click', function () {
    clearAddTeacherForm();
    var f = $('add-teacher-form');
    if (f) f.classList.add('hidden');
  });
  api('getTeachers', {}).then(function (data) {
    teachersCache = data;
    state.teachersData = data;
    renderTeachersBody(data.teachers || []);
  }).catch(function (e) {
    $('tutorsGrid').innerHTML = viewError(e.message);
  });
  refreshIcons();
}

function filterTeachers() {
  if (!teachersCache) return;
  var q = ($('tutorSearchInput').value || '').trim().toLowerCase();
  var list = (teachersCache.teachers || []).filter(function (t) {
    if (!q) return true;
    var hay = [t.payslipName, t.chineseName, (t.subjects || []).join(' '), (t.aliases || []).join(' ')]
      .join(' ').toLowerCase();
    return hay.indexOf(q) !== -1;
  });
  renderTeachersBody(list);
}

function refreshTeachersList() {
  return api('getTeachers', {}).then(function (data) {
    teachersCache = data;
    state.teachersData = data;
    renderTeachersBody(data.teachers || []);
  });
}

function clearAddTeacherForm() {
  ['nt-name', 'nt-chinese', 'nt-subjects', 'nt-joindate', 'nt-aliases',
   'nt-split', 'nt-rate', 'nt-fixedsalary', 'nt-fixedfrom', 'nt-notes', 'nt-bankname', 'nt-bankno',
   'nt-hkid', 'nt-address', 'nt-dob', 'nt-email', 'nt-phone'].forEach(function (id) {
    var el = $(id);
    if (el) el.value = '';
  });
  var pos = $('nt-position');
  if (pos) pos.value = '導師';
  var fm = $('nt-fixedmode');
  if (fm) fm.value = 'replace';
  var st = $('nt-status');
  if (st) st.textContent = '';
}

// 新老師入職儲存（兩步，唔可以調轉）：
//   1) upsertTeacher 起老師主檔記錄（HR-only；重名／缺名會被拒，資料保留唔清走）；
//   2) 有填私人資料先 call saveTeachersPrivate 存戶口名／戶口號碼等
//      （HR-only，存入 teachers-private.json；糧單絕對唔會顯示）。
// 私人資料儲存失敗唔等於老師未新增：老師記錄已經寫入，
// 呢個情況會明確話返俾 HR 知，叫佢去老師詳細頁補入，唔會扮成功。
function saveNewTeacher() {
  var st = $('nt-status');
  var name = ($('nt-name').value || '').trim();
  if (!name) { if (st) st.textContent = '請填老師姓名（糧單名）。'; return; }
  var splitVal = $('nt-split').value;
  var rateVal = $('nt-rate').value;
  var fixedSalaryVal = $('nt-fixedsalary').value;
  var teacher = {
    payslipName: name,
    chineseName: ($('nt-chinese').value || '').trim(),
    position: ($('nt-position').value || '').trim(),
    subjects: ($('nt-subjects').value || '').trim(),
    joinDate: $('nt-joindate').value || null,
    aliases: ($('nt-aliases').value || '').trim(),
    contractDefaultSplit: splitVal === '' ? null : Number(splitVal) / 100,
    fixedLessonRate: rateVal === '' ? null : Number(rateVal),
    // 每月固定薪金（SPEC §19）：有填先傳，模式預設 replace（代替堂費）。
    fixedMonthlySalary: fixedSalaryVal === '' ? null : Number(fixedSalaryVal),
    fixedMonthlyMode: ($('nt-fixedmode') ? $('nt-fixedmode').value : 'replace') || 'replace',
    // 生效月可留空：後端自動計（有入職日期就用入職月，否則用今個月）。
    fixedMonthlyFrom: ($('nt-fixedfrom') ? $('nt-fixedfrom').value : '') || null,
    notes: ($('nt-notes').value || '').trim()
  };
  if (st) st.textContent = '完整性檢查緊…';
  api('completenessCheck', { teacher: Object.assign({}, teacher, { subjects: teacher.subjects ? teacher.subjects.split(/[,、，]/) : [] }),
    private: { bankAccountName: $('nt-bankname').value, bankAccountNumber: $('nt-bankno').value } })
  .then(function (chk) {
    if (!chk.complete && !confirm('資料未齊，缺：' + chk.missing.join('、') + '。\n照儲存？之後要喺問題中心跟進補返。')) {
      if (st) st.textContent = '已取消，請補齊再儲存。缺：' + chk.missing.join('、');
      return null;
    }
    if (st) st.textContent = '新增老師緊…';
    return api('upsertTeacher', { teacher: teacher });
  }).then(function (res) {
    if (!res) return;
    var t = res.teacher;
    var fields = {};
    [['bankAccountName', 'nt-bankname'], ['bankAccountNumber', 'nt-bankno'],
     ['hkid', 'nt-hkid'], ['address', 'nt-address'], ['dateOfBirth', 'nt-dob'],
     ['email', 'nt-email'], ['phone', 'nt-phone']].forEach(function (pair) {
      var el = $(pair[1]);
      var v = el ? el.value : '';
      if (v) fields[pair[0]] = v;
    });
    if (!Object.keys(fields).length) {
      finishAddTeacher(name, false);
      return;
    }
    api('saveTeachersPrivate', { teacherId: t.id, fields: fields }).then(function () {
      finishAddTeacher(name, true);
    }).catch(function (e2) {
      if (st) st.textContent = '老師已新增，但私人資料儲存失敗：' + e2.message +
        '。請去老師詳細頁再入戶口號碼（老師記錄已經喺名單）。';
      refreshTeachersList().catch(function () {});
    });
  }).catch(function (e) {
    if (st) st.textContent = '新增失敗：' + e.message + '（已填資料保留，請改好再試。）';
  });
}

function finishAddTeacher(name, privSaved) {
  var st = $('nt-status');
  if (st) st.textContent = '已新增 ' + name + '。' +
    (privSaved ? '私人資料（戶口等）已儲存，唔會顯示喺糧單。' : '未填私人資料，可以之後喺老師詳細頁補入。') +
    '記得再按合約加返佢嘅分成規則。';
  showToast('已新增老師：' + name);
  clearAddTeacherForm();
  var f = $('add-teacher-form');
  if (f) f.classList.add('hidden');
  refreshTeachersList().catch(function (e) {
    if (st) st.textContent = '已新增 ' + name + '，但名單更新失敗：' + e.message + '。請重新整理呢頁。';
  });
}

function renderTeachersBody(list) {
  var grid = $('tutorsGrid');
  if (!grid) return;
  var badge = $('tutorCountBadge');
  if (badge) badge.textContent = '共 ' + list.length + ' 位導師';
  grid.innerHTML = list.map(function (t) {
    var splitText = t.contractDefaultSplit != null
      ? '合約預設 ' + Math.round(t.contractDefaultSplit * 100) + '%'
      : '按課程規則';
    return '<div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm flex flex-col justify-between">' +
      '<div><div class="flex items-start justify-between gap-2"><div>' +
      '<h4 class="font-bold text-slate-900 text-sm">' + esc(t.payslipName) + (t.chineseName ? ' <span class="text-xs font-normal text-slate-500">' + esc(t.chineseName) + '</span>' : '') + '</h4>' +
      '<p class="text-[11px] text-slate-500">' + esc(t.position || '') + ' · 入職 ' + esc(t.joinDate || '-') + '</p>' +
      '</div>' +
      ((t.status === 'active')
        ? '<span class="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-emerald-100 text-emerald-700">在職</span>'
        : '<span class="px-2 py-0.5 text-[11px] font-semibold rounded-full bg-rose-100 text-rose-700">已離職</span>') +
      '</div>' +
      '<ul class="mt-3 text-xs text-slate-600 space-y-1">' +
      '<li class="flex items-center justify-between gap-2 py-1 border-b border-slate-100"><span class="font-medium text-slate-800">科目</span><span class="text-right">' + esc((t.subjects || []).join('、') || '—') + '</span></li>' +
      '<li class="flex items-center justify-between gap-2 py-1 border-b border-slate-100"><span class="font-medium text-slate-800">分成</span><span class="text-indigo-700 font-medium text-right">' + esc(splitText) + '</span></li>' +
      (t.fixedLessonRate != null
        ? '<li class="flex items-center justify-between gap-2 py-1 border-b border-slate-100"><span class="font-medium text-slate-800">固定堂費（網上）</span><span class="text-indigo-700 font-medium text-right">$' + fmt(t.fixedLessonRate) + '／堂</span></li>'
        : '') +
      (t.fixedMonthlySalary != null
        ? '<li class="flex items-center justify-between gap-2 py-1 border-b border-slate-100"><span class="font-medium text-slate-800">固定月薪</span><span class="text-indigo-700 font-medium text-right">$' + fmt(t.fixedMonthlySalary) + '／月（' + ((t.fixedMonthlyMode || 'replace') === 'additional' ? '堂費以外再加' : '代替堂費') + (t.fixedMonthlyFrom ? '，由 ' + t.fixedMonthlyFrom + ' 起' : (t.joinDate ? '，由 ' + String(t.joinDate).slice(0, 7) + ' 起' : '')) + '）</span></li>'
        : '') +
      '<li class="flex items-center justify-between gap-2 py-1"><span class="font-medium text-slate-800">別名</span><span class="text-right text-slate-500">' + esc((t.aliases || []).join('、') || '—') + '</span></li>' +
      '</ul></div>' +
      '<div class="flex gap-2 mt-3">' +
      '<button type="button" data-teacher-id="' + esc(t.id) + '" class="flex-1 px-2.5 py-1.5 text-xs font-medium bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded-lg">詳細／合約</button>' +
      '<button type="button" data-add-rule="' + esc(t.id) + '" class="flex-1 px-2.5 py-1.5 text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg">新增規則</button>' +
      '</div></div>';
  }).join('');
  grid.querySelectorAll('[data-teacher-id]').forEach(function (b) {
    b.addEventListener('click', function () { loadTeacherDetail(b.getAttribute('data-teacher-id')); });
  });
  grid.querySelectorAll('[data-add-rule]').forEach(function (b) {
    b.addEventListener('click', function () { openRuleModal(b.getAttribute('data-add-rule')); });
  });
}

function loadTeacherDetail(teacherId) {
  var t = null;
  (teachersCache.teachers || []).forEach(function (x) { if (x.id === teacherId) t = x; });
  var box = $('teacher-detail');
  if (!t || !box) return;
  box.innerHTML = viewLoading('載入 ' + t.payslipName + ' 詳細資料…');
  box.scrollIntoView({ behavior: 'smooth', block: 'start' });
  var privP = api('getTeachersPrivate', { teacherId: teacherId }).catch(function () { return { records: [] }; });
  var contractsP = api('contracts', { op: 'list', teacher: t.payslipName }).catch(function () { return { files: [], contracts: [] }; });
  Promise.all([privP, contractsP]).then(function (res) {
    renderTeacherDetail(t, (res[0].records || [])[0] || {}, res[1]);
  }).catch(function (e) {
    box.innerHTML = viewError(e.message);
  });
}

function renderTeacherDetail(t, priv, contractsRes) {
  var box = $('teacher-detail');
  if (!box) return;
  var html = '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm mt-2"><h3 class="text-base font-bold text-slate-900">' + esc(t.payslipName) + '　' +
    (t.status === 'active' ? '<span class="badge ok">在職</span>' : '<span class="badge bad">已離職</span>') + '</h3>';
  html += '<p class="text-sm text-slate-600 mt-1">職位：' + esc(t.position || '') + '　科目：' + esc((t.subjects || []).join('、')) +
    '　入職：' + esc(t.joinDate || '') + '　別名：' + esc((t.aliases || []).join('、') || '—') + '</p>';
  if (t.notes) html += '<p class="text-xs text-slate-500 mt-1">備註：' + esc(t.notes) + '</p>';

  // 合約分成（詳細）：2026-12-09 用戶要求喺每位老師資料詳細睇到合約寫嘅分成。
  html += '<div class="mt-4 rounded-xl border border-indigo-100 bg-indigo-50/50 p-4">' +
    '<h4 class="text-sm font-bold text-slate-900">合約分成（詳細）</h4>';
  var parsedContractLines = [];
  ((contractsRes && contractsRes.contracts) || []).forEach(function (c) {
    if (c.note && c.note.indexOf('合約分成：') === 0) {
      parsedContractLines = c.note.replace('合約分成：', '').split('；').filter(Boolean);
    }
  });
  var splitDetailLines = (t.contractSplitDetail && t.contractSplitDetail.length) ? t.contractSplitDetail : parsedContractLines; // HR 改過嘅合約分成優先顯示
  if (splitDetailLines.length) {
    html += '<ul class="list-disc pl-5 text-sm text-slate-700 mt-2 space-y-1">' +
      splitDetailLines.map(function (line) { return '<li>' + esc(line) + '</li>'; }).join('') +
      '</ul>';
  } else if (t.contractDefaultSplit != null) {
    html += '<p class="text-sm text-slate-700 mt-2">合約預設分成：老師 ' + Math.round(t.contractDefaultSplit * 100) + '%（公司 ' + Math.round((1 - t.contractDefaultSplit) * 100) + '%）。</p>';
  } else {
    html += '<p class="text-sm text-slate-500 mt-2">未入合約分成詳細資料。請上傳合約正本，或者將合約俾 Muse 認資料後入返。</p>';
  }
  if (t.contractEffectiveDate) html += '<p class="text-xs text-slate-500 mt-1">合約生效日期：' + esc(t.contractEffectiveDate) + '</p>';
  html += '<p class="text-xs text-slate-500 mt-2">網上堂分成以扣除手續費後嘅實收金額計；實體堂唔扣手續費。</p>';
  if (session.role === 'HR') {
    html += '<button type="button" id="contract-edit-toggle" class="mt-3 px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">修改合約</button> ' +
      '<button type="button" id="contract-new-btn" class="mt-3 px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-medium rounded-xl transition">出新合約</button>' +
      '<p class="text-xs text-slate-500 mt-1">改完合約資料，撳「出新合約」即去出合約頁，老師名／英文名／戶口名／生效日期同合約分成會預填好，核對後生成 Word／PDF。</p>' +
      '<div id="contract-edit-form" hidden class="mt-3 bg-white border border-slate-200 rounded-xl p-4 space-y-3">' +
      '<p class="text-xs text-slate-600">HR 自己改、自己儲存即生效，唔使經後台。改嘅係合約資料（科目／分成逐行／生效日期）；<strong>計糧規則本身唔會自動改</strong>——如果改咗分成比例，儲存後請同步去「新增規則」改規則，先影響計糧。</p>' +
      '<label class="block text-xs font-semibold text-slate-700">科目（用、分隔，例如 Science、Chemistry、Biology）' +
      '<input id="ce-subjects" type="text" value="' + esc((t.subjects || []).join('、')) + '" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></label>' +
      '<label class="block text-xs font-semibold text-slate-700">合約分成（每行一項，例如：Biology 老師 70%）' +
      '<textarea id="ce-lines" rows="5" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">' + esc(splitDetailLines.join('\n')) + '</textarea></label>' +
      '<label class="block text-xs font-semibold text-slate-700">合約生效日期' +
      '<input id="ce-effective" type="date" value="' + esc(t.contractEffectiveDate || ((t.contracts && t.contracts[0] && t.contracts[0].effectiveDate) || '')) + '" class="mt-1 px-3 py-2 border border-slate-300 rounded-lg text-sm"></label>' +
      '<div class="flex flex-wrap items-center gap-2">' +
      '<button type="button" id="ce-save" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">儲存合約修改</button>' +
      '<button type="button" id="ce-cancel" class="px-4 py-2 bg-white border border-slate-300 text-slate-700 text-sm font-medium rounded-xl transition">取消</button>' +
      '<button type="button" id="ce-goto-rule" class="px-4 py-2 bg-amber-50 border border-amber-300 text-amber-800 text-sm font-medium rounded-xl transition">同步改計糧規則（新增規則）</button>' +
      '<span class="text-xs text-slate-500" id="ce-status"></span></div></div>';
  }
  html += '</div>';

  // 離職開關
  html += '<p class="text-sm mt-4"><strong>標記離職／恢復在職：</strong> ' +
    (t.status === 'active' ? '而家係在職。' : '而家係已離職（唔計薪、唔出糧單，歷史糧單保留）。') +
    '<br><button type="button" id="teacher-status-toggle" class="mt-2 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">' +
    (t.status === 'active' ? '標記離職' : '恢復在職') + '</button> ' +
    '<span class="text-xs text-slate-500" id="teacher-status"></span></p>';

  // 固定堂費：有 fixedLessonRate 嘅老師先顯示（而家得 Sanko Tsang $300）。
  if (t.fixedLessonRate != null) {
    var curRate = Number(t.fixedLessonRate);
    html += '<p class="text-sm mt-4"><strong>固定堂費（網上）：</strong> <span id="teacher-rate-current">而家 $' + curRate + '／堂。</span>' +
      '<br><label class="text-sm">新費率 $ <input type="number" id="teacher-rate-input" min="1" step="1" value="' + curRate + '" class="w-24 px-2 py-1 border border-slate-300 rounded-lg text-sm"></label>／堂 ' +
      '<button type="button" id="teacher-rate-save" class="mt-2 px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">儲存費率</button> ' +
      '<span class="text-xs text-slate-500" id="teacher-rate-status"></span>' +
      '<br><span class="text-xs text-slate-500">改完只影響之後計嘅月份（下次計糧／上傳嗰陣用新費率）；已鎖定／已入表嘅月份唔會自動重計，要重開月份再重計。Sanko 網上所有堂一律用呢個費率，唔扣手續費，唔計入數學累計。</span></p>';
  }

  // 每月固定薪金（SPEC §19）：全部老師都顯示，HR 可以設定／更改／取消。
  // 預設 replace（代替堂費）；additional 係堂費以外再加。改完只影響之後計嘅月份。
  var curFixed = (t.fixedMonthlySalary != null) ? Number(t.fixedMonthlySalary) : null;
  var curFixedMode = t.fixedMonthlyMode || 'replace';
  var curFixedFrom = t.fixedMonthlyFrom || (t.joinDate ? String(t.joinDate).slice(0, 7) : null);
  html += '<p class="text-sm mt-4"><strong>每月固定薪金：</strong> <span id="teacher-fixed-current">' +
    (curFixed == null ? '未設定。' : '而家 $' + curFixed + '／月（' + (curFixedMode === 'additional' ? '堂費以外再加' : '代替堂費') + (curFixedFrom ? '，由 ' + curFixedFrom + ' 起' : '') + '）。') + '</span>' +
    '<br><label class="text-sm">新金額 $ <input type="number" id="teacher-fixed-input" min="0" step="1" value="' + (curFixed == null ? '' : curFixed) + '" placeholder="留空＝取消" class="w-28 px-2 py-1 border border-slate-300 rounded-lg text-sm"></label>／月 ' +
    '<label class="text-sm">模式 <select id="teacher-fixed-mode" class="px-2 py-1 border border-slate-300 rounded-lg text-sm bg-white">' +
    '<option value="replace"' + (curFixedMode === 'replace' ? ' selected' : '') + '>代替堂費</option>' +
    '<option value="additional"' + (curFixedMode === 'additional' ? ' selected' : '') + '>堂費以外再加</option></select></label> ' +
    '<label class="text-sm">由 <input type="month" id="teacher-fixed-from" value="' + (curFixedFrom || '') + '" class="px-2 py-1 border border-slate-300 rounded-lg text-sm"></label> 起 ' +
    '<button type="button" id="teacher-fixed-save" class="mt-2 px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">儲存固定月薪</button> ' +
    '<span class="text-xs text-slate-500" id="teacher-fixed-status"></span>' +
    '<br><span class="text-xs text-slate-500">留空金額＝取消固定月薪（之後按堂計）。生效月留空＝自動（有入職日期用入職月，否則用設定嗰個月）。改完只影響之後計嘅月份；已鎖定／已入表嘅月份唔會自動重計，要重開月份再重計。固定月薪計入月總同年度總數（online）。</span></p>';

  // 敏感資料（只限 HR，2026-12-31）：HR 睇到完整資料、自己改自己儲存；
  // 預設顯示，可撳「遮住」；董事唔渲染呢區，後端亦 HR-only，糧單唔顯示。
  if (session.role === 'HR') {
    html += '<h4 class="text-sm font-bold text-slate-900 mt-5">私人資料（只限 HR，董事睇唔到，糧單唔顯示）</h4>' +
      '<p class="text-xs text-slate-500">戶口名、戶口號碼、身份證、地址、出生日期、電話、電郵完整顯示俾 HR 核對，改完撳儲存即生效。旁邊有人就撳「遮住」。</p>' +
      '<button type="button" id="priv-toggle" class="mt-2 px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-medium rounded-lg transition">遮住敏感資料</button>' +
      '<table class="w-full text-left border-collapse text-xs sm:text-sm mt-2"><tbody>';
    Object.keys(PRIVATE_FIELD_LABELS).forEach(function (f) {
      var val = priv[f];
      var sensitive = (f === 'hkid' || f === 'bankAccountNumber' || f === 'spouseId');
      html += '<tr class="border-b border-slate-100"><th class="py-2 px-2 w-48 text-slate-600 font-medium">' + esc(PRIVATE_FIELD_LABELS[f]) + '</th><td class="py-2 px-2">' +
        '<input type="text" autocomplete="off" data-priv-field="' + esc(f) + '"' + (sensitive ? ' data-priv-sensitive="1"' : '') +
        ' value="' + esc(val == null ? '' : val) + '" placeholder="未填" class="w-full max-w-md px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm">' +
        (val ? ' <span class="text-xs text-slate-400">已填</span>' : ' <span class="text-xs text-slate-400">未填</span>') + '</td></tr>';
    });
    html += '</tbody></table>' +
      '<button type="button" id="priv-save" class="mt-3 px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">儲存私人資料</button> ' +
      '<span class="text-xs text-slate-500" id="priv-save-status"></span>';
  }

  // 合約正本
  var files = contractsRes.files || [];
  var metas = contractsRes.contracts || t.contracts || [];
  html += '<h4 class="text-sm font-bold text-slate-900 mt-5">合約檔案（正本）</h4>';
  if (!files.length && !metas.length) html += '<p class="text-xs text-slate-500">未有合約檔案。</p>';
  if (metas.length) {
    html += '<table class="w-full text-left border-collapse text-xs mt-2"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200"><th class="py-2 px-2">生效日期</th><th class="py-2 px-2">渠道</th><th class="py-2 px-2">備註</th></tr></thead><tbody>';
    metas.forEach(function (c) {
      html += '<tr class="border-b border-slate-100"><td class="py-2 px-2">' + esc(c.effectiveDate || '') + '</td><td class="py-2 px-2">' + esc(c.channel || '') + '</td><td class="py-2 px-2">' + esc(c.note || '') + '</td></tr>';
    });
    html += '</tbody></table>';
  }
  if (files.length) {
    html += '<ul class="text-xs text-slate-600 mt-2 space-y-1">' + files.map(function (f) {
      return '<li>' + esc(f.fileName) + '（' + esc(f.mimeType || '') + '，' + fmt(f.size) + ' bytes）' +
        ' <button type="button" class="text-indigo-600 hover:underline" data-contract-download="' + esc(f.fileId) + '">下載</button>' +
        ' <button type="button" class="text-rose-600 hover:underline" data-contract-delete="' + esc(f.fileId) + '">刪除</button></li>';
    }).join('') + '</ul>';
  }
  html += '<p class="text-sm mt-3"><label class="inline-flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs sm:text-sm font-medium rounded-xl cursor-pointer transition">上傳合約正本（PDF／Word／相片）<input type="file" id="contract-upload" accept=".pdf,.doc,.docx,.jpg,.jpeg,.png" class="hidden"></label> ' +
    '<label class="text-sm">生效日期 <input type="date" id="contract-effective" class="px-2 py-1.5 border border-slate-300 rounded-lg text-sm"></label> ' +
    '<label class="text-sm">渠道 <select id="contract-channel" class="px-2 py-1.5 border border-slate-300 rounded-lg text-sm"><option value="online">網上</option><option value="inperson">實體</option><option value="fixed">固定項目</option></select></label> ' +
    '<span class="text-xs text-slate-500" id="contract-upload-status"></span></p>' +
    '<p class="text-xs text-slate-500">上傳合約會自動讀取科目、分成比例、時薪／固定金額同生效日期（PDF／Word 直接讀文字，相片用 OCR）。讀完會先俾 HR 核對，確認先上傳同儲存。身份證、銀行戶口、MPF、地址、電話一律唔會抽出或顯示。</p>' +
    '<div id="contract-parse-preview"></div>';
  html += '<p class="mt-3"><button type="button" class="px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition" id="copy-split-btn">抄返其他老師嘅分成（去「其他課程」加規則）</button></p>';
  html += '</div>';
  box.innerHTML = html;

  var ceToggle = $('contract-edit-toggle');
  if (ceToggle) ceToggle.addEventListener('click', function () {
    var form = $('contract-edit-form'); if (form) form.hidden = !form.hidden;
  });
  var newContractBtn = $('contract-new-btn');
  if (newContractBtn) newContractBtn.addEventListener('click', function () {
    // 用最新改緊／已儲存嘅合約資料預填出合約頁，HR 核對先生成。
    var linesEl = $('ce-lines'), effEl = $('ce-effective');
    var lines = linesEl ? linesEl.value.split('\n').map(function (x) { return x.trim(); }).filter(Boolean) : splitDetailLines;
    var eff = effEl ? effEl.value : (t.contractEffectiveDate || '');
    state.contractPrefill = buildContractPrefill(t, priv, lines, eff);
    switchTab('contracts');
  });
  var ceCancel = $('ce-cancel');
  if (ceCancel) ceCancel.addEventListener('click', function () { $('contract-edit-form').hidden = true; });
  var ceRule = $('ce-goto-rule');
  if (ceRule) ceRule.addEventListener('click', function () { openRuleModal(t.id); });
  var ceSave = $('ce-save');
  if (ceSave) ceSave.addEventListener('click', function () {
    var subjects = $('ce-subjects').value.split(/[,、，]/).map(function (x) { return x.trim(); }).filter(Boolean);
    var lines = $('ce-lines').value.split('\n').map(function (x) { return x.trim(); }).filter(Boolean);
    var eff = $('ce-effective').value || '';
    var st = $('ce-status');
    if (!subjects.length) { st.textContent = '科目唔可以空白。'; return; }
    if (!lines.length) { st.textContent = '合約分成最少一行。'; return; }
    if (!confirm('確定儲存 ' + t.payslipName + ' 合約修改？科目：' + subjects.join('、') + '；分成：' + lines.join('；') + (eff ? '；生效 ' + eff : '') + '。\n注意：計糧規則本身唔會自動改，改咗比例要同步去「新增規則」改。')) return;
    ceSave.disabled = true; st.textContent = '儲存緊…';
    api('updateTeacherContract', { tutorId: t.id, subjects: subjects,
      contractSplitDetail: lines, contractEffectiveDate: eff }).then(function (res) {
      (teachersCache.teachers || []).forEach(function (x) {
        if (x.id === t.id) { x.subjects = res.subjects; x.contractSplitDetail = res.contractSplitDetail; x.contractEffectiveDate = res.contractEffectiveDate; }
      });
      t.subjects = res.subjects; t.contractSplitDetail = res.contractSplitDetail; t.contractEffectiveDate = res.contractEffectiveDate;
      showToast('合約已儲存，即時更新。記得同步改計糧規則（如改咗比例）。');
      filterTeachers(); loadTeacherDetail(t.id);
    }).catch(function (e) { ceSave.disabled = false; st.textContent = '儲存失敗：' + e.message + '（已填資料保留）'; });
  });

  var privToggle = $('priv-toggle');
  if (privToggle) privToggle.addEventListener('click', function () {
    var hide = privToggle.textContent.indexOf('遮住') === 0;
    box.querySelectorAll('[data-priv-sensitive]').forEach(function (inp) { inp.type = hide ? 'password' : 'text'; });
    privToggle.textContent = hide ? '顯示敏感資料' : '遮住敏感資料';
  });
  if ($('priv-save')) $('priv-save').addEventListener('click', function () {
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

  var fixedSaveBtn = $('teacher-fixed-save');
  if (fixedSaveBtn) fixedSaveBtn.addEventListener('click', function () {
    var inp = $('teacher-fixed-input');
    var raw = inp ? inp.value : '';
    var mode = $('teacher-fixed-mode') ? $('teacher-fixed-mode').value : 'replace';
    var fromEl = $('teacher-fixed-from');
    var fromVal = fromEl ? fromEl.value : '';
    var st = $('teacher-fixed-status');
    var val = raw === '' ? null : Number(raw);
    if (val != null && (!isFinite(val) || val <= 0)) {
      if (st) st.textContent = '金額要係正數，留空就係取消。';
      return;
    }
    if (val === curFixed && mode === curFixedMode && fromVal === (curFixedFrom || '')) {
      if (st) st.textContent = '無變，唔使儲存。';
      return;
    }
    var msg = val == null
      ? '確定取消 ' + t.payslipName + ' 嘅固定月薪？之後按堂計。只影響之後計嘅月份。'
      : '確定將 ' + t.payslipName + ' 嘅固定月薪改為 $' + val + '／月（' + (mode === 'additional' ? '堂費以外再加' : '代替堂費') + (fromVal ? '，由 ' + fromVal + ' 起' : '') + '）？只影響之後計嘅月份，已鎖定／已入表嘅月份唔會自動重計。';
    if (!confirm(msg)) return;
    if (st) st.textContent = '儲存緊…';
    api('setTeacherFixedMonthly', { tutorId: t.id, fixedMonthlySalary: val, fixedMonthlyMode: mode, fixedMonthlyFrom: fromVal || null }).then(function (res) {
      var label = res.fixedMonthlySalary == null ? '未設定。' : '而家 $' + res.fixedMonthlySalary + '／月（' + (res.fixedMonthlyMode === 'additional' ? '堂費以外再加' : '代替堂費') + (res.fixedMonthlyFrom ? '，由 ' + res.fixedMonthlyFrom + ' 起' : '') + '）。';
      if (st) st.textContent = '已儲存：固定月薪 ' + (res.fixedMonthlySalary == null ? '已取消' : '$' + res.fixedMonthlySalary + '／月') + '。只影響之後計嘅月份。';
      var cur = $('teacher-fixed-current');
      if (cur) cur.textContent = label;
      curFixed = res.fixedMonthlySalary;
      curFixedMode = res.fixedMonthlyMode || 'replace';
      curFixedFrom = res.fixedMonthlyFrom || null;
      (teachersCache.teachers || []).forEach(function (x) {
        if (x.id === t.id) {
          if (res.fixedMonthlySalary == null) { delete x.fixedMonthlySalary; delete x.fixedMonthlyMode; }
          else { x.fixedMonthlySalary = res.fixedMonthlySalary; x.fixedMonthlyMode = res.fixedMonthlyMode; }
        }
      });
      if (res.fixedMonthlySalary == null) { delete t.fixedMonthlySalary; delete t.fixedMonthlyMode; }
      else { t.fixedMonthlySalary = res.fixedMonthlySalary; t.fixedMonthlyMode = res.fixedMonthlyMode; }
      filterTeachers();
    }).catch(function (e) {
      if (st) st.textContent = '儲存失敗：' + e.message;
    });
  });

  var cu = $('contract-upload');
  if (cu) cu.addEventListener('change', function () {
    var f = cu.files && cu.files[0];
    if (!f) return;
    var st = $('contract-upload-status');
    var preview = $('contract-parse-preview');
    if (st) st.textContent = '讀取合約內容緊…（相片 OCR 可能要等一陣）';
    extractContractText(f).then(function (text) {
      var parsed = parseContractText(text);
      if (parsed.effectiveDate && !$('contract-effective').value) {
        $('contract-effective').value = parsed.effectiveDate;
      }
      if (st) st.textContent = '已讀取，請核對下面資料先確認上傳。';
      if (!preview) return;
      preview.innerHTML =
        '<div class="mt-3 rounded-xl border border-amber-200 bg-amber-50 p-4">' +
        '<h4 class="text-sm font-bold text-amber-900">自動讀取結果 — 請核對（可以改）</h4>' +
        '<p class="text-xs text-amber-800 mt-1">檔案：' + esc(f.name) +
        (parsed.subjects.length ? '　科目：' + esc(parsed.subjects.join('、')) : '') +
        (parsed.effectiveDate ? '　生效日期：' + esc(parsed.effectiveDate) : '') + '</p>' +
        '<label class="block text-xs font-semibold text-slate-700 mt-3">合約分成（每行一項，確認後會儲存喺老師詳細頁）' +
        '<textarea id="contract-parsed-lines" rows="6" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white">' +
        esc(parsed.lines.join('\n')) + '</textarea></label>' +
        '<p class="text-xs text-slate-500 mt-2">注意：呢度儲存嘅係合約分成詳細資料俾 HR 查看；計糧用嘅分成規則如果係新課程，仍然要喺「新增規則」按課程名加入，系統唔會自己估課程名。</p>' +
        '<div class="flex flex-wrap gap-2 mt-3">' +
        '<button type="button" id="contract-confirm-upload" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">確認無誤，上傳並儲存分成</button>' +
        '<button type="button" id="contract-cancel-upload" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">取消</button>' +
        '<span class="text-xs text-slate-500" id="contract-confirm-status"></span></div></div>';
      $('contract-cancel-upload').addEventListener('click', function () {
        preview.innerHTML = '';
        if (st) st.textContent = '已取消，未上傳。';
        cu.value = '';
      });
      $('contract-confirm-upload').addEventListener('click', function () {
        var cst = $('contract-confirm-status');
        var lines = $('contract-parsed-lines').value.split('\n').map(function (s) { return s.trim(); }).filter(Boolean);
        if (cst) cst.textContent = '上傳緊…';
        readFileAsBase64(f).then(function (b64) {
          return api('contracts', {
            op: 'upload', teacher: t.payslipName, fileName: f.name,
            mimeType: f.type || 'application/octet-stream', contentBase64: b64,
            channel: $('contract-channel').value,
            effectiveDate: $('contract-effective').value || parsed.effectiveDate || null,
            note: lines.length ? '合約分成：' + lines.join('；') : ''
          });
        }).then(function () {
          if (st) st.textContent = '已上傳，合約分成已儲存。';
          loadTeacherDetail(t.id);
        }).catch(function (e) {
          if (cst) cst.textContent = '上傳失敗：' + e.message;
        });
      });
    }).catch(function (e) {
      if (st) st.textContent = '讀取失敗：' + e.message + '。可以再試，或者將合約俾 Muse 認資料。';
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
  if (csb) csb.addEventListener('click', function () { switchTab('courses'); });
  refreshIcons();
}

// ---------------------------------------------------------------------------
// §10. 新增分成規則 Modal — 經後端 upsertRule 即刻寫入 split-rules.json
//      規則跟「導師 × 課程 × 學費」配對；無合約嘅話，之後上傳會顯示黃燈
//      「無合約，人手確認」，HR 確認先入數。
// ---------------------------------------------------------------------------
var modalRuleTeacherId = null;

function openRuleModal(teacherId) {
  modalRuleTeacherId = teacherId || null;
  var teachers = (teachersCache && teachersCache.teachers) || [];
  var t = teacherId ? teachers.filter(function (x) { return x.id === teacherId; })[0] : null;
  $('modalTitle').textContent = t ? '新增分成規則：' + t.payslipName : '新增分成規則';
  $('modalBody').innerHTML =
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3">' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">老師 *</label>' +
    '<select id="rm-teacher" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">' +
    teachers.map(function (x) { return '<option value="' + esc(x.id) + '"' + (t && x.id === t.id ? ' selected' : '') + '>' + esc(x.payslipName) + '</option>'; }).join('') +
    '</select></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">課程名 *（照報表寫全名）</label>' +
    '<input id="rm-course" type="text" placeholder="例如：English Mock-017-(P1 - P6)-HKD450/lesson" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">計法 *</label>' +
    '<select id="rm-method" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">' +
    '<option value="fixed-split">固定百分比分成</option>' +
    '<option value="progressive">數學累進分成（≤15 堂 50%、16–35 堂 55%、≥36 堂 60%）</option>' +
    '<option value="fixed-amount">固定每堂金額</option>' +
    '<option value="hourly">時薪制</option>' +
    '</select></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">數值 *（分成填 %，例如 60；固定／時薪填金額）</label>' +
    '<input id="rm-value" type="number" min="0" step="1" value="60" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">每堂學費（HKD，可留空由報表攞）</label>' +
    '<input id="rm-fee" type="number" min="0" step="1" placeholder="例如 450" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div><label class="block text-xs font-semibold text-slate-700 mb-1">生效月份</label>' +
    '<input id="rm-effective" type="month" value="' + esc(state.payPeriod || todayMonth()) + '" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm"></div>' +
    '<div class="flex items-center gap-4">' +
    '<label class="inline-flex items-center gap-1.5 text-xs text-slate-700"><input id="rm-contract" type="checkbox" checked class="rounded border-slate-300 text-indigo-600"> 有合約</label>' +
    '<label class="inline-flex items-center gap-1.5 text-xs text-slate-700"><input id="rm-maths" type="checkbox" class="rounded border-slate-300 text-indigo-600"> 計入數學累計</label>' +
    '</div></div>' +
    '<div class="bg-slate-50 border border-slate-200 rounded-xl p-3 space-y-2.5">' +
    '<div class="text-xs font-semibold text-slate-600">一鍵套用合約範本（再按實際課程名微調）：</div>' +
    '<div class="flex flex-wrap gap-2">' +
    '<button type="button" data-tpl="sophia" class="tpl-btn px-2.5 py-1 text-xs bg-white border border-slate-300 hover:border-indigo-500 rounded-lg font-medium">Sophia 網上合約（固定 60%）</button>' +
    '<button type="button" data-tpl="leo" class="tpl-btn px-2.5 py-1 text-xs bg-white border border-slate-300 hover:border-indigo-500 rounded-lg font-medium">Leo 數學累進＋按年級時薪</button>' +
    '<button type="button" data-tpl="fixed_lesson" class="tpl-btn px-2.5 py-1 text-xs bg-white border border-slate-300 hover:border-indigo-500 rounded-lg font-medium">固定每堂（$300/堂）</button>' +
    '</div></div>' +
    '<p class="text-xs text-slate-500">寫入後下個月上傳報表會自動用新規則計。無合約嘅規則，上傳嗰陣會顯示黃燈「無合約，人手確認」，HR 確認先入數。</p>' +
    '<p class="text-xs font-medium text-rose-600" id="rm-status"></p>';
  document.querySelectorAll('#modalBody .tpl-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var tpl = btn.getAttribute('data-tpl');
      if (tpl === 'sophia') {
        $('rm-method').value = 'fixed-split'; $('rm-value').value = 60;
        $('rm-contract').checked = true; $('rm-maths').checked = false;
      } else if (tpl === 'leo') {
        $('rm-method').value = 'progressive'; $('rm-value').value = '';
        $('rm-contract').checked = true; $('rm-maths').checked = true;
      } else if (tpl === 'fixed_lesson') {
        $('rm-method').value = 'fixed-amount'; $('rm-value').value = 300;
        $('rm-contract').checked = false; $('rm-maths').checked = false;
      }
      showToast('已套用範本，請核對課程名同數值。');
    });
  });
  $('tutorModal').classList.remove('hidden');
  refreshIcons();
}

function closeRuleModal() {
  $('tutorModal').classList.add('hidden');
}

function saveRuleModal() {
  var teacherSel = $('rm-teacher');
  var teacherId = teacherSel ? teacherSel.value : null;
  var teachers = (teachersCache && teachersCache.teachers) || [];
  var t = teachers.filter(function (x) { return x.id === teacherId; })[0];
  var course = ($('rm-course').value || '').trim();
  var method = $('rm-method').value;
  var value = Number($('rm-value').value);
  var fee = $('rm-fee').value === '' ? null : Number($('rm-fee').value);
  var effective = $('rm-effective').value || (state.payPeriod || todayMonth());
  var hasContract = $('rm-contract').checked;
  var countsMaths = $('rm-maths').checked;
  var st = $('rm-status');
  if (!t) { if (st) st.textContent = '請揀老師。'; return; }
  if (!course) { if (st) st.textContent = '請填課程名（照報表寫全名）。'; return; }
  if (method !== 'progressive' && (!isFinite(value) || value <= 0)) { if (st) st.textContent = '請填正確數值。'; return; }
  var rule = {
    tutor: t.payslipName, course: course,
    feePerLesson: fee, packageLessons: null,
    kind: method === 'fixed-split' ? 'fixed-split' : (method === 'progressive' ? 'progressive' : (method === 'fixed-amount' ? 'fixed-amount' : 'hourly')),
    channel: 'online', effectiveFrom: effective,
    hasContract: hasContract, countsTowardMaths: countsMaths ? 1 : 0,
    note: '由 App「導師合約與分成」登記' + (hasContract ? '' : '（無合約，人手確認）')
  };
  if (method === 'fixed-split') rule.fixedSplit = value / 100;
  if (method === 'progressive') rule.tiers = [{ upTo: 15, split: 0.5 }, { upTo: 35, split: 0.55 }, { upTo: null, split: 0.6 }];
  if (method === 'fixed-amount') rule.fixedAmount = value;
  if (method === 'hourly') rule.hourlyRate = value;
  if (st) st.textContent = '完整性檢查緊…';
  api('completenessCheck', { rule: rule }).then(function (chk) {
    if (chk.duplicate) { if (st) st.textContent = chk.duplicate.message; return null; }
    if (!chk.complete && !confirm('規則資料未齊，缺：' + chk.missing.join('、') + '。\n照寫入？')) {
      if (st) st.textContent = '已取消，缺：' + chk.missing.join('、');
      return null;
    }
    if (st) st.textContent = '寫入規則檔緊…';
    return api('upsertRule', { rule: rule });
  }).then(function (res) {
    if (!res) return;
    showToast('已寫入規則檔：' + course + ' × ' + t.payslipName + '（appRuleId ' + res.appRuleId + '）。');
    closeRuleModal();
  }).catch(function (e) {
    if (st) st.textContent = '寫入失敗：' + e.message;
  });
}

// ---------------------------------------------------------------------------
// §11. 中文糧單預覽與列印 — 經後端 payslip 攞安全行，
//      糧單只印課程名、節數、該科總額、同總報酬。
//      學費／手續費／分成絕對唔會印喺糧單。
//      出糧日期 = 下個月 7 號。
// ---------------------------------------------------------------------------
function payDateForMonth(month) {
  var y = parseInt(month.slice(0, 4), 10);
  var m = parseInt(month.slice(5, 7), 10);
  m += 1;
  if (m > 12) { m = 1; y += 1; }
  return y + '-' + String(m).padStart(2, '0') + '-07';
}

function renderPayslips() {
  var sec = tabEl('payslips');
  if (!sec) return;
  var month = state.payPeriod || todayMonth();
  sec.innerHTML = viewLoading('載入 ' + monthLabel(month) + ' 糧單…');
  loadMonthData(month).then(function (data) {
    renderPayslipsBody(data);
  }).catch(function (e) {
    if (e.code === 'month-not-found') {
      sec.innerHTML = '<div class="bg-amber-50 border border-amber-200 rounded-2xl p-5 shadow-sm"><h2 class="text-base font-bold text-amber-900">' + esc(monthLabel(month)) + ' 未有課堂紀錄。</h2><p class="text-sm text-amber-800 mt-1">請先去「總覽與匯入」上傳報表。</p></div>';
    } else {
      sec.innerHTML = viewError(e.message);
    }
  });
}

function renderPayslipsBody(data) {
  var sec = tabEl('payslips');
  if (!sec) return;
  var tutors = (data.tutors || []).slice().sort(function (a, b) { return a.formalName.localeCompare(b.formalName); });
  var first = tutors.filter(function (t) { return (t.totalInt || 0) > 0; })[0] || tutors[0];
  state.payslipTeacher = state.payslipTeacher || (first ? first.formalName : '');
  var batchMonth = state.payPeriod || '';
  if (state.payslipBatchMonth !== batchMonth) {
    state.payslipBatchMonth = batchMonth;
    state.payslipBatchSelected = [];
  }
  var tutorNames = tutors.map(function (t) { return t.formalName; });
  state.payslipBatchSelected = (state.payslipBatchSelected || []).filter(function (name) {
    return tutorNames.indexOf(name) !== -1;
  });
  var batchSelectedCount = state.payslipBatchSelected.length;
  var batchRows = tutors.map(function (t) {
    var checked = state.payslipBatchSelected.indexOf(t.formalName) !== -1;
    return '<label class="flex items-center gap-2 rounded-lg border border-slate-200 px-3 py-2 text-sm hover:bg-slate-50 cursor-pointer">' +
      '<input type="checkbox" class="batchPayslipTeacher h-4 w-4 shrink-0" value="' + esc(t.formalName) + '"' + (checked ? ' checked' : '') + '>' +
      '<span class="flex-1 min-w-0 truncate">' + esc(t.formalName) + '</span>' +
      '<span class="text-xs text-slate-500">' + money(t.totalInt) + '</span></label>';
  }).join('');
  var batchPanelHtml = '<div id="batchPayslipPanel" class="hidden mt-4 rounded-xl border border-indigo-100 bg-indigo-50/50 p-4">' +
    '<div class="flex flex-wrap items-start justify-between gap-3">' +
    '<div><div class="text-sm font-bold text-slate-900">批量導出糧單 PDF（每位老師一個獨立檔案）</div>' +
    '<p class="text-xs text-slate-500 mt-1">勾選老師，撳導出之後每位老師會各自下載一個 PDF 檔案，可以逐份俾返老師。第一次瀏覽器可能會問准唔准下載多個檔案，請揀允許。</p></div>' +
    '<span id="batchPayslipCount" class="rounded-full bg-white px-3 py-1 text-xs font-semibold text-indigo-700 border border-indigo-100">已選 ' + batchSelectedCount + ' 位</span></div>' +
    '<div class="flex flex-wrap gap-2 mt-3">' +
    '<button type="button" data-batch-select="all" class="px-3 py-1.5 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-medium rounded-lg transition">全選</button>' +
    '<button type="button" data-batch-select="paid" class="px-3 py-1.5 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-medium rounded-lg transition">只選有薪</button>' +
    '<button type="button" data-batch-select="none" class="px-3 py-1.5 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-medium rounded-lg transition">清除選擇</button></div>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 mt-3 max-h-80 overflow-y-auto pr-1">' + batchRows + '</div>' +
    '<div class="flex flex-wrap items-center gap-3 mt-4">' +
    '<button type="button" id="btnPrintSelected" class="inline-flex items-center gap-1.5 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white text-sm font-medium rounded-xl shadow-sm transition"' + (batchSelectedCount ? '' : ' disabled') + '><i data-lucide="printer" class="w-4 h-4"></i><span id="btnPrintSelectedLabel">導出所選糧單 PDF（' + batchSelectedCount + ' 份）</span></button>' +
    '<span id="batchPayslipStatus" class="text-xs text-slate-500"></span></div></div>';
  var html = '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="printer" class="w-5 h-5 text-indigo-600"></i> 中文糧單預覽與列印</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">糧單只顯示課程名、節數、該科總額同總報酬。$0 嘅老師一樣會出 $0 糧單。</p>' +
    '<div class="flex flex-col sm:flex-row gap-3 mt-4">' +
    '<div class="flex-1"><label class="block text-xs font-semibold text-slate-700 mb-1">選擇導師</label>' +
    '<select id="payslipTeacherSelect" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white">' +
    tutors.map(function (t) {
      return '<option value="' + esc(t.formalName) + '"' + (t.formalName === state.payslipTeacher ? ' selected' : '') + '>' +
        esc(t.formalName) + '（' + money(t.totalInt) + '）</option>';
    }).join('') +
    '</select></div></div>' +
    '<div class="flex flex-wrap gap-2 mt-4">' +
    '<button type="button" id="btnPrintSingle" class="inline-flex items-center gap-1.5 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition"><i data-lucide="printer" class="w-4 h-4"></i> 列印呢張糧單</button>' +
    '<button type="button" id="btnToggleBatchPrint" aria-expanded="false" aria-controls="batchPayslipPanel" class="inline-flex items-center gap-1.5 px-4 py-2 bg-white border border-indigo-200 hover:bg-indigo-50 text-indigo-700 text-sm font-medium rounded-xl transition"><i data-lucide="list-checks" class="w-4 h-4"></i> 批量導出糧單 PDF</button>' +
    '<button type="button" id="btnPrintAll" class="inline-flex items-center gap-1.5 px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">列印全部糧單</button>' +
    '</div>' + batchPanelHtml +
    (session.role === 'HR'
      ? '<div class="mt-4 border-t border-slate-100 pt-4"><label class="block text-xs font-semibold text-slate-700 mb-1">上載糧單 PDF 去 Drive（HR）</label>' +
        '<p class="text-xs text-slate-500 mb-2">先用瀏覽器「列印 → 儲存為 PDF」印出糧單，再喺呢度揀返個 PDF 檔案，系統會上傳去指定 Drive 資料夾「AI 糧單&amp; APP」入面嘅 payslips／' + esc(state.payPeriod || '') + '／。檔名：月份_老師名_支付員工薪金單據.pdf。</p>' +
        '<label class="inline-flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl cursor-pointer transition">揀 PDF 檔案<input type="file" id="payslipPdfFile" accept=".pdf" class="hidden"></label> ' +
        '<span class="text-xs text-slate-500" id="payslipPdfStatus"></span></div>'
      : '') +
    '</div>' +
    '<div id="payslipPreview"></div>';
  sec.innerHTML = html;
  $('payslipTeacherSelect').addEventListener('change', function (e) {
    state.payslipTeacher = e.target.value;
    renderPayslipPreview();
  });
  $('btnPrintSingle').addEventListener('click', printSinglePayslip);
  $('btnPrintAll').addEventListener('click', printAllPayslips);
  function syncBatchSelectionFromDom() {
    state.payslipBatchSelected = Array.prototype.slice.call(sec.querySelectorAll('.batchPayslipTeacher:checked'))
      .map(function (input) { return input.value; });
    var count = state.payslipBatchSelected.length;
    var countEl = $('batchPayslipCount');
    var printBtn = $('btnPrintSelected');
    var printLabel = $('btnPrintSelectedLabel');
    if (countEl) countEl.textContent = '已選 ' + count + ' 位';
    if (printLabel) printLabel.textContent = '導出所選糧單 PDF（' + count + ' 份）';
    if (printBtn) printBtn.disabled = count === 0;
  }
  function setBatchSelection(names) {
    state.payslipBatchSelected = names.slice();
    Array.prototype.forEach.call(sec.querySelectorAll('.batchPayslipTeacher'), function (input) {
      input.checked = names.indexOf(input.value) !== -1;
    });
    syncBatchSelectionFromDom();
  }
  $('btnToggleBatchPrint').addEventListener('click', function () {
    var panel = $('batchPayslipPanel');
    var willOpen = panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !willOpen);
    this.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
    if (willOpen) syncBatchSelectionFromDom();
  });
  Array.prototype.forEach.call(sec.querySelectorAll('.batchPayslipTeacher'), function (input) {
    input.addEventListener('change', syncBatchSelectionFromDom);
  });
  Array.prototype.forEach.call(sec.querySelectorAll('[data-batch-select]'), function (btn) {
    btn.addEventListener('click', function () {
      var mode = btn.getAttribute('data-batch-select');
      if (mode === 'all') setBatchSelection(tutorNames);
      else if (mode === 'paid') {
        setBatchSelection(tutors.filter(function (t) { return (t.totalInt || 0) > 0; })
          .map(function (t) { return t.formalName; }));
      } else setBatchSelection([]);
    });
  });
  $('btnPrintSelected').addEventListener('click', function () {
    var selected = tutorNames.filter(function (name) {
      return state.payslipBatchSelected.indexOf(name) !== -1;
    });
    exportSelectedPayslipPdfs(selected);
  });
  var pdfFile = $('payslipPdfFile');
  if (pdfFile) pdfFile.addEventListener('change', function () {
    var f = pdfFile.files && pdfFile.files[0];
    if (!f) return;
    var st = $('payslipPdfStatus');
    if (st) st.textContent = '上傳緊…';
    readFileAsBase64(f).then(function (b64) {
      return api('uploadPayslipPdf', { month: state.payPeriod, teacher: state.payslipTeacher, contentBase64: b64 });
    }).then(function (res) {
      if (st) st.textContent = '已上傳：' + res.fileName + '。';
      showToast('糧單 PDF 已上傳去 Drive。');
    }).catch(function (e) {
      if (st) st.textContent = '上傳失敗：' + e.message;
    });
  });
  renderPayslipPreview();
  refreshIcons();
}

// 2026-12-06 修：後端回嘅 payPeriod 係物件 {start, end, payDay}，唔可以直接 esc，
// 否則會顯示 [object Object]。糧單「薪金月份」顯示「2026 年 11 月」。
function payPeriodLabel(p) {
  if (p.month) return monthLabel(p.month);
  if (p.payPeriod && typeof p.payPeriod === 'object' && p.payPeriod.start) {
    return p.payPeriod.start + ' 至 ' + (p.payPeriod.end || '');
  }
  if (typeof p.payPeriod === 'string' && p.payPeriod) return p.payPeriod;
  return '—';
}
function payslipPaperHtml(p) {
  // 2026-12-06 糧單稿件（用戶定）：邊界上下左右 2cm；公司 logo 做水印放中間，
  // 透明度 50%；上方只顯示員工姓名、職位、入職日期、薪金月份；下方唔再加註腳。
  // 2026-12-06 上方（用戶定）：公司名 Think.Math Group Limited 用 30pt；
  // 標題改為英文 Salary Receipt；唔再顯示電話號碼。
  // 2026-12-06 水印 logo（用戶定）：online 老師用 Mega Think Online logo
  // （logo-online.svg）；CG／DRAWING 用 Mega Think Edu Ctr logo
  // （logo-eductr.svg，用戶 2026-12-06 01:56 改咗，唔再用舊 logo.png）。
  // Sophia Lui 用 online logo。
  var watermarkSrc = (p.teacher === 'Jenny Yeung' || p.teacher === 'CG') ? 'logo-eductr.svg' : 'logo-online.svg';
  var html = '<div class="payslip-paper">' +
    '<div class="payslip-watermark"><img src="' + watermarkSrc + '" alt="MEGA THINK"></div>' +
    '<div class="payslip-content">' +
    '<div class="text-center border-b-2 border-slate-900 pb-3 mb-4">' +
    '<div class="font-bold" style="font-size:30pt">' + esc(p.company || 'Think.Math Group Limited') + '</div>' +
    '<div class="text-base font-bold mt-2">Salary Receipt</div></div>' +
    '<table class="w-full text-sm mb-4"><tbody>' +
    '<tr><td class="py-1 pr-2 font-medium text-slate-600 w-28">員工姓名</td><td class="py-1">' + esc(p.teacher) + '</td>' +
    '<td class="py-1 pr-2 font-medium text-slate-600 w-28">職位</td><td class="py-1">' + esc(p.position || '') + '</td></tr>' +
    '<tr><td class="py-1 pr-2 font-medium text-slate-600">入職日期</td><td class="py-1">' + esc(p.joinDate || '—') + '</td>' +
    '<td class="py-1 pr-2 font-medium text-slate-600">薪金月份</td><td class="py-1">' + esc(payPeriodLabel(p)) + '</td></tr>' +
    '</tbody></table>' +
    '<table class="w-full text-sm border-collapse"><thead><tr class="border-b-2 border-slate-900">' +
    '<th class="text-left py-2">課程</th><th class="text-right py-2">節數</th><th class="text-right py-2">該科總額</th></tr></thead><tbody>';
  (p.lines || []).forEach(function (l) {
    // 固定月薪行節數係 null，fmt(null) 本身出「—」，唔使靠 kind 分辨。
    html += '<tr class="border-b border-slate-200"><td class="py-2">' + esc(l.course) + '</td>' +
      '<td class="py-2 text-right">' + fmt(l.lessons) + (l.hours ? '（' + fmt(l.hours, 2) + ' 小時）' : '') + '</td>' +
      '<td class="py-2 text-right">' + money1(l.subtotal1dp) + '</td></tr>';
  });
  if (!(p.lines || []).length) {
    html += '<tr class="border-b border-slate-200"><td class="py-2 text-slate-500" colspan="3">本月無課堂紀錄。</td><td class="py-2"></td><td class="py-2"></td></tr>';
  }
  html += '</tbody><tfoot><tr><td class="py-3 font-bold" colspan="2">總報酬</td>' +
    '<td class="py-3 text-right font-bold text-lg">' + money(p.totalInt) + '</td></tr></tfoot></table>' +
    '</div></div>';
  return html;
}

function renderPayslipPreview() {
  var box = $('payslipPreview');
  if (!box) return;
  var teacher = state.payslipTeacher;
  if (!teacher) { box.innerHTML = ''; return; }
  box.innerHTML = viewLoading('載入 ' + teacher + ' 嘅糧單…');
  api('payslip', { month: state.payPeriod, teacher: teacher }).then(function (p) {
    box.innerHTML = payslipPaperHtml(p);
  }).catch(function (e) {
    box.innerHTML = viewError(e.message);
  });
}

function payslipFileTitle(teacher, month) {
  var parts = String(month || '').split('-');
  return 'Salary -' + teacher + '-' + (parts[1] || '') + '-' + (parts[0] || '');
}
function printWithTitle(title) {
  var oldTitle = document.title;
  document.title = title;
  window.print();
  setTimeout(function () { document.title = oldTitle; }, 1000);
}
function printSinglePayslip() {
  var teacher = state.payslipTeacher;
  if (!teacher) return;
  api('payslip', { month: state.payPeriod, teacher: teacher }).then(function (p) {
    $('print-area').innerHTML = payslipPaperHtml(p);
    printWithTitle(payslipFileTitle(teacher, state.payPeriod));
  }).catch(function (e) { showToast('列印失敗：' + e.message); });
}

function printPayslipsByNames(names) {
  var month = state.payPeriod;
  var papers = [];
  var chain = Promise.resolve();
  names.forEach(function (name) {
    chain = chain.then(function () {
      return api('payslip', { month: month, teacher: name }).then(function (p) {
        papers.push(payslipPaperHtml(p));
      });
    });
  });
  return chain.then(function () {
    $('print-area').innerHTML = papers.join('<div style="page-break-after: always;"></div>');
    window.print();
  });
}

// 2026-12-09 用戶澄清：批量唔係一次過列印，而係勾選幾位老師，
// 每位老師各自導出一個獨立 PDF 檔案，逐份俾返老師。
function exportSelectedPayslipPdfs(names) {
  if (!names || !names.length) {
    showToast('請先勾選要導出糧單嘅老師。');
    return;
  }
  if (typeof html2canvas === 'undefined' || !window.jspdf) {
    showToast('PDF 導出工具載入唔到，請重新整理頁面再試。');
    return;
  }
  var btn = $('btnPrintSelected');
  var status = $('batchPayslipStatus');
  var month = state.payPeriod;
  if (btn) btn.disabled = true;
  var done = 0;
  var chain = Promise.resolve();
  names.forEach(function (name, idx) {
    chain = chain.then(function () {
      if (status) status.textContent = '導出緊 ' + (idx + 1) + '／' + names.length + '：' + name + '…';
      return api('payslip', { month: month, teacher: name }).then(function (p) {
        return payslipToPdfBlob(p).then(function (blob) {
          downloadBlob(month + '_' + name + '_支付員工薪金單據.pdf', blob);
          done++;
          // 逐份下載之間停一停，避免瀏覽器擋住連續下載。
          return new Promise(function (r) { setTimeout(r, 600); });
        });
      });
    });
  });
  chain.then(function () {
    if (status) status.textContent = '已導出 ' + done + ' 份 PDF（每位老師一個檔案），請喺下載資料夾查看。';
  }).catch(function (e) {
    if (status) status.textContent = '導出停咗（已完成 ' + done + ' 份）：' + e.message;
    showToast('導出失敗：' + e.message);
  }).then(function () {
    if (btn) btn.disabled = false;
  });
}

function payslipToPdfBlob(p) {
  var holder = document.createElement('div');
  holder.style.cssText = 'position:fixed;left:-10000px;top:0;width:21cm;background:#ffffff;';
  holder.innerHTML = payslipPaperHtml(p);
  document.body.appendChild(holder);
  var paper = holder.querySelector('.payslip-paper');
  paper.style.border = '0';
  paper.style.boxShadow = 'none';
  paper.style.width = '21cm';
  paper.style.minHeight = '29.7cm';
  var imgs = holder.querySelectorAll('img');
  var waits = Array.prototype.map.call(imgs, function (img) {
    return img.complete ? Promise.resolve() : new Promise(function (r) {
      img.onload = r; img.onerror = r;
    });
  });
  return Promise.all(waits).then(function () {
    return html2canvas(paper, { scale: 2, backgroundColor: '#ffffff', useCORS: true });
  }).then(function (canvas) {
    var jsPDF = window.jspdf.jsPDF;
    var pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
    pdf.addImage(canvas.toDataURL('image/jpeg', 0.95), 'JPEG', 0, 0, 210, 297);
    return pdf.output('blob');
  }).then(function (blob) {
    document.body.removeChild(holder);
    return blob;
  }).catch(function (e) {
    if (holder.parentNode) document.body.removeChild(holder);
    throw e;
  });
}

function downloadBlob(fileName, blob) {
  var url = URL.createObjectURL(blob);
  var a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(function () { URL.revokeObjectURL(url); }, 5000);
}

function printAllPayslips() {
  var month = state.payPeriod;
  loadMonthData(month).then(function (data) {
    var tutors = (data.tutors || []).map(function (t) { return t.formalName; }).sort();
    return printPayslipsByNames(tutors);
  }).catch(function (e) { showToast('列印失敗：' + e.message); });
}

// ---------------------------------------------------------------------------
// §12. 年度薪金總表 & IR56M — 經後端 annual；
//      全年總數只計 ONLINE＋CG＋DRAWING，實體唔計。
// ---------------------------------------------------------------------------
var IR56M_FIELD_LABELS = {
  hkid: '身份證號碼', sex: '性別', maritalStatus: '婚姻狀況',
  spouseName: '配偶姓名', spouseId: '配偶身份證／護照號碼'
};

function renderAnnual() {
  var sec = tabEl('annual');
  if (!sec) return;
  var year = state.fiscalYear || '2026-27';
  sec.innerHTML =
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col sm:flex-row sm:items-center justify-between gap-3">' +
    '<div><h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="landmark" class="w-5 h-5 text-indigo-600"></i> 年度薪金總表 &amp; IR56M</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">全年總數只計 ONLINE＋CG＋DRAWING，實體唔計。CG 用「CG」呢個名；DRAWING 用「Jenny Yeung」呢個老師名。</p></div>' +
    '<label class="text-xs font-semibold text-slate-700 flex items-center gap-2">財政年度 <input id="fiscalYearInput" type="text" value="' + esc(year) + '" class="w-24 px-2 py-1.5 border border-slate-300 rounded-lg text-sm"></label>' +
    '</div>' +
    '<div id="annualBody"></div>';
  $('fiscalYearInput').addEventListener('change', function (e) {
    state.fiscalYear = e.target.value.trim() || '2026-27';
    renderAnnualBody();
  });
  renderAnnualBody();
  refreshIcons();
}

function renderAnnualBody() {
  var body = $('annualBody');
  if (!body) return;
  var year = state.fiscalYear || '2026-27';
  body.innerHTML = viewLoading('載入 ' + year + ' 年度總表…');
  var annualP = api('annual', { year: year });
  var logP = session.role === 'HR' ? api('getChangeLog', {}).catch(function () { return { entries: [], total: 0 }; }) : Promise.resolve(null);
  Promise.all([annualP, logP]).then(function (res) {
    var a = res[0];
    var log = res[1];
    var months = [];
    for (var m = 4; m <= 12; m++) months.push('2026-' + String(m).padStart(2, '0'));
    for (var m2 = 1; m2 <= 3; m2++) months.push('2027-' + String(m2).padStart(2, '0'));
    var html = '';
    if (a.totalsMismatch || a.grandTotal !== a.grandTotalCheck) {
      html += '<div class="bg-rose-50 border border-rose-200 rounded-2xl p-4 text-sm text-rose-800">年度總數校驗唔吻合：行總和 ' + money(a.grandTotalCheck) + '，年度總數 ' + money(a.grandTotal) + '。請 HR 核對。</div>';
    }
    html += '<div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden"><div class="overflow-x-auto">' +
      '<table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
      '<th class="py-2.5 px-3 sticky left-0 bg-slate-50">導師</th>' +
      months.map(function (mk) { return '<th class="py-2.5 px-3 text-right">' + mk.slice(5) + '月</th>'; }).join('') +
      '<th class="py-2.5 px-3 text-right">合共</th><th class="py-2.5 px-3 text-right">對比上年度</th></tr></thead><tbody>';
    (a.rows || []).forEach(function (r) {
      html += '<tr class="border-b border-slate-100 hover:bg-slate-50/60"><td class="py-2.5 px-3 sticky left-0 bg-white font-medium text-slate-800">' + esc(r.teacher) + '</td>';
      months.forEach(function (mk) {
        var v = (r.months || {})[mk];
        html += '<td class="py-2.5 px-3 text-right">' + (v ? money(v) : '—') + '</td>';
      });
      html += '<td class="py-2.5 px-3 text-right font-bold text-indigo-700">' + money(r.total) + '</td>';
      if (r.baselineTotal != null) {
        var diffTxt = (r.diff >= 0 ? '+' : '') + money(r.diff) + (r.diffPct != null ? '（' + (r.diffPct >= 0 ? '+' : '') + r.diffPct + '%）' : '');
        html += '<td class="py-2.5 px-3 text-right ' + (r.diff >= 0 ? 'text-emerald-600' : 'text-rose-600') + '">' + diffTxt + '</td>';
      } else {
        html += '<td class="py-2.5 px-3 text-right text-slate-400">—</td>';
      }
      html += '</tr>';
    });
    html += '<tr class="bg-slate-50 font-bold border-t-2 border-slate-300"><td class="py-2.5 px-3 sticky left-0 bg-slate-50">月總數</td>';
    months.forEach(function (mk) {
      var v = (a.monthlyTotals || {})[mk];
      html += '<td class="py-2.5 px-3 text-right">' + (v ? money(v) : '—') + '</td>';
    });
    html += '<td class="py-2.5 px-3 text-right text-indigo-700">' + money(a.grandTotal) + '</td><td class="py-2.5 px-3"></td></tr>';
    html += '</tbody></table></div>' +
      '<p class="px-5 py-3 text-xs text-slate-500">' + esc(a.scope || '') + '　' + esc(a.sourceRule || '') +
      (a.highestMonth ? '　最高月份：' + esc(a.highestMonth) + '（' + money((a.monthlyTotals || {})[a.highestMonth]) + '）' : '') +
      (a.lowestMonth ? '；最低月份：' + esc(a.lowestMonth) + '（' + money((a.monthlyTotals || {})[a.lowestMonth]) + '）' : '') + '。</p></div>';

    // IR56M
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900 flex items-center gap-2"><i data-lucide="file-text" class="w-4 h-4 text-indigo-600"></i> IR56M 報稅資料</h3>' +
      '<p class="text-xs text-slate-500 mt-1">僱主檔案號碼：' + (a.employerFileNoSet ? '已設定（喺公司設定入一次）' : '未設定 — 請 HR 喺公司設定入一次僱主檔案號碼。') + ' 每位老師嘅性別、婚姻狀況、配偶資料喺老師主檔入一次，IR56M 會自動填入。</p>';
    var missing = a.missingIr56m || [];
    if (!missing.length) {
      html += '<p class="text-sm text-emerald-600 font-medium mt-3">全部在職老師嘅 IR56M 資料已齊。</p>';
    } else {
      html += '<ul class="mt-3 text-xs text-slate-600 space-y-1">' + missing.map(function (x) {
        return '<li><span class="font-medium text-slate-800">' + esc(x.teacher) + '</span> 欠：' +
          x.missing.map(function (f) { return esc(IR56M_FIELD_LABELS[f] || f); }).join('、') + '</li>';
      }).join('') + '</ul>';
    }
    html += '</div>';

    // 改數紀錄（HR）
    if (log) {
      html += '<div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden"><div class="px-5 py-4 border-b border-slate-100"><h3 class="text-sm font-bold text-slate-900">改數紀錄（Audit Trail）</h3><p class="text-xs text-slate-500 mt-1">共 ' + fmt(log.total) + ' 筆；鎖定／解鎖／改數／上傳全部留記錄。</p></div>' +
        '<div class="overflow-x-auto max-h-96 overflow-y-auto"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200"><th class="py-2 px-3">#</th><th class="py-2 px-3">時間</th><th class="py-2 px-3">用戶</th><th class="py-2 px-3">動作</th><th class="py-2 px-3">內容</th></tr></thead><tbody>';
      (log.entries || []).forEach(function (e) {
        html += '<tr class="border-b border-slate-100"><td class="py-2 px-3">' + esc(String(e.id != null ? e.id : '')) + '</td>' +
          '<td class="py-2 px-3 whitespace-nowrap">' + esc(e.at || '') + '</td>' +
          '<td class="py-2 px-3">' + esc(e.by || '') + '</td>' +
          '<td class="py-2 px-3">' + esc(e.action || '') + '</td>' +
          '<td class="py-2 px-3">' + esc(e.detail || '') + '</td></tr>';
      });
      html += '</tbody></table></div></div>';
    }
    body.innerHTML = html;
    refreshIcons();
  }).catch(function (e) {
    body.innerHTML = viewError(e.message);
  });
}

// ---------------------------------------------------------------------------
// §13. Google Drive & Muse 自動化 — 真後端，唔使手動貼 script。
// ---------------------------------------------------------------------------
var MUSE_SOP_TEXT = '每月出糧 SOP（Muse 專用提示）：\n' +
  '1. 上傳本月 TP 匯出＋EnrollmentDetail_Report（總覽頁「每月上傳上堂記錄」）。\n' +
  '2. 核對紅燈（搵唔到分成規則會成批停）同黃燈（無合約課程要 HR 確認）。\n' +
  '3. 計糧預覽，逐科小計去小數一位、總數去整數；對數無誤先「完成計糧」鎖定月份。\n' +
  '4. 列印糧單（每人一張，$0 照出），印做 PDF 上傳去 Drive payslips／月份／。\n' +
  '5. 年度總表自動計 ONLINE＋CG＋DRAWING（實體唔計）；CG 以 Wing Man 發票為準。\n' +
  '6. IR56M 資料欠邊位，喺老師資料頁補返。';

function renderAutomation() {
  var sec = tabEl('automation');
  if (!sec) return;
  sec.innerHTML =
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="cloud-upload" class="w-5 h-5 text-indigo-600"></i> Google Drive &amp; Muse 自動化</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">呢個 App 已經接駁咗後端，唔使手動貼 Apps Script code，唔使人手搬檔案。</p>' +
    '<div class="grid grid-cols-1 md:grid-cols-3 gap-3 mt-4">' +
    '<div class="p-3.5 rounded-xl border bg-emerald-50 border-emerald-200"><div class="text-xs font-semibold text-emerald-800">糧單自動上傳 Drive</div><div class="text-xs mt-1 text-emerald-700">列印糧單後揀 PDF 上傳，系統自動存入指定 Drive 資料夾「AI 糧單&amp; APP」入面嘅 payslips／月份／，檔名：月份_老師名_支付員工薪金單據.pdf。老師只收 PDF。</div></div>' +
    '<div class="p-3.5 rounded-xl border bg-slate-50 border-slate-200"><div class="text-xs font-semibold text-slate-800">每月計糧自動寫入年度總表</div><div class="text-xs mt-1 text-slate-600">計完糧，年度總表嗰個月嗰格會自動更新；全年總數只計 ONLINE＋CG＋DRAWING。</div></div>' +
    '<div class="p-3.5 rounded-xl border bg-slate-50 border-slate-200"><div class="text-xs font-semibold text-slate-800">改數自動留記錄</div><div class="text-xs mt-1 text-slate-600">鎖定／解鎖／改數／上傳全部寫入改數紀錄，喺「年度薪金總表 &amp; IR56M」頁睇到。</div></div>' +
    '</div></div>' +
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<div class="flex items-center justify-between gap-3"><h3 class="text-sm font-bold text-slate-900">Muse 每月出糧 SOP（參考文字）</h3>' +
    '<button type="button" id="btnCopySop" class="inline-flex items-center gap-1.5 px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-medium rounded-lg transition"><i data-lucide="copy" class="w-3.5 h-3.5"></i> 複製 SOP</button></div>' +
    '<pre id="sopText" class="mt-3 whitespace-pre-wrap text-xs text-slate-600 bg-slate-50 border border-slate-200 rounded-xl p-3 font-mono">' + esc(MUSE_SOP_TEXT) + '</pre>' +
    '<p class="text-xs text-slate-500 mt-2">注意：呢個 SOP 只係流程參考。計數、分成、糧單、Drive 上傳全部由呢個 App 嘅後端做，唔使另外貼任何 script。</p></div>';
  $('btnCopySop').addEventListener('click', function () {
    var txt = $('sopText').textContent;
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(txt).then(function () { showToast('已複製 SOP。'); });
    } else {
      var ta = document.createElement('textarea');
      ta.value = txt; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); showToast('已複製 SOP。'); } catch (e) { showToast('複製唔到，請手動複製。'); }
      document.body.removeChild(ta);
    }
  });
  refreshIcons();
}

// ---------------------------------------------------------------------------
// §14. CG & DRAWING（只限 HR）— getCg（當月）＋ annual（全年 CG／DRAWING 行）
//      CG 60%，DRAWING 65%（Jenny Yeung），兩樣分開計，唔出糧單，計入全年總數。
// ---------------------------------------------------------------------------
function renderCg() {
  var sec = tabEl('cg');
  if (!sec) return;
  var month = state.payPeriod || todayMonth();
  sec.innerHTML =
    '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="calculator" class="w-5 h-5 text-indigo-600"></i> CG &amp; DRAWING</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">CG 60%，DRAWING 65%（Jenny Yeung），兩樣分開計，唔出糧單，計入全年總數。CG 最正確總數以 Wing Man 發票為準；如果報表計出嚟嘅數同發票唔同，會顯示紅色警告。</p></div>' +
    '<div id="cgBody"></div>';
  var cgP = api('getCg', { month: month });
  var annualP = api('annual', { year: state.fiscalYear || '2026-27' }).catch(function () { return null; });
  Promise.all([cgP, annualP]).then(function (res) {
    var cg = res[0];
    var annual = res[1];
    var records = cg.records || [];
    var cgRec = records.filter(function (r) { return r.project === 'CG'; })[0];
    var drRec = records.filter(function (r) { return r.project === 'DRAWING'; })[0];
    var html = '<div class="grid grid-cols-1 sm:grid-cols-2 gap-4">';
    html += cgSummaryCard('CG', cgRec, '60%');
    html += cgSummaryCard('DRAWING（Jenny Yeung）', drRec, '65%');
    html += '</div>';
    if (annual) {
      var cgRow = (annual.rows || []).filter(function (r) { return r.teacher === 'CG'; })[0];
      var drRow = (annual.rows || []).filter(function (r) { return r.teacher === 'Jenny Yeung'; })[0];
      html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900">全年累計（' + esc(annual.fiscalYear) + '）</h3>' +
        '<p class="text-sm text-slate-600 mt-1">CG 全年：' + money(cgRow ? cgRow.total : 0) + '　·　DRAWING（Jenny Yeung）全年：' + money(drRow ? drRow.total : 0) + '</p></div>';
    }
    html += '<div class="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden"><div class="px-5 py-4 border-b border-slate-100"><h3 class="text-sm font-bold text-slate-900">' + esc(monthLabel(month)) + ' 紀錄</h3></div>';
    if (!records.length) {
      html += '<p class="px-5 py-4 text-sm text-slate-500">' + esc(cg.note || (month + ' 未有 CG／DRAWING 紀錄。')) + ' 每月上傳 EnrollmentDetail_Report 嗰陣，揀來源 CG／DRAWING 就會入到呢度。</p>';
    } else {
      html += '<div class="overflow-x-auto"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
        '<th class="py-2.5 px-3">項目</th><th class="py-2.5 px-3 text-right">出席人數</th><th class="py-2.5 px-3 text-right">學費總額</th>' +
        '<th class="py-2.5 px-3 text-right">老師金額</th><th class="py-2.5 px-3">發票</th><th class="py-2.5 px-3">備註／警告</th></tr></thead><tbody>';
      records.forEach(function (r) {
        html += '<tr class="border-b border-slate-100"><td class="py-2.5 px-3 font-medium text-slate-800">' + esc(r.project) + '</td>' +
          '<td class="py-2.5 px-3 text-right">' + (r.presentCount != null ? fmt(r.presentCount) : '—') + '</td>' +
          '<td class="py-2.5 px-3 text-right">' + (r.studentFees != null ? money(r.studentFees) : '—') + '</td>' +
          '<td class="py-2.5 px-3 text-right font-bold text-indigo-700">' + money(r.authoritativeAmount != null ? r.authoritativeAmount : r.teacherAmount) + '</td>' +
          '<td class="py-2.5 px-3">' + (r.invoiceNumber ? esc(r.invoiceNumber) + (r.verifiedByInvoice ? '（已核對）' : '') : '—') + '</td>' +
          '<td class="py-2.5 px-3 ' + (r.warning ? 'text-rose-600 font-medium' : 'text-slate-500') + '">' + esc((r.warning ? r.warning + '　' : '') + (r.note || '')) + '</td></tr>';
      });
      html += '</tbody></table></div>';
    }
    html += '</div>';
    // 發票／收據上傳（2026-12-09 用戶要求）：CG 同畫班冇糧單，發票喺呢度上傳，
    // 存 Drive 指定夾，audit 連單交。CG 每月分成後減銀行手續費 $10。
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900">上傳發票／收據（' + esc(monthLabel(month)) + '）</h3>' +
      '<p class="text-xs text-slate-500 mt-1">CG 發票同畫班（Jenny Yeung）發票喺呢度上傳，存入 Drive 指定資料夾，audit 嗰陣連付款記錄一齊交。CG 每月分成後減銀行手續費 $10，實際俾嘅數入年度總表。</p>' +
      '<div class="flex flex-wrap gap-4 mt-3">' +
      '<label class="inline-flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl cursor-pointer transition">上傳 CG 發票<input type="file" id="cg-invoice-upload" accept=".pdf,.jpg,.jpeg,.png" class="hidden"></label>' +
      '<label class="inline-flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl cursor-pointer transition">上傳畫班發票（Jenny Yeung）<input type="file" id="drawing-invoice-upload" accept=".pdf,.jpg,.jpeg,.png" class="hidden"></label>' +
      '<span class="text-xs text-slate-500" id="cg-invoice-status"></span></div></div>';
    // CG 學費表（HR 可改）
    var fees = cg.courseFees || [];
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold text-slate-900">CG 學費表（HR 可改）</h3>' +
      '<p class="text-xs text-slate-500 mt-1">改完之後上傳嘅 CG 報表會用新學費計；已入表嘅月份唔會自動重計。</p>' +
      '<div id="cgFeesForm" class="mt-3 space-y-2">' +
      fees.map(function (f, i) {
        return '<div class="flex flex-wrap items-center gap-2 text-sm">' +
          '<input type="text" data-cg-fee-name="' + i + '" value="' + esc(f.courseName) + '" class="px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm w-44">' +
          '<label class="text-slate-600">$ <input type="number" data-cg-fee-value="' + i + '" value="' + esc(String(f.fee)) + '" min="0" step="1" class="w-24 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm"></label>' +
          '<span class="text-xs text-slate-400">' + esc(f.note || '') + '</span></div>';
      }).join('') +
      '</div>' +
      '<div class="flex flex-wrap gap-2 mt-3">' +
      '<button type="button" id="btnAddCgFee" class="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">加一行</button>' +
      '<button type="button" id="btnSaveCgFees" class="px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl transition">儲存學費表</button>' +
      '<span class="text-xs text-slate-500 self-center" id="cgFeesStatus"></span></div></div>';
    $('cgBody').innerHTML = html;
    [['cg-invoice-upload', 'CG'], ['drawing-invoice-upload', 'Jenny Yeung']].forEach(function (pair) {
      var inp = $(pair[0]);
      if (!inp) return;
      inp.addEventListener('change', function () {
        var f = inp.files && inp.files[0];
        if (!f) return;
        var st = $('cg-invoice-status');
        if (st) st.textContent = '上傳緊…';
        readFileAsBase64(f).then(function (b64) {
          return api('contracts', {
            op: 'upload', teacher: pair[1], fileName: month + '_' + f.name,
            mimeType: f.type || 'application/octet-stream', contentBase64: b64,
            channel: 'fixed', effectiveDate: null, note: month + ' 發票／收據'
          });
        }).then(function () {
          if (st) st.textContent = pair[1] + ' 發票已上傳去 Drive。';
        }).catch(function (e) {
          if (st) st.textContent = '上傳失敗：' + e.message;
        });
      });
    });
    $('btnAddCgFee').addEventListener('click', function () {
      var form = $('cgFeesForm');
      var idx = form.querySelectorAll('[data-cg-fee-name]').length;
      var row = document.createElement('div');
      row.className = 'flex flex-wrap items-center gap-2 text-sm';
      row.innerHTML = '<input type="text" data-cg-fee-name="' + idx + '" placeholder="課程名" class="px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm w-44">' +
        '<label class="text-slate-600">$ <input type="number" data-cg-fee-value="' + idx + '" value="0" min="0" step="1" class="w-24 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm"></label>';
      form.appendChild(row);
    });
    $('btnSaveCgFees').addEventListener('click', function () {
      var feesObj = {};
      var ok = true;
      document.querySelectorAll('#cgFeesForm [data-cg-fee-name]').forEach(function (inp) {
        var name = inp.value.trim();
        var valInp = document.querySelector('[data-cg-fee-value="' + inp.getAttribute('data-cg-fee-name') + '"]');
        var val = valInp ? Number(valInp.value) : NaN;
        if (!name || !isFinite(val) || val < 0) { ok = false; return; }
        feesObj[name] = val;
      });
      var st = $('cgFeesStatus');
      if (!ok || !Object.keys(feesObj).length) { if (st) st.textContent = '學費表有錯：課程名唔可以空，費用要係正數。'; return; }
      if (st) st.textContent = '儲存緊…';
      api('setCgFees', { fees: feesObj }).then(function () {
        if (st) st.textContent = '已儲存學費表。';
        showToast('CG 學費表已儲存。');
      }).catch(function (e) {
        if (st) st.textContent = '儲存失敗：' + e.message;
      });
    });
    refreshIcons();
  }).catch(function (e) {
    $('cgBody').innerHTML = viewError(e.message);
  });
}

function cgSummaryCard(title, rec, splitLabel) {
  var amount = rec ? (rec.authoritativeAmount != null ? rec.authoritativeAmount : rec.teacherAmount) : null;
  var src = rec ? (rec.authoritativeSource || (rec.verifiedByInvoice ? 'invoice' : 'enrollment')) : null;
  return '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<div class="flex items-center justify-between"><h3 class="text-sm font-bold text-slate-900">' + esc(title) + '</h3>' +
    '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-indigo-100 text-indigo-700">分成 ' + esc(splitLabel) + '</span></div>' +
    '<div class="text-2xl font-bold text-slate-900 mt-2">' + (amount != null ? money(amount) : '—') + '</div>' +
    '<p class="text-xs text-slate-500 mt-1">' + (rec
      ? (rec.presentCount != null ? '出席 ' + fmt(rec.presentCount) + ' 人　' : '') +
        (rec.studentFees != null ? '學費總額 ' + money(rec.studentFees) + '　' : '') +
        (src === 'invoice' ? '以 Wing Man 發票為準' + (rec.invoiceNumber ? '（' + esc(rec.invoiceNumber) + '）' : '') : '由 Enrollment 報表計出')
      : '本月未有紀錄。') + '</p>' +
    (rec && rec.warning ? '<p class="text-xs text-rose-600 font-medium mt-1">' + esc(rec.warning) + '</p>' : '') +
    '</div>';
}

// ---------------------------------------------------------------------------
// §15. 上傳上堂記錄（只限 HR）— 前端先將試算表解析做行，後端逐行驗證＋計數。
//      逐行計，唔跟報表尾行總數。TP 假行（公式複製）同空白行由前端解析嗰陣排除。
//      注意：唔做「去重」— 同一個學生連上 2 堂係正常堂數，唔可以扣起。
//      只有日期＋時間＋課程＋學生四樣完全相同嘅行先算重複（公式複製假行）。
//      上傳列喺總覽頁（renderDashboardUploadBar），月份用頂欄 #payPeriodInput。
// ---------------------------------------------------------------------------
var uploadState = { source: 'tp', month: '', parsed: null, cgFees: [], cgProject: 'CG', fileName: null };

function uploadStatusEl() { return $('dashUploadStatus') || $('upload-file-status'); }
function uploadPreviewBox() { return $('dashUploadPreview') || $('upload-preview'); }
function uploadResultBox() { return $('dashUploadResult') || $('upload-result'); }

function xlsxAvailable() {
  return typeof XLSX !== 'undefined' && XLSX && XLSX.read;
}

// ---- 檔案讀取：XLSX（SheetJS）或 CSV（原生）----
function parseUploadFile(file) {
  var monthInput = $('payPeriodInput');
  var month = monthInput ? monthInput.value : (state.payPeriod || todayMonth());
  if (!isValidMonth(month)) {
    var st0 = uploadStatusEl();
    if (st0) st0.textContent = '請先揀啱月份。';
    return;
  }
  uploadState.month = month;
  // 2026-12-06 加：記低上傳檔案名，提交嗰陣傳埋去後端，等改動記錄睇到每次用邊個檔案。
  uploadState.fileName = file.name || null;
  var st = uploadStatusEl();
  if (st) st.textContent = '讀緊檔案…';
  var name = (file.name || '').toLowerCase();
  if (/\.csv$/i.test(name)) {
    var r = new FileReader();
    r.onload = function () { handleParsedText(String(r.result || ''), month); };
    r.onerror = function () { if (st) st.textContent = '讀唔到檔案。'; };
    r.readAsText(file);
    return;
  }
  if (!xlsxAvailable()) {
    if (st) st.textContent = '試算表解析器（SheetJS）載入唔到（網絡問題）。請將檔案轉做 CSV 再上傳，或者檢查網絡後重新整理。';
    return;
  }
  var r2 = new FileReader();
  r2.onload = function () {
    try {
      var wb = XLSX.read(r2.result, { type: 'array', cellDates: true });
      handleWorkbook(wb, month);
    } catch (e) {
      if (st) st.textContent = '解析失敗：' + e.message + '。請確認係試算表檔案（.xlsx／.xls）。';
    }
  };
  r2.onerror = function () { if (st) st.textContent = '讀唔到檔案。'; };
  r2.readAsArrayBuffer(file);
}

// 2026-12-08 修：上傳欄預設來源係 TP，用戶上傳 EnrollmentDetail_Report
// 而唔記得轉下拉選單，份表就會用 TP 解析器讀、入唔到實體堂，糧單唔更新。
// 而家自動偵測：內容係 Enrollment Detail Report 就自動轉做實體來源
// （用戶已揀 CG／DRAWING 嗰陣唔轉，嗰個係有心揀嘅）。
function detectEnrollmentAoa(aoa) {
  for (var i = 0; i < Math.min(aoa.length, 15); i++) {
    var text = (aoa[i] || []).join(' ').toLowerCase();
    if (text.indexOf('enrollment detail report') !== -1) return true;
    if (text.indexOf('staff') !== -1 && text.indexOf('paid amount') !== -1 &&
        text.indexOf('attendance') !== -1) return true;
  }
  return false;
}
function autoSwitchToEnrollment(aoa) {
  if (uploadState.source !== 'tp') return;
  if (!detectEnrollmentAoa(aoa)) return;
  uploadState.source = 'enrollment';
  var sel = $('upload-source');
  if (sel) sel.value = 'enrollment';
  var st = uploadStatusEl();
  if (st) st.textContent = '偵測到 EnrollmentDetail_Report，已自動轉做「實體／其他」來源。';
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
  autoSwitchToEnrollment(aoa);
  source = uploadState.source;
  if (source === 'cg') parseCgSheet(aoa, month);
  else if (source === 'tp') parseTpSheet(aoa, month);
  else parseEnrollmentSheet(aoa, month);
}

function handleParsedText(text, month) {
  var aoa = parseCsv(text);
  autoSwitchToEnrollment(aoa);
  if (uploadState.source === 'cg') parseCgSheet(aoa, month);
  else if (uploadState.source === 'tp') parseTpSheet(aoa, month);
  else parseEnrollmentSheet(aoa, month);
}

// 簡單 CSV 解析（支援引號）。
function parseCsv(text) {
  var rows = [];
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
  var st = uploadStatusEl();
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
    if (st) st.textContent = '搵唔到 TP Student 表頭（Date／Time／Event／Tutor）。請確認上傳嘅係 TP 匯出。';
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
    // 同一個學生連上 2 堂（唔同時段）唔係重複，唔會扣起。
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
  if (st) st.textContent = '解析完成：' + counts.total + ' 行（已排除空白 ' + counts.blank + '、重複 ' + counts.duplicate + '）。';
  renderUploadPreview();
}

// 由課程名抽學費同套票堂數：「HKD250/lesson」→ 250；「12 lessons」→ 12。
// 冇「N lessons」嗰啲（例如 Mock）當 1 堂套票。
// 課程名識別科目：IAL/AL Biology-...-HKD900/lesson → Biology。只識別，唔估分成。
function parseCourseSubject(course) {
  var subjects = ['Biology','Chemistry','Physics','Maths','Math','English','Chinese','Science','Humanities','Economics','General Studies','Geography','History','Accounting','Business'];
  for (var i = 0; i < subjects.length; i++) {
    if (new RegExp('\\b' + subjects[i].replace(' ', '\\s+') + '\\b', 'i').test(String(course || ''))) {
      return subjects[i] === 'Math' ? 'Maths' : subjects[i];
    }
  }
  return null;
}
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
  var st = uploadStatusEl();
  var headerIdx = -1, col = {};
  for (var i = 0; i < Math.min(aoa.length, 15); i++) {
    var row = aoa[i] || [];
    var found = 0;
    row.forEach(function (cell, j) {
      var h = String(cell || '').trim().toLowerCase();
      if (!h) return;
      // 注意次序：先配 course（「Course Name」都含 name，唔可以先配 name）。
      // 2026-12-05 修：實際 EnrollmentDetail_Report 冇「Course」欄，課程編號喺「Name」欄
      // （例如 C-TA-F-1O4-8L）；「Customer Name」已先配咗 student，所以「Name」可做 courseCode。
      if (/course/.test(h) && col.courseCode == null) { col.courseCode = j; found++; }
      else if (/category/.test(h) && col.category == null) { col.category = j; found++; }
      else if (/customer|student/.test(h) && col.student == null) { col.student = j; found++; }
      else if (h === 'name' && col.courseCode == null) { col.courseCode = j; found++; }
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
    if (st) st.textContent = '搵唔到 Enrollment 報表頭（要有 Date／Course／Staff 等欄）。請確認上傳嘅係 EnrollmentDetail_Report。';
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
    // 2026-12-06 修：Staff 有時寫「金額, 名」（例如「125, Sophia Lui」），
    // 後端固定價只認「金額 名」（空格分隔）。喺度轉做空格，等後端認到固定價。
    var _fm = staff.match(/^(\d+(?:\.\d+)?)\s*,\s*(.+)$/);
    if (_fm) staff = _fm[1] + ' ' + _fm[2].trim();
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
      category: col.category != null ? String(row[col.category] || '').trim() : '',
      student: student, staff: staff, attendance: attendance,
      paidAmount: (col.paidAmount != null && row[col.paidAmount] !== '')
        ? Number(String(row[col.paidAmount]).replace(/[^0-9.]/g, '')) || null : null,
      grade: col.grade != null ? String(row[col.grade] || '').trim() : null
    });
  }
  uploadState.parsed = { kind: 'enrollment', rows: rows, counts: counts };
  if (st) st.textContent = '解析完成：' + counts.total + ' 行（Present ' + counts.present + '、其他 ' + counts.notPresent + '、空白 ' + counts.blank + '）。';
  renderUploadPreview();
}

// ---- CG／DRAWING 解析 ----
// 將 Enrollment 報表按課程分組，計 Present 人次；學費優先用 Paid Amount
// （每堂平均），Paid Amount 缺失先用學費表（可改）。
function parseCgSheet(aoa, month) {
  var st = uploadStatusEl();
  // 先攞學費表（getCg），再解析報表。
  api('getCg', { month: month }).then(function (cg) {
    uploadState.cgFees = cg.courseFees || [];
    parseCgRows(aoa, month);
  }).catch(function (e) {
    if (st) st.textContent = '攞學費表失敗：' + e.message;
  });
}

function parseCgRows(aoa, month) {
  var st = uploadStatusEl();
  // 用返 Enrollment 解析嘅欄位配對。
  var headerIdx = -1, col = {};
  for (var i = 0; i < Math.min(aoa.length, 15); i++) {
    var row = aoa[i] || [];
    var found = 0;
    row.forEach(function (cell, j) {
      var h = String(cell || '').trim().toLowerCase();
      if (!h) return;
      if (/course/.test(h) && col.courseCode == null) { col.courseCode = j; found++; }
      // 2026-12-05 修：實際 EnrollmentDetail_Report 冇「Course」欄，課程編號喺「Name」欄
      // （例如 C-TA-F-1O4-8L）；CG 解析冇 student 欄，「Name」可直接做 courseCode。
      else if (h === 'name' && col.courseCode == null) { col.courseCode = j; found++; }
      else if (/^date/.test(h) && col.date == null) { col.date = j; found++; }
      else if (/staff|tutor|teacher/.test(h) && col.staff == null) { col.staff = j; found++; }
      else if (/attend/.test(h) && col.attendance == null) { col.attendance = j; found++; }
      // 2026-12-06 修：學費用 Paid Amount 計（用戶定）。同一課程唔同學生嘅
      // Paid Amount 可能唔同（例如 295.38／320／350），所以要逐行加總，唔可以用單一學費。
      else if (/paid|amount|fee/.test(h) && col.paidAmount == null) { col.paidAmount = j; found++; }
    });
    if (found >= 2 && col.date != null) { headerIdx = i; break; }
  }
  if (headerIdx === -1) {
    // 2026-12-06 加：有啲 Enrollment 報表冇表頭行（例如 7、8 月 DRAWING 檔，
    // 資料由第 1 行開始），直接用標準欄位：Name（課程）=3、Date=5、Staff=8、
    // Attendance=9、Paid Amount=11。先檢查頭幾行係咪真係呢個格式
    // （Date 欄有日期、Name 欄有課程編號），唔係就照舊報錯。
    var looksLike = 0;
    for (var k = 0; k < Math.min(aoa.length, 5); k++) {
      var rk = aoa[k] || [];
      if (parseAnyDate(rk[5]) && String(rk[3] || '').trim()) looksLike++;
    }
    if (looksLike >= 1) {
      col = { courseCode: 3, date: 5, staff: 8, attendance: 9, paidAmount: 11 };
      headerIdx = -1; // 冇表頭，由第 0 行開始讀（下面迴圈由 headerIdx+1 開始）。
    } else {
      if (st) st.textContent = '搵唔到 CG 報表頭（要有 Date／Course／Staff／Attendance）。';
      return;
    }
  }
  // 先收齊行，再認項目、再過濾：Staff 決定邊個項目嘅行先計
  // （例如 DRAWING 檔入面 Biki 嘅開放日行唔計入 Jenny Yeung）。
  var rowsData = [];
  var staffSeen = {};
  for (var r = headerIdx + 1; r < aoa.length; r++) {
    var row = aoa[r] || [];
    var date = parseAnyDate(row[col.date]);
    var course = String(row[col.courseCode] || '').trim();
    var attendance = String(row[col.attendance] || '').trim();
    var staff = col.staff != null ? String(row[col.staff] || '').trim() : '';
    var paid = null;
    if (col.paidAmount != null && row[col.paidAmount] !== '' && row[col.paidAmount] != null) {
      paid = Number(String(row[col.paidAmount]).replace(/[^0-9.]/g, '')) || null;
    }
    if (staff) staffSeen[staff.toLowerCase()] = (staffSeen[staff.toLowerCase()] || 0) + 1;
    if (!date || !course) continue;
    rowsData.push({ course: course, paid: paid, staff: staff, attendance: attendance });
  }
  // 2026-12-05 加：用 Staff 欄自動認 CG／DRAWING（用戶定）：「CG Tutor」= CG（60%），
  // 「Jenny Yeung」= DRAWING（65%）。認到就自動轉項目，唔使用戶人手揀。
  var detected = null, detectedBy = '';
  Object.keys(staffSeen).forEach(function (s) {
    if (s.indexOf('jenny') !== -1) { detected = 'DRAWING'; detectedBy = 'Jenny Yeung'; }
  });
  if (!detected) {
    Object.keys(staffSeen).forEach(function (s) {
      if (s.indexOf('cg tutor') !== -1 || s === 'cg') { detected = 'CG'; detectedBy = 'CG Tutor'; }
    });
  }
  var autoNote = '';
  if (detected && detected !== uploadState.cgProject) {
    uploadState.cgProject = detected;
    var sel = document.getElementById('cg-project');
    if (sel) sel.value = detected;
    autoNote = '已自動認出係 ' + detected + '（Staff：' + detectedBy + '），已轉做 ' + (detected === 'CG' ? '60%' : '65%') + '。';
  } else if (detected) {
    autoNote = '已自動認出係 ' + detected + '（Staff：' + detectedBy + '）。';
  }
  // 只計返嗰個項目嘅老師嘅行（Staff 唔夾嘅 Present 行排除，例如 Biki 開放日行）。
  var staffFilter = null;
  if (detected === 'CG') staffFilter = function (s) { var l = String(s || '').toLowerCase(); return l.indexOf('cg tutor') !== -1 || l === 'cg'; };
  if (detected === 'DRAWING') staffFilter = function (s) { return String(s || '').toLowerCase().indexOf('jenny') !== -1; };
  var groups = {};
  var order = [];
  var counts = { total: rowsData.length, present: 0 };
  var excluded = 0, excludedStaff = {};
  rowsData.forEach(function (rd) {
    if (rd.attendance !== 'Present') return;
    if (staffFilter && !staffFilter(rd.staff)) {
      excluded++;
      var es = String(rd.staff || '').trim() || '（無 Staff）';
      excludedStaff[es] = (excludedStaff[es] || 0) + 1;
      return;
    }
    counts.present++;
    // 2026-12-06 改（用戶定）：同一課程唔同學生嘅 Paid Amount 唔同，
    // 唔再用平均數，改為按「課程 + 實際學費」分拆成多行，每行一個準確學費。
    // 例如 C-TA-F-1O4-Single 分做 320（3 堂）同 350（1 堂）兩行。
    var key = rd.course + '|' + (rd.paid != null ? String(rd.paid) : 'NOPAID');
    if (!groups[key]) { groups[key] = { course: rd.course, fee: rd.paid, present: 0, paidTotal: 0, paidCount: 0 }; order.push(key); }
    groups[key].present += 1;
    if (rd.paid != null) { groups[key].paidTotal += rd.paid; groups[key].paidCount += 1; }
  });
  var excludedNote = '';
  if (excluded) {
    excludedNote = '已排除 ' + excluded + ' 行（Staff 唔係' + (detected === 'CG' ? ' CG Tutor' : ' Jenny Yeung') + '：' + Object.keys(excludedStaff).map(function (k) { return k + ' ' + excludedStaff[k] + ' 行'; }).join('、') + '）。';
  }
  // 學費：每行一個準確 Paid Amount（同一學費先會同一行，唔再平均）；
  // 冇 Paid Amount 嘅行先用學費表配對課程名，配對唔到就留空等 HR 填。
  var feeByCourse = {};
  uploadState.cgFees.forEach(function (f) { feeByCourse[String(f.courseName).toLowerCase()] = f.fee; });
  var courses = order.map(function (k) {
    var g = groups[k];
    var fee = null, feeSource = null;
    if (g.fee != null) {
      fee = g.fee;
      feeSource = 'paid';
    } else if (feeByCourse[g.course.toLowerCase()] != null) {
      fee = feeByCourse[g.course.toLowerCase()];
      feeSource = 'table';
    }
    return { course: g.course, fee: fee, feeSource: feeSource, paidTotal: g.paidTotal, present: g.present, deduct: 0 };
  });
  uploadState.parsed = { kind: 'cg', courses: courses, counts: counts, reportMonth: month };
  var distinctCourses = {};
  courses.forEach(function (cs) { distinctCourses[cs.course] = true; });
  var nCourses = Object.keys(distinctCourses).length;
  if (st) st.textContent = '解析完成：' + counts.total + ' 行，Present ' + counts.present + ' 人次，分 ' + nCourses + ' 個課程、' + courses.length + ' 個收費組合。' + (autoNote ? autoNote : '') + excludedNote + '學費已由 Paid Amount 自動填入（每行一個準確學費，同一課程唔同收費會分開列），請核對學費同扣堂，撳提交。';
  renderUploadPreview();
}

// ---- 上傳預覽＋提交 ----
function cgSplitForProject() {
  return uploadState.cgProject === 'CG' ? 0.60 : 0.65;
}
function cgTeacherAmountFromFees(fees) {
  var split = cgSplitForProject();
  if (window.MEGATHINK_PAYROLL) {
    return split === 0.60 ? window.MEGATHINK_PAYROLL.cgFromEnrollment(fees) : window.MEGATHINK_PAYROLL.drawingFromEnrollment(fees);
  }
  return Math.round(fees * split * 100) / 100;
}

// ---- 學生年級（時薪課程用）----
// Leo 時薪按年級計（例如 Science-031），TP 匯出無年級欄。
// 每次上傳都要問用戶每個學生咩年級，絕對唔可以自動套用對照表舊年級
// （學生每年升班，舊年級會過期）。對照表只係「上次年級」預填提示。
var GRADE_LIST = ['P1', 'P2', 'P3', 'P4', 'P5', 'P6', 'S1', 'S2', 'S3', 'S4', 'S5', 'S6'];
function gradeOptionsHtml(selected) {
  var html = '<option value="">— 請揀年級 —</option>';
  GRADE_LIST.forEach(function (g) {
    html += '<option value="' + g + '"' + (selected === g ? ' selected' : '') + '>' + g + '</option>';
  });
  return html;
}
// 上傳前檢查邊啲時薪堂欠年級，彈提示問用戶（每學生問一次）。
// 結果存入 uploadState.hourlyNeeds；提交嗰陣 submitUpload 會讀返
// 下拉選咗嘅年級，寫入 rows 先至提交。每次上傳都要問，
// 唔可以因為對照表有舊年級就跳過。
function checkHourlyNeeds() {
  var p = uploadState.parsed;
  var box = $('hourly-grade-box');
  if (!box || !p || (p.kind !== 'tp' && p.kind !== 'enrollment')) return;
  uploadState.hourlyNeeds = [];
  box.innerHTML = '<p class="text-xs text-slate-500">檢查緊邊啲時薪課程要問年級…</p>';
  api('getHourlyNeeds', { source: uploadState.source, rows: p.rows }).then(function (res) {
    var needs = res.needs || [];
    uploadState.hourlyNeeds = needs;
    if (!needs.length) { box.innerHTML = ''; return; }
    var html = '<div class="bg-amber-50 border border-amber-200 rounded-xl p-4 mt-2">' +
      '<h4 class="text-sm font-bold text-amber-900">時薪課程：請確認每個學生嘅年級</h4>' +
      '<p class="text-xs text-amber-800 mt-1">以下時薪課程（按年級計）喺檔案入面無年級。每次上傳都要確認一次，因為學生每年升班，舊年級會過期，App 唔會自動用返上次嘅年級計。括號入面係上次確認嘅年級，只係提示，等你唔使由頭諗；揀完先可以提交上傳。</p>' +
      '<div class="mt-3 space-y-2">';
    needs.forEach(function (n, i) {
      html += '<div class="flex flex-wrap items-center gap-2 text-sm">' +
        '<span class="font-medium text-slate-800">' + esc(n.tutor) + ' — ' + esc(n.course) + '（' + esc(n.student) + '）</span>' +
        (n.lastGrade ? '<span class="text-xs text-slate-500">上次係 ' + esc(n.lastGrade) + '</span>' : '<span class="text-xs text-slate-500">未有上次記錄</span>') +
        '<select data-hourly-idx="' + i + '" class="px-2 py-1.5 border border-slate-300 rounded-lg text-sm bg-white">' +
        gradeOptionsHtml(n.lastGrade || '') + '</select></div>';
    });
    html += '</div></div>';
    box.innerHTML = html;
  }).catch(function (e) {
    uploadState.hourlyNeeds = [];
    box.innerHTML = '<p class="text-xs text-rose-700">檢查年級失敗：' + esc(e.message) + '。請稍後再試，或者直接提交（後端會再檢查）。</p>';
  });
}

function renderUploadPreview() {
  var p = uploadState.parsed;
  var box = uploadPreviewBox();
  if (!box || !p) return;
  var html = '';
  // 2026-12-06 加：預覽頂顯示今次上傳嘅檔案名，提交前核對。
  if (uploadState.fileName) html += '<p class="text-xs text-slate-600 mt-2">上傳檔案：<span class="font-medium text-slate-900">' + esc(uploadState.fileName) + '</span></p>';
  if (p.kind === 'tp') {
    var c = p.counts;
    html += '<h3 class="text-sm font-bold text-slate-900 mt-2">預覽 — TP（網上課程）</h3>' +
      '<p class="text-xs text-slate-500 mt-1">總行 ' + c.total + '（有薪 ' + c.paid + '、試堂 ' + c.trial + '、Availability ' + c.availability +
      '；已排除空白 ' + c.blank + '、重複 ' + c.duplicate + '）。試堂／Availability／IT Support／Curtis／App Test 由後端排除，會計入排除數。</p>';
    html += '<div class="overflow-x-auto mt-2"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
      '<th class="py-2 px-2"></th><th class="py-2 px-2">日期</th><th class="py-2 px-2">時間</th><th class="py-2 px-2">課程</th><th class="py-2 px-2">學生</th><th class="py-2 px-2">導師</th><th class="py-2 px-2">狀態</th><th class="py-2 px-2 text-right">學費／堂</th><th class="py-2 px-2 text-right">套票</th></tr></thead><tbody>';
    p.rows.slice(0, 50).forEach(function (r) {
      html += '<tr class="border-b border-slate-100"><td class="py-1.5 px-2">' + esc(r.date) + '</td><td class="py-1.5 px-2">' + esc(r.time) + '</td><td class="py-1.5 px-2">' + esc(r.course) + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.student) + '</td><td class="py-1.5 px-2">' + esc(r.tutor) + '</td><td class="py-1.5 px-2">' + esc(r.status) + '</td>' +
        '<td class="py-1.5 px-2 text-right">' + (r.feePerLesson != null ? money(r.feePerLesson) : '—') + '</td>' +
        '<td class="py-1.5 px-2 text-right">' + fmt(r.packageLessons) + '</td></tr>';
    });
    html += '</tbody></table></div>';
    if (p.rows.length > 50) html += '<p class="text-xs text-slate-500 mt-1">只顯示頭 50 行，總共 ' + p.rows.length + ' 行會一齊提交。</p>';
  } else if (p.kind === 'enrollment') {
    var c2 = p.counts;
    html += '<h3 class="text-sm font-bold text-slate-900 mt-2">預覽 — EnrollmentDetail_Report（實體）</h3>' +
      '<p class="text-xs text-slate-500 mt-1">總行 ' + c2.total + '（Present ' + c2.present + '、其他 ' + c2.notPresent + '、空白 ' + c2.blank + '）。只計 Attendance = Present；CG Tutor 行會提示去 CG 頁入。</p>';
    html += '<div class="overflow-x-auto mt-2"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
      '<th class="py-2 px-2">日期</th><th class="py-2 px-2">課程</th><th class="py-2 px-2">學生</th><th class="py-2 px-2">Staff</th><th class="py-2 px-2">時間</th><th class="py-2 px-2">Attendance</th><th class="py-2 px-2 text-right">已付金額</th></tr></thead><tbody>';
    p.rows.slice(0, 50).forEach(function (r) {
      html += '<tr class="border-b border-slate-100"><td class="py-1.5 px-2">' + esc(r.date) + '</td><td class="py-1.5 px-2">' + esc(r.courseCode) + '</td><td class="py-1.5 px-2">' + esc(r.student) + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.staff) + '</td><td class="py-1.5 px-2">' + esc(r.startTime) + '–' + esc(r.endTime) + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.attendance) + '</td><td class="py-1.5 px-2 text-right">' + (r.paidAmount != null ? money(r.paidAmount) : '—') + '</td></tr>';
    });
    html += '</tbody></table></div>';
    if (p.rows.length > 50) html += '<p class="text-xs text-slate-500 mt-1">只顯示頭 50 行，總共 ' + p.rows.length + ' 行會一齊提交。</p>';
    var edwardRows = p.rows.filter(function (r) {
      return r.attendance === 'Present' && /^edward(\s+leung)?$/i.test(String(r.staff || '').trim());
    });
    if (edwardRows.length) {
      var edwardPaidRows = edwardRows.filter(function (r) { return r.paidAmount != null && Number(r.paidAmount) > 0; });
      var edwardPaidTotal = edwardPaidRows.reduce(function (a, r) { return a + Number(r.paidAmount); }, 0);
      html += '<div class="bg-amber-50 border border-amber-200 rounded-xl p-4 mt-3">' +
        '<h4 class="text-sm font-bold text-amber-900">Edward Leung：請確認今個月實際人工</h4>' +
        '<p class="text-xs text-amber-800 mt-1">Edward 係實體老師，人工有時喺 EnrollmentDetail_Report 顯示、有時唔顯示。每次都要問返用戶／HR 當月實際人工，唔可以假設固定價。今次有 ' + edwardRows.length + ' 行 Present，其中 ' + edwardPaidRows.length + ' 行有 Paid Amount，合共 ' + money(edwardPaidTotal) + '。請填今個月實際人工總額；系統會按有 Paid Amount 嘅人次分配到各課程，Paid Amount 空白行唔計薪。</p>' +
        '<label class="block text-xs font-semibold text-slate-700 mt-3">Edward 今個月實際人工總額（HKD）' +
        '<input type="number" id="manual-actual-edward" min="0" step="0.01" class="mt-1 w-48 px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white" placeholder="例如 1080"></label></div>';
    }
  } else if (p.kind === 'cg') {
    var split = cgSplitForProject();
    var teacherName = uploadState.cgProject === 'CG' ? 'CG' : 'Jenny Yeung';
    html += '<h3 class="text-sm font-bold text-slate-900 mt-2">預覽 — ' + esc(uploadState.cgProject) + '（' + esc(teacherName) + '，' + Math.round(split * 100) + '%）</h3>' +
      '<p class="text-xs text-slate-500 mt-1">逐行計，唔跟報表尾行總數。每堂學費由 Paid Amount 自動填入（同一課程唔同學生嘅 Paid Amount 可能唔同，呢度顯示每堂平均；扣堂按平均計）。學費可以改；扣堂請喺每行填要扣幾多堂（0 即唔扣）。</p>';
    html += '<div class="overflow-x-auto mt-2"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
      '<th class="py-2 px-2">課程</th><th class="py-2 px-2">每堂學費</th><th class="py-2 px-2 text-right">Present 人次</th><th class="py-2 px-2">扣堂</th><th class="py-2 px-2 text-right">學生學費（扣後）</th><th class="py-2 px-2 text-right">老師金額</th></tr></thead><tbody>';
    p.courses.forEach(function (cs, i) {
      var kept = Math.max(0, (cs.present || 0) - (cs.deduct || 0));
      var fees = (cs.fee || 0) * kept;
      var teacherAmt = cgTeacherAmountFromFees(fees);
      html += '<tr class="border-b border-slate-100"><td class="py-1.5 px-2">' + esc(cs.course) + '</td>' +
        '<td class="py-1.5 px-2"><input type="number" min="0" step="1" class="cg-fee w-24 px-2 py-1 border border-slate-300 rounded-lg text-xs" data-cg-idx="' + i + '" value="' + (cs.fee == null ? '' : esc(Math.round(cs.fee * 100) / 100)) + '" placeholder="請填學費"></td>' +
        '<td class="py-1.5 px-2 text-right">' + fmt(cs.present) + '</td>' +
        '<td class="py-1.5 px-2"><input type="number" min="0" max="' + fmt(cs.present) + '" step="1" class="cg-deduct w-20 px-2 py-1 border border-slate-300 rounded-lg text-xs" data-cg-idx="' + i + '" value="' + fmt(cs.deduct || 0) + '"></td>' +
        '<td class="py-1.5 px-2 text-right" data-cg-fees="' + i + '">' + money2(fees) + '</td>' +
        '<td class="py-1.5 px-2 text-right font-medium" data-cg-teacher="' + i + '">' + money2(teacherAmt) + '</td></tr>';
    });
    html += '</tbody></table></div>';
    html += '<p class="text-xs text-slate-500 mt-1" id="cg-preview-total"></p>';
    html += '<p class="text-xs text-slate-500 mt-1">注意：CG 以 Wing Man 發票為準。如果 Enrollment 計出嚟同發票唔同，提交後會出紅色警告，顯示兩邊數字，以發票為準。</p>';
  }
  html += '<div id="hourly-grade-box"></div>' +
    '<div class="flex flex-wrap items-center gap-2 mt-3"><button type="button" id="upload-submit" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">提交上傳</button> ' +
    '<span class="text-xs text-slate-500" id="upload-submit-status"></span></div>';
  box.innerHTML = html;
  // 時薪課程要問年級：解析完即刻檢查，彈提示（每次上傳都要問）。
  if (p.kind === 'tp' || p.kind === 'enrollment') checkHourlyNeeds();
  // CG：改學費／扣堂即時重計預覽。
  // 注意：每堂學費格顯示嘅係該行嘅準確學費（2026-12-06 改：同一課程唔同收費
  // 會分開列，唔再用平均數；例如 320 同 350 係兩行）。改格先至更新 cs.fee；
  // recalc 只讀 cs.fee／cs.deduct。
  if (p.kind === 'cg') {
    var recalc = function () {
      var totalFees = 0, totalTeacher = 0, totalKept = 0, totalDeduct = 0;
      p.courses.forEach(function (cs, i) {
        var kept = Math.max(0, (cs.present || 0) - (cs.deduct || 0));
        var fees = (cs.fee || 0) * kept;
        var teacherAmt = cgTeacherAmountFromFees(fees);
        totalFees += fees; totalTeacher += teacherAmt; totalKept += kept; totalDeduct += (cs.deduct || 0);
        var fEl = document.querySelector('[data-cg-fees="' + i + '"]');
        var tEl = document.querySelector('[data-cg-teacher="' + i + '"]');
        if (fEl) fEl.textContent = money2(fees);
        if (tEl) tEl.textContent = money2(teacherAmt);
      });
      var tot = $('cg-preview-total');
      if (tot) tot.textContent = '預覽總計：' + totalKept + ' 人次（扣 ' + totalDeduct + ' 堂）、學生學費 ' + money2(totalFees) + '、老師 ' + money2(totalTeacher) + '。';
    };
    box.querySelectorAll('.cg-fee').forEach(function (el) {
      el.addEventListener('input', function () {
        var i = Number(el.getAttribute('data-cg-idx'));
        var cs = p.courses[i];
        if (cs) cs.fee = el.value === '' ? null : Number(el.value);
        recalc();
      });
    });
    box.querySelectorAll('.cg-deduct').forEach(function (el) {
      el.addEventListener('input', function () {
        var i = Number(el.getAttribute('data-cg-idx'));
        var cs = p.courses[i];
        if (cs) cs.deduct = Math.max(0, Number(el.value) || 0);
        recalc();
      });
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
  // 時薪課程年級：每次上傳都要用戶確認。讀返提示入面每位學生揀咗嘅年級，
  // 寫入對應嘅行先至提交；有任何一位未揀就唔提交。
  var needs = uploadState.hourlyNeeds || [];
  if (needs.length && (p.kind === 'tp' || p.kind === 'enrollment')) {
    var confirmed = {};
    for (var ni = 0; ni < needs.length; ni++) {
      var sel = document.querySelector('[data-hourly-idx="' + ni + '"]');
      var g = sel ? sel.value : '';
      if (!g) {
        if (st) st.textContent = '請先揀返每位學生嘅年級（時薪按年級計，唔揀就計唔到）。';
        return;
      }
      confirmed[needs[ni].tutor + '|' + needs[ni].course + '|' + needs[ni].student.toLowerCase()] = g;
    }
    p.rows.forEach(function (r) {
      var key = String(r.tutor || r.staff || '').trim() + '|' + String(r.course || r.courseCode || '').trim() + '|' + String(r.student || '').trim().toLowerCase();
      if (confirmed[key]) r.grade = confirmed[key];
    });
  }
  if (st) st.textContent = '提交緊…';
  var body = { month: month, source: uploadState.source, fileName: uploadState.fileName || null };
  if (p.kind === 'tp') {
    body.rows = p.rows;
  } else if (p.kind === 'enrollment') {
    body.rows = p.rows;
    var edwardNeedsActual = p.rows.some(function (r) {
      return r.attendance === 'Present' && /^edward(\s+leung)?$/i.test(String(r.staff || '').trim());
    });
    if (edwardNeedsActual) {
      var edwardActualEl = $('manual-actual-edward');
      var edwardActual = edwardActualEl ? Number(edwardActualEl.value) : NaN;
      if (!isFinite(edwardActual) || edwardActual < 0 || edwardActualEl.value === '') {
        if (st) st.textContent = '請先填 Edward Leung 今個月實際人工總額。每次都要確認，唔可以假設固定價。';
        return;
      }
      body.manualActualSalaries = { 'Edward Leung': { total: edwardActual } };
    }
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
    var html = '<div class="bg-emerald-50 border border-emerald-200 rounded-xl p-4 text-sm text-emerald-900"><strong>上傳成功。</strong>';
    if (uploadState.fileName) html += '<p class="mt-1">檔案：' + esc(uploadState.fileName) + '</p>';
    if (res.source === 'tp') {
      html += '<p class="mt-1">有薪 ' + fmt(res.paidLessons) + ' 堂，全月 ' + money(res.grandTotal) + '，共 ' +
        fmt(res.tutorsCount) + ' 位老師有堂，$0 糧單 ' + fmt(res.zeroPayslipCount) + ' 位。</p>';
      if (res.excluded) {
        html += '<p class="mt-1">排除：試堂 ' + fmt(res.excluded.trial) + '、Availability ' + fmt(res.excluded.availability) +
          '、IT Support ' + fmt(res.excluded.itSupport) + '、Curtis ' + fmt(res.excluded.curtis) +
          '、App Test ' + fmt(res.excluded.test) + '、重複 ' + fmt(res.excluded.duplicate) + '。</p>';
      }
    } else if (res.source === 'enrollment') {
      html += '<p class="mt-1">實體 ' + money(res.inpersonTotal) + '，全月 ' + money(res.grandTotal) + '。</p>';
      if (res.skipped) html += '<p class="mt-1">唔計：非 Present ' + fmt(res.skipped.absent) + ' 行、CG Tutor 行 ' + fmt(res.skipped.cgTutor) + ' 行（請去 CG 頁入）。</p>';
    } else {
      html += '<p class="mt-1">' + esc(res.project) + '：' + fmt(res.presentCount) + ' 人次、學生 ' + money2(res.studentFees) +
        '、老師 ' + money2(res.teacherAmount) + '（扣 ' + fmt(res.deductedLessons) + ' 堂）。</p>';
      if (res.invoice) html += '<p class="mt-1">發票：' + esc(res.invoice.source) + ' ' + money2(res.invoice.amount) + '。</p>';
      if (res.warning) html += '<p class="mt-1"><span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-rose-100 text-rose-700">' + esc(res.warning) + '</span></p>';
    }
    if (res.issues && res.issues.length) {
      html += '<ul class="mt-2 space-y-1">' + res.issues.map(function (it) {
        return '<li class="text-xs ' + ((it.level || 'yellow') === 'red' ? 'text-rose-700' : 'text-amber-700') + '">' + esc(it.message || '') + '</li>';
      }).join('') + '</ul>';
    }
    html += '</div>';
    var resultBox = uploadResultBox();
    if (resultBox) resultBox.innerHTML = html;
    if (st) st.textContent = '';
    // 上傳完清快取，去總覽頁睇結果。
    if (monthCache.month === month) monthCache = { month: '', data: null };
    var goBtn = document.createElement('button');
    goBtn.type = 'button';
    goBtn.className = 'mt-3 px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition';
    goBtn.textContent = '去每月總覽睇結果';
    goBtn.addEventListener('click', function () { switchTab('dashboard'); });
    if (resultBox) resultBox.appendChild(goBtn);
  }).catch(function (e) {
    var html = '<div class="bg-rose-50 border border-rose-200 rounded-xl p-4 text-sm text-rose-900"><strong>上傳停咗，未匯入任何嘢。</strong><p class="mt-1">' + esc(e.message) + '</p>';
    var d = e.data || {};
    if (d.badRows && d.badRows.length) {
      html += '<p class="mt-2 font-medium">日期唔啱嘅行（頭 10 行）：</p><ul class="list-disc pl-5 text-xs">' + d.badRows.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.date || '') + ' ' + esc(r.course || '') + ' ' + esc(r.student || '') + '</li>';
      }).join('') + '</ul>';
    }
    if (d.mismatches && d.mismatches.length) {
      html += '<p class="mt-2 font-medium">課程／導師唔夾（頭 10 行）：</p><ul class="list-disc pl-5 text-xs">' + d.mismatches.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.course || '') + '（導師 ' + esc(r.tutor || '') + '，課程名入面係 ' + (r.mentioned || []).join('、') + '）</li>';
      }).join('') + '</ul>';
    }
    if (d.missingRules && d.missingRules.length) {
      html += '<p class="mt-2 font-medium">搵唔到分成規則（已入問題中心預填，去總覽問題中心入分成 % 儲存，之後再上傳）：</p><ul class="list-disc pl-5 text-xs">' + d.missingRules.map(function (r) {
        var subj = r.subject || parseCourseSubject(r.course);
        return '<li>' + esc(r.tutor || '') + (subj ? ' 教 <strong>' + esc(subj) + '</strong>' : '') + ' — ' + esc(r.course || '') +
          (r.feePerLesson != null ? '（$' + fmt(r.feePerLesson) + '／堂）' : '') + '</li>';
      }).join('') + '</ul>';
    }
    if (d.unresolved && d.unresolved.length) {
      html += '<p class="mt-2 font-medium">導師唔喺名單：</p><ul class="list-disc pl-5 text-xs">' + d.unresolved.map(function (r) {
        return '<li>第 ' + r.row + ' 行：' + esc(r.tutor || '') + ' — ' + esc(r.course || '') + '</li>';
      }).join('') + '</ul>';
    }
    html += '</div>';
    var resultBox2 = uploadResultBox();
    if (resultBox2) resultBox2.innerHTML = html;
    if (st) st.textContent = '';
  });
}

// ---------------------------------------------------------------------------
// §16. 出合約（只限 HR）— HR 影身份證上傳或人手入資料、入出糧戶口號碼同戶口名、
//      揀科目，App 按科目計法自動出合約。範本：Think.Math Group Limited，
//      Director Yeung Lai Nga, Biki，3 頁，第 3 節按科目計法。
//      唔會做的事：身份證相唔會自動讀出姓名／身份證號碼／銀行戶口／MPF；
//      呢頁唔會顯示身份證號碼、銀行戶口號碼、MPF。銀行戶口號碼只係用嚟寫入
//      合約文件本身，輸入嗰陣會遮住，唔會喺畫面其他地方顯示。
// ---------------------------------------------------------------------------
var CONTRACT_SUBJECTS = [
  '小學數學', '中學數學', '小學中文', '中學中文', '小學英文', '中學英文',
  '小學科學', '中學科學', '化學', '生物', '物理', '人文', '常識', '其他'
];

// 老師詳細頁「出新合約」預填：英文名／戶口名用私人資料戶口名，冇就用糧單名；
// 合約分成行自動對科目及計法（例 S1-S6 AL Biology…70% → 生物／固定70%），
// 對唔到先留薪酬補充，HR 核對修改後先生成，唔自動生成、唔留預設錯科。
function parseContractSplitLine(line) {
  var raw = String(line || '').trim()
    // 合約分成行前綴（例「合約（2026-11-11 生效）：」「網上合約（…生效）：」）
    // 係檔案標籤唔係合約內容，剝走先對科目，唔好漏入薪酬節。
    .replace(/^[^：:]{0,30}合約[^：:]{0,30}[：:]\s*/, '');
  if (!raw) return null;
  var lower = raw.toLowerCase();
  var secondary = /中學|secondary|\bs[1-6]\b|s1\s*[-–]\s*s6|\bal\b|ial|igcse|gcse|a[-\s]?level/.test(lower);
  var primary = /小學|primary|\bp[1-6]\b|p1\s*[-–]\s*p6/.test(lower);
  var subject = null, subjectWords = [];
  var defs = [
    ['生物', ['biology', '生物']], ['化學', ['chemistry', '化學']],
    ['物理', ['physics', '物理']], ['人文', ['humanities', '人文']],
    ['常識', ['general studies', '常識']],
    [secondary ? '中學科學' : '小學科學', ['science', '科學']],
    [primary ? '小學數學' : '中學數學', ['mathematics', 'maths', 'math', '數學']],
    [primary ? '小學英文' : '中學英文', ['english', '英文', '英語']],
    [primary ? '小學中文' : '中學中文', ['chinese', '中文', '語文']]
  ];
  for (var i = 0; i < defs.length; i++) {
    for (var j = 0; j < defs[i][1].length; j++) {
      if (lower.indexOf(defs[i][1][j]) !== -1) { subject = defs[i][0]; subjectWords = defs[i][1]; break; }
    }
    if (subject) break;
  }
  if (!subject) return null;
  var method = null;
  var pct = raw.match(/(\d+(?:\.\d+)?)\s*%/);
  if (/累進|progressive/.test(lower)) method = 'progressive';
  else if (pct && Number(pct[1]) === 60) method = 'fixed60';
  else if (pct && Number(pct[1]) === 70) method = 'fixed70';
  else if (/時薪|hourly|\/\s*(小時|hour|hr)\b/.test(lower)) method = 'hourly';
  else if (/固定.*(每堂|堂費)|每堂\s*\$|fixed.*lesson/.test(lower)) method = 'fixedamount';
  if (!method) return null;
  var note = raw.replace(/(\d+(?:\.\d+)?)\s*%/g, '').replace(/老師|teacher/gi, '');
  subjectWords.forEach(function (w) {
    note = note.replace(new RegExp(w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), '');
  });
  note = note.split(/[,，、;；]/).map(function (x) {
    return x.replace(/^[\s\-–—:：/]+|[\s\-–—:：/]+$/g, '').trim();
  }).filter(function (x, idx, arr) { return x && arr.indexOf(x) === idx; }).join(', ');
  if (method === 'hourly' || method === 'fixedamount') note = raw;
  // 科目名稱自由文字：預填完整分成行（只刪分成%同「老師」），HR 可改，合約用呢個名。
  var subjectName = raw.replace(/(\d+(?:\.\d+)?)\s*%/g, '').replace(/老師|teacher/gi, '')
    // 累進/分成細節（≤15 堂、16–35 堂…）係計法唔係科目名，薪酬節另有表列明
    .replace(/累進分成.*$/, '').replace(/累進.*$/, '')
    .replace(/[≤<]\s*\d+\s*堂.*$/, '').replace(/\d+\s*[-–—]\s*\d+\s*堂.*$/, '')
    .replace(/[\s,，、;；:：]+$/, '').replace(/\s{2,}/g, ' ').trim();
  if (method !== 'hourly' && method !== 'fixedamount') note = '';
  return { subject: subject, subjectName: subjectName, method: method, note: note };
}
function buildContractPrefill(t, priv, lines, effective) {
  var bankName = (priv && priv.bankAccountName) || '';
  var subjectLines = [], manualLines = [];
  (lines || []).map(function (x) { return String(x).trim(); }).filter(Boolean).forEach(function (line) {
    var parsed = parseContractSplitLine(line);
    if (parsed) subjectLines.push(parsed);
    // 純標籤行（合約生效標題等）唔係薪酬內容，唔入薪酬補充
    else if (!/合約.*生效|生效日期/.test(line)) manualLines.push(line);
  });
  return {
    tutorId: (t && t.id) || '',
    teacher: (t && t.payslipName) || '',
    idname: bankName || (t && t.payslipName) || '',
    bankName: bankName,
    effective: effective || (t && t.contractEffectiveDate) || '',
    subjectLines: subjectLines,
    manualLines: manualLines
  };
}

function renderContracts() {
  var v = viewEl(
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="file-signature" class="w-5 h-5 text-indigo-600"></i> 出合約</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">HR 影身份證上傳或人手入資料、入出糧戶口號碼同戶口名、揀科目，App 按科目計法自動出合約。按公司正本格式生成：網上＝Self Employed Contract（英文）；實體＝中文自僱導師聘書。萬用樣本：條款鎖死跟公司參考正本一字不改，只替換姓名、日期、科目同薪酬節；薪酬補充可人手加入。</p>' +
    '<p class="text-xs text-slate-500 mt-1"><strong>唔會做的事：</strong>上傳嘅身份證相唔會自動讀出姓名／身份證號碼／銀行戶口／MPF；呢頁唔會顯示身份證號碼、銀行戶口號碼、MPF。銀行戶口號碼只係用嚟寫入合約文件本身，輸入嗰陣會遮住，唔會喺畫面其他地方顯示。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-4">' +
    '<label class="block text-xs font-semibold text-slate-700">老師姓名 <input id="ct-teacher" type="text" placeholder="例如：陳大文" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">身份證上英文名 <input id="ct-idname" type="text" placeholder="合約上嘅英文全名" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">Country（正本欄位） <input id="ct-country" type="text" value="HONG KONG" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">ID/passport number（正本欄位，只印文件） <input id="ct-idno" type="password" autocomplete="off" placeholder="輸入後遮住，唔儲存唔顯示" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">生效日期 <input id="ct-effective" type="date" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">渠道 <select id="ct-channel" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal bg-white"><option value="online">網上</option><option value="inperson">實體</option></select></label>' +
    '<label class="block text-xs font-semibold text-slate-700">戶口名 <input id="ct-bankname" type="text" placeholder="出糧戶口名" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">出糧戶口號碼 <input id="ct-bankno" type="password" autocomplete="off" placeholder="輸入後會遮住，唔會顯示" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '</div>' +
     '<h3 class="text-sm font-bold text-slate-900 mt-5">科目及計法（每科揀一種）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">科目名稱格可人手入／改（例如 AL Biology, IAL Biology, IGCSE Biology, Biology），生成合約用呢個名稱；下拉科目同計法照揀，名稱留空就用下拉科目名。</p>' +
    '<div id="ct-subjects" class="space-y-2 mt-2"></div>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">薪酬補充（人手加入，可加多行）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">例如獎金／特別安排。打乜就喺合約薪酬節加嗰行，唔影響鎖死條款；唔填就唔出。</p>' +
    '<div id="ct-manuals" class="space-y-2 mt-2"></div>' +
    '<p class="mt-2"><button type="button" id="ct-add-manual" class="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">加一行薪酬補充</button></p>' +
    '<p class="mt-2"><button type="button" id="ct-add-subject" class="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium rounded-xl transition">加一科</button></p>' +
    '<p class="mt-3"><button type="button" id="ct-generate" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">生成合約（預覽）</button> ' +
    '<span class="text-xs text-slate-500" id="ct-status"></span></p>' +
    '<div id="ct-preview"></div>'
  );
  var subjBox = $('ct-subjects');
  function subjectRow(prefill) {
    var div = document.createElement('div');
    div.className = 'subject-row flex flex-wrap items-center gap-2';
    div.innerHTML =
      '<input type="text" class="ct-subject-name flex-1 min-w-64 px-2.5 py-2 border border-slate-300 rounded-lg text-sm" placeholder="科目名稱（人手入，合約用呢個名）"> ' +
      '<select class="ct-subject px-2.5 py-2 border border-slate-300 rounded-lg text-sm bg-white">' + CONTRACT_SUBJECTS.map(function (s) {
        return '<option value="' + esc(s) + '">' + esc(s) + '</option>';
      }).join('') + '</select> ' +
      '<select class="ct-method px-2.5 py-2 border border-slate-300 rounded-lg text-sm bg-white">' +
      '<option value="progressive">小學數學累進（≤15 堂 50%、16–35 堂 55%、≥36 堂 60%）</option>' +
      '<option value="fixed60">固定分成 60%</option>' +
      '<option value="fixed70">固定分成 70%</option>' +
      '<option value="hourly">時薪制（請喺備註寫時薪）</option>' +
      '<option value="fixedamount">固定每堂（請喺備註寫金額）</option>' +
      '</select> ' +
      '<input type="text" class="ct-note flex-1 min-w-40 px-2.5 py-2 border border-slate-300 rounded-lg text-sm" placeholder="備註（例如時薪／固定金額／年級）"> ' +
      '<button type="button" class="ct-remove text-xs text-rose-600 hover:underline">刪除呢科</button>';
    div.querySelector('.ct-remove').addEventListener('click', function () { div.remove(); });
    if (prefill) {
      div.querySelector('.ct-subject-name').value = prefill.subjectName || '';
      div.querySelector('.ct-subject').value = prefill.subject;
      div.querySelector('.ct-method').value = prefill.method;
      div.querySelector('.ct-note').value = prefill.note || '';
    }
    return div;
  }
  subjBox.appendChild(subjectRow());
  $('ct-add-subject').addEventListener('click', function () { subjBox.appendChild(subjectRow()); });
  var manualBox = $('ct-manuals');
  function manualRow() {
    var div = document.createElement('div');
    div.className = 'manual-row flex flex-wrap items-center gap-2';
    div.innerHTML = '<input type="text" class="ct-manual flex-1 min-w-40 px-2.5 py-2 border border-slate-300 rounded-lg text-sm" placeholder="薪酬補充（例如：每月獎金港幣 500 元）"> ' +
      '<button type="button" class="ct-remove-manual text-xs text-rose-600 hover:underline">刪除呢行</button>';
    div.querySelector('.ct-remove-manual').addEventListener('click', function () { div.remove(); });
    return div;
  }
  manualBox.appendChild(manualRow());
  $('ct-add-manual').addEventListener('click', function () { manualBox.appendChild(manualRow()); });
  // 由老師詳細頁「出新合約」過嚟：預填一次，HR 核對先生成 Word／PDF。
  if (state.contractPrefill) {
    var pf = state.contractPrefill;
    state.contractPrefill = null;
    $('ct-teacher').value = pf.teacher || '';
    $('ct-idname').value = pf.idname || '';
    $('ct-bankname').value = pf.bankName || '';
    $('ct-effective').value = pf.effective || '';
    if ((pf.subjectLines || []).length) {
      subjBox.innerHTML = '';
      pf.subjectLines.forEach(function (s) { subjBox.appendChild(subjectRow(s)); });
    }
    if ((pf.manualLines || []).length) {
      manualBox.innerHTML = '';
      pf.manualLines.forEach(function (line) {
        var row = manualRow();
        row.querySelector('.ct-manual').value = line;
        manualBox.appendChild(row);
      });
    }
    $('ct-status').textContent = '已按最新合約資料預填 ' + (pf.teacher || '') + '（科目及計法已自動更新），請核對身份證號碼同戶口號碼後，撳「生成合約（預覽）」。';
  }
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
  refreshIcons();
}

// 公司正本格式生成（2026-12-15 用戶要求：必須用公司現有合約格式）。
// 網上正本：Self Employed Contract，THINK. MATH GROUP LIMITED，A4 3 頁，
// 萬用樣本（2026-12-15 用戶拍板）：條款鎖死逐字跟參考 docx
// Scope of Work / Terms / Compensation / MPF / Teaching hours Calculation /
// Termination of Employment / Confidentiality / Miscellaneous / Governing Law，
// 簽署欄 Director: Yeung Lai Nga, Biki + Tutor。只改變數同薪酬節，
// 薪酬補充人手行加喺薪酬節。
// 實體正本：中文聘書，A4 2 頁，職位/聘用期/薪酬(按課程而定)/強積金/
// 聘用的終止/不可競爭/保密/其他規則，簽署欄主管 + 僱員姓名/H.K.I.D。
// 敏感欄（ID/passport number、H.K.I.D、出糧戶口號碼）只以 print-only
// 寫入文件，畫面預覽只見底線，唔儲存。
var CONTRACT_SUBJECT_EN = {
  '小學數學': 'Primary Math', '中學數學': 'Secondary Math',
  '小學中文': 'Primary Chinese', '中學中文': 'Secondary Chinese',
  '小學英文': 'Primary English', '中學英文': 'Secondary English',
  '小學科學': 'Primary Science', '中學科學': 'Secondary Science',
  '化學': 'Chemistry', '生物': 'Biology', '物理': 'Physics',
  '人文': 'Humanities', '常識': 'General Studies', '其他': 'Other'
};
function contractDateEn(iso) {
  if (!iso) return { day: '____', monthYear: '____________', dmy: '____/____/________' };
  var p = iso.split('-');
  var mon = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][Number(p[1]) - 1];
  return { day: String(Number(p[2])), monthYear: mon + ' ' + p[0],
    dmy: p[2] + '/' + p[1] + '/' + p[0] };
}
function contractCompensationEn(subjects) {
  var html = '';
  subjects.forEach(function (s) {
    var name = (s.subjectName && s.subjectName.trim()) || CONTRACT_SUBJECT_EN[s.subject] || s.subject;
    html += '<p class="ct-subj">' + esc(name) + (s.note ? ' (' + esc(s.note) + ')' : '') + '</p>';
    if (s.method === 'progressive') {
      html += '<p>This amount will be distributed between the Company and the Tutor ' +
        'according to the following ratio based on monthly attendance.</p><ul>' +
        '<li>For 15 attendances or below: 50/50</li>' +
        '<li>For 16 to 35 attendances: 45/55</li>' +
        '<li>For 36 attendances or above: 40/60</li></ul>';
    } else if (s.method === 'fixed60' || s.method === 'fixed70') {
      var ratio = s.method === 'fixed60' ? '40/60' : '30/70';
      html += '<p>The Tutor fee for each class will be based on the actual amount received ' +
        'and will be split in a ' + ratio + ' ratio between the Company and the Tutor ' +
        '(Company ' + (s.method === 'fixed60' ? '40' : '30') + '% / Tutor ' +
        (s.method === 'fixed60' ? '60' : '70') + '%).</p>';
    } else if (s.method === 'hourly') {
      html += '<p>Tutor fees will be calculated based on the student\'s monthly attendance ' +
        'and the following hourly rates:</p><ul>' +
        String(s.note || '').split(/[；;\n]/).filter(Boolean).map(function (line) {
          return '<li>' + esc(line.trim()) + '</li>';
        }).join('') + '</ul>';
    } else {
      html += '<p>Tutor fees will be calculated at a fixed amount per lesson' +
        (s.note ? ': ' + esc(s.note) : '') + '.</p>';
    }
  });
  return html;
}

// 合約抬頭（2026-12-15 用戶要求：online 及實體都要抬頭+logo，
// 預覽/列印/Word/PDF 一致）+ 頁尾公司資料。
function contractLetterheadHtml(channel) {
  var company = channel === 'inperson' ? 'THINK.MATH GROUP LIMITED' : 'THINK. MATH GROUP LIMITED';
  // 用戶 2026-12-15 更正兩個 logo：online 用 Online 橫版、實體用 Education Centre 橫版
  // （SVG 正本 logo-online.svg／logo-eductr.svg，預覽/PDF/Word 用高清 PNG 版一致清晰）。
  var logoSrc = channel === 'inperson' ? 'logo-eductr.png' : 'logo-online.png';
  var logoAlt = channel === 'inperson' ? 'MEGA THINK Education Centre' : 'MEGA THINK ONLINE';
  var logoCls = 'ct-logo ct-logo-wide';
  return '<div class="ct-letterhead"><img class="' + logoCls + '" src="' + logoSrc + '" alt="' + logoAlt + '">' +
    '<div class="ct-head-text"><p class="ct-company">' + company + '</p></div></div>';
}
function contractFooterHtml() {
  // 頁尾跟參考 docx：只有頁碼（online「P.」+頁碼、實體頁碼），
  // Word 用 footer PAGE 欄位、PDF 下載逐頁蓋頁碼，HTML 本身唔加公司名行。
  return '';
}
function contractPageLabel(channel, pageNo) {
  return channel === 'inperson' ? String(pageNo) : 'P.' + pageNo;
}
function contractManualLinesHtml(d) {
  return (d.manualLines || []).map(function (line) {
    return String(line || '').trim();
  }).filter(Boolean).map(function (line) {
    return '<p class="ct-manual">' + esc(line) + '</p>';
  }).join('');
}
function buildContractHtml(d) {
  var dt = contractDateEn(d.effective);
  // 老師資料填入值加底線（2026-12-15 用戶要求，跟參考檔空白底線樣式；
  // 預覽/PDF 用 CSS .ct-fill，Word 轉 <w:u>，三處一致）
  var fill = function (v) { return '<span class="ct-fill">' + esc(v) + '</span>'; };
  var idPrint = d.idNo ? '<span class="ct-fill"><span class="print-only-inline">' + esc(d.idNo) + '</span>' +
    '<span class="screen-only">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span></span>' : '________________';
  // 戶口資料唔入合約正文（參考合約冇 Payment account 行）。
  if (d.channel === 'inperson') {
    var p = d.effective ? d.effective.split('-') : null;
    var dateCn = p ? fill(p[0]) + ' 年  ' + fill(Number(p[1])) + '  月  ' + fill(Number(p[2])) + '  日' : '_________ 年  ___  月  _____  日';
    var salary = subjectsSalaryCn(d.subjects);
    return '<div class="contract-doc" id="contract-doc">' + contractLetterheadHtml('inperson') +
      '<p>致   ' + fill(d.idname || d.teacher) + '    :</p>' +
      '<p>於 ' + dateCn + '起，我們樂意根據下列條件聘用您為 自僱導師 :</p>' +
      '<h4>職位</h4><p>職位為     ' + fill('自僱導師') + '   。主要職責是自備教材及教導學生。</p>' +
      '<h4>聘用期</h4><p>聘用日期自   ' + (p ? fill(p[0]) + '   年   ' + fill(Number(p[1])) + '   月   ' + fill(Number(p[2])) + '   日' : '_____   年   ____   月   _____   日') + '開始。</p>' +
      '<h4>薪酬(按課程而定)</h4>' + salary + contractManualLinesHtml(d) +
      '<h4>強積金</h4><p>根據勞工法例安排。</p>' +
      '<h4>聘用的終止</h4><p>簽署本僱傭合約後，本校及您都可以根據下列情況終止僱傭關係：</p><ol>' +
      '<li>受聘首7天期間︰以7天的書面通知或代通知金;</li>' +
      '<li>受聘首兩個月期間︰以30天的書面通知或代通知金;</li>' +
      '<li>受聘首三個月或以上期間︰以60天的書面通知或代通知金;</li>' +
      '<li>若發現您有任何行為不檢，或任何有損本校利益及形象之行為，本校可以無須通知而立刻終止聘用。</li></ol>' +
      '<h4>不可競爭</h4><p>在聘用終止之後的24個月內，您絕對不能以任何方式，直接或間接經營或受聘與 ' +
      'Mega Think Education Centre或 Think.Math Group Limited相關的教育業務。</p>' +
      '<h4>保密</h4><p>在受聘期間及在聘用終止之後，您均不能向任何第三者透露本校的所有事務運作及任何資料。</p>' +
      '<h4>其他規則</h4><ol>' +
      '<li>您的受聘會受管理層不時發出的規定、章則或指引的規範，並受僱傭條例管轄。</li>' +
      '<li>本公司保留不時對本合約條款進行合理變更的權利</li>' +
      '<li>請假需要兩個星期前通知。</li>' +
      '<li>必須準時上課及下課後匯報學生上課報告。</li></ol>' +
      '<p>如願意接受本聘書所列出的各項聘用條件，請將已簽署的聘書正本交回本校。' +
      '我們深信您的資歷，定必可以發揮所長，開拓您在教育的事業。</p>' +
      '<div class="ct-sign"><div class="ct-sign-cell">' +
      '<p class="ct-sign-party">Mega Think  Education Centre<br>Think.Math Group Limited</p>' +
      '<div class="ct-sigspace"></div>' +
      '<p class="ct-sigline">主管︰_' + fill('Yeung Lai Nga ,Biki') + '____</p>' +
      '<p>日期︰___________________________</p></div>' +
      '<div class="ct-sign-cell">' +
      '<p class="ct-sign-party">僱員姓名︰    ' + fill(d.idname || d.teacher) + '     </p>' +
      '<div class="ct-sigspace"></div>' +
      '<p class="ct-sigline">H.K.I.D︰       ' + idPrint + '         </p>' +
      '<p>日期︰ ___________________________</p></div></div>' + contractFooterHtml() + '</div>';
  }
  var subjEn = d.subjects.map(function (s) {
    return (s.subjectName && s.subjectName.trim()) || CONTRACT_SUBJECT_EN[s.subject] || s.subject;
  }).join(', ');
  return '<div class="contract-doc" id="contract-doc">' + contractLetterheadHtml('online') +
    '<h3>Self Employed Contract</h3>' +
    '<p><strong>**THIS CONTRACT*</strong> is made this ' + (d.effective ? fill(dt.day) : dt.day) +
    ' day of ' + (d.effective ? fill(dt.monthYear) : dt.monthYear) +
    ', by and between Think.Math Group Limited (hereinafter "School"), and ID name ' +
    fill(d.idname || d.teacher) + ', Country ' + fill(d.country || 'HONG KONG') +
    ' ID/passport number ' + idPrint + '  (hereinafter "Tutor").</p>' +
    '<p>With effect from ' + (d.effective ? fill(dt.dmy) : dt.dmy) + ', we are pleased to engage you as Self-Employed ' +
    fill(d.subjects.map(function (s) { return CONTRACT_SUBJECT_EN[s.subject] || s.subject; }).join(', ')) + ' Tutor under the following criteria:</p>' +
    '<h4>1. Scope of Work</h4>' +
    '<p>a. The Tutor agrees to provide tutoring services to the School in the following ' +
    'subject(s): ' + fill(subjEn) + '. The Tutor will act as an agent of the School, ' +
    'delivering educational services to students as directed by the School. The main ' +
    'responsibilities include teaching, preparing teaching materials, managing teaching ' +
    'timeslots, reporting teaching progress to parents, responding to parents\' inquiries, ' +
    'and managing student attendance through the school-designated channel(s).</p>' +
    '<p>b. The Tutor shall be responsible for preparing the teaching materials and examination ' +
    'papers for the subjects taught, and ensuring the quality of instruction. The Tutor shall be ' +
    'required to regularly update their availability schedule for lessons. In the event that a time ' +
    'slot is booked by a student, the Tutor shall assume responsibility for that appointment and ' +
    'shall not be entitled to excuse any failure to fulfill it on the grounds of not having updated ' +
    'their schedule.</p>' +
    '<h4>2. Terms</h4><p>The Contract shall commence on ' + (d.effective ? fill(dt.dmy) : dt.dmy) +
    ' unless earlier terminated as provided herein.</p>' +
    '<h4>3. Compensation</h4><p>\u25cf Compensation</p>' +
    '<p>The School agrees to compensate the Tutor based on the actual revenue received of each class.  </p>' +
    contractCompensationEn(d.subjects) + contractManualLinesHtml(d) +
    '<p>\u25cf Calculation Method:</p>' +
    '<p>Actual tuition fees refer to the amount after deducting credit card processing fees ' +
    '(actual received amount x 3.4% + $2.35/transaction) (which can be adjusted based on ' +
    'data provided by the credit card company). Actual charges are calculated based on the ' +
    'attendance rate of the students being taught by the Tutor. The Tutor should verify the ' +
    'attendance of students before and after classes, and in case of any disputes regarding ' +
    'student attendance, the Tutor should report accordingly.</p>' +
    '<p>\u25cf Commission payments will be disbursed on the seventh day of the subsequent month.</p>' +
    '<h4>4. MPF</h4><p>Self-Employed Person under the MPF System is required to make mandatory ' +
    'contributions equal to 5% of their relevant income to an MPF scheme at regular intervals. ' +
    'Contributions are subject to the minimum and maximum relevant income levels. The Tutor ' +
    'should contribute in accordance with the Laws of Hong Kong.</p>' +
    '<h4>5. Teaching hours Calculation</h4>' +
    '<p>a.  The Teaching hours will be calculated as per student attendance by the ' +
    'School-designated channel(s).</p>' +
    '<p>b. The tutor should check the student\'s attendance before and after the lesson.</p>' +
    '<p>c. The tutor should report any disputes regarding student attendance records.</p>' +
    '<h4>6. Termination of Employment</h4>' +
    '<p>a. Upon signing this employment contract, either party may terminate this Agreement by ' +
    'providing 30 days\' advance written notice to the other party and completing all ' +
    'outstanding paid lessons.</p>' +
    '<p>b. If you are found to have engaged in any misconduct or any behavior that is detrimental ' +
    'to the interests and image of the School, the School may terminate the contract ' +
    'immediately without notice.</p>' +
    '<h4>7. Confidentiality</h4>' +
    '<p>c. The Tutor agrees to keep all student information confidential and not to disclose such ' +
    'information to any third party without the prior written consent of the School.</p>' +
    '<p>d. The Tutor agrees not to disclose the School business operation to third parties.</p>' +
    '<p>e. No private communication with parents or students is permitted; any such communication ' +
    'will be deemed a serious violation. All communication must be conducted through the ' +
    'company\'s designated platform. Under no circumstances shall the contractor provide personal ' +
    'contact information to parents or any third parties, including but not limited to phone ' +
    'numbers, WhatsApp, WeChat, or other communication tools. Any breach of this provision will ' +
    'be considered a violation of company regulations and may result in immediate termination of ' +
    'the contract and the pursuit of legal remedies.</p>' +
    '<h4>8. Miscellaneous</h4><p>The Company reserves the right to make reasonable changes to ' +
    'the terms of this Agreement from time to time.</p>' +
    '<h4>9. Governing Law</h4><p>This Agreement shall be governed by and construed in accordance ' +
    'with the laws of Hong Kong.</p>' +
    '<p>Please return the signed contract to the School if you accept all the terms herein. We are ' +
    'confident that your qualifications will enable you to advance your career in the education industry</p>' +
    '<div class="ct-sign"><div class="ct-sign-cell">' +
    '<p class="ct-sign-party">Mega Think Education Centre<br>Think.Math Group Limited</p>' +
    '<div class="ct-sigspace"></div><p class="ct-siglabel">Signature</p>' +
    '<p class="ct-sigline">Director:  ' + fill('Yeung Lai Nga, Biki') + '</p>' +
    '<p>Date: ___________________________</p></div>' +
    '<div class="ct-sign-cell"><p class="ct-sign-party">The Tutor</p>' +
    '<div class="ct-sigspace"></div><p class="ct-siglabel">Signature</p>' +
    '<p class="ct-sigline">The Tutor Name: ' + fill(d.idname || d.teacher) + '</p>' +
    '<p>Date: ___________________________</p></div></div>' + contractFooterHtml() + '</div>';
}
function subjectsSalaryCn(subjects) {
  // 次序跟參考：時薪句先、分成句後（多科都係咁排）
  var ordered = subjects.slice().sort(function (a, b) {
    return (a.method === 'hourly' ? 0 : 1) - (b.method === 'hourly' ? 0 : 1);
  });
  var lines = ordered.map(function (s) {
    var m = { progressive: '按每月出席累進分成（15堂或以下公司/老師 50/50、16–35堂 45/55、36堂或以上 40/60）',
      fixed60: ' 由老師準備教材，按堂數課算，該課堂實際收取學費  60 %。',
      fixed70: ' 由老師準備教材，按堂數課算，該課堂實際收取學費  70 %。',
      hourly: ' 教材由我司提供基本時薪港幣   ' + (s.note || '100') + '   元(不包括任何休息日及午飯時段)',
      fixedamount: '固定每堂港幣 ' + (s.note || '____') + ' 元' }[s.method] || s.method;
    return '<li>' + esc((s.subjectName && s.subjectName.trim()) || s.subject) + '：' + esc(m) + '</li>';
  });
  return '<ol>' + lines.join('') + '</ol>';
}
// ---- 合約下載 Word (.docx) / PDF（2026-12-15 用戶要求）----
// Word 係真 OOXML（手寫 zip store + document.xml，唔係假 .doc HTML），
// 內容由同一份 buildContractHtml 抽出，連抬頭 logo、條款、分成表、
// 簽署欄；敏感號碼（ID/戶口）入文件本身，畫面預覽仍然遮住
// （screen-only 底線唔入檔，print-only 號碼入檔）。
function contractXmlEsc(t) {
  return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function contractDecodeEntities(t) {
  return String(t).replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&');
}
// 將合約 HTML 抽成段落清單（純函數，瀏覽器/測試共用，唔靠 DOMParser）
function contractHtmlToBlocks(html) {
  var blocks = [], stack = [], skip = 0;
  var tokens = String(html).match(/<[^>]+>|[^<]+/g) || [];
  function nearestBlock() {
    for (var i = stack.length - 1; i >= 0; i--) if (stack[i].block) return stack[i];
    return null;
  }
  function flush(ctx) {
    if (ctx.block && ctx.block.text.replace(/\s+/g, ' ').trim()) {
      ctx.block.text = ctx.block.text.replace(/\n\s*\n+/g, '\n').replace(/^\s+/, '').replace(/\n+$/, '');
      blocks.push(ctx.block);
    }
    if (ctx.block) ctx.block = { type: ctx.block.type, text: '' };
  }
  tokens.forEach(function (tok) {
    if (tok.charAt(0) !== '<') {
      if (skip) return;
      var text = contractDecodeEntities(tok).replace(/[\uE000\uE001]/g, '');
      // .ct-fill 底線段用標記包住，contractParaXml 轉 Word <w:u>
      var underlined = false;
      for (var ui = 0; ui < stack.length; ui++) if (stack[ui].underline) underlined = true;
      if (underlined && text) text = '\uE000' + text + '\uE001';
      for (var i = stack.length - 1; i >= 0; i--) {
        if (stack[i].cell) { stack[i].cellLine += text; return; }
        if (stack[i].block) { stack[i].block.text += text; return; }
      }
      return;
    }
    var m = tok.match(/^<\s*(\/?)\s*([a-zA-Z0-9]+)([^>]*)>/);
    if (!m) return;
    var closing = !!m[1], tag = m[2].toLowerCase(), attrs = m[3] || '';
    var cls = (attrs.match(/class="([^"]*)"/) || [])[1] || '';
    if (skip) {
      if (!closing && tag !== 'br' && tag !== 'img') skip++;
      if (closing) skip--;
      return;
    }
    if (!closing && cls.indexOf('screen-only') !== -1) { skip = 1; return; }
    if (tag === 'br') {
      for (var j = stack.length - 1; j >= 0; j--) {
        if (stack[j].cell) { stack[j].cell.push(stack[j].cellLine.trim()); stack[j].cellLine = ''; return; }
        if (stack[j].block) { stack[j].block.text += '\n'; return; }
      }
      return;
    }
    if (tag === 'img') {
      if (cls.indexOf('ct-logo') !== -1) blocks.push({ type: 'logo', text: '' });
      return;
    }
    if (!closing) {
      var parent = nearestBlock();
      if (parent && (tag === 'p' || tag === 'h3' || tag === 'h4' || tag === 'li')) flush(parent);
      var ctx = { tag: tag };
      if (cls.indexOf('ct-fill') !== -1 || tag === 'u') ctx.underline = true;
      var inCell = stack.some(function (c) { return !!c.cell; });
      if (inCell && tag === 'div' && cls.indexOf('ct-sigspace') !== -1) {
        // 簽名空白位入 Word：記低標記，生成時出 2.8cm 空白加簽名線
        for (var q3 = stack.length - 1; q3 >= 0; q3--) {
          if (stack[q3].cell) {
            if (stack[q3].cellLine.trim()) stack[q3].cell.push(stack[q3].cellLine.trim());
            stack[q3].cellLine = '';
            stack[q3].cell.push('__SIGSPACE__');
            break;
          }
        }
      } else if (inCell && ['span', 'strong', 'em', 'b', 'i', 'u', 'a'].indexOf(tag) !== -1) {
        // 簽署欄內 inline 標籤（例如 H.K.I.D 號碼 span）唔拆行
      } else if (inCell && tag !== 'div') {
        ctx.cellPara = true;
        for (var q2 = stack.length - 1; q2 >= 0; q2--) {
          if (stack[q2].cell) {
            if (stack[q2].cellLine.trim()) stack[q2].cell.push(stack[q2].cellLine.trim());
            stack[q2].cellLine = ''; break;
          }
        }
      }
      else if (tag === 'div' && /(^|\s)ct-sign(\s|$)/.test(cls)) ctx.sign = { cells: [] };
      else if (tag === 'div' && stack.length && stack[stack.length - 1].sign) {
        ctx.cell = []; ctx.cellLine = '';
        stack[stack.length - 1].sign.cells.push(ctx.cell);
      } else if (tag === 'ol') ctx.counter = 0;
      else if (tag === 'h3') ctx.block = { type: 'title', text: '' };
      else if (tag === 'h4') ctx.block = { type: 'heading', text: '' };
      else if (tag === 'li') {
        var list = null;
        for (var k = stack.length - 1; k >= 0; k--) {
          if (stack[k].tag === 'ol' || stack[k].tag === 'ul') { list = stack[k]; break; }
        }
        var prefix = '\u2022 ';
        if (list && list.tag === 'ol') { list.counter++; prefix = list.counter + '. '; }
        ctx.block = { type: 'li', text: prefix };
      } else if (tag === 'p') {
        var type = 'p';
        if (cls.indexOf('ct-company') !== -1) type = 'company';
        else if (cls.indexOf('ct-centre') !== -1) type = 'centre';
        else if (cls.indexOf('ct-footer') !== -1) type = 'footer';
        else if (cls.indexOf('ct-subj') !== -1) type = 'subj';
        ctx.block = { type: type, text: '' };
      }
      stack.push(ctx);
    } else {
      for (var n = stack.length - 1; n >= 0; n--) {
        if (stack[n].tag === tag) {
          var done = stack.splice(n);
          done.forEach(function (c) {
            if (c.cellPara) {
              for (var q = stack.length - 1; q >= 0; q--) {
                if (stack[q].cell) {
                  if (stack[q].cellLine.trim()) stack[q].cell.push(stack[q].cellLine.trim());
                  stack[q].cellLine = ''; break;
                }
              }
            }
            if (c.cell) { if (c.cellLine.trim()) c.cell.push(c.cellLine.trim()); }
            if (c.block) flush(c);
            if (c.sign) blocks.push({ type: 'sign', cells: c.sign.cells, text: '' });
          });
          break;
        }
      }
    }
  });
  return blocks;
}
function contractParaXml(text, opts) {
  opts = opts || {};
  var jc = opts.jc || 'both';
  var under = false;
  var runs = String(text).split(/(\uE000|\uE001|\n)/).map(function (part) {
    if (part === '\uE000') { under = true; return ''; }
    if (part === '\uE001') { under = false; return ''; }
    if (part === '\n') return '<w:r><w:br/></w:r>';
    if (!part) return '';
    return '<w:r><w:rPr>' +
      '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="PMingLiU"/>' +
      (opts.bold ? '<w:b/>' : '') + (under ? '<w:u w:val="single"/>' : '') +
      '<w:sz w:val="' + (opts.sz || 24) + '"/></w:rPr>' +
      '<w:t xml:space="preserve">' + contractXmlEsc(part) + '</w:t></w:r>';
  }).join('');
  return '<w:p><w:pPr><w:jc w:val="' + jc + '"/>' +
    (opts.keepNext ? '<w:keepNext/>' : '') +
    (opts.borderBottom ? '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="111111"/></w:pBdr>' : '') +
    '<w:spacing w:before="' + (opts.before || 0) + '" w:after="' +
    (opts.after == null ? 100 : opts.after) + '" w:line="360" w:lineRule="auto"/>' +
    (opts.indent ? '<w:ind w:left="360" w:hanging="180"/>' : '') +
    '</w:pPr>' + runs + '</w:p>';
}
function contractBlocksToDocumentXml(blocks, hasLogo, channel) {
  // logo 尺寸跟渠道比例：online／實體都係橫版 5cm 闊，唔拉變形
  var logoCx = 1800000;
  var logoCy = channel === 'inperson' ? 439589 : 438046;
  var body = blocks.map(function (b) {
    if (b.type === 'logo') {
      if (!hasLogo) return '';
      return '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="60"/></w:pPr><w:r><w:drawing>' +
        '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="' + logoCx + '" cy="' + logoCy + '"/><wp:docPr id="1" name="logo"/>' +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:nvPicPr><pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
        '<pic:blipFill><a:blip r:embed="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>' +
        '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + logoCx + '" cy="' + logoCy + '"/></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    }
    if (b.type === 'company') return contractParaXml(b.text, { jc: 'center', bold: true, sz: 25, after: 0 });
    if (b.type === 'centre') return contractParaXml(b.text, { jc: 'center', after: 240 });
    if (b.type === 'title') return contractParaXml(b.text, { jc: 'center', bold: true, sz: 32, after: 240 });
    if (b.type === 'heading') return contractParaXml(b.text, { jc: 'left', bold: true, sz: 25, keepNext: true, before: 200, after: 60 });
    if (b.type === 'subj') return contractParaXml(b.text, { jc: 'left', bold: true, sz: 25, keepNext: true, before: 140, after: 60 });
    if (b.type === 'li') return contractParaXml(b.text, { jc: 'left', indent: true, after: 40 });
    if (b.type === 'footer') return contractParaXml(b.text, { jc: 'center', sz: 18, after: 0 });
    if (b.type === 'sign') {
      // 雙欄簽名線對齊：party 行數少嗰邊補空行
      var sigIdx = b.cells.map(function (lines) { return lines.indexOf('__SIGSPACE__'); });
      var sigMax = Math.max.apply(null, sigIdx.concat([0]));
      var cells = b.cells.map(function (lines, ci) {
        var pad = sigIdx[ci] >= 0 ? sigMax - sigIdx[ci] : 0;
        var padded = lines.slice();
        for (var pi = 0; pi < pad; pi++) padded.splice(sigIdx[ci], 0, '');
        lines = padded;
        return '<w:tc><w:tcPr><w:tcW w:w="4625" w:type="dxa"/>' +
          '<w:tcMar>' + (ci === 0
            ? '<w:right w:w="500" w:type="dxa"/>'
            : '<w:left w:w="500" w:type="dxa"/>') + '</w:tcMar></w:tcPr>' +
          lines.map(function (line) {
            if (line === '__SIGSPACE__') {
              // 簽名線之上留約 2.8cm 空白（1500 twips + 空行本身）
              return contractParaXml('', { jc: 'left', sz: 2, before: 1500, after: 100, borderBottom: true });
            }
            return contractParaXml(line, { jc: 'left', after: 80 });
          }).join('') + '</w:tc>';
      }).join('');
      return '<w:p><w:pPr><w:spacing w:before="300" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p>' +
        '<w:tbl><w:tblPr><w:tblW w:w="9250" w:type="dxa"/>' +
        '<w:tblLayout w:type="fixed"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="4625"/><w:gridCol w:w="4625"/></w:tblGrid>' +
        '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cells + '</w:tr></w:tbl>';
    }
    return contractParaXml(b.text, {});
  }).join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    body +
    '<w:sectPr><w:footerReference w:type="default" r:id="rId2" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>' +
    '<w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="907" w:right="1077" w:bottom="907" w:left="1077" w:header="720" w:footer="720"/>' +
    '</w:sectPr></w:body></w:document>';
}
var CONTRACT_CRC_TABLE = null;
function contractCrc32(bytes) {
  if (!CONTRACT_CRC_TABLE) {
    CONTRACT_CRC_TABLE = [];
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      CONTRACT_CRC_TABLE[n] = c >>> 0;
    }
  }
  var crc = 0xFFFFFFFF;
  for (var i = 0; i < bytes.length; i++) {
    crc = CONTRACT_CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}
// 最小 zip（store 無壓縮）— docx 本身就係 zip，Word/LibreOffice 都開到
function contractZipStore(files) {
  var enc = new TextEncoder(), chunks = [], central = [], offset = 0;
  function u16(v) { return [v & 255, (v >>> 8) & 255]; }
  function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
  files.forEach(function (f) {
    var name = enc.encode(f.name), data = f.data, crc = contractCrc32(data);
    var local = new Uint8Array([].concat(u32(0x04034b50), u16(20), u16(0x0800), u16(0),
      u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length),
      u16(name.length), u16(0)));
    chunks.push(local, name, data);
    central.push(new Uint8Array([].concat(u32(0x02014b50), u16(20), u16(20), u16(0x0800),
      u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length),
      u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(offset))), name);
    offset += local.length + name.length + data.length;
  });
  var centralSize = central.reduce(function (s, c) { return s + c.length; }, 0);
  var end = new Uint8Array([].concat(u32(0x06054b50), u16(0), u16(0),
    u16(files.length), u16(files.length), u32(centralSize), u32(offset), u16(0)));
  var out = new Uint8Array(offset + centralSize + end.length), pos = 0;
  chunks.concat(central, [end]).forEach(function (c) { out.set(c, pos); pos += c.length; });
  return out;
}
function buildContractDocxBytes(html, logoBytes, channel) {
  var enc = new TextEncoder();
  var blocks = contractHtmlToBlocks(html);
  var files = [
    { name: '[Content_Types].xml', data: enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      (logoBytes ? '<Default Extension="png" ContentType="image/png"/>' : '') +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
      '</Types>') },
    { name: '_rels/.rels', data: enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>') },
    { name: 'word/document.xml',
      data: enc.encode(contractBlocksToDocumentXml(blocks, !!logoBytes, channel)) }
  ];
  // 頁尾頁碼跟參考：online「P.」+PAGE 欄位、實體只有 PAGE 欄位
  var footerPrefix = channel === 'inperson' ? '' : 'P.';
  files.push({ name: 'word/footer1.xml', data: enc.encode(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>' +
    (footerPrefix ? '<w:r><w:t>' + footerPrefix + '</w:t></w:r>' : '') +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p></w:ftr>') });
  files.push({ name: 'word/_rels/document.xml.rels', data: enc.encode(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    (logoBytes ? '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>' : '') +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
    '</Relationships>') });
  if (logoBytes) files.push({ name: 'word/media/logo.png', data: logoBytes });
  return contractZipStore(files);
}
function contractFileBase(d) {
  var name = String(d.idname || d.teacher || 'teacher').replace(/[\\/:*?"<>|]/g, '').trim() || 'teacher';
  return 'contract_' + name.replace(/\s+/g, '_') + '_' + d.channel;
}
function downloadContractWord(d) {
  var st = $('ct-status');
  if (st) st.textContent = '生成 Word 檔緊…';
  fetch(d.channel === 'inperson' ? 'logo-eductr.png' : 'logo-online.png')
    .then(function (r) { return r.ok ? r.arrayBuffer() : null; })
    .catch(function () { return null; })
    .then(function (buf) {
      var bytes = buildContractDocxBytes(buildContractHtml(d),
        buf ? new Uint8Array(buf) : null, d.channel);
      downloadBlob(contractFileBase(d) + '.docx', new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
      if (st) st.textContent = 'Word 檔已下載（連抬頭 logo，敏感號碼已入文件）。';
    }).catch(function (e) {
      if (st) st.textContent = 'Word 生成失敗：' + e.message;
    });
}
// PDF 直接下載：離屏 A4 闊渲染（print-only 號碼顯示），分頁切喺空白行，
// 唔切斷條款/簽署位。
function downloadContractPdf(d) {
  var st = $('ct-status');
  if (typeof html2canvas === 'undefined' || !window.jspdf) {
    if (st) st.textContent = 'PDF 工具載入唔到，請重新整理頁面再試。';
    return;
  }
  if (st) st.textContent = '生成 PDF 檔緊…';
  var wrap = document.createElement('div');
  wrap.className = 'ct-exporting';
  wrap.style.cssText = 'position:fixed;left:-10000px;top:0;width:21cm;background:#fff;';
  wrap.innerHTML = buildContractHtml(d);
  document.body.appendChild(wrap);
  var node = wrap.querySelector('.contract-doc');
  html2canvas(node, { scale: 2, useCORS: true, backgroundColor: '#ffffff' })
    .then(function (canvas) {
      var pdf = new window.jspdf.jsPDF('p', 'mm', 'a4');
      // 每頁底部預留 12mm 俾頁碼，正文切點唔入頁腳區，頁碼唔壓正文
      var pageHpx = canvas.width * 285 / 210, y = 0, first = true, pageNo = 0;
      var ctx = canvas.getContext('2d');
      while (y < canvas.height) {
        var cut = Math.min(y + pageHpx, canvas.height);
        if (cut < canvas.height) {
          // 向上搵空白行做切點，避免切斷文字/簽署位
          var limit = Math.max(y + pageHpx * 0.8, cut - pageHpx * 0.15);
          for (var row = Math.floor(cut); row > limit; row--) {
            var px = ctx.getImageData(0, row, canvas.width, 1).data, dark = 0;
            for (var x = 0; x < px.length; x += 16) if (px[x] < 200) dark++;
            if (dark === 0) { cut = row; break; }
          }
        }
        var slice = document.createElement('canvas');
        slice.width = canvas.width; slice.height = Math.max(1, Math.round(cut - y));
        slice.getContext('2d').drawImage(canvas, 0, y, canvas.width, slice.height,
          0, 0, canvas.width, slice.height);
        if (!first) pdf.addPage();
        first = false;
        pdf.addImage(slice.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, 210,
          210 * slice.height / canvas.width);
        pageNo++;
        pdf.setFontSize(9);
        pdf.text(contractPageLabel(d.channel, pageNo), 105, 292, { align: 'center' });
        y = cut;
      }
      pdf.save(contractFileBase(d) + '.pdf');
      if (st) st.textContent = 'PDF 檔已下載（連抬頭 logo，敏感號碼已入文件）。';
    }).catch(function (e) {
      if (st) st.textContent = 'PDF 生成失敗：' + e.message;
    }).then(function () { wrap.remove(); });
}

function saveGeneratedContract(d, ust) {
  if (ust) ust.textContent = '儲存合約正本緊…';
  fetch(d.channel === 'inperson' ? 'logo-eductr.png' : 'logo-online.png')
    .then(function (r) { return r.ok ? r.arrayBuffer() : null; }).catch(function () { return null; })
    .then(function (buf) {
      var bytes = buildContractDocxBytes(buildContractHtml(d), buf ? new Uint8Array(buf) : null, d.channel);
      var bin = '';
      for (var i = 0; i < bytes.length; i += 8192) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
      var note = '合約分成：' + d.subjects.map(function (x) {
        return (x.subjectName || x.subject) + ' ' + ({fixed60:'60%',fixed70:'70%',progressive:'累進',hourly:'時薪',fixedamount:'固定每堂'}[x.method] || x.method);
      }).join('；');
      return api('contracts', { op: 'upload', teacher: d.teacher,
        fileName: contractFileBase(d) + '_' + (d.effective || 'nodate') + '.docx',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        contentBase64: btoa(bin), channel: d.channel, effectiveDate: d.effective || null, note: note });
    }).then(function () {
      if (ust) ust.textContent = '已儲存做合約正本（舊合約保留，唔會覆蓋）。記得同步計糧規則（如改咗比例）。';
    }).catch(function (e) {
      if (ust) ust.textContent = '儲存失敗：' + e.message + '（可先下載 Word／PDF 再去老師頁上傳）';
    });
}

function generateContract() {
  var d = {
    teacher: $('ct-teacher').value.trim(), idname: $('ct-idname').value.trim(),
    country: $('ct-country').value.trim(), idNo: $('ct-idno').value.trim(),
    effective: $('ct-effective').value, channel: $('ct-channel').value,
    bankName: $('ct-bankname').value.trim(), bankNo: $('ct-bankno').value,
    subjects: [], manualLines: []
  };
  var st = $('ct-status');
  if (!d.teacher && !d.idname) { if (st) st.textContent = '請填老師姓名。'; return; }
  document.querySelectorAll('.subject-row').forEach(function (row) {
    d.subjects.push({ subject: row.querySelector('.ct-subject').value,
      subjectName: row.querySelector('.ct-subject-name').value.trim(),
      method: row.querySelector('.ct-method').value,
      note: row.querySelector('.ct-note').value.trim() });
  });
  document.querySelectorAll('.ct-manual').forEach(function (input) {
    if (input.value.trim()) d.manualLines.push(input.value.trim());
  });
  if (!d.subjects.length) { if (st) st.textContent = '請加最少一科。'; return; }
  var preview = $('ct-preview');
  preview.innerHTML = buildContractHtml(d) +
    '<p class="text-xs text-slate-500">預覽即列印樣（敏感號碼畫面只見底線，列印先出）。請 HR 核對後下載 Word／PDF 或列印。</p>' +
    '<div class="flex flex-wrap gap-2 mt-3"><button type="button" id="ct-word" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">下載 Word (.docx)</button> ' +
    '<button type="button" id="ct-pdf" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">下載 PDF</button> ' +
    '<button type="button" id="ct-print" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">列印</button> ' +
    '<button type="button" id="ct-upload" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">儲存呢份合約做正本</button> ' +
    ((state.contractPrefill && state.contractPrefill.tutorId && state.contractPrefill.teacher === d.teacher) ?
    '<button type="button" id="ct-goto-rule" class="px-4 py-2 bg-amber-50 border border-amber-300 text-amber-800 text-sm font-medium rounded-xl transition">同步計糧規則（新增規則）</button> ' : '') +
    '<span class="text-xs text-slate-500 self-center" id="ct-upload-status"></span></div>';
  if (st) st.textContent = '已按公司正本格式生成預覽，請核對。' + (!d.idNo ? '注意：ID/passport number 未填，合約嗰格係空白底線。' : '') + (!d.effective ? '注意：生效日期未填，合約日期係空白底線。' : '');
  $('ct-word').addEventListener('click', function () { downloadContractWord(d); });
  $('ct-pdf').addEventListener('click', function () { downloadContractPdf(d); });
  $('ct-print').addEventListener('click', function () {
    var pa = $('print-area');
    pa.innerHTML = $('contract-doc').outerHTML;
    document.body.classList.add('printing');
    window.print();
    setTimeout(function () {
      document.body.classList.remove('printing');
      pa.innerHTML = '';
    }, 500);
  });
  $('ct-upload').addEventListener('click', function () {
    saveGeneratedContract(d, $('ct-upload-status'));
  });
  var ruleBtn = $('ct-goto-rule');
  if (ruleBtn) ruleBtn.addEventListener('click', function () {
    if (state.contractPrefill && state.contractPrefill.tutorId) openRuleModal(state.contractPrefill.tutorId);
  });
}

// ---------------------------------------------------------------------------
// §17. 其他課程（只限 HR）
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
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="plus-square" class="w-5 h-5 text-indigo-600"></i> 其他課程</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">HR 隨時加新班（朗誦班、暑期班等），打課程名、老師、計法，打一次記住，下個月自動計。短期班可停用。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-4">' +
    '<label class="block text-xs font-semibold text-slate-700">課程名 <input id="oc-course" type="text" placeholder="例如：朗誦班（P1–P3）" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">老師 <input id="oc-teacher" type="text" placeholder="老師正式名" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">計法 <select id="oc-method" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal bg-white">' +
    '<option value="split">分 %（固定分成）</option>' +
    '<option value="hourly">時薪制</option>' +
    '<option value="fixed">固定每堂</option>' +
    '</select></label>' +
    '<label class="block text-xs font-semibold text-slate-700">數值 <input id="oc-value" type="number" min="0" step="1" placeholder="分 % 填 60／70；時薪／固定填金額" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">每堂學費 <input id="oc-fee" type="number" min="0" step="1" placeholder="例如 380（唔填就由報表攞）" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">有合約？ <select id="oc-contract" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal bg-white"><option value="yes">有合約</option><option value="no">無合約</option></select></label>' +
    '</div>' +
    '<p class="mt-3"><button type="button" id="oc-add" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">加入待辦清單</button> ' +
    '<button type="button" id="oc-export" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">匯出規則 JSON（俾後端管理員加入）</button> ' +
    '<span class="text-xs text-slate-500" id="oc-status"></span></p>' +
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
  refreshIcons();
}

function renderPendingCourses() {
  var box = $('oc-list');
  if (!box) return;
  if (!pendingCourses.length) {
    box.innerHTML = '<p class="text-xs text-slate-500 mt-3">未有待辦新班。</p>';
    return;
  }
  var html = '<div class="overflow-x-auto mt-3"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200">' +
    '<th class="py-2 px-2">課程</th><th class="py-2 px-2">老師</th><th class="py-2 px-2">計法</th><th class="py-2 px-2 text-right">數值</th>' +
    '<th class="py-2 px-2 text-right">學費／堂</th><th class="py-2 px-2">合約</th><th class="py-2 px-2">狀態</th><th class="py-2 px-2"></th></tr></thead><tbody>';
  pendingCourses.forEach(function (c, i) {
    var methodText = c.method === 'split' ? '固定分成 ' + c.value + '%'
      : c.method === 'hourly' ? '時薪 $' + c.value + '／小時' : '固定 $' + c.value + '／堂';
    html += '<tr class="border-b border-slate-100"><td class="py-2 px-2 font-medium text-slate-800">' + esc(c.course) + '</td><td class="py-2 px-2">' + esc(c.tutor) + '</td><td class="py-2 px-2">' + esc(methodText) + '</td>' +
      '<td class="py-2 px-2 text-right">' + fmt(c.value) + '</td>' +
      '<td class="py-2 px-2 text-right">' + (c.fee != null ? money(c.fee) : '—') + '</td>' +
      '<td class="py-2 px-2">' + (c.hasContract ? '有合約' : '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-amber-100 text-amber-700">無合約，人手確認</span>') + '</td>' +
      '<td class="py-2 px-2">' + (c.confirmed ? '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-emerald-100 text-emerald-700">已寫入規則檔' + (c.appRuleId != null ? '（appRuleId ' + c.appRuleId + '）' : '') + '</span>' : '<span class="px-2 py-0.5 text-[11px] font-bold rounded-full bg-amber-100 text-amber-700">未寫入規則檔</span>') +
      (c.active ? '' : '（已停用）') + '</td>' +
      '<td class="py-2 px-2 whitespace-nowrap">' +
      (!c.confirmed ? '<button type="button" class="text-indigo-600 hover:underline text-xs" data-oc-confirm="' + i + '">寫入規則檔</button> ' : '') +
      '<button type="button" class="text-slate-600 hover:underline text-xs" data-oc-toggle="' + i + '">' + (c.active ? '停用' : '恢復') + '</button> ' +
      '<button type="button" class="text-rose-600 hover:underline text-xs" data-oc-del="' + i + '">刪除</button></td></tr>';
  });
  html += '</tbody></table></div>';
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
// §18. 設定（只限 HR）— 開戶口（createUser）＋ 重設密碼 ＋ 停用／啟用 ＋
//      公司設定 ＋ 改動記錄
// ---------------------------------------------------------------------------
function renderSettings() {
  var v = viewEl(
    '<h2 class="text-base font-bold text-slate-900 flex items-center gap-2"><i data-lucide="settings" class="w-5 h-5 text-indigo-600"></i> 設定</h2>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">登入帳號管理（開戶口）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">幫新人開帳號（用戶名＋密碼）。密碼只存加鹽雜湊，唔存明文，唔會喺呢度顯示。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-3">' +
    '<label class="block text-xs font-semibold text-slate-700">新用戶名 <input id="su-username" type="text" autocomplete="off" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">新密碼（最少 4 位） <input id="su-password" type="password" autocomplete="new-password" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">角色 <select id="su-role" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal bg-white"><option value="HR">HR</option><option value="director">董事</option></select></label>' +
    '<label class="block text-xs font-semibold text-slate-700">Google 電郵（第一重登入用） <input id="su-email" type="email" placeholder="例如：xxx@gmail.com（可留空，之後補）" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '</div>' +
    '<p class="mt-3"><button type="button" id="su-create" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">開戶口</button> ' +
    '<span class="text-xs text-slate-500" id="su-status"></span></p>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">重設密碼</h3>' +
    '<p class="text-xs text-slate-500 mt-1">幫現有帳號重設密碼（新密碼只存加鹽雜湊，唔存明文；改動記錄只記邊個帳號重設咗，唔記密碼值）。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-3">' +
    '<label class="block text-xs font-semibold text-slate-700">用戶名 <input id="rp-username" type="text" autocomplete="off" placeholder="例如：Biki" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">新密碼（最少 4 位） <input id="rp-password" type="password" autocomplete="new-password" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '</div>' +
    '<p class="mt-3"><button type="button" id="rp-reset" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">重設密碼</button> ' +
    '<span class="text-xs text-slate-500" id="rp-status"></span></p>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">停用／啟用帳號</h3>' +
    '<p class="text-xs text-slate-500 mt-1">停用後該帳號登入會被拒。唔可以停用自己嘅帳號（全公司得一位 HR，停用自己就冇人可以再啟用返）。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-3">' +
    '<label class="block text-xs font-semibold text-slate-700">用戶名 <input id="sa-username" type="text" autocomplete="off" placeholder="例如：Henry" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '</div>' +
    '<p class="mt-3"><button type="button" id="sa-deactivate" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">停用</button> ' +
    '<button type="button" id="sa-activate" class="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-sm font-medium rounded-xl transition">啟用</button> ' +
    '<span class="text-xs text-slate-500" id="sa-status"></span></p>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">學生年級（上次確認記錄）</h3>' +
    '<p class="text-xs text-slate-500 mt-1">時薪課程（例如 Leo Science-031）按年級計，TP 匯出無年級欄。呢度只係「上次確認」記錄，等上傳嗰陣提示可以預填（例如「上次係 P4」），唔係計數依據——每次上傳 App 都會再問一次，唔會自動用返舊年級，因為學生每年升班。只存學生名同年級，唔存其他資料。</p>' +
    '<div class="grid grid-cols-1 sm:grid-cols-3 gap-3 mt-3">' +
    '<label class="block text-xs font-semibold text-slate-700">學生名 <input id="sg-name" type="text" autocomplete="off" placeholder="輸入學生名" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal"></label>' +
    '<label class="block text-xs font-semibold text-slate-700">年級 <select id="sg-grade" class="mt-1 w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-normal bg-white">' + gradeOptionsHtml('') + '</select></label>' +
    '<div class="flex items-end"><button type="button" id="sg-save" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-medium rounded-xl shadow-sm transition">儲存</button> ' +
    '<span class="text-xs text-slate-500 ml-2" id="sg-status"></span></div></div>' +
    '<div id="sg-list" class="mt-2">' + viewLoading() + '</div>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">公司設定</h3>' +
    '<div id="company-box" class="mt-2">' + viewLoading() + '</div>' +
    '<h3 class="text-sm font-bold text-slate-900 mt-5">改動記錄（只限 HR）</h3>' +
    '<div id="changelog-box" class="mt-2">' + viewLoading() + '</div>'
  );
  $('su-create').addEventListener('click', function () {
    var username = $('su-username').value.trim();
    var password = $('su-password').value;
    var role = $('su-role').value;
    var email = $('su-email').value.trim();
    var st = $('su-status');
    if (!username || !password) { if (st) st.textContent = '請輸入新用戶名同密碼。'; return; }
    if (st) st.textContent = '開緊戶口…';
    api('createUser', { newUsername: username, newPassword: password, role: role, newGoogleEmail: email || '' })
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
    api('resetPassword', { targetUsername: username, newPassword: password }).then(function (res) {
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
    api('setUserActive', { targetUsername: username, active: active }).then(function (res) {
      if (st) st.textContent = res.username + (res.active ? ' 已啟用。' : ' 已停用（登入會被拒）。');
      $('sa-username').value = '';
    }).catch(function (e) {
      if (st) st.textContent = (active ? '啟用失敗：' : '停用失敗：') + e.message;
    });
  }
  $('sa-deactivate').addEventListener('click', function () { setUserActive(false); });
  $('sa-activate').addEventListener('click', function () { setUserActive(true); });
  // 學生年級（上次確認記錄）：載入列表、儲存／更新。
  function loadStudentGradesList() {
    var box = $('sg-list');
    if (!box) return;
    api('getStudentGrades', {}).then(function (data) {
      var grades = data.grades || [];
      if (!grades.length) {
        box.innerHTML = '<p class="text-xs text-slate-500">未有學生年級記錄。第一次上傳時薪課程嗰陣，App 會問你每個學生咩年級，確認咗之後會自動記低喺呢度。</p>';
        return;
      }
      var html = '<div class="overflow-x-auto max-h-64 overflow-y-auto"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200"><th class="py-2 px-2">學生</th><th class="py-2 px-2">上次年級</th><th class="py-2 px-2"></th></tr></thead><tbody>';
      grades.forEach(function (g) {
        html += '<tr class="border-b border-slate-100"><td class="py-2 px-2">' + esc(g.student) + '</td><td class="py-2 px-2">' + esc(g.grade) + '</td>' +
          '<td class="py-2 px-2"><button type="button" class="sg-edit text-indigo-600 hover:text-indigo-800 font-medium" data-sg-student="' + esc(g.student) + '" data-sg-grade="' + esc(g.grade) + '">改</button></td></tr>';
      });
      html += '</tbody></table></div><p class="text-xs text-slate-500 mt-1">共 ' + fmt(grades.length) + ' 位學生。撳「改」會將學生名同年級填返入上面，改完撳儲存。</p>';
      box.innerHTML = html;
      box.querySelectorAll('.sg-edit').forEach(function (btn) {
        btn.addEventListener('click', function () {
          $('sg-name').value = btn.getAttribute('data-sg-student') || '';
          $('sg-grade').value = btn.getAttribute('data-sg-grade') || '';
          $('sg-name').focus();
        });
      });
    }).catch(function (e) {
      box.innerHTML = viewError(e.message);
    });
  }
  loadStudentGradesList();
  $('sg-save').addEventListener('click', function () {
    var name = $('sg-name').value.trim();
    var grade = $('sg-grade').value;
    var st = $('sg-status');
    if (!name || !grade) { if (st) st.textContent = '請輸入學生名同揀年級。'; return; }
    if (st) st.textContent = '儲存緊…';
    api('setStudentGrade', { studentName: name, grade: grade }).then(function (res) {
      if (st) st.textContent = '已儲存：' + res.student + '（' + res.grade + '）' + (res.isNew ? '。' : '（已更新上次記錄）。');
      $('sg-name').value = '';
      $('sg-grade').value = '';
      loadStudentGradesList();
    }).catch(function (e) {
      if (st) st.textContent = '儲存失敗：' + e.message;
    });
  });
  // 公司設定：僱主檔案號碼由 Script Property 設定，App 冇 action 改佢；呢度只顯示狀態。
  api('annual', { year: '2026-27' }).then(function (data) {
    var box = $('company-box');
    if (!box) return;
    box.innerHTML = '<table class="w-full text-left border-collapse text-xs sm:text-sm"><tbody>' +
      '<tr class="border-b border-slate-100"><th class="py-2 pr-2 w-44 text-slate-600 font-medium">公司</th><td class="py-2">' + esc(SCHOOL) + '</td></tr>' +
      '<tr class="border-b border-slate-100"><th class="py-2 pr-2 text-slate-600 font-medium">電話</th><td class="py-2">' + esc(SCHOOL_PHONE) + '</td></tr>' +
      '<tr class="border-b border-slate-100"><th class="py-2 pr-2 text-slate-600 font-medium">Drive 資料夾</th><td class="py-2">AI 糧單&amp; APP（ID ' + esc(DRIVE_FOLDER_ID) + '，擁有人 megathink00@gmail.com）</td></tr>' +
      '<tr><th class="py-2 pr-2 text-slate-600 font-medium">僱主檔案號碼（IR56M）</th><td class="py-2">' + (data.employerFileNoSet ? '已設定' : '未設定') +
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
      box.innerHTML = '<p class="text-xs text-slate-500">未有改動記錄。</p>';
      return;
    }
    var html = '<div class="overflow-x-auto max-h-96 overflow-y-auto"><table class="w-full text-left border-collapse text-xs"><thead><tr class="bg-slate-50 text-slate-600 border-b border-slate-200"><th class="py-2 px-2">時間</th><th class="py-2 px-2">動作</th><th class="py-2 px-2">邊個</th><th class="py-2 px-2">詳情</th></tr></thead><tbody>';
    entries.forEach(function (en) {
      html += '<tr class="border-b border-slate-100"><td class="py-2 px-2 whitespace-nowrap">' + esc((en.at || '').replace('T', ' ').substring(0, 19)) + '</td>' +
        '<td class="py-2 px-2">' + esc(en.action || '') + '</td><td class="py-2 px-2">' + esc(en.by || '') + '</td><td class="py-2 px-2">' + esc(en.detail || '') + '</td></tr>';
    });
    html += '</tbody></table></div><p class="text-xs text-slate-500 mt-1">共 ' + fmt(data.total) + ' 筆，顯示最新 ' + entries.length + ' 筆。</p>';
    box.innerHTML = html;
  }).catch(function (e) {
    var box = $('changelog-box');
    if (box) box.innerHTML = viewError(e.message);
  });
  refreshIcons();
}

// ---------------------------------------------------------------------------
// §19. 初始化
// ---------------------------------------------------------------------------
// ============================================================================
// 公司付款／Claim（2026-12-10 定案）
// HR 影相 OCR 入數（全部欄位可改）→ 提交 Edward → 批准/退回（唔使原因）
// → 報告 PDF（憑證＋收據逐頁）存 claim 夾＋App 存檔。唔印紙唔簽名。
// ============================================================================
var CLAIMANTS = ['Biki', 'Edward', 'Stephanie', 'Henry'];
var CLAIM_CATEGORIES = ['清潔', '水電', '廣告', '傢俬設備', '交通', '餐飲', '政府費用', '影印機', '郵費', '雜項'];
var claimsState = { data: null, canApprove: false, isHR: false, search: '', receiptFileId: null, receiptDataUrl: null, receiptKind: null, ocr: null, editingId: null, recFilterMode: 'selected', recYear: '', recMonth: '', flash: '' };

function cleaningSaturdays(month) {
  var p = String(month || '').split('-'), y = Number(p[0]), m = Number(p[1]), out = [];
  if (!y || !m) return out;
  var d = new Date(y, m - 1, 1);
  while (d.getMonth() === m - 1) {
    if (d.getDay() === 6) out.push(y + '-' + String(m).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'));
    d.setDate(d.getDate() + 1);
  }
  return out;
}
function cleaningFee(month) { return 7000 + cleaningSaturdays(month).length * 200; }
// 清潔費掣拆賬文字：跟所選月份計，唔係計死（4個星期六$7,800／5個$8,000）
function cleaningFeeLabel(month) {
  var sats = cleaningSaturdays(month).length;
  var m = Number(String(month || '').slice(5, 7));
  return '加' + m + '月清潔費（Biki $7,000＋' + sats + '個星期六×$200＝$' +
    cleaningFee(month).toLocaleString('en-US') + '）';
}
// Claim 編號顯示：新編號（稅務年度序號，例如 202631）優先；未補號嘅舊記錄
// 顯示原編號 #30 等；兩樣都冇顯示 —。編號由後端派（舊表#30之後202631起，
// 12月清潔202631…冬至202634，之後202635起、刪除唔重用），前端唔自己計號。
function claimNoDisplay(rec) {
  if (!rec) return '—';
  if (rec.claimNo) return String(rec.claimNo);
  if (rec.originalNumber != null) return '#' + rec.originalNumber;
  return '—';
}
// 收據檔名顯示（2027-01-02 用戶定案）：CLAIM-<編號> <CLAIM人大寫> $<銀碼>
// 例如 CLAIM-202633 BIKI $2350。實際檔名由後端儲存時改（連副檔名），
// 前端顯示已儲存嘅 receiptFileName，未改名就顯示預期名。
function claimReceiptAmountText(amount) {
  var n = Math.round(Number(amount || 0) * 100) / 100;
  return n % 1 === 0 ? String(n) : n.toFixed(2);
}
function claimReceiptFileNameDisplay(rec) {
  if (!rec) return '';
  if (rec.receiptFileName) return String(rec.receiptFileName);
  if (!rec.claimNo) return '';
  return 'CLAIM-' + rec.claimNo + ' ' + String(rec.claimant || '').toUpperCase() +
    ' $' + claimReceiptAmountText(rec.amount);
}
var CLAIM_RECEIPT_FOLDER_PATH = 'megathink00 Drive「AI 糧單& APP」> claim > receipts';
// 每月 Claim 表（獨立列印）：該月全部 claim 人，編號／日期／claim人／類別／
// 用途／商戶／銀碼＋總額＋每位小計（用戶2027-01-02：唔要狀態欄）；duplicate-excluded 唔入表唔入總額。
function claimMonthRecords(records, month) {
  return (records || []).filter(function (r) {
    return r.month === month && r.status !== 'duplicate-excluded';
  }).sort(function (a, b) {
    var ka = String(a.claimTaxYear || '') + '|' + String(a.claimSeq || 999999).padStart(6, '0') + '|' + String(a.date || '');
    var kb = String(b.claimTaxYear || '') + '|' + String(b.claimSeq || 999999).padStart(6, '0') + '|' + String(b.date || '');
    return ka.localeCompare(kb);
  });
}
function claimMonthTableHtml(records, month) {
  var recs = claimMonthRecords(records, month);
  var total = recs.reduce(function (sum, r) { return sum + Number(r.amount || 0); }, 0);
  var byClaimant = {};
  recs.forEach(function (r) { byClaimant[r.claimant] = (byClaimant[r.claimant] || 0) + Number(r.amount || 0); });
  var rows = recs.map(function (r) {
    return '<tr><td>' + esc(claimNoDisplay(r)) + '</td><td>' + esc(r.date || '待確認') + '</td><td>' +
      esc(r.claimant) + '</td><td>' + esc(r.category) + '</td><td>' + esc(r.description) + '</td><td>' +
      esc(r.merchant || '') + '</td><td style="text-align:right">' + money2(r.amount) + '</td></tr>';
  }).join('');
  return '<h1>Think.Math Group Limited</h1><h2>' + esc(monthLabel(month)) + ' Claim 表（全部 Claim 人）</h2>' +
    '<table><thead><tr><th>編號</th><th>日期</th><th>Claim人</th><th>類別</th><th>用途</th><th>商戶</th>' +
    '<th style="text-align:right">銀碼</th></tr></thead><tbody>' +
    (rows || '<tr><td colspan="7">呢個月冇 Claim 記錄。</td></tr>') +
    '<tr class="total"><td colspan="6">總額（共 ' + recs.length + ' 筆）</td>' +
    '<td style="text-align:right">' + money2(total) + '</td></tr></tbody></table>' +
    '<p>' + CLAIMANTS.filter(function (c) { return byClaimant[c]; }).map(function (c) {
      return esc(c) + ' 小計 ' + money2(byClaimant[c]);
    }).join('　·　') + '</p>';
}
function claimMonthPrintHtml(records, month) {
  return '<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8">' +
    '<title>' + esc(month) + ' Claim 表</title><style>' +
    '@page{size:A4;margin:15mm}body{font-family:sans-serif;color:#111;font-size:11pt}' +
    'h1{font-size:18pt;margin:0}h2{font-size:14pt;margin:4px 0 12px}' +
    'table{width:100%;border-collapse:collapse}th,td{border:1px solid #999;padding:5px 6px;text-align:left;vertical-align:top}' +
    'th{background:#f1f5f9}.total{font-weight:bold}</style></head><body>' +
    claimMonthTableHtml(records, month) + '</body></html>';
}
function printClaimMonth(month) {
  var html = claimMonthPrintHtml((claimsState.data && claimsState.data.records) || [], month);
  var w = window.open('', '_blank');
  if (!w) { alert('瀏覽器擋住列印視窗，請允許彈出視窗再試。'); return; }
  w.document.open(); w.document.write(html); w.document.close();
  w.focus();
  setTimeout(function () { w.print(); }, 300);
}
// 清潔服務月份：支薪表跟服務月份，唔跟 Claim 入數日期月份。
// 例：記錄日期 2026-12-01、用途「清潔費(2026年11月)」，支薪表係 2026 年 11 月，
// 星期六用 11 月 7/14/21/28 日。用途抽唔到先用傳入月份（報告／所選月份）做後備。
function cleaningServiceMonth(rec, fallbackMonth) {
  function validMonth(y, m) {
    y = Number(y); m = Number(m);
    return y >= 2000 && y <= 2100 && m >= 1 && m <= 12
      ? y + '-' + String(m).padStart(2, '0') : '';
  }
  if (rec && (rec.serviceMonth || rec.cleaningMonth)) {
    var explicit = String(rec.serviceMonth || rec.cleaningMonth);
    var ep = explicit.match(/^(20\d{2})[-/](1[0-2]|0?[1-9])$/);
    if (ep && validMonth(ep[1], ep[2])) return validMonth(ep[1], ep[2]);
  }
  var desc = String((rec && rec.description) || '');
  var ym = desc.match(/(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月/) ||
    desc.match(/(20\d{2})[-/](1[0-2]|0[1-9])(?![-/]?\d)/);
  if (ym && validMonth(ym[1], ym[2])) return validMonth(ym[1], ym[2]);
  var onlyMonth = desc.match(/清潔費[^0-9]{0,6}(1[0-2]|0?[1-9])\s*月/);
  if (onlyMonth) {
    var base = String((rec && (rec.date || rec.month)) || fallbackMonth || '');
    var bp = base.match(/^(20\d{2})[-/](1[0-2]|0?[1-9])/);
    if (bp) {
      var serviceYear = Number(bp[1]);
      if (Number(onlyMonth[1]) > Number(bp[2])) serviceYear -= 1;
      if (validMonth(serviceYear, onlyMonth[1])) return validMonth(serviceYear, onlyMonth[1]);
    }
  }
  return fallbackMonth;
}
// 清潔支薪表成頁（整合 PDF 同報告 PDF 共用，唔重複寫兩份）
// 版面跟用戶原表（2027-01-02 截圖）整靚：公司名大字置中、標題置中、
// 工作日期／名稱／薪金／收款人簽署四欄、簽署欄夠闊夠高、銀碼右齊加 $
// 同千位、合共粗體、服務月份同 Claim 編號標示。rec 可選，俾編號同服務月份。
function cleaningSheetHtml(month, rec) {
  month = cleaningServiceMonth(rec, month);
  var sats = cleaningSaturdays(month);
  var claimNo = rec ? claimNoDisplay(rec) : '';
  function dmy(iso) {
    var p = String(iso || '').split('-');
    return p.length === 3 ? Number(p[2]) + '/' + Number(p[1]) + '/' + p[0] : iso;
  }
  var td = 'border:1px solid #333;padding:8px 10px;vertical-align:middle;white-space:nowrap';
  var signTd = td + ';height:1.1cm';
  function row(date, name, amount) {
    return '<tr><td style="' + td + ';text-align:center">' + esc(date) + '</td>' +
      '<td style="' + td + ';text-align:center;white-space:normal">' + esc(name) + '</td>' +
      '<td style="' + td + ';text-align:right">' + money(amount) + '</td>' +
      '<td style="' + signTd + '"></td></tr>';
  }
  return '<div style="text-align:center;margin-bottom:18px">' +
    '<div style="font-family:Georgia,serif;font-size:26pt;font-weight:bold;letter-spacing:.5px">Think.Math Group Limited</div>' +
    '<div style="font-size:19pt;font-weight:bold;margin-top:8px">清潔支薪表</div>' +
    '<div style="font-size:12pt;margin-top:6px">' + esc(monthLabel(month)) +
    (claimNo && claimNo !== '—' ? '　·　編號 ' + esc(claimNo) : '') + '</div></div>' +
    '<table style="width:100%;border-collapse:collapse;table-layout:fixed;font-size:12pt">' +
    '<colgroup><col style="width:24%"><col style="width:22%"><col style="width:16%"><col style="width:38%"></colgroup>' +
    '<thead><tr>' +
    '<th style="' + td + ';background:#f1f5f9;text-align:center;width:24%">工作日期</th>' +
    '<th style="' + td + ';background:#f1f5f9;text-align:center;width:22%">名稱</th>' +
    '<th style="' + td + ';background:#f1f5f9;text-align:center;width:16%">薪金</th>' +
    '<th style="' + td + ';background:#f1f5f9;text-align:center;width:38%">收款人簽署</th></tr></thead><tbody>' +
    row(dmy(month + '-01'), 'bikiyeung', 7000) +
    sats.map(function (d) { return row(dmy(d) + '（星期六）', 'bikiyeung', 200); }).join('') +
    '<tr style="background:#f8fafc"><td colspan="2" style="' + td + ';text-align:right;font-weight:bold;font-size:13pt">合共</td>' +
    '<td style="' + td + ';text-align:right;font-weight:bold;font-size:13pt">' + money(cleaningFee(month)) + '</td>' +
    '<td style="' + signTd + '"></td></tr></tbody></table>' +
    '<p style="font-size:10.5pt;color:#444;margin-top:12px">固定月費 $7,000 ＋ ' + sats.length +
    ' 個星期六 × $200 ＝ ' + money(cleaningFee(month)) + '</p>';
}
// 整合 PDF 計劃（純函數，方便測試）：第一頁 claim 表，之後逐筆一頁；
// 清潔費（cleaning-sheet）成頁清潔支薪表，唔係寫冇附件；冇收據寫明冇附件。
function claimIntegratedPdfPlan(records, month) {
  var recs = claimMonthRecords(records, month);
  var pages = [{ kind: 'table', month: month, count: recs.length,
    total: recs.reduce(function (sum, r) { return sum + Number(r.amount || 0); }, 0) }];
  recs.forEach(function (r) {
    var kind = r.receiptFileId === 'cleaning-sheet' ? 'cleaning'
      : r.receiptFileId ? 'receipt' : 'none';
    pages.push({ kind: kind, recordId: r.id, claimNo: claimNoDisplay(r),
      claimant: r.claimant, amount: Number(r.amount || 0),
      fileName: kind === 'receipt' ? claimReceiptFileNameDisplay(r) : kind === 'cleaning' ? '清潔支薪表' : '冇附件' });
  });
  return pages;
}
function claimIntegratedPdfFileName(month) { return month + '_Claim表連收據整合.pdf'; }
function claimReceiptPageHeaderHtml(rec) {
  return '<div style="border-bottom:2px solid #111;padding-bottom:8px;margin-bottom:12px">' +
    '<strong>編號 ' + esc(claimNoDisplay(rec)) + '</strong>　Claim人：' + esc(rec.claimant) +
    '　銀碼：' + money2(rec.amount) + '　日期：' + esc(rec.date || '待確認') +
    '<br>檔名：' + esc(claimReceiptFileNameDisplay(rec) || '冇附件') +
    '　用途：' + esc(rec.description || '') + (rec.merchant ? '　商戶：' + esc(rec.merchant) : '') + '</div>';
}
function claimPdfPageWrap(inner) {
  return '<div style="width:21cm;min-height:29.7cm;padding:1.5cm;background:#fff;color:#111;' +
    'font-family:sans-serif;font-size:11pt;box-sizing:border-box">' + inner + '</div>';
}
// 草稿（同退回後）先改得刪得；已提交／已批准／歷史記錄鎖定
function claimRecordEditable(rec, reports) {
  if (!rec || rec.status === '歷史記錄' || rec.status === 'duplicate-excluded') return false;
  var rep = (reports || []).filter(function (r) { return r.id === rec.reportId; })[0];
  if (rep && (rep.status === 'submitted' || rep.status === 'approved')) return false;
  if (rec.status === '已提交' || rec.status === '已批准') return !!(rep && rep.status === 'returned');
  return true;
}
// 記錄篩選：selected=所選月（預設）／all=全部歷史／specific=指定年+月；搜尋喺篩選結果入面搵
// （預設所選月+搜尋時照舊搜全部，唔好搵唔到舊單）
function filterClaimRecords(records, opts) {
  var q = String(opts.search || '').toLowerCase();
  var base = (records || []).filter(function (r) {
    if (opts.mode === 'all') return true;
    if (opts.mode === 'specific') {
      if (opts.year && String(r.month || '').slice(0, 4) !== String(opts.year)) return false;
      if (opts.month && String(r.month || '').slice(5, 7) !== String(opts.month).padStart(2, '0')) return false;
      return true;
    }
    return q ? true : r.month === opts.selectedMonth;
  });
  if (q) base = base.filter(function (r) {
    return (claimNoDisplay(r) + r.claimant + r.description + r.merchant + r.date + r.amount + r.category + claimReceiptFileNameDisplay(r)).toLowerCase().indexOf(q) !== -1;
  });
  return base.sort(function (a, b) { return String(b.date || '').localeCompare(String(a.date || '')); });
}


// ---- Claim 八個優化純函數（2026-12-18）----
// 疑似重複配對（同claim人/日期/銀碼/用途）
function claimDuplicatePairs(records) {
  var pairs = [], seen = {};
  (records || []).forEach(function (a) {
    (records || []).forEach(function (b) {
      if (a.id >= b.id || a.status === 'duplicate-excluded' || b.status === 'duplicate-excluded') return;
      if (a.claimant === b.claimant && a.date === b.date && Number(a.amount) === Number(b.amount) &&
          String(a.description || '') === String(b.description || '')) {
        var k = a.id + '|' + b.id;
        if (!seen[k]) { seen[k] = 1; pairs.push([a, b]); }
      }
    });
  });
  return pairs;
}
// 每月未交提醒＋草稿放耐（>7日，createdAt 優先，舊記錄用日期）
function claimReminders(records, reports, month, todayStr) {
  var today = todayStr ? new Date(todayStr + 'T00:00:00') : new Date();
  var unsubmitted = CLAIMANTS.map(function (c) {
    var rep = (reports || []).filter(function (r) { return r.month === month && r.claimant === c; })[0];
    var drafts = (records || []).filter(function (r) {
      return r.month === month && r.claimant === c && r.type === 'claim' &&
        r.status !== 'duplicate-excluded' && r.status !== '歷史記錄';
    }).length;
    return { claimant: c, drafts: drafts, submitted: !!(rep && (rep.status === 'submitted' || rep.status === 'approved')),
      returned: !!(rep && rep.status === 'returned') };
  }).filter(function (x) { return !x.submitted; });
  var stale = (records || []).filter(function (r) {
    if (r.status !== '草稿') return false;
    var base = String(r.createdAt || r.date || '').slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(base)) return false;
    return (today - new Date(base + 'T00:00:00')) > 7 * 86400000;
  });
  return { unsubmitted: unsubmitted, stale: stale };
}
// 年度總覽：每位全年、類別分佈、逐月走勢（唔計 duplicate-excluded）
function claimAnnualSummary(records, year) {
  var byClaimant = {}, byCategory = {}, byMonth = {}, total = 0;
  CLAIMANTS.forEach(function (c) { byClaimant[c] = 0; });
  for (var m = 1; m <= 12; m++) byMonth[String(m).padStart(2, '0')] = 0;
  (records || []).forEach(function (r) {
    if (r.status === 'duplicate-excluded' || String(r.month || '').slice(0, 4) !== String(year)) return;
    var amt = Number(r.amount || 0);
    total += amt;
    if (byClaimant[r.claimant] == null) byClaimant[r.claimant] = 0;
    byClaimant[r.claimant] += amt;
    byCategory[r.category || '雜項'] = (byCategory[r.category || '雜項'] || 0) + amt;
    var mm = String(r.month).slice(5, 7);
    if (byMonth[mm] != null) byMonth[mm] += amt;
  });
  function roundObj(o) { Object.keys(o).forEach(function (k) { o[k] = Math.round(o[k] * 100) / 100; }); return o; }
  return { year: String(year), total: Math.round(total * 100) / 100,
    byClaimant: roundObj(byClaimant), byCategory: roundObj(byCategory), byMonth: roundObj(byMonth) };
}
// 年度 Claim 總覽版面：標題+總額、每位卡片、類別佔比條、逐月格仔（1-12月順序）
function claimAnnualHtml(annual, annualYear, recYears) {
  function pct(v) { return annual.total > 0 ? Math.round(v / annual.total * 1000) / 10 : 0; }
  var maxMonth = 0;
  for (var i = 1; i <= 12; i++) {
    var k = String(i).padStart(2, '0');
    if ((annual.byMonth[k] || 0) > maxMonth) maxMonth = annual.byMonth[k] || 0;
  }
  var cats = Object.keys(annual.byCategory).sort(function (a, b) {
    return (annual.byCategory[b] || 0) - (annual.byCategory[a] || 0);
  });
  var html = '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<div class="flex flex-wrap gap-3 items-end justify-between">' +
    '<div class="flex flex-wrap gap-2 items-center"><h3 class="text-base font-bold">年度 Claim 總覽</h3>' +
    '<select id="cl-annual-year" class="px-2 py-1.5 border rounded-lg text-sm">' +
    recYears.map(function (y) { return '<option value="' + y + '"' + (annualYear === y ? ' selected' : '') + '>' + y + '年</option>'; }).join('') +
    '</select></div>' +
    '<div class="text-right"><div class="text-xs text-slate-500">全年總額</div>' +
    '<div class="text-2xl font-bold tabular-nums">' + money2(annual.total) + '</div></div></div>';

  html += '<h4 class="text-xs font-bold text-slate-500 mt-5 mb-2">每位 Claim 人</h4>' +
    '<div class="grid grid-cols-2 lg:grid-cols-4 gap-3">' +
    CLAIMANTS.map(function (c) {
      var v = annual.byClaimant[c] || 0;
      return '<div class="bg-slate-50 rounded-xl border border-slate-200 p-3 min-w-0">' +
        '<div class="text-xs text-slate-500 truncate">' + esc(c) + '</div>' +
        '<div class="text-lg font-bold tabular-nums truncate' + (v ? '' : ' text-slate-400') + '">' + money2(v) + '</div>' +
        '<div class="text-xs text-slate-400 tabular-nums">佔 ' + pct(v) + '%</div></div>';
    }).join('') + '</div>';

  html += '<h4 class="text-xs font-bold text-slate-500 mt-5 mb-2">類別分佈</h4>' +
    (cats.length
      ? '<div class="grid grid-cols-1 lg:grid-cols-2 gap-x-8 gap-y-3">' + cats.map(function (c) {
          var v = annual.byCategory[c] || 0;
          return '<div class="min-w-0"><div class="flex items-baseline justify-between gap-2">' +
            '<span class="text-sm truncate">' + esc(c) + '</span>' +
            '<span class="text-sm font-semibold tabular-nums whitespace-nowrap">' + money2(v) +
            ' <span class="text-xs font-normal text-slate-400">' + pct(v) + '%</span></span></div>' +
            '<div class="h-2 mt-1 rounded-full bg-slate-100 overflow-hidden">' +
            '<div class="h-full rounded-full bg-indigo-500" style="width:' + pct(v) + '%"></div></div></div>';
        }).join('') + '</div>'
      : '<p class="text-sm text-slate-400">冇記錄</p>');

  html += '<h4 class="text-xs font-bold text-slate-500 mt-5 mb-2">逐月</h4>' +
    '<div class="grid grid-cols-3 sm:grid-cols-4 lg:grid-cols-6 gap-2">';
  for (var m = 1; m <= 12; m++) {
    var mk = String(m).padStart(2, '0');
    var mv = annual.byMonth[mk] || 0;
    var isMax = mv > 0 && mv === maxMonth;
    html += '<div class="rounded-lg border p-2 text-center min-w-0 ' +
      (isMax ? 'border-indigo-300 bg-indigo-50' : 'border-slate-200' + (mv ? '' : ' bg-slate-50')) + '">' +
      '<div class="text-xs ' + (isMax ? 'text-indigo-600 font-bold' : 'text-slate-500') + '">' + m + '月' +
      (isMax ? ' · 最高' : '') + '</div>' +
      '<div class="text-sm font-semibold tabular-nums truncate' + (mv ? '' : ' text-slate-400') + '">' + money2(mv) + '</div></div>';
  }
  html += '</div></div>';
  return html;
}
// 草稿自動儲存（本地）：只存表單欄位，唔存相片數據
var CLAIM_DRAFT_KEY = 'megathink-claim-draft-v1';
function claimDraftHasContent(d) {
  if (!d) return false;
  return !!((d.date || '') || (d.amount || '') || (d.merchant || '') || (d.description || '') || (d.card || ''));
}

function claimProblems(rec, all) {
  var problems = [];
  if (CLAIMANTS.indexOf(rec.claimant) === -1) problems.push('claim人唔啱');
  if (!(Number(rec.amount) > 0)) problems.push('銀碼空白或唔合理');
  if (!rec.date || !/^\d{4}-\d{2}-\d{2}$/.test(rec.date)) problems.push('日期唔合理');
  if (rec.type === 'claim' && rec.status !== '歷史記錄' && !rec.receiptFileId) problems.push('冇收據相');
  (all || []).forEach(function (o) {
    if (o.id !== rec.id && o.status !== 'duplicate-excluded' && o.claimant === rec.claimant &&
        o.date === rec.date && Number(o.amount) === Number(rec.amount) &&
        String(o.description || '') === String(rec.description || '') &&
        (rec.duplicateConfirmedWith || []).indexOf(o.id) === -1) problems.push('同' + o.id + '重複');
  });
  return problems;
}

// OCR 文字抽商戶/日期/銀碼（中英文、印刷手寫；抽唔準由 HR 改，全部欄位可改）
function parseReceiptText(text) {
  var t = String(text || '');
  var lines = t.split(/\n+/).map(function (x) { return x.trim(); }).filter(function (x) { return x.length > 1; });
  var flags = [];
  // 黑名單：餘額/找續/現金交收/號碼永不做銀碼候選
  var excludeRe = /餘額|結餘|Remaining|Balance|找款|找續|Change|現金|Cash Tendered|八達通號碼|交易號碼|機號|店號|Till|Cashier|電話|Tel|上期/i;
  // 白名單標籤
  var totalRe = /總計|總額|合計|應付總額|應付|銀碼|金額|TOTAL|Amount Due|Grand Total|八達通增值|Octopus Top.?up/i;
  function lineAmounts(line) {
    var out = [], re = /\$?\s*(\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+\.\d{1,2}|\d+)\b/g, m;
    while ((m = re.exec(line))) { var v = Number(m[1].replace(/,/g, '')); if (v > 0 && v < 1000000) out.push(v); }
    return out;
  }
  var candidates = []; // {value,label,confidence}
  function addCand(v,label,conf){ if(v>0 && !candidates.some(function(c){return c.value===v&&c.label===label;})) candidates.push({value:v,label:label,confidence:conf}); }
  lines.forEach(function(line,idx){
    if (excludeRe.test(line)) return;
    var hk = line.match(/HK\s*\$\s*(\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+\.\d{1,2}|\d+)/i);
    if (hk) addCand(Number(hk[1].replace(/,/g,'')),'HK$','high');
    else if (/HK\s*\$/i.test(line) && lines[idx+1] && !excludeRe.test(lines[idx+1])) {
      var ha=lineAmounts(lines[idx+1]); if(ha.length) addCand(ha[ha.length-1],'HK$（下一行）','yellow');
    }
    if (totalRe.test(line)) {
      var cleaned=line.replace(/^\D*\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}/,'');
      var a=lineAmounts(cleaned);
      // 八達通增值行可能同時有卡號長數字，取最後一個合理銀碼
      if (a.length) addCand(a[a.length-1], line.slice(0,30),'high');
      else for (var n=idx+1;n<=idx+2&&n<lines.length;n++){ if(excludeRe.test(lines[n]))break; var b=lineAmounts(lines[n]); if(b.length){addCand(b[b.length-1],line.slice(0,30)+'（下一行）','yellow');break;} }
    }
  });
  var amount=null, amountConf='red';
  var distinct=[]; candidates.forEach(function(c){if(distinct.indexOf(c.value)===-1)distinct.push(c.value);});
  if (distinct.length===1){ amount=distinct[0]; amountConf=candidates.some(function(c){return c.confidence==='high';})?'high':'yellow'; }
  else if (distinct.length>1){ flags.push('銀碼候選衝突：'+distinct.join(' / ')+'，請人手揀，唔自動揀最大'); }
  else {
    // 無白名單：只收集 $ 銀碼做候選；單一值先自動填（黃燈），多值唔估
    var freq={};
    lines.forEach(function(line){ if(excludeRe.test(line))return;
      var cl=line.replace(/\d{4}\s*年\s*\d{1,2}\s*月(\s*\d{1,2}\s*日)?/g,'');
      (cl.match(/\$\s*(\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+\.\d{1,2}|\d+)/g)||[]).forEach(function(x){
        var v=Number(x.replace(/[$,\s]/g,'')); if(v>=1){freq[v]=(freq[v]||0)+1; addCand(v,'$ 銀碼（無總計標籤）','yellow');}});
    });
    var vals=Object.keys(freq).map(Number);
    if(vals.length===1){amount=vals[0];amountConf='yellow';}
    else if(vals.length>1) flags.push('多個銀碼候選，冇總計標籤，請人手揀');
  }
  // 英文大寫金額（手寫/正式收據）：同數字衝突＝紅鎖
  function wordsAmount(s2){var ones={zero:0,one:1,two:2,three:3,four:4,five:5,six:6,seven:7,eight:8,nine:9,ten:10,eleven:11,twelve:12,thirteen:13,fourteen:14,fifteen:15,sixteen:16,seventeen:17,eighteen:18,nineteen:19};var tens={twenty:20,thirty:30,forty:40,fifty:50,sixty:60,seventy:70,eighty:80,ninety:90};var words=String(s2).toLowerCase().replace(/[^a-z\s]/g,' ').split(/\s+/).filter(Boolean);var total=0,cur=0,seen=false;for(var w=0;w<words.length;w++){var word=words[w];if(word in ones){cur+=ones[word];seen=true;}else if(word in tens){cur+=tens[word];seen=true;}else if(word==='hundred'){cur=(cur||1)*100;seen=true;}else if(word==='thousand'){total+=(cur||1)*1000;cur=0;seen=true;}else if(word==='and'||word==='only'||word==='dollars'||word==='dollar'||word==='hk'){if(word==='only'&&seen)break;}else if(seen)break;}return seen?total+cur:null;}
  var sumOf=t.replace(/\s+/g,' ').match(/sum of[:\s]+([A-Za-z\s]+?)(?:\s+only\b|\s+in payment\b|$)/i);
  var wordAmt=sumOf?wordsAmount(sumOf[1]+' only'):null;
  var handwrittenConflict=false;
  if(wordAmt){ addCand(wordAmt,'英文大寫金額','yellow');
    if(amount!==null && Math.abs(amount-wordAmt)>0.005){handwrittenConflict=true;flags.push('手寫/大寫金額 $'+wordAmt+' 同數字銀碼 $'+amount+' 唔一致，紅鎖，HR核對後先可儲存');amountConf='red';}
    else if(amount===null && distinct.length<=1){amount=wordAmt;amountConf='yellow';} }
  // 日期：英文 10 Dec 2026 / Dec 10, 2026、中文、數字；跳到期日
  var date=null,dateConf='red';
  function findDate(s2){var months={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,sept:9,oct:10,nov:11,dec:12};
    var em=s2.match(/(\d{1,2})(?:st|nd|rd|th)?[\s\-\/](Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?[\s\-\/,]*(\d{4})/i)||s2.match(/(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?\s*,?\s*(\d{4})/i);
    if(em){var day=/^\d/.test(em[1])?em[1]:em[2];var mon=months[(/^\d/.test(em[1])?em[2]:em[1]).toLowerCase()];return em[3]+'-'+String(mon).padStart(2,'0')+'-'+String(day).padStart(2,'0');}
    var m=s2.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/)||s2.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/)||s2.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if(!m)return null; if(m[1].length===4)return m[1]+'-'+String(m[2]).padStart(2,'0')+'-'+String(m[3]).padStart(2,'0');
    return m[3]+'-'+String(m[2]).padStart(2,'0')+'-'+String(m[1]).padStart(2,'0');}
  for(var d=0;d<lines.length&&!date;d++){if(/日期|Date/i.test(lines[d])&&!/到期|截止|Due/i.test(lines[d])){date=findDate(lines[d]);if(date)dateConf='high';}}
  for(var d2=0;d2<lines.length&&!date;d2++){if(!/到期|截止|Due/i.test(lines[d2])){date=findDate(lines[d2]);if(date)dateConf='yellow';}}
  if(!date)flags.push('日期讀唔到，請人手填');
  // Claim人：只認 RECEIVED FROM（同行或下一行）唯一配對
  var claimant=null,claimantConf='red';
  var seg=''; lines.forEach(function(line,idx){var m=line.match(/RECEIVED\s+FROM[:\s]*(.*)/i);if(m)seg+=(m[1]||'')+' '+(lines[idx+1]||'')+' ';});
  if(seg){var hits=CLAIMANTS.filter(function(c){return new RegExp('\\b'+c+'\\b','i').test(seg);});
    if(hits.length===1){claimant=hits[0];claimantConf='high';}
    else flags.push('RECEIVED FROM 配對唔唯一（'+(hits.join('/')||'冇員工名')+'），唔自動填claim人');}
  // 商戶：只跟收據文字；已知名高信心，第一行黃燈，唔估
  var merchant='',merchantConf='red';
  var known=[[/CIRCLE\s*K/i,'Circle K'],[/7[\s\-]?ELEVEN/i,'7-Eleven'],[/OK便利店/i,'Circle K'],[/惠康|Wellcome/i,'惠康'],[/百佳|PARKnSHOP/i,'百佳'],[/中電|CLP/i,'中電'],[/港鐵|MTR/i,'港鐵'],[/Canon|佳能/i,'Canon'],[/聖安娜|Saint Honore/i,'聖安娜'],[/東海堂/i,'東海堂'],[/GOGOVAN/i,'GOGOVAN'],[/Lalamove/i,'Lalamove'],[/Meta|Facebook/i,'Meta'],[/\bBNI\b[\s\S]{0,30}INSPIRE|INSPIRE[\s\S]{0,30}\bBNI\b/i,'BNI Inspire'],[/\bBNI\b/i,'BNI']];
  for(var k=0;k<known.length;k++){if(known[k][0].test(t)){merchant=known[k][1];merchantConf='high';break;}}
  if(!merchant){for(var j=0;j<Math.min(lines.length,5);j++){if(/[A-Za-z\u4e00-\u9fff]{2,}/.test(lines[j])&&!/店號|機號|Store|Till|Cashier|RECEIVED|^\d/i.test(lines[j])){merchant=lines[j].slice(0,40);merchantConf='yellow';break;}}}
  if(!merchant)flags.push('商戶讀唔到，請人手填');
  // 用途：只抽收據明寫；冇就留空唔估
  var purpose='',purposeConf='red',category='雜項';
  var pm=t.match(/(?:用途|Purpose|For)[:：]\s*([^\n]{1,40})/i);
  if(/(八達通|Octopus).{0,6}(增值|充值|Top.?up)|(增值|充值).{0,6}(八達通|Octopus)/i.test(t)){category='交通';purpose='八達通增值';purposeConf='high';}
  else if(pm){purpose=pm[1].trim();purposeConf='high';}
  else if(/\bMBA\b/.test(t)){purpose='MBA';purposeConf='high';}
  else if(/清潔費/.test(t)){purpose='清潔費';purposeConf='yellow';}
  if(/的士|Taxi|GOGOVAN|Lalamove|運費/i.test(t))category='交通';
  else if(/中電|電費|水費|煤氣/i.test(t))category='水電';
  else if(/Canon|影印/i.test(t))category='影印機';
  else if(/廣告|Meta|Facebook|小紅書/i.test(t))category='廣告';
  else if(/清潔|漂白水|垃圾袋|地拖/i.test(t))category='清潔';
  else if(/郵費|Postage/i.test(t))category='郵費';
  else if(/餐|飯|餅|蛋糕|乳豬|午餐|Dinner/i.test(t))category='餐飲';
  else if(/枱|櫃|窗簾|白板|傢俬/i.test(t))category='傢俬設備';
  else if(/地政|商業登記|政府/i.test(t))category='政府費用';
  if(amount===null)flags.push('銀碼未定，請揀候選或人手填');
  var confidence={amount:amountConf,date:dateConf,merchant:merchantConf,claimant:claimantConf,purpose:purposeConf};
  var overall=Object.keys(confidence).some(function(x){return confidence[x]==='red';})?'red':(Object.keys(confidence).some(function(x){return confidence[x]==='yellow';})?'yellow':'high');
  return {amount:amount,date:date,merchant:merchant,category:category,purpose:purpose,claimant:claimant,
    amountCandidates:candidates,confidence:confidence,overallConfidence:overall,flags:flags,
    handwrittenConflict:handwrittenConflict,wordAmount:wordAmt,rawText:t};
}

// 收據相方向修正（建議4基本版）：按 EXIF 方向旋正，輸出 JPEG dataURL
function normalizeReceiptImage(file) {
  // EXIF 方向自動轉正＋canvas 重編碼剝走 EXIF/GPS；失敗唔回原圖（避免 GPS 外洩），改報錯人手處理
  function draw(bmp){var canvas=document.createElement('canvas');var scale=Math.min(1,1600/Math.max(bmp.width,bmp.height));
    canvas.width=Math.round(bmp.width*scale);canvas.height=Math.round(bmp.height*scale);
    canvas.getContext('2d').drawImage(bmp,0,0,canvas.width,canvas.height);return canvas.toDataURL('image/jpeg',0.85);}
  if (window.createImageBitmap) return createImageBitmap(file,{imageOrientation:'from-image'}).then(draw);
  return new Promise(function(resolve,reject){var img=new Image();var url=URL.createObjectURL(file);
    img.onload=function(){try{resolve(draw(img));}catch(e){reject(e);}URL.revokeObjectURL(url);};
    img.onerror=function(){URL.revokeObjectURL(url);reject(new Error('相片讀唔到'));};img.src=url;});
}
function rotateReceiptDataUrl(dataUrl,deg){
  return new Promise(function(resolve,reject){var img=new Image();
    img.onload=function(){var c=document.createElement('canvas');var swap=(deg%180!==0);
      c.width=swap?img.height:img.width;c.height=swap?img.width:img.height;
      var ctx=c.getContext('2d');ctx.translate(c.width/2,c.height/2);ctx.rotate(deg*Math.PI/180);
      ctx.drawImage(img,-img.width/2,-img.height/2);resolve(c.toDataURL('image/jpeg',0.85));};
    img.onerror=reject;img.src=dataUrl;});
}
function ocrReceiptDataUrl(dataUrl){
  // 先試現方向；讀唔齊關鍵欄先試 90/270/180，揀信心最高（唔無謂燒時間）
  function score(p){var n=0;['amount','date','merchant','claimant','purpose'].forEach(function(k){if(p.confidence[k]==='high')n+=2;else if(p.confidence[k]==='yellow')n+=1;});return n;}
  function run(url){return window.Tesseract.recognize(url,'chi_tra+eng').then(function(res){return parseReceiptText(res.data&&res.data.text);});}
  return run(dataUrl).then(function(first){
    if(first.amount&&first.date&&first.merchant) return {parsed:first,dataUrl:dataUrl,rotation:0};
    var best={parsed:first,dataUrl:dataUrl,rotation:0},chain=Promise.resolve();
    [90,270,180].forEach(function(deg){chain=chain.then(function(){
      if(best.parsed.amount&&best.parsed.date&&best.parsed.merchant)return null;
      return rotateReceiptDataUrl(dataUrl,deg).then(function(url){return run(url).then(function(p){
        if(score(p)>score(best.parsed))best={parsed:p,dataUrl:url,rotation:deg};});});});});
    return chain.then(function(){return best;});
  });
}

// ---- Claim 夾附件（2026-12-14 用戶要求）：相片／PDF／Word 都識別內容 ----
// 純函數（可單元測試）：判斷附件類型。副檔名優先，冇副檔名先睇 mimeType。
// 舊 Word .doc 唔支援（mammoth 只讀 .docx），回 null 由 UI 清楚報錯。
function receiptAttachmentKind(file) {
  var name = String((file && file.name) || file || '').toLowerCase();
  var type = String((file && file.type) || '').toLowerCase();
  if (/\.pdf$/.test(name)) return 'pdf';
  if (/\.docx$/.test(name)) return 'docx';
  if (/\.(jpg|jpeg|png|webp|gif|bmp|heic|heif)$/.test(name)) return 'image';
  if (type === 'application/pdf') return 'pdf';
  if (type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document') return 'docx';
  if (type.indexOf('image/') === 0) return 'image';
  return null;
}
// PDF 文字層夠唔夠用：非空白字元少過 20 當掃描 PDF，要逐頁 render 做 OCR。
function receiptTextLayerInsufficient(text) {
  return String(text || '').replace(/\s+/g, '').length < 20;
}
// 掃描 PDF 逐頁 OCR 上限 10 頁（手機逐頁 OCR 慢，超過講明只讀頭 10 頁）。
function receiptPdfOcrPageCount(numPages) {
  var n = Math.floor(Number(numPages) || 0);
  if (n < 0) return 0;
  return Math.min(n, 10);
}
function receiptAttachmentMime(kind, file) {
  if (kind === 'pdf') return 'application/pdf';
  if (kind === 'docx') return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  return (file && file.type) || 'image/jpeg';
}
// 附件存檔檔名加月份前綴（已有就唔重複加），去掉路徑分隔符。
function receiptAttachmentFileName(month, originalName) {
  var name = String(originalName || 'receipt').replace(/[\\\/]/g, '_');
  var prefix = String(month || '') + '_';
  return name.indexOf(prefix) === 0 ? name : prefix + name;
}

// PDF 收據抽文字：先讀全部頁文字層；太少（掃描 PDF）就逐頁 render canvas
// 逐頁 OCR（上限 10 頁），合併文字。回 {text, source, pages, ocrPages, truncated}
function extractPdfReceiptText(file, onStatus) {
  if (!window.pdfjsLib) return Promise.reject(new Error('PDF 讀取工具載入唔到，請重新整理再試'));
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
  return file.arrayBuffer().then(function (buf) {
    return window.pdfjsLib.getDocument({ data: buf }).promise;
  }).then(function (pdf) {
    var pageTexts = [];
    var chain = Promise.resolve();
    for (var i = 1; i <= pdf.numPages; i++) {
      (function (pageNo) {
        chain = chain.then(function () {
          return pdf.getPage(pageNo).then(function (page) {
            return page.getTextContent();
          }).then(function (tc) {
            // 按 y 座標分行，同一行碎片用空格連，保留「總計 $500」成一行俾 parser
            var lines = [], curY = null, cur = [];
            (tc.items || []).forEach(function (it) {
              var y = it.transform ? Math.round(it.transform[5]) : null;
              if (curY !== null && y !== null && Math.abs(y - curY) > 2 && cur.length) {
                lines.push(cur.join(' ')); cur = [];
              }
              if (y !== null) curY = y;
              if (it.str) cur.push(it.str);
            });
            if (cur.length) lines.push(cur.join(' '));
            pageTexts[pageNo - 1] = lines.join('\n');
          });
        });
      })(i);
    }
    return chain.then(function () {
      var text = pageTexts.join('\n');
      if (!receiptTextLayerInsufficient(text)) {
        return { text: text, source: 'pdf-text', pages: pdf.numPages, ocrPages: 0, truncated: false };
      }
      // 掃描 PDF：逐頁 render + OCR
      if (!window.Tesseract) throw new Error('呢份係掃描 PDF，但 OCR 工具載入唔到，請重新整理再試');
      var ocrPages = receiptPdfOcrPageCount(pdf.numPages);
      var ocrTexts = [];
      var ocrChain = Promise.resolve();
      for (var p = 1; p <= ocrPages; p++) {
        (function (pageNo) {
          ocrChain = ocrChain.then(function () {
            if (onStatus) onStatus('掃描 PDF 逐頁 OCR 緊：第 ' + pageNo + '／' + ocrPages + ' 頁…');
            return pdf.getPage(pageNo).then(function (page) {
              var base = page.getViewport({ scale: 1 });
              var scale = Math.min(2, 1600 / Math.max(base.width, 1));
              var viewport = page.getViewport({ scale: scale });
              var canvas = document.createElement('canvas');
              canvas.width = Math.round(viewport.width);
              canvas.height = Math.round(viewport.height);
              return page.render({ canvasContext: canvas.getContext('2d'), viewport: viewport }).promise
                .then(function () { return canvas.toDataURL('image/jpeg', 0.85); });
            }).then(function (dataUrl) {
              return window.Tesseract.recognize(dataUrl, 'chi_tra+eng');
            }).then(function (res) {
              ocrTexts[pageNo - 1] = (res && res.data && res.data.text) || '';
            });
          });
        })(p);
      }
      return ocrChain.then(function () {
        return { text: ocrTexts.join('\n'), source: 'pdf-ocr', pages: pdf.numPages,
          ocrPages: ocrPages, truncated: pdf.numPages > ocrPages };
      });
    });
  });
}

// Word (.docx) 收據抽文字（mammoth，同合約自動讀取同一工具）
function extractDocxReceiptText(file) {
  if (!window.mammoth) return Promise.reject(new Error('Word 讀取工具載入唔到，請重新整理再試'));
  return file.arrayBuffer().then(function (buf) {
    return window.mammoth.extractRawText({ arrayBuffer: buf });
  }).then(function (res) {
    return { text: (res && res.value) || '', source: 'docx-text', pages: 1, ocrPages: 0, truncated: false };
  });
}

function renderClaims() {
  var sec = tabEl('claims');
  if (!sec) return;
  sec.innerHTML = viewLoading('載入公司付款／Claim…');
  api('claims', { op: 'get' }).then(function (res) {
    claimsState.data = res.data; claimsState.canApprove = res.canApprove; claimsState.isHR = res.isHR;
    renderClaimsBody(res);
  }).catch(function (e) { sec.innerHTML = viewError(e.message); });
}

function renderClaimsBody(res) {
  var sec = tabEl('claims');
  var data = claimsState.data;
  var month = state.payPeriod || todayMonth();
  var records = data.records || [];
  var monthRecs = records.filter(function (r) { return r.month === month && r.status !== 'duplicate-excluded'; });
  var claimTotal = monthRecs.filter(function (r) { return r.type === 'claim'; })
    .reduce(function (s, r) { return s + Number(r.amount); }, 0);
  var autoTotal = monthRecs.filter(function (r) { return r.type === 'autodebit'; })
    .reduce(function (s, r) { return s + Number(r.amount); }, 0);
  // 每月使費對比（建議6）
  var prevD = new Date(Number(month.slice(0, 4)), Number(month.slice(5, 7)) - 2, 1);
  var prevMonth = prevD.getFullYear() + '-' + String(prevD.getMonth() + 1).padStart(2, '0');
  var catTotals = {};
  records.forEach(function (r) {
    if (r.status === 'duplicate-excluded') return;
    if (r.month === month) { catTotals[r.category] = catTotals[r.category] || { cur: 0, prev: 0 }; catTotals[r.category].cur += Number(r.amount); }
    if (r.month === prevMonth) { catTotals[r.category] = catTotals[r.category] || { cur: 0, prev: 0 }; catTotals[r.category].prev += Number(r.amount); }
  });
  // 合約到期前30日紅燈
  var today = new Date(); var soon = new Date(today.getTime() + 30 * 86400000);
  var dueContracts = (data.contracts || []).filter(function (c) {
    return c.nextDueDate && new Date(c.nextDueDate) <= soon && Number(c.totalAmount) > Number(c.paidAmount || 0);
  });
  var html = '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<h2 class="text-base font-bold text-slate-900">公司付款／Claim</h2>' +
    '<p class="text-xs sm:text-sm text-slate-500 mt-1">' + esc(monthLabel(month)) +
    ' Claim 合共 ' + money2(claimTotal) + '　·　自動轉帳 ' + money2(autoTotal) +
    '　·　待 Edward 批：' + res.pendingApprovalCount + ' 份（' + money2(res.pendingApprovalTotal) + '）</p>';
  if (dueContracts.length) {
    html += '<p class="mt-2 text-sm font-medium text-rose-600">合約到期提醒（30日內）：' +
      dueContracts.map(function (c) {
        return esc(c.name) + ' ' + esc(c.nextDueDate) + ' 尚欠 ' + money2(Number(c.totalAmount) - Number(c.paidAmount || 0));
      }).join('；') + '</p>';
  }
  html += '<div class="mt-3 text-xs text-slate-600">每月使費對比（今月 vs 上月）：' +
    Object.keys(catTotals).map(function (c) {
      return esc(c) + ' ' + money2(catTotals[c].cur) + '（上月 ' + money2(catTotals[c].prev) + '）';
    }).join('　·　') + '</div></div>';

  var reports = data.reports || [];
  // 未交提醒＋草稿放耐＋Edward退回通知（HR頁頂）
  if (claimsState.isHR) {
    var rem = claimReminders(records, reports, month);
    var returned = reports.filter(function (r) { return r.status === 'returned'; });
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold">提醒</h3>';
    if (returned.length) {
      html += '<p class="text-sm mt-1 text-rose-600 font-medium"><span class="inline-block w-2.5 h-2.5 rounded-full bg-rose-600"></span> Edward 已退回 ' +
        returned.length + ' 份：' + returned.map(function (r) {
          return esc(r.month) + ' ' + esc(r.claimant) + ' ' + money2(r.total) +
            '（' + esc(String(r.returnedAt || '').slice(0, 10)) + ' 退回，改完再交）';
        }).join('；') + '</p>';
    }
    html += '<p class="text-sm mt-1">' + esc(monthLabel(month)) + '未提交報告：' +
      (rem.unsubmitted.length ? rem.unsubmitted.map(function (x) {
        return esc(x.claimant) + (x.returned ? '（已退回待重交）' : x.drafts ? '（' + x.drafts + ' 筆未交）' : '（冇記錄）');
      }).join('、') : '全部已提交') + '</p>';
    if (rem.stale.length) {
      html += '<p class="text-sm mt-1 text-rose-600 font-medium">草稿放咗超過7日（' + rem.stale.length + ' 筆）：' +
        rem.stale.map(function (r) {
          return '編號' + esc(claimNoDisplay(r)) + ' ' + esc(r.date || '') + ' ' + esc(r.claimant) + ' ' + esc(r.merchant || r.description || '') + ' ' + money2(r.amount);
        }).join('；') + '</p>';
    }
    html += '</div>';
  }

  // 待批報告（建議2紅點）＋付款清單（建議3）
  if (reports.length) {
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold">Claim 報告</h3>' +
      reports.map(function (r) {
        var statusText = { submitted: '待 Edward 批', approved: '已批准', returned: '已退回，HR 檢查後再交', draft: '草稿' }[r.status] || r.status;
        var btns = '';
        if (r.status === 'submitted' && claimsState.canApprove) {
          btns = ' <button type="button" class="px-3 py-1.5 bg-emerald-600 text-white text-xs rounded-lg" data-claim-approve="' + esc(r.id) + '">批准</button>' +
            ' <button type="button" class="px-3 py-1.5 bg-rose-100 text-rose-700 text-xs rounded-lg" data-claim-return="' + esc(r.id) + '">退回</button>';
        }
        if (r.status === 'approved' && claimsState.isHR && !r.paidDate) {
          btns = ' <button type="button" class="px-3 py-1.5 bg-indigo-600 text-white text-xs rounded-lg" data-claim-paid="' + esc(r.id) + '">已付款（俾返' + esc(r.claimant) + ' ' + money2(r.total) + '）</button>';
        }
        if (r.status === 'approved') {
          btns += ' <button type="button" class="px-3 py-1.5 bg-slate-100 text-slate-700 text-xs rounded-lg" data-claim-pdf="' + esc(r.id) + '">生成報告 PDF 存 claim 夾</button>';
        }
        var diffHtml='';
        if (r.status==='submitted' || r.status==='approved') {
          diffHtml=(data.records||[]).filter(function(x){return x.reportId===r.id && x.ocrOriginal;}).map(function(x){
            var o=x.ocrOriginal, rows=[['Claim人',o.claimant,x.claimant],['日期',o.date,x.date],['銀碼',o.amount,x.amount],['商戶',o.merchant,x.merchant],['用途',o.purpose,x.description]];
            return '<div class="mt-1 text-xs bg-slate-50 rounded-lg p-2">OCR原文 vs HR修改（編號'+esc(claimNoDisplay(x))+'）'+
              rows.map(function(row){var changed=String(row[1]==null?'':row[1])!==String(row[2]==null?'':row[2]);
                return '<div class="'+(changed?'text-amber-700 font-medium':'text-slate-500')+'">'+row[0]+'：OCR「'+esc(row[1]==null?'（冇）':row[1])+'」→ HR「'+esc(row[2]==null?'':row[2])+'」'+(changed?'（已改）':'')+'</div>';}).join('')+
              (o.flags&&o.flags.length?'<div class="text-rose-600">'+esc(o.flags.join('；'))+'</div>':'')+'</div>';}).join('');
        }
        return '<p class="text-sm mt-2">' + esc(r.month) + '　' + esc(r.claimant) + '　' + money2(r.total) +
          '　<span class="font-medium">' + esc(statusText) + '</span>' +
          (r.approvedBy ? '（' + esc(r.approvedBy) + ' ' + esc(String(r.approvedAt || '').slice(0, 10)) + ' 批）' : '') +
          (r.paidDate ? '　已付款 ' + esc(r.paidDate) : '') + btns + '</p>' + diffHtml;
      }).join('') + '</div>';
  }

  if (claimsState.isHR) {
    html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold" id="cl-form-title">新增 Claim（影相／夾附件 OCR，全部欄位可改）</h3>' +
      '<div class="grid grid-cols-2 sm:grid-cols-4 gap-2 mt-3 text-sm">' +
      '<label>Claim人<select id="cl-claimant" class="mt-1 w-full px-2 py-1.5 border rounded-lg">' +
      CLAIMANTS.map(function (c) { return '<option>' + c + '</option>'; }).join('') + '</select></label>' +
      '<label>日期<input type="date" id="cl-date" class="mt-1 w-full px-2 py-1.5 border rounded-lg"></label>' +
      '<label>類別<select id="cl-category" class="mt-1 w-full px-2 py-1.5 border rounded-lg">' +
      CLAIM_CATEGORIES.map(function (c) { return '<option>' + c + '</option>'; }).join('') + '</select></label>' +
      '<label>銀碼 $<input type="number" id="cl-amount" step="0.01" min="0" class="mt-1 w-full px-2 py-1.5 border rounded-lg"></label>' +
      '<label>商戶<input type="text" id="cl-merchant" class="mt-1 w-full px-2 py-1.5 border rounded-lg"></label>' +
      '<label>用途<input type="text" id="cl-desc" class="mt-1 w-full px-2 py-1.5 border rounded-lg"></label>' +
      '<label>付款方式<select id="cl-type" class="mt-1 w-full px-2 py-1.5 border rounded-lg">' +
      '<option value="claim">Claim（墊支）</option><option value="creditcard">信用卡</option><option value="autodebit">自動轉帳</option></select></label>' +
      '<label>信用卡（邊張卡）<input type="text" id="cl-card" placeholder="信用卡先填" class="mt-1 w-full px-2 py-1.5 border rounded-lg"></label></div>' +
      '<div class="flex flex-wrap gap-2 mt-3 items-center">' +
      '<label class="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-sm rounded-xl cursor-pointer">影／揀收據相<input type="file" id="cl-receipt" accept="image/*" capture="environment" class="hidden"></label>' +
      '<label class="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-sm rounded-xl cursor-pointer">夾附件（PDF／相片／Word）<input type="file" id="cl-attachment" accept=".pdf,.jpg,.jpeg,.png,.webp,.docx,image/*,application/pdf" class="hidden"></label>' +
      '<button type="button" id="cl-save" class="px-4 py-2 bg-indigo-600 text-white text-sm rounded-xl">儲存記錄</button>' +
      '<button type="button" id="cl-edit-cancel" class="px-3 py-2 bg-rose-100 text-rose-700 text-sm rounded-xl" hidden>取消修改</button>' +
      '<button type="button" id="cl-cleaning" class="px-3 py-2 bg-slate-100 text-sm rounded-xl">' + esc(cleaningFeeLabel(month)) + '</button>' +
      '<button type="button" id="cl-rotate" class="px-3 py-2 bg-slate-100 text-sm rounded-xl">旋轉90°重讀</button>' +
      '<span class="text-sm font-bold text-emerald-700" id="cl-status">' + esc(claimsState.flash || '') + '</span></div><div id="cl-ocr-panel" class="mt-2 text-xs"></div>' +
      '<div class="flex flex-wrap gap-2 mt-4 items-center border-t pt-3">' +
      '<span class="text-sm font-medium">提交報告俾 Edward：</span>' +
      CLAIMANTS.map(function (c) {
        return '<button type="button" class="px-3 py-1.5 bg-emerald-100 text-emerald-800 text-xs rounded-lg" data-claim-submit="' + c + '">' + c + ' ' + esc(month) + '</button>';
      }).join('') + '</div></div>';
  }

  // 記錄表：月份/年份篩選睇過往記錄＋搜尋＋草稿修改/刪除（大額>$2,000標黃）
  var shown = filterClaimRecords(records, { mode: claimsState.recFilterMode, selectedMonth: month,
    year: claimsState.recYear, month: claimsState.recMonth, search: claimsState.search });
  var shownTotal = shown.filter(function (r) { return r.status !== 'duplicate-excluded'; })
    .reduce(function (sum, r) { return sum + Number(r.amount || 0); }, 0);
  var recYears = [];
  records.forEach(function (r) { var y = String(r.month || '').slice(0, 4); if (y && recYears.indexOf(y) === -1) recYears.push(y); });
  recYears.sort().reverse();
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">' +
    '<div class="flex flex-wrap gap-2 items-center"><h3 class="text-sm font-bold">記錄</h3>' +
    '<select id="cl-rec-mode" class="px-2 py-1.5 border rounded-lg text-sm">' +
    '<option value="selected"' + (claimsState.recFilterMode === 'selected' ? ' selected' : '') + '>所選月 ' + esc(month) + '</option>' +
    '<option value="all"' + (claimsState.recFilterMode === 'all' ? ' selected' : '') + '>全部歷史</option>' +
    '<option value="specific"' + (claimsState.recFilterMode === 'specific' ? ' selected' : '') + '>指定年月</option></select>' +
    '<select id="cl-rec-year" class="px-2 py-1.5 border rounded-lg text-sm"><option value="">全部年份</option>' +
    recYears.map(function (y) { return '<option value="' + y + '"' + (claimsState.recYear === y ? ' selected' : '') + '>' + y + '年</option>'; }).join('') + '</select>' +
    '<select id="cl-rec-month" class="px-2 py-1.5 border rounded-lg text-sm"><option value="">全部月份</option>' +
    [1,2,3,4,5,6,7,8,9,10,11,12].map(function (m) {
      var mv = String(m).padStart(2, '0');
      return '<option value="' + mv + '"' + (claimsState.recMonth === mv ? ' selected' : '') + '>' + m + '月</option>';
    }).join('') + '</select>' +
    '<input type="text" id="cl-search" placeholder="搜尋商戶／銀碼／日期／claim人" value="' + esc(claimsState.search) + '" class="px-3 py-1.5 border rounded-lg text-sm">' +
    '<button type="button" id="cl-audit-export" class="px-3 py-1.5 bg-emerald-600 text-white text-xs rounded-lg">Audit 一鍵包（Excel總表）</button>' +
    '<input type="month" id="cl-print-month" value="' + esc(month) + '" class="px-2 py-1.5 border rounded-lg text-sm" aria-label="列印月份">' +
    '<button type="button" id="cl-print-month-btn" class="px-3 py-1.5 bg-slate-800 text-white text-xs rounded-lg">列印該月 Claim 表（可另存 PDF）</button>' +
    '<button type="button" id="cl-integrated-pdf-btn" class="px-3 py-1.5 bg-indigo-600 text-white text-xs rounded-lg">下載整合 PDF（Claim 表連收據）</button>' +
    '<span class="text-sm font-medium">共 ' + shown.length + ' 筆　總額 ' + money2(shownTotal) + '</span>' +
    (claimsState.isHR ? '<button type="button" id="cl-batch-delete" class="px-3 py-1.5 bg-rose-100 text-rose-700 text-xs rounded-lg">批量刪除所選草稿</button>' : '') +
    (claimsState.isHR ? '<button type="button" id="cl-rename-receipts" class="px-3 py-1.5 bg-amber-100 text-amber-800 text-xs rounded-lg">整理收據檔名</button>' : '') + '</div>' +
    '<p class="text-xs text-slate-500 mt-2">收據附件存喺 ' + esc(CLAIM_RECEIPT_FOLDER_PATH) +
    '，檔名格式 CLAIM-編號 CLAIM人 $銀碼（例如 CLAIM-202633 BIKI $2350.jpg），儲存記錄時自動改名。</p>' +
    '<div class="overflow-x-auto mt-3"><table class="w-full text-left text-xs"><thead><tr class="bg-slate-50 text-slate-600">' +
    '<th class="py-2 px-2"></th><th class="py-2 px-2">編號</th><th class="py-2 px-2">日期</th><th class="py-2 px-2">Claim人</th><th class="py-2 px-2">類別</th><th class="py-2 px-2">用途</th>' +
    '<th class="py-2 px-2">商戶</th><th class="py-2 px-2 text-right">銀碼</th><th class="py-2 px-2">收據</th><th class="py-2 px-2">操作</th></tr></thead><tbody>' +
    shown.map(function (r) {
      var big = Number(r.amount) > 2000 ? ' bg-amber-100' : '';
      var flag = (r.flags && r.flags.length) ? '<div class="text-rose-600">' + esc(r.flags.join('；')) + '</div>' : '';
      var editable = claimsState.isHR && claimRecordEditable(r, reports);
      var ops = editable
        ? '<button type="button" class="px-2 py-1 bg-indigo-100 text-indigo-800 rounded" data-claim-edit="' + esc(r.id) + '">修改</button> ' +
          '<button type="button" class="px-2 py-1 bg-rose-100 text-rose-700 rounded" data-claim-delete="' + esc(r.id) + '">刪除</button>'
        : '<span class="text-slate-400">已鎖定</span>';
      var receiptName = claimReceiptFileNameDisplay(r);
      var receiptBtn = r.receiptFileId === 'cleaning-sheet'
        ? '<span class="text-slate-500">清潔支薪表</span>'
        : r.receiptFileId
          ? '<button type="button" class="px-2 py-1 bg-slate-100 rounded text-left" data-claim-receipt="' + esc(r.id) +
            '" title="收據：' + esc(receiptName || '收據') + '（' + esc(CLAIM_RECEIPT_FOLDER_PATH) + '）">' +
            esc(receiptName || '收據') + '</button>'
          : '<span class="text-slate-400">冇收據</span>';
      return '<tr class="border-b' + big + '"><td class="py-1.5 px-2">' +
        (editable ? '<input type="checkbox" data-claim-check="' + esc(r.id) + '">' : '') + '</td>' +
        '<td class="py-1.5 px-2 font-medium whitespace-nowrap">' + esc(claimNoDisplay(r)) + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.date || '待確認') + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.claimant) + '</td><td class="py-1.5 px-2">' + esc(r.category) + '</td>' +
        '<td class="py-1.5 px-2">' + esc(r.description) + flag + '</td><td class="py-1.5 px-2">' + esc(r.merchant || '') + '</td>' +
        '<td class="py-1.5 px-2 text-right font-medium">' + money2(r.amount) + '</td>' +
        '<td class="py-1.5 px-2 whitespace-nowrap">' + receiptBtn + '</td>' +
        '<td class="py-1.5 px-2 whitespace-nowrap">' + ops + '</td></tr>';
    }).join('') + '</tbody></table></div>' +
    ((data.pendingItems || []).length ? '<p class="text-xs text-rose-600 mt-2">待補明細：' +
      data.pendingItems.map(function (p) { return esc(p.claimant) + ' ' + money2(p.amount) + '（' + esc(p.note) + '）'; }).join('；') + '</p>' : '') +
    '</div>';

  // 年度 claim 總覽
  var annualYear = claimsState.annualYear || month.slice(0, 4);
  var annual = claimAnnualSummary(records, annualYear);
  html += claimAnnualHtml(annual, annualYear, recYears);

  // 合約／定期／信用卡對數（簡表，HR 維護）
  html += '<div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm"><h3 class="text-sm font-bold">合約付款／定期自動轉帳／信用卡對數</h3>' +
    '<p class="text-xs text-slate-500 mt-1">合約到期前30日紅燈；定期自動轉帳自動出記錄唔使claim；信用卡月底月結單總額同已入賬逐筆對，差額紅燈。</p>' +
    (data.contracts || []).map(function (c) {
      return '<p class="text-sm mt-1">合約：' + esc(c.name) + '（' + esc(c.supplier || '') + '）總額 ' + money2(c.totalAmount) +
        ' 已俾 ' + money2(c.paidAmount || 0) + ' 尚欠 ' + money2(Number(c.totalAmount) - Number(c.paidAmount || 0)) +
        ' 下一期 ' + esc(c.nextDueDate || '—') + '</p>';
    }).join('') +
    (data.cardStatements || []).map(function (s) {
      var entered = records.filter(function (r) { return r.type === 'creditcard' && r.month === s.month && r.card === s.card; })
        .reduce(function (sum, r) { return sum + Number(r.amount); }, 0);
      var diff = Math.round((Number(s.statementTotal) - entered) * 100) / 100;
      return '<p class="text-sm mt-1' + (diff !== 0 ? ' text-rose-600 font-medium' : '') + '">信用卡 ' + esc(s.card) + ' ' +
        esc(s.month) + ' 月結單 ' + money2(s.statementTotal) + ' 已入賬 ' + money2(entered) + ' 差額 ' + money2(diff) + '</p>';
    }).join('') + '</div>';

  html += '<div id="cl-modal"></div>';
  sec.innerHTML = html;
  bindClaimsEvents(month);
}

function bindClaimsEvents(month) {
  var status = function (t) { var el = $('cl-status'); if (el) el.textContent = t; };
  function showModal(html) {
    var m = $('cl-modal'); if (!m) return;
    m.innerHTML = '<div class="fixed inset-0 bg-black/40 flex items-center justify-center z-50 p-4">' +
      '<div class="bg-white rounded-2xl p-5 max-w-2xl w-full max-h-[85vh] overflow-auto shadow-xl">' + html + '</div></div>';
    var close = $('cl-modal-close');
    if (close) close.addEventListener('click', function () { m.innerHTML = ''; });
  }
  function closeModal() { var m = $('cl-modal'); if (m) m.innerHTML = ''; }
  // 草稿自動儲存：輸入即存本地，重新整理載入返；儲存成功清除
  var draftFields = ['cl-claimant', 'cl-date', 'cl-category', 'cl-amount', 'cl-merchant', 'cl-desc', 'cl-type', 'cl-card'];
  function saveDraftLocal() {
    if (claimsState.editingId || !$('cl-save')) return;
    try {
      var d = { claimant: $('cl-claimant').value, date: $('cl-date').value, category: $('cl-category').value,
        amount: $('cl-amount').value, merchant: $('cl-merchant').value, description: $('cl-desc').value,
        type: $('cl-type').value, card: $('cl-card').value, receiptFileId: claimsState.receiptFileId || null };
      if (claimDraftHasContent(d)) localStorage.setItem(CLAIM_DRAFT_KEY, JSON.stringify(d));
      else localStorage.removeItem(CLAIM_DRAFT_KEY);
    } catch (e) { /* 本地儲存唔到唔阻入數 */ }
  }
  function clearDraftLocal() { try { localStorage.removeItem(CLAIM_DRAFT_KEY); } catch (e) {} }
  if ($('cl-save') && !claimsState.editingId) {
    try {
      var savedDraft = JSON.parse(localStorage.getItem(CLAIM_DRAFT_KEY) || 'null');
      if (claimDraftHasContent(savedDraft)) {
        $('cl-claimant').value = savedDraft.claimant || 'Biki';
        $('cl-date').value = savedDraft.date || ''; $('cl-category').value = savedDraft.category || '清潔';
        $('cl-amount').value = savedDraft.amount || ''; $('cl-merchant').value = savedDraft.merchant || '';
        $('cl-desc').value = savedDraft.description || ''; $('cl-type').value = savedDraft.type || 'claim';
        $('cl-card').value = savedDraft.card || '';
        if (savedDraft.receiptFileId) claimsState.receiptFileId = savedDraft.receiptFileId;
        status('已載入自動儲存草稿，改完㩒「儲存記錄」。');
      }
    } catch (e) { /* 草稿損壞就忽略 */ }
    draftFields.forEach(function (id) {
      var el = $(id);
      if (el) { el.addEventListener('input', saveDraftLocal); el.addEventListener('change', saveDraftLocal); }
    });
  }
  var receipt = $('cl-receipt');
  function applyOcr(result) {
    // result.dataUrl／rotation 只相片有；PDF／Word 附件冇，照出信心燈同候選
    var parsed = result.parsed; claimsState.ocr = parsed;
    claimsState.receiptDataUrl = result.dataUrl || null;
    if (parsed.claimant) $('cl-claimant').value = parsed.claimant;
    if (parsed.amount) $('cl-amount').value = parsed.amount;
    if (parsed.date) $('cl-date').value = parsed.date;
    if (parsed.merchant) $('cl-merchant').value = parsed.merchant;
    if (parsed.category) $('cl-category').value = parsed.category;
    if (parsed.purpose) $('cl-desc').value = parsed.purpose;
    var lamp = { high: '🟢', yellow: '🟡', red: '🔴' };
    var panel = $('cl-ocr-panel');
    if (panel) panel.innerHTML =
      '<div>OCR信心：銀碼' + lamp[parsed.confidence.amount] + ' 日期' + lamp[parsed.confidence.date] +
      ' 商戶' + lamp[parsed.confidence.merchant] + ' Claim人' + lamp[parsed.confidence.claimant] +
      ' 用途' + lamp[parsed.confidence.purpose] + (result.rotation ? '（已自動旋轉' + result.rotation + '°）' : '') + '</div>' +
      (result.sourceLabel ? '<div class="mt-1 text-slate-600">來源：' + esc(result.sourceLabel) + '</div>' : '') +
      (result.note ? '<div class="mt-1 text-amber-700">' + esc(result.note) + '</div>' : '') +
      (parsed.amountCandidates.length ? '<div class="mt-1">銀碼候選：' + parsed.amountCandidates.map(function (c) {
        return '<button type="button" class="px-2 py-0.5 bg-slate-100 rounded" data-amt-cand="' + c.value + '">$' + c.value + '（' + esc(c.label) + '）</button>';
      }).join(' ') + '</div>' : '') +
      (parsed.flags.length ? '<div class="text-rose-600 mt-1">' + esc(parsed.flags.join('；')) + '</div>' : '') +
      (parsed.handwrittenConflict ? '<label class="block mt-1 text-rose-700"><input type="checkbox" id="cl-handwritten-ok"> 我已核對手寫/大寫金額衝突，照現填銀碼儲存</label>' : '');
    document.querySelectorAll('[data-amt-cand]').forEach(function (b) {
      b.addEventListener('click', function () { $('cl-amount').value = b.getAttribute('data-amt-cand'); });
    });
    saveDraftLocal();
    status('已讀取，請逐格核對修改先儲存。');
  }
  function uploadAndOcr(dataUrl, fileName) {
    return api('claims', { op: 'uploadReceipt', fileName: fileName, mimeType: 'image/jpeg', contentBase64: dataUrl.split(',')[1] })
      .then(function (res) { claimsState.receiptFileId = res.fileId; })
      .then(function () {
        if (!window.Tesseract) { status('收據已上傳（已剝EXIF），OCR工具未載入，請人手填。'); return null; }
        return ocrReceiptDataUrl(dataUrl);
      }).then(function (result) {
        if (!result) return;
        if (result.dataUrl !== dataUrl) { // 自動旋正後以正向版覆蓋上載
          return api('claims', { op: 'uploadReceipt', fileName: fileName, mimeType: 'image/jpeg', contentBase64: result.dataUrl.split(',')[1] })
            .then(function (res) { claimsState.receiptFileId = res.fileId; applyOcr(result); });
        }
        applyOcr(result);
      });
  }
  if (receipt) receipt.addEventListener('change', function () {
    var f = receipt.files && receipt.files[0];
    receipt.value = '';
    if (!f) return;
    claimsState.receiptKind = 'image';
    status('讀收據緊…（自動轉正方向；手寫可能讀唔準，讀完逐格改）');
    normalizeReceiptImage(f).then(function (dataUrl) {
      claimsState.receiptDataUrl = dataUrl;
      return uploadAndOcr(dataUrl, month + '_' + f.name.replace(/\.[^.]+$/, '') + '.jpg');
    }).catch(function (e) { status('讀取失敗：' + e.message + '，請人手填。'); });
  });
  // 夾附件：相片同影相一樣；PDF／Word 先上載原檔存檔，再抽文字識別填欄。
  // receiptFileId 指向附件原檔（PDF／Word）或正向相，儲存記錄照用。
  var attachment = $('cl-attachment');
  if (attachment) attachment.addEventListener('change', function () {
    var f = attachment.files && attachment.files[0];
    attachment.value = '';
    if (!f) return;
    var kind = receiptAttachmentKind(f);
    if (!kind) {
      status('唔支援呢種檔案（' + f.name + '）。只支援 PDF／相片（JPG、PNG、WebP）／Word (.docx)；舊 Word (.doc) 請另存做 .docx 或 PDF 再夾。');
      return;
    }
    claimsState.receiptKind = kind;
    claimsState.receiptFileId = null; claimsState.receiptDataUrl = null; claimsState.ocr = null;
    if (kind === 'image') {
      status('讀附件相片緊…（自動轉正方向；手寫可能讀唔準，讀完逐格改）');
      normalizeReceiptImage(f).then(function (dataUrl) {
        claimsState.receiptDataUrl = dataUrl;
        return uploadAndOcr(dataUrl, month + '_' + f.name.replace(/\.[^.]+$/, '') + '.jpg');
      }).catch(function (e) { status('附件相片讀取失敗：' + e.message + '，請人手填。'); });
      return;
    }
    status('上載附件原檔存檔緊…');
    readFileAsBase64(f).then(function (base64) {
      return api('claims', { op: 'uploadReceipt',
        fileName: receiptAttachmentFileName(month, f.name),
        mimeType: receiptAttachmentMime(kind, f), contentBase64: base64 });
    }).then(function (res) {
      claimsState.receiptFileId = res.fileId;
      status(kind === 'pdf' ? '附件已存檔，讀 PDF 內容緊…' : '附件已存檔，讀 Word 內容緊…');
      return kind === 'pdf' ? extractPdfReceiptText(f, status) : extractDocxReceiptText(f);
    }).then(function (extracted) {
      var sourceLabel = { 'pdf-text': 'PDF 附件（文字層）',
        'pdf-ocr': 'PDF 附件（掃描檔，逐頁 OCR ' + extracted.ocrPages + ' 頁）',
        'docx-text': 'Word 附件（.docx 文字）' }[extracted.source] || '附件';
      var note = extracted.truncated
        ? '呢份 PDF 有 ' + extracted.pages + ' 頁，OCR 只讀頭 ' + extracted.ocrPages + ' 頁，其餘頁請人手核對。' : '';
      if (receiptTextLayerInsufficient(extracted.text)) {
        note = (note ? note + ' ' : '') + '附件抽唔到足夠文字，請逐格人手填。';
      }
      applyOcr({ parsed: parseReceiptText(extracted.text), dataUrl: null, rotation: 0,
        sourceLabel: sourceLabel, note: note });
    }).catch(function (e) {
      status(claimsState.receiptFileId
        ? '附件已上載存檔，但內容讀取失敗：' + e.message + '。請人手填欄位後儲存。'
        : '附件上載失敗：' + e.message + '，請再夾一次或人手填。');
    });
  });
  var rotateBtn = $('cl-rotate');
  if (rotateBtn) rotateBtn.addEventListener('click', function () {
    if (!claimsState.receiptDataUrl) {
      status(claimsState.receiptKind === 'pdf' || claimsState.receiptKind === 'docx'
        ? '旋轉只適用相片；PDF／Word 附件唔使旋轉，欄位唔啱直接改。'
        : '未有收據相，先影相或夾附件。');
      return;
    }
    status('旋轉90°重讀緊…');
    rotateReceiptDataUrl(claimsState.receiptDataUrl, 90).then(function (url) {
      return uploadAndOcr(url, month + '_receipt-rotated.jpg');
    }).catch(function (e) { status('旋轉失敗：' + e.message); });
  });
  var save = $('cl-save');
  if (save) save.addEventListener('click', function () {
    var editing = claimsState.editingId
      ? (claimsState.data.records || []).filter(function (r) { return r.id === claimsState.editingId; })[0] : null;
    var rec = {
      claimant: $('cl-claimant').value, date: $('cl-date').value, category: $('cl-category').value,
      amount: Number($('cl-amount').value), merchant: $('cl-merchant').value,
      description: $('cl-desc').value, type: $('cl-type').value, card: $('cl-card').value,
      receiptFileId: claimsState.receiptFileId || (editing ? editing.receiptFileId : null),
      status: editing ? editing.status : '草稿',
      flags: claimsState.ocr ? claimsState.ocr.flags : (editing ? (editing.flags || []) : []),
      ocrOriginal: claimsState.ocr ? { claimant: claimsState.ocr.claimant, date: claimsState.ocr.date,
        amount: claimsState.ocr.amount, merchant: claimsState.ocr.merchant, purpose: claimsState.ocr.purpose,
        confidence: claimsState.ocr.confidence, flags: claimsState.ocr.flags,
        handwrittenConflict: claimsState.ocr.handwrittenConflict,
        handwrittenConfirmed: !!($('cl-handwritten-ok') && $('cl-handwritten-ok').checked) }
        : (editing ? (editing.ocrOriginal || null) : null)
    };
    if (editing) { rec.id = editing.id; if (editing.reportId) rec.reportId = editing.reportId; }
    if (claimsState.ocr && claimsState.ocr.handwrittenConflict && !rec.ocrOriginal.handwrittenConfirmed) {
      status('🔴 手寫/大寫金額衝突未核對，唔儲存得。核對後勾選確認先。'); return;
    }
    if (!rec.date) { status('🔴 未填日期，唔儲存得。填返日期先。'); alert('未填日期，唔儲存得。'); return; }
    if (!(rec.amount > 0)) { status('🔴 未填銀碼，唔儲存得。填返銀碼先。'); alert('未填銀碼，唔儲存得。'); return; }
    var problems = claimProblems(rec, claimsState.data.records);
    status('儲存緊…');
    api('claims', { op: 'saveRecord', record: rec }).then(function (res) {
      var savedNo = res && res.record ? claimNoDisplay(res.record) : '—';
      claimsState.flash = '✅ 已儲存（編號 ' + savedNo + '）：' + rec.date + ' ' + rec.claimant + ' ' + rec.category + ' $' + rec.amount +
        (res && res.receiptFileName ? '。收據檔名：' + res.receiptFileName + '（' + CLAIM_RECEIPT_FOLDER_PATH + '）' : '') +
        (res && res.receiptRenameWarning ? '。⚠️ ' + res.receiptRenameWarning : '') +
        (problems.length ? '（注意：' + problems.join('；') + '）' : '') +
        (rec.date.slice(0, 7) !== month ? '。呢筆係' + rec.date.slice(0, 7) + '，記錄表已跳去嗰個月俾你睇。' : '');
      if (rec.date.slice(0, 7) !== month) {
        claimsState.recFilterMode = 'specific';
        claimsState.recYear = rec.date.slice(0, 4); claimsState.recMonth = rec.date.slice(5, 7);
      }
      claimsState.receiptFileId = null; claimsState.receiptDataUrl = null; claimsState.receiptKind = null; claimsState.ocr = null;
      claimsState.editingId = null;
      clearDraftLocal();
      renderClaims();
    }).catch(function (e) { status('🔴 儲存失敗：' + e.message + '。你填嘅資料仲喺度，再㩒一次「儲存記錄」。'); alert('儲存失敗：' + e.message); });
  });
  var cleaning = $('cl-cleaning');
  if (cleaning) cleaning.addEventListener('click', function () {
    var sats = cleaningSaturdays(month);
    api('claims', { op: 'saveRecord', record: {
      claimant: 'Biki', date: month + '-01', category: '清潔',
      description: '清潔費(' + month.slice(0, 4) + '年' + Number(month.slice(5, 7)) + '月) Biki固定$7,000＋星期六' +
        sats.join('、') + ' ×$200', merchant: '', amount: cleaningFee(month),
      type: 'claim', receiptFileId: 'cleaning-sheet', status: '草稿', flags: []
    } }).then(function (res) { claimsState.flash = '✅ 已加入' + month + '清潔費 $' + cleaningFee(month) +
      '（編號 ' + (res && res.record ? claimNoDisplay(res.record) : '—') + '）。'; renderClaims(); }).catch(function (e) { status('🔴 失敗：' + e.message); alert('加入清潔費失敗：' + e.message); });
  });
  function doSubmitReport(claimant, confirmDuplicates) {
    return api('claims', { op: 'submitReport', month: month, claimant: claimant,
      confirmDuplicates: !!confirmDuplicates }).then(function () { closeModal(); renderClaims(); });
  }
  function previewSubmit(claimant) {
    var recs = (claimsState.data.records || []).filter(function (r) {
      return r.month === month && r.claimant === claimant && r.type === 'claim' &&
        r.status !== 'duplicate-excluded' && r.status !== '歷史記錄';
    });
    if (!recs.length) { alert('呢個月冇claim記錄。'); return; }
    var total = recs.reduce(function (sum, r) { return sum + Number(r.amount || 0); }, 0);
    var sats = cleaningSaturdays(month);
    var hasCleaning = recs.some(function (r) { return r.category === '清潔'; });
    showModal('<h3 class="text-base font-bold">提交前預覽：' + esc(month) + ' ' + esc(claimant) + ' Claim 報告</h3>' +
      '<table class="w-full text-left text-sm mt-3"><thead><tr class="bg-slate-50"><th class="py-1 px-2">編號</th><th class="py-1 px-2">日期</th>' +
      '<th class="py-1 px-2">類別</th><th class="py-1 px-2">用途</th><th class="py-1 px-2">商戶</th>' +
      '<th class="py-1 px-2 text-right">銀碼</th></tr></thead><tbody>' +
      recs.map(function (r) {
        return '<tr class="border-b"><td class="py-1 px-2">' + esc(claimNoDisplay(r)) + '</td><td class="py-1 px-2">' + esc(r.date || '') + '</td><td class="py-1 px-2">' +
          esc(r.category) + '</td><td class="py-1 px-2">' + esc(r.description) + '</td><td class="py-1 px-2">' +
          esc(r.merchant || '') + '</td><td class="py-1 px-2 text-right">' + money2(r.amount) + '</td></tr>';
      }).join('') + '<tr><td colspan="5" class="py-1 px-2 font-bold">總額</td>' +
      '<td class="py-1 px-2 text-right font-bold">' + money2(total) + '</td></tr></tbody></table>' +
      (hasCleaning ? '<div class="mt-3 text-sm bg-slate-50 rounded-lg p-3"><strong>清潔支薪表（' + esc(month) + '）</strong>' +
        '<div>' + esc(month) + '-01 bikiyeung $7,000</div>' +
        sats.map(function (d) { return '<div>' + d + '（星期六）bikiyeung $200</div>'; }).join('') +
        '<div class="font-bold">合共 ' + money2(cleaningFee(month)) + '</div></div>' : '') +
      '<p class="text-xs text-slate-500 mt-2">確認無誤先提交俾 Edward 批；提交後記錄鎖定，退回先改得。</p>' +
      '<div class="flex gap-2 mt-4"><button type="button" id="cl-preview-confirm" class="px-4 py-2 bg-emerald-600 text-white text-sm rounded-xl">確認提交</button>' +
      '<button type="button" id="cl-modal-close" class="px-4 py-2 bg-slate-100 text-sm rounded-xl">取消</button></div>');
    var closeBtn = $('cl-modal-close');
    if (closeBtn) closeBtn.addEventListener('click', closeModal);
    $('cl-preview-confirm').addEventListener('click', function () {
      doSubmitReport(claimant, false).catch(function (e) {
        var problems = (e && ((e.data && e.data.problems) || e.problems)) || [];
        var dupOnly = problems.length && problems.every(function (x) { return x.indexOf('重複') !== -1; });
        if (!dupOnly) { alert(e.message); return; }
        // 重複改提示唔擋死：俾 HR 揀刪一筆定照交
        showModal('<h3 class="text-base font-bold">疑似重複記錄</h3>' +
          '<p class="text-sm mt-2">' + esc(problems.join('；')) + '</p>' +
          '<p class="text-sm mt-1">係咪真係重複入咗？</p>' +
          '<div class="flex flex-wrap gap-2 mt-4">' +
          '<button type="button" id="cl-dup-delete" class="px-4 py-2 bg-rose-600 text-white text-sm rounded-xl">係重複，刪一筆</button>' +
          '<button type="button" id="cl-dup-keep" class="px-4 py-2 bg-emerald-600 text-white text-sm rounded-xl">唔係，照交</button>' +
          '<button type="button" id="cl-modal-close" class="px-4 py-2 bg-slate-100 text-sm rounded-xl">取消</button></div>');
        var cb = $('cl-modal-close'); if (cb) cb.addEventListener('click', closeModal);
        $('cl-dup-keep').addEventListener('click', function () {
          doSubmitReport(claimant, true).catch(function (e2) { alert(e2.message); });
        });
        $('cl-dup-delete').addEventListener('click', function () {
          var pairs = claimDuplicatePairs(recs);
          if (!pairs.length) { alert('搵唔到重複配對，請人手檢查。'); return; }
          var toDelete = pairs.map(function (pr) { return pr[1].id; });
          api('claims', { op: 'deleteRecords', recordIds: toDelete }).then(function () {
            closeModal(); alert('已刪除重複 ' + toDelete.length + ' 筆，請重新提交。'); renderClaims();
          }).catch(function (e2) { alert('刪除失敗：' + e2.message); });
        });
      });
    });
  }
  document.querySelectorAll('[data-claim-submit]').forEach(function (b) {
    b.addEventListener('click', function () { previewSubmit(b.getAttribute('data-claim-submit')); });
  });
  document.querySelectorAll('[data-claim-approve]').forEach(function (b) {
    b.addEventListener('click', function () {
      api('claims', { op: 'approveReport', reportId: b.getAttribute('data-claim-approve') }).then(renderClaims)
        .catch(function (e) { alert(e.message); });
    });
  });
  document.querySelectorAll('[data-claim-return]').forEach(function (b) {
    b.addEventListener('click', function () {
      api('claims', { op: 'returnReport', reportId: b.getAttribute('data-claim-return') }).then(renderClaims)
        .catch(function (e) { alert(e.message); });
    });
  });
  document.querySelectorAll('[data-claim-paid]').forEach(function (b) {
    b.addEventListener('click', function () {
      api('claims', { op: 'markPaid', reportId: b.getAttribute('data-claim-paid'),
        paidDate: new Date().toISOString().slice(0, 10), paymentMethod: '轉賬' }).then(renderClaims)
        .catch(function (e) { alert(e.message); });
    });
  });
  document.querySelectorAll('[data-claim-pdf]').forEach(function (b) {
    b.addEventListener('click', function () { exportClaimReportPdf(b.getAttribute('data-claim-pdf')); });
  });
  var search = $('cl-search');
  if (search) search.addEventListener('change', function () { claimsState.search = search.value; renderClaims(); });
  function fillEditForm(r) {
    claimsState.editingId = r.id;
    claimsState.receiptFileId = null; claimsState.receiptDataUrl = null; claimsState.receiptKind = null; claimsState.ocr = null;
    $('cl-claimant').value = r.claimant; $('cl-date').value = r.date || '';
    $('cl-category').value = r.category; $('cl-amount').value = r.amount;
    $('cl-merchant').value = r.merchant || ''; $('cl-desc').value = r.description || '';
    $('cl-type').value = r.type || 'claim'; $('cl-card').value = r.card || '';
    var t = $('cl-form-title'); if (t) t.textContent = '修改 Claim 記錄（編號 ' + claimNoDisplay(r) + '，改完儲存，唔會新增一筆）';
    var sv = $('cl-save'); if (sv) sv.textContent = '儲存修改';
    var cx = $('cl-edit-cancel'); if (cx) cx.hidden = false;
    status('修改緊編號 ' + claimNoDisplay(r) + '，改完㩒「儲存修改」。');
    var form = $('cl-form-title'); if (form && form.scrollIntoView) form.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
  // 重繪後仍在修改中（例如轉篩選）：載入返表單，唔好唔見咗
  if (claimsState.editingId && $('cl-save')) {
    var cur = (claimsState.data.records || []).filter(function (r) { return r.id === claimsState.editingId; })[0];
    if (cur && claimRecordEditable(cur, claimsState.data.reports)) fillEditForm(cur);
    else claimsState.editingId = null;
  }
  var editCancel = $('cl-edit-cancel');
  if (editCancel) editCancel.addEventListener('click', function () {
    claimsState.editingId = null; claimsState.receiptFileId = null; claimsState.ocr = null;
    renderClaims();
  });
  document.querySelectorAll('[data-claim-edit]').forEach(function (b) {
    b.addEventListener('click', function () {
      var r = (claimsState.data.records || []).filter(function (x) { return x.id === b.getAttribute('data-claim-edit'); })[0];
      if (r) fillEditForm(r);
    });
  });
  document.querySelectorAll('[data-claim-delete]').forEach(function (b) {
    b.addEventListener('click', function () {
      var id = b.getAttribute('data-claim-delete');
      var r = (claimsState.data.records || []).filter(function (x) { return x.id === id; })[0];
      if (!r) return;
      if (!confirm('確定刪除呢筆草稿？（編號 ' + claimNoDisplay(r) + ' 刪除後唔重用）\n' + (r.date || '') + ' ' + r.claimant + ' ' + (r.merchant || '') +
          ' ' + (r.description || '') + ' $' + r.amount + '\n刪咗唔可以復原。')) return;
      api('claims', { op: 'deleteRecord', recordId: id }).then(function () {
        if (claimsState.editingId === id) claimsState.editingId = null;
        renderClaims();
      }).catch(function (e) { alert('刪除失敗：' + e.message); });
    });
  });
  var recMode = $('cl-rec-mode');
  if (recMode) recMode.addEventListener('change', function () { claimsState.recFilterMode = recMode.value; renderClaims(); });
  var recYear = $('cl-rec-year');
  if (recYear) recYear.addEventListener('change', function () {
    claimsState.recYear = recYear.value;
    if (recYear.value) claimsState.recFilterMode = 'specific';
    renderClaims();
  });
  var recMonth = $('cl-rec-month');
  if (recMonth) recMonth.addEventListener('change', function () {
    claimsState.recMonth = recMonth.value;
    if (recMonth.value) claimsState.recFilterMode = 'specific';
    renderClaims();
  });
  document.querySelectorAll('[data-claim-receipt]').forEach(function (b) {
    b.addEventListener('click', function () {
      api('claims', { op: 'getReceiptLink', recordId: b.getAttribute('data-claim-receipt') }).then(function (res) {
        if (!res.url) { alert('呢筆冇收據。'); return; }
        showModal('<h3 class="text-base font-bold">收據：' + esc(res.fileName || '') + '</h3>' +
          '<p class="text-xs text-slate-500 mt-1">位置：' + esc(CLAIM_RECEIPT_FOLDER_PATH) + '</p>' +
          (res.previewUrl ? '<iframe src="' + esc(res.previewUrl) + '" class="w-full mt-3" style="height:65vh" title="收據預覽"></iframe>' : '') +
          '<div class="flex gap-2 mt-3"><a href="' + esc(res.url) + '" target="_blank" rel="noopener" class="px-4 py-2 bg-indigo-600 text-white text-sm rounded-xl">開新頁睇收據</a>' +
          '<button type="button" id="cl-modal-close" class="px-4 py-2 bg-slate-100 text-sm rounded-xl">關閉</button></div>');
        var cb2 = $('cl-modal-close'); if (cb2) cb2.addEventListener('click', closeModal);
      }).catch(function (e) { alert('收據讀取失敗：' + e.message); });
    });
  });
  var batchDelete = $('cl-batch-delete');
  if (batchDelete) batchDelete.addEventListener('click', function () {
    var ids = Array.prototype.map.call(document.querySelectorAll('[data-claim-check]:checked'),
      function (c) { return c.getAttribute('data-claim-check'); });
    if (!ids.length) { alert('未勾選草稿。'); return; }
    var sel = (claimsState.data.records || []).filter(function (r) { return ids.indexOf(r.id) !== -1; });
    var total = sel.reduce(function (sum, r) { return sum + Number(r.amount || 0); }, 0);
    if (!confirm('確定批量刪除 ' + sel.length + ' 筆草稿，總額 ' + money2(total) + '？\n刪咗唔可以復原。')) return;
    api('claims', { op: 'deleteRecords', recordIds: ids }).then(function () {
      if (ids.indexOf(claimsState.editingId) !== -1) claimsState.editingId = null;
      renderClaims();
    }).catch(function (e) { alert('批量刪除失敗：' + e.message); });
  });
  var renameReceiptsBtn = $('cl-rename-receipts');
  if (renameReceiptsBtn) renameReceiptsBtn.addEventListener('click', function () {
    if (!confirm('將現有收據附件全部改名做 CLAIM-編號 CLAIM人 $銀碼（例如 CLAIM-202633 BIKI $2350.jpg）？\n位置：' + CLAIM_RECEIPT_FOLDER_PATH)) return;
    renameReceiptsBtn.disabled = true;
    api('claims', { op: 'renameReceipts' }).then(function (res) {
      var lines = ['改名完成：改咗 ' + (res.renamedCount || 0) + ' 份，本身已啱名 ' +
        (res.alreadyCount || 0) + ' 份，冇收據/未有編號跳過 ' + (res.skippedCount || 0) + ' 筆。'];
      (res.renamed || []).forEach(function (x) { lines.push(x.oldName + ' → ' + x.fileName); });
      (res.errors || []).forEach(function (x) { lines.push('編號' + x.claimNo + ' 改名失敗：' + x.error); });
      alert(lines.join('\n'));
      renderClaims();
    }).catch(function (e) { renameReceiptsBtn.disabled = false; alert('整理收據檔名失敗：' + e.message); });
  });
  var annualYearSel = $('cl-annual-year');
  if (annualYearSel) annualYearSel.addEventListener('change', function () {
    claimsState.annualYear = annualYearSel.value; renderClaims();
  });
  var auditBtn = $('cl-audit-export');
  if (auditBtn) auditBtn.addEventListener('click', exportClaimsAuditExcel);
  var printMonthBtn = $('cl-print-month-btn');
  if (printMonthBtn) printMonthBtn.addEventListener('click', function () {
    var pm = $('cl-print-month');
    printClaimMonth(pm && pm.value ? pm.value : month);
  });
  var integratedBtn = $('cl-integrated-pdf-btn');
  if (integratedBtn) integratedBtn.addEventListener('click', function () {
    var pm = $('cl-print-month');
    downloadClaimIntegratedPdf(pm && pm.value ? pm.value : month, integratedBtn);
  });
}


// 整合 PDF：第一頁該月 Claim 表，之後逐筆收據一頁（頁眉編號/claim人/銀碼/檔名），
// 圖片直接併入，PDF 附件逐頁 render 併入，Word 抽文字成頁，清潔費成頁清潔支薪表，
// 冇收據寫明冇附件。收據內容經後端 getReceiptContent 攞（Drive 連結跨域讀唔到）。
function claimReceiptContentPages(rec, month) {
  if (rec.receiptFileId === 'cleaning-sheet') {
    return Promise.resolve([claimPdfPageWrap(claimReceiptPageHeaderHtml(rec) + cleaningSheetHtml(month, rec))]);
  }
  if (!rec.receiptFileId) {
    return Promise.resolve([claimPdfPageWrap(claimReceiptPageHeaderHtml(rec) +
      '<p style="font-size:14pt">呢筆冇附件收據。</p>')]);
  }
  return api('claims', { op: 'getReceiptContent', recordId: rec.id }).then(function (res) {
    var mime = String(res.mimeType || '');
    var head = claimReceiptPageHeaderHtml(rec);
    if (mime.indexOf('image/') === 0) {
      return [claimPdfPageWrap(head + '<img src="data:' + mime + ';base64,' + res.contentBase64 +
        '" style="max-width:100%;max-height:24cm;object-fit:contain">')];
    }
    var bin = atob(res.contentBase64), bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    if (mime === 'application/pdf') {
      if (!window.pdfjsLib) throw new Error('PDF 工具未載入');
      window.pdfjsLib.GlobalWorkerOptions.workerSrc =
        'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
      return window.pdfjsLib.getDocument({ data: bytes.buffer }).promise.then(function (pdf) {
        var out = [], chain = Promise.resolve();
        for (var pno = 1; pno <= pdf.numPages; pno++) {
          (function (n) {
            chain = chain.then(function () {
              return pdf.getPage(n).then(function (page) {
                var base = page.getViewport({ scale: 1 });
                var scale = Math.min(2, 1600 / Math.max(base.width, 1));
                var vp = page.getViewport({ scale: scale });
                var canvas = document.createElement('canvas');
                canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
                return page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise
                  .then(function () {
                    out.push(claimPdfPageWrap(head + '<p>附件第 ' + n + '／' + pdf.numPages + ' 頁</p>' +
                      '<img src="' + canvas.toDataURL('image/jpeg', 0.9) +
                      '" style="max-width:100%;max-height:23cm;object-fit:contain">'));
                  });
              });
            });
          })(pno);
        }
        return chain.then(function () { return out; });
      });
    }
    if (mime.indexOf('wordprocessingml') !== -1 || /\.docx$/i.test(res.fileName || '')) {
      if (!window.mammoth) throw new Error('Word 工具未載入');
      return window.mammoth.extractRawText({ arrayBuffer: bytes.buffer }).then(function (r) {
        return [claimPdfPageWrap(head + '<pre style="white-space:pre-wrap;font-family:sans-serif">' +
          esc((r && r.value) || '（Word 附件讀唔到文字）') + '</pre>')];
      });
    }
    return [claimPdfPageWrap(head + '<p style="font-size:14pt">附件格式（' + esc(mime || '未知') +
      '）唔可以直接併入，請去 ' + esc(CLAIM_RECEIPT_FOLDER_PATH) + ' 開返原檔。</p>')];
  }).catch(function (e) {
    return [claimPdfPageWrap(claimReceiptPageHeaderHtml(rec) +
      '<p style="font-size:14pt;color:#b91c1c">收據讀取失敗：' + esc(e.message) +
      '。原檔喺 ' + esc(CLAIM_RECEIPT_FOLDER_PATH) + '。</p>')];
  });
}
function downloadClaimIntegratedPdf(month, btn) {
  if (typeof html2canvas === 'undefined' || !window.jspdf) { alert('PDF工具未載入，請重新整理再試。'); return; }
  var records = (claimsState.data && claimsState.data.records) || [];
  var recs = claimMonthRecords(records, month);
  if (btn) { btn.disabled = true; btn.textContent = '生成整合 PDF 緊…'; }
  var pages = [claimPdfPageWrap('<style>h1{font-size:18pt;margin:0}h2{font-size:14pt;margin:4px 0 12px}' +
    'table{width:100%;border-collapse:collapse}th,td{border:1px solid #999;padding:5px 6px;text-align:left;vertical-align:top}' +
    'th{background:#f1f5f9}.total{font-weight:bold}</style>' + claimMonthTableHtml(records, month))];
  var chain = Promise.resolve();
  recs.forEach(function (rec) {
    chain = chain.then(function () {
      return claimReceiptContentPages(rec, month).then(function (ps) { pages = pages.concat(ps); });
    });
  });
  chain.then(function () {
    var host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-9999px;top:0';
    document.body.appendChild(host);
    var pdf = new window.jspdf.jsPDF('p', 'cm', 'a4');
    var render = Promise.resolve();
    pages.forEach(function (pageHtml, i) {
      render = render.then(function () {
        host.innerHTML = pageHtml;
        var imgs = host.querySelectorAll('img'), waits = [];
        imgs.forEach(function (img) {
          if (!img.complete) waits.push(new Promise(function (res) { img.onload = img.onerror = res; }));
        });
        return Promise.all(waits).then(function () {
          return html2canvas(host.firstChild, { scale: 2, backgroundColor: '#ffffff' });
        }).then(function (canvas) {
          if (i > 0) pdf.addPage();
          pdf.addImage(canvas.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, 21, 29.7);
        });
      });
    });
    return render.then(function () {
      document.body.removeChild(host);
      pdf.save(claimIntegratedPdfFileName(month));
      alert(month + ' 整合 PDF 已下載：共 ' + pages.length + ' 頁（第1頁 Claim 表，之後逐筆收據）。');
    });
  }).catch(function (e) {
    alert('生成整合 PDF 失敗：' + e.message);
  }).then(function () {
    if (btn) { btn.disabled = false; btn.textContent = '下載整合 PDF（Claim 表連收據）'; }
  });
}

// 報告 PDF：憑證第一頁＋清潔支薪表＋收據逐頁，存 claim 夾（建議12雙份：雲端＋App記錄）
function exportClaimReportPdf(reportId) {
  var data = claimsState.data;
  var report = (data.reports || []).filter(function (r) { return r.id === reportId; })[0];
  if (!report || typeof html2canvas === 'undefined' || !window.jspdf) { alert('PDF工具未載入。'); return; }
  var recs = data.records.filter(function (r) { return (report.recordIds || []).indexOf(r.id) !== -1; });
  var sats = cleaningSaturdays(report.month);
  var hasCleaning = recs.some(function (r) { return r.category === '清潔'; });
  var pages = [];
  pages.push('<div style="width:21cm;min-height:29.7cm;padding:2cm;background:#fff;color:#111;font-family:sans-serif">' +
    '<h1 style="font-size:22pt">Think.Math Group Limited</h1><h2>報銷憑證 Claim Report</h2>' +
    '<p>月份：' + esc(report.month) + '　Claim人：' + esc(report.claimant) + '</p>' +
    '<table style="width:100%;border-collapse:collapse" border="1" cellspacing="0" cellpadding="6">' +
    '<tr><th>編號</th><th>日期</th><th>類別</th><th>用途</th><th>商戶</th><th>銀碼</th></tr>' +
    recs.map(function (r) {
      return '<tr><td>' + esc(claimNoDisplay(r)) + '</td><td>' + esc(r.date) + '</td><td>' + esc(r.category) + '</td><td>' + esc(r.description) +
        '</td><td>' + esc(r.merchant || '') + '</td><td style="text-align:right">' + money2(r.amount) + '</td></tr>';
    }).join('') + '<tr><td colspan="5"><strong>總額</strong></td><td style="text-align:right"><strong>' +
    money2(report.total) + '</strong></td></tr></table>' +
    '<p>提交：' + esc(report.submittedBy || '') + ' ' + esc(String(report.submittedAt || '').slice(0, 10)) +
    '　批准：' + esc(report.approvedBy || '') + ' ' + esc(String(report.approvedAt || '').slice(0, 10)) +
    '（電子批核，唔使簽名）</p></div>');
  if (hasCleaning) pages.push(claimPdfPageWrap(cleaningSheetHtml(report.month,
    recs.filter(function (r) { return r.receiptFileId === 'cleaning-sheet' || r.category === '清潔'; })[0])));
  var host = document.createElement('div');
  host.style.cssText = 'position:fixed;left:-9999px;top:0';
  document.body.appendChild(host);
  var pdf = new window.jspdf.jsPDF('p', 'cm', 'a4');
  var chain = Promise.resolve();
  pages.forEach(function (pageHtml, i) {
    chain = chain.then(function () {
      host.innerHTML = pageHtml;
      return html2canvas(host.firstChild, { scale: 2, backgroundColor: '#ffffff' }).then(function (canvas) {
        if (i > 0) pdf.addPage();
        pdf.addImage(canvas.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, 21, 29.7);
      });
    });
  });
  chain.then(function () {
    document.body.removeChild(host);
    var fileName = report.month + '_' + report.claimant + '_Claim報告.pdf';
    var blob = pdf.output('blob');
    var reader = new FileReader();
    reader.onload = function () {
      api('claims', { op: 'uploadReportPdf', reportId: report.id, fileName: fileName,
        contentBase64: String(reader.result).split(',')[1] })
        .then(function () { alert('報告 PDF 已存入雲端 claim 夾。'); renderClaims(); })
        .catch(function (e) { alert('上載失敗：' + e.message); });
    };
    reader.readAsDataURL(blob);
  }).catch(function (e) { alert('生成PDF失敗：' + e.message); });
}

// Audit 一鍵包（建議10）：Excel 總表匯出
function exportClaimsAuditExcel() {
  if (typeof XLSX === 'undefined') { alert('Excel工具未載入。'); return; }
  var data = claimsState.data;
  var rows = (data.records || []).map(function (r) {
    return { 編號: claimNoDisplay(r), 稅務年度: r.claimTaxYear || '', 日期: r.date || '待確認', 月份: r.month || '', Claim人: r.claimant, 類別: r.category,
      用途: r.description, 商戶: r.merchant || '', 銀碼: r.amount, 類型: r.type, 狀態: r.status,
      來源: r.source || '', 備註: (r.flags || []).join('；') };
  });
  var wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Claim總表');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.reports || []), '報告批核記錄');
  XLSX.writeFile(wb, 'MegaThink_Claim_Audit.xlsx');
}


var __inited = false;
function init() {
  if (__inited) return;
  __inited = true;
  // 未設定：顯示未設定提示，登入掣保持 disabled。
  if (!CONFIGURED) {
    var nc = $('not-configured');
    if (nc) nc.hidden = false;
    setStatus('google-status', '狀態：未設定 — 後端未部署。');
    setStatus('app-status', '狀態：未設定 — 後端未部署。');
    return;
  }
  var nc2 = $('not-configured');
  if (nc2) nc2.hidden = true;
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
  // 頂欄分頁掣
  document.querySelectorAll('.tab-btn').forEach(function (b) {
    b.addEventListener('click', function () { switchTab(b.getAttribute('data-tab')); });
  });
  // 頂欄月份：轉月份即刻重載當前頁（清快取，唔覆蓋上個月數據）。
  $('payPeriodInput').addEventListener('change', function (e) {
    var m = e.target.value;
    if (!isValidMonth(m)) { e.target.value = state.payPeriod; return; }
    state.payPeriod = m;
    monthCache = { month: '', data: null };
    uploadState.parsed = null;
    switchTab(state.activeTab);
  });
  // 頂欄匯出 AUDIT
  var expBtn = $('btnExportAuditTop');
  if (expBtn) expBtn.addEventListener('click', exportAuditExcel);
  // 新增分成規則 Modal
  var saveRuleBtn = $('btnSaveRule');
  if (saveRuleBtn) saveRuleBtn.addEventListener('click', saveRuleModal);
  var closeRuleBtn = $('btnCloseModal');
  if (closeRuleBtn) closeRuleBtn.addEventListener('click', closeRuleModal);
  var cancelRuleBtn = $('btnCancelModal');
  if (cancelRuleBtn) cancelRuleBtn.addEventListener('click', closeRuleModal);
  // 後端狀態（唔使登入）：如果後端未設定，喺登入頁提示。
  // 重新整理／部署新版：恢復 sessionStorage 入面嘅 token，唔使再入密碼；
  // token 真失效嗰陣第一次 api 會回 session-expired，先返登入表。
  if (restoreSession()) enterApp();
  backendStatus().then(function (s) {
    if (s && s.status === 'not-configured') {
      setStatus('google-status', '狀態：後端未設定（搵唔到指定 Drive 資料夾）。請先完成部署。');
    }
  });
}

document.addEventListener('DOMContentLoaded', init);
if (document.readyState !== 'loading') init();

})();
