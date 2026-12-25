// 獨立的 Apps Script 專案，部署成網頁應用程式。收件試算表：「共通職能 IDP 收件」
const SS_ID = '1sPLSUs5Us4_uiR3uAidiYk5pkdXNmjifhE-EDUftY7I';
// 表單收件工作表（第一次送出時自動建表頭）
const SHEETS = ['自評與IDP', 'IDP檢核表', '學習成效回饋', '主管回饋'];
const ROSTER_SHEET = '人員名冊';
const CHECKIN_SHEET = '進度更新';
// 收件通知信箱：留空則自動寄給試算表／腳本擁有者
const NOTIFY_EMAIL = '';

const OTP_TTL_SEC = 600;        // 驗證碼有效 10 分鐘
const OTP_COOLDOWN_SEC = 45;    // 同一人 45 秒內不可重複寄送
const SESSION_TTL_SEC = 21600;  // 登入狀態維持 6 小時（CacheService 上限）

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function safeCell(v) {
  if (v == null || v === '') return '';
  return "'" + String(v);
}

function cleanStr(v) {
  return String(v == null ? '' : v).replace(/^'/, '').trim();
}

function maskEmail(email) {
  const parts = String(email || '').split('@');
  if (parts.length !== 2) return '***';
  const name = parts[0];
  const visible = name.length <= 2 ? name.slice(0, 1) : name.slice(0, 2);
  return `${visible}***@${parts[1]}`;
}

function ensureSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0 && headers && headers.length) {
    sh.appendRow(headers);
  }
  return sh;
}

function readSheetObjects(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(h => cleanStr(h));
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const obj = {};
    let hasAny = false;
    for (let j = 0; j < headers.length; j++) {
      const k = headers[j];
      if (!k) continue;
      const val = row[j];
      if (val instanceof Date) {
        obj[k] = Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
      } else {
        obj[k] = cleanStr(val);
      }
      if (obj[k] !== '') hasAny = true;
    }
    if (hasAny) rows.push(obj);
  }
  return rows;
}

function getOwnerEmail() {
  try {
    return (NOTIFY_EMAIL || Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  } catch (err) {
    return (NOTIFY_EMAIL || '').trim().toLowerCase();
  }
}

function upsertRoster(ss, empno, name, email) {
  const cleanEmp = cleanStr(empno);
  const cleanName = cleanStr(name);
  const cleanEmail = cleanStr(email).toLowerCase();
  if (!cleanEmp) return;

  const sh = ensureSheet(ss, ROSTER_SHEET, ['員工編號', '姓名', 'Email', '角色']);
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (cleanStr(values[i][0]).toLowerCase() === cleanEmp.toLowerCase()) {
      // 若名冊尚未填 Email，自動補齊
      if (cleanEmail && !cleanStr(values[i][2])) {
        sh.getRange(i + 1, 3).setValue(safeCell(cleanEmail));
      }
      if (cleanName && !cleanStr(values[i][1])) {
        sh.getRange(i + 1, 2).setValue(safeCell(cleanName));
      }
      return;
    }
  }
  const ownerEmail = getOwnerEmail();
  const role = (cleanEmail && ownerEmail && cleanEmail === ownerEmail) ? 'manager' : 'staff';
  sh.appendRow([safeCell(cleanEmp), safeCell(cleanName), safeCell(cleanEmail), safeCell(role)]);
}

function findRosterUser(ss, identifier) {
  const q = cleanStr(identifier).toLowerCase();
  if (!q) return null;

  const roster = readSheetObjects(ss, ROSTER_SHEET);
  for (let i = 0; i < roster.length; i++) {
    const r = roster[i];
    const empno = cleanStr(r['員工編號']);
    const email = cleanStr(r['Email']).toLowerCase();
    if ((empno && empno.toLowerCase() === q) || (email && email === q)) {
      const role = cleanStr(r['角色']).toLowerCase() === 'manager' ? 'manager' : 'staff';
      return {
        empno: empno || email,
        name: cleanStr(r['姓名']) || empno,
        email: email,
        role: role,
      };
    }
  }

  // 腳本擁有者（主管）即使尚未加入人員名冊，也可用自己的 Email 登入主管總覽
  const ownerEmail = getOwnerEmail();
  if (ownerEmail && q === ownerEmail) {
    return {
      empno: 'MANAGER',
      name: '主管',
      email: ownerEmail,
      role: 'manager',
    };
  }
  return null;
}

// 首次啟用寄信功能前，請在 Apps Script 編輯器選擇此函式並點選「執行」完成寄信權限授權
function authorizeMail() {
  const quota = MailApp.getRemainingDailyQuota();
  Logger.log('MailApp 已授權，今日剩餘寄信額度：' + quota);
  return quota;
}

function handleRequestOtp(ss, d) {
  const user = findRosterUser(ss, d.identifier);
  if (!user) {
    return jsonOut({ ok: false, error: '找不到此員工編號或 Email。若尚未填寫 IDP，請先完成填寫，或請主管將您加入「人員名冊」。' });
  }
  if (!user.email || !user.email.includes('@')) {
    return jsonOut({ ok: false, error: '人員名冊尚未登記您的 Email，請聯繫主管補齊後再試。' });
  }

  const cache = CacheService.getScriptCache();
  const cooldownKey = 'otp_cd:' + user.empno.toLowerCase();
  if (cache.get(cooldownKey)) {
    return jsonOut({ ok: false, error: '驗證碼寄送過於頻繁，請稍候 45 秒後再試。' });
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  const payload = {
    code: code,
    empno: user.empno,
    name: user.name,
    email: user.email,
    role: user.role,
    tries: 0,
  };

  const subject = '[IDP 進度表] 登入驗證碼：' + code;
  const body = [
    `${user.name} 您好：`,
    '',
    `您的線上 IDP 進度表登入驗證碼為：${code}`,
    '此驗證碼將於 10 分鐘後失效，且僅限使用一次。',
    '',
    '若非本人操作，請忽略此信件。',
  ].join('\n');

  try {
    MailApp.sendEmail(user.email, subject, body);
  } catch (err) {
    const detail = String(err || '');
    if (/permission|authoriz|權限|授權/i.test(detail)) {
      return jsonOut({ ok: false, error: '後端尚未授權寄信權限，請主管在 Apps Script 編輯器執行一次 authorizeMail 完成授權。' });
    }
    return jsonOut({ ok: false, error: '驗證碼寄送失敗：' + detail });
  }

  // 寄信成功後才寫入驗證碼與冷卻時間，避免寄信失敗時誤鎖 45 秒
  cache.put('otp:' + user.empno.toLowerCase(), JSON.stringify(payload), OTP_TTL_SEC);
  cache.put(cooldownKey, '1', OTP_COOLDOWN_SEC);

  return jsonOut({
    ok: true,
    maskedEmail: maskEmail(user.email),
    empno: user.empno,
  });
}

function handleVerifyOtp(ss, d) {
  const user = findRosterUser(ss, d.identifier);
  if (!user) {
    return jsonOut({ ok: false, error: '找不到此員工編號或 Email。' });
  }

  const cache = CacheService.getScriptCache();
  const otpKey = 'otp:' + user.empno.toLowerCase();
  const raw = cache.get(otpKey);
  if (!raw) {
    return jsonOut({ ok: false, error: '驗證碼已過期或尚未申請，請重新取得驗證碼。' });
  }

  const entry = JSON.parse(raw);
  const inputCode = cleanStr(d.code);
  if (inputCode !== String(entry.code)) {
    entry.tries = (entry.tries || 0) + 1;
    if (entry.tries >= 5) {
      cache.remove(otpKey);
      return jsonOut({ ok: false, error: '驗證碼錯誤次數過多，請重新取得新的驗證碼。' });
    }
    cache.put(otpKey, JSON.stringify(entry), OTP_TTL_SEC);
    return jsonOut({ ok: false, error: '驗證碼不正確，請重新確認。' });
  }

  // 一次性使用，驗證成功立即刪除
  cache.remove(otpKey);

  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const session = {
    empno: entry.empno,
    name: entry.name,
    email: entry.email,
    role: entry.role,
  };
  cache.put('sess:' + token, JSON.stringify(session), SESSION_TTL_SEC);

  return jsonOut({
    ok: true,
    token: token,
    user: { empno: session.empno, name: session.name, role: session.role },
  });
}

function getSession(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess:' + cleanStr(token));
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (err) {
    return null;
  }
}

function matchPerson(row, empno, name) {
  const rEmp = cleanStr(row['員工編號']).toLowerCase();
  const targetEmp = cleanStr(empno).toLowerCase();
  if (rEmp && targetEmp) return rEmp === targetEmp;
  // 舊資料尚未有員工編號時，退回以姓名比對
  const rName = cleanStr(row['同仁姓名'] || row['姓名']);
  return Boolean(rName && name && rName === cleanStr(name));
}

function computeStatus(rec) {
  if (!rec.plan) return '未填寫';
  if (rec.feedback) return '已完成';
  if (rec.review) return '待主管回饋';
  if (rec.check) return '執行中';
  return '待主管檢核';
}

function getRowYear(row, fallbackYear) {
  const y = cleanStr(row['計畫年度']);
  if (y) return y;
  const dateStr = cleanStr(row['填寫日期'] || row['檢核日期'] || row['送出時間']);
  const m = dateStr.match(/\b(20\d{2})\b/);
  return m ? m[1] : fallbackYear;
}

function handleGetProgress(ss, d) {
  const session = getSession(d.token);
  if (!session) {
    return jsonOut({ ok: false, authError: true, error: '登入已逾時，請重新驗證。' });
  }

  const defaultYear = String(new Date().getFullYear());
  const targetYear = cleanStr(d.year) || defaultYear;
  const roster = readSheetObjects(ss, ROSTER_SHEET);
  const plans = readSheetObjects(ss, '自評與IDP');
  const checks = readSheetObjects(ss, 'IDP檢核表');
  const reviews = readSheetObjects(ss, '學習成效回饋');
  const feedbacks = readSheetObjects(ss, '主管回饋');
  const checkins = readSheetObjects(ss, CHECKIN_SHEET);

  // 收集可用年度
  const yearSet = {};
  yearSet[targetYear] = true;
  [plans, checks, reviews, feedbacks, checkins].forEach(list => {
    list.forEach(r => {
      const y = getRowYear(r, '');
      if (y) yearSet[y] = true;
    });
  });
  const years = Object.keys(yearSet).sort((a, b) => b.localeCompare(a));

  function buildPersonRecord(empno, name, email, unit, title) {
    const filterYear = r => getRowYear(r, defaultYear) === targetYear;
    const personPlans = plans.filter(r => filterYear(r) && matchPerson(r, empno, name));
    const personChecks = checks.filter(r => filterYear(r) && matchPerson(r, empno, name));
    const personReviews = reviews.filter(r => filterYear(r) && matchPerson(r, empno, name));
    const personFeedbacks = feedbacks.filter(r => filterYear(r) && matchPerson(r, empno, name));
    const personCheckins = checkins.filter(r => filterYear(r) && matchPerson(r, empno, name));

    const latestPlan = personPlans.length ? personPlans[personPlans.length - 1] : null;
    const latestCheck = personChecks.length ? personChecks[personChecks.length - 1] : null;
    const latestReview = personReviews.length ? personReviews[personReviews.length - 1] : null;
    const latestFeedback = personFeedbacks.length ? personFeedbacks[personFeedbacks.length - 1] : null;
    const latestCheckin = personCheckins.length ? personCheckins[personCheckins.length - 1] : null;

    const rec = {
      year: targetYear,
      empno: empno,
      name: (latestPlan && latestPlan['姓名']) || name,
      unit: (latestPlan && latestPlan['單位']) || unit || '',
      title: (latestPlan && latestPlan['職稱']) || title || '',
      email: email || (latestPlan && latestPlan['Email']) || '',
      plan: latestPlan,
      check: latestCheck,
      review: latestReview,
      feedback: latestFeedback,
      checkins: personCheckins.slice().reverse(), // 最新在上
      latestProgress1: latestCheckin ? Number(latestCheckin['目標1_進度'] || 0) : 0,
      latestProgress2: latestCheckin && latestCheckin['目標2_進度'] !== '' ? Number(latestCheckin['目標2_進度']) : null,
      lastUpdatedAt: (latestCheckin && latestCheckin['送出時間'])
        || (latestFeedback && latestFeedback['送出時間'])
        || (latestReview && latestReview['送出時間'])
        || (latestCheck && latestCheck['送出時間'])
        || (latestPlan && latestPlan['送出時間'])
        || '',
    };
    rec.status = computeStatus(rec);
    return rec;
  }

  // 一般同仁：嚴格隔離，後端僅回傳本人資料
  if (session.role !== 'manager') {
    const mine = buildPersonRecord(session.empno, session.name, session.email, '', '');
    return jsonOut({
      ok: true,
      role: 'staff',
      user: { empno: session.empno, name: session.name, role: session.role },
      year: targetYear,
      years: years,
      record: mine,
    });
  }

  // 主管：彙整人員名冊與已提交 IDP 的所有同仁
  const peopleMap = {};
  roster.forEach(r => {
    const empno = cleanStr(r['員工編號']);
    if (!empno) return;
    if (cleanStr(r['角色']).toLowerCase() === 'manager') return; // 主管本身不強制列在同仁名單，若有填 IDP 下面會補入
    peopleMap[empno.toLowerCase()] = {
      empno: empno,
      name: cleanStr(r['姓名']) || empno,
      email: cleanStr(r['Email']),
    };
  });
  plans.forEach(p => {
    const pEmp = cleanStr(p['員工編號']);
    const pName = cleanStr(p['姓名']);
    if (!pEmp && !pName) return;
    // 若舊資料沒有員工編號，先檢查是否已在人員名冊中以同姓名登錄，避免重複列示
    if (!pEmp && pName) {
      const existsByName = Object.keys(peopleMap).some(k => peopleMap[k].name === pName);
      if (existsByName) return;
    }
    const key = (pEmp || pName).toLowerCase();
    if (!peopleMap[key]) {
      peopleMap[key] = {
        empno: pEmp,
        name: pName || pEmp,
        email: cleanStr(p['Email']) || '',
      };
    }
  });

  const records = Object.keys(peopleMap).map(k => {
    const p = peopleMap[k];
    return buildPersonRecord(p.empno, p.name, p.email, '', '');
  });

  // 排序：待主管檢核、待主管回饋優先，其次執行中、未填寫、已完成
  const order = { '待主管檢核': 1, '待主管回饋': 2, '執行中': 3, '未填寫': 4, '已完成': 5 };
  records.sort((a, b) => (order[a.status] || 9) - (order[b.status] || 9) || a.empno.localeCompare(b.empno));

  return jsonOut({
    ok: true,
    role: 'manager',
    user: { empno: session.empno, name: session.name, role: session.role },
    year: targetYear,
    years: years,
    records: records,
  });
}

function handleAddCheckin(ss, d) {
  const session = getSession(d.token);
  if (!session) {
    return jsonOut({ ok: false, authError: true, error: '登入已逾時，請重新驗證。' });
  }

  const year = cleanStr(d.year) || String(new Date().getFullYear());
  const p1 = Math.max(0, Math.min(100, Number(d.progress1 || 0)));
  const p2 = d.progress2 === '' || d.progress2 == null ? '' : Math.max(0, Math.min(100, Number(d.progress2)));
  const note = cleanStr(d.note);
  if (!note) {
    return jsonOut({ ok: false, error: '請填寫本次執行紀錄或卡點說明。' });
  }

  const sh = ensureSheet(ss, CHECKIN_SHEET, ['送出時間', '計畫年度', '員工編號', '姓名', '目標1_進度', '目標2_進度', '執行紀錄與卡點']);
  sh.appendRow([
    new Date(),
    safeCell(year),
    safeCell(session.empno),
    safeCell(session.name),
    p1,
    p2,
    safeCell(note),
  ]);

  return jsonOut({ ok: true });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.openById(SS_ID);

    // 進度表驗證與查詢 API
    if (d._action) {
      if (d._action === 'request_otp') return handleRequestOtp(ss, d);
      if (d._action === 'verify_otp') return handleVerifyOtp(ss, d);
      if (d._action === 'get_progress') return handleGetProgress(ss, d);
      if (d._action === 'add_checkin') return handleAddCheckin(ss, d);
      return jsonOut({ ok: false, error: '未知的操作類型' });
    }

    // 表單送出流程
    const name = d._sheet;
    if (!SHEETS.includes(name)) return jsonOut({ ok: false, error: 'bad sheet' });
    delete d._sheet;
    if (!d['計畫年度']) d['計畫年度'] = String(new Date().getFullYear());

    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(['送出時間', ...Object.keys(d)]);
    let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    // 之後表單加了新欄位，就補在表頭最後
    const extra = Object.keys(d).filter(k => !head.includes(k));
    if (extra.length) {
      sh.getRange(1, head.length + 1, 1, extra.length).setValues([extra]);
      head = head.concat(extra);
    }
    // 前面加單引號，避免有人輸入 = 開頭被當成公式
    sh.appendRow(head.map(h => h === '送出時間' ? new Date() : safeCell(d[h])));

    // 同仁送出「自評與IDP」時，自動寫入或補齊「人員名冊」
    if (name === '自評與IDP' && d['員工編號']) {
      upsertRoster(ss, d['員工編號'], d['姓名'], d['Email']);
    }

    // 收件 Email 通知（失敗不影響主流程）
    try {
      const to = getOwnerEmail();
      if (to) {
        const who = d['同仁姓名'] || d['姓名'] || '未填姓名';
        const year = d['計畫年度'] || '';
        const subject = `[IDP 收件通知] ${who} 已送出「${name}」（${year}）`;
        const lines = [
          `表單類型：${name}`,
          `計畫年度：${year}`,
          `對象姓名：${who}`,
          d['員工編號'] ? `員工編號：${d['員工編號']}` : '',
          d['主管姓名'] ? `主管姓名：${d['主管姓名']}` : '',
          d['目標1_職能'] ? `目標 1：${d['目標1_職能']} ${d['目標1_級別'] || ''} 級` : '',
          d['目標2_職能'] ? `目標 2：${d['目標2_職能']} ${d['目標2_級別'] || ''} 級` : '',
          '',
          `管理總覽試算表：https://docs.google.com/spreadsheets/d/${SS_ID}/edit`,
        ].filter(Boolean);
        MailApp.sendEmail(to, subject, lines.join('\n'));
      }
    } catch (mailErr) {
      console.error('Notify email failed:', mailErr);
    }

    return jsonOut({ ok: true });
  } catch (err) {
    return jsonOut({ ok: false, error: '系統處理發生錯誤：' + String(err) });
  } finally {
    lock.releaseLock();
  }
}
