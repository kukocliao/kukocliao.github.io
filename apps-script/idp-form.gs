// 獨立的 Apps Script 專案，部署成網頁應用程式。收件試算表：「共通職能 IDP 收件」
const SS_ID = '1sPLSUs5Us4_uiR3uAidiYk5pkdXNmjifhE-EDUftY7I';
// 每種表單寫進自己的工作表（自評與IDP／IDP檢核表／學習成效回饋／主管回饋），第一次送出時自動建表頭。
const SHEETS = ['自評與IDP', 'IDP檢核表', '學習成效回饋', '主管回饋'];
// 收件通知信箱：留空則自動寄給試算表／腳本擁有者
const NOTIFY_EMAIL = '';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // 全域鎖，幾百人同時送才需要更細
  try {
    const d = JSON.parse(e.postData.contents);
    const name = d._sheet;
    if (!SHEETS.includes(name)) return ContentService.createTextOutput('bad sheet');
    delete d._sheet;
    if (!d['計畫年度']) d['計畫年度'] = String(new Date().getFullYear());

    const ss = SpreadsheetApp.openById(SS_ID);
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
    sh.appendRow(head.map(h => h === '送出時間' ? new Date() : (d[h] == null ? '' : "'" + String(d[h]))));

    // 收件 Email 通知（失敗不影響主流程）
    try {
      const to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
      if (to) {
        const who = d['同仁姓名'] || d['姓名'] || '未填姓名';
        const year = d['計畫年度'] || '';
        const subject = `[IDP 收件通知] ${who} 已送出「${name}」（${year}）`;
        const lines = [
          `表單類型：${name}`,
          `計畫年度：${year}`,
          `對象姓名：${who}`,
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

    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
