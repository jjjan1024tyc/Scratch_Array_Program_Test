/**
 * Scratch 清單旋律拼圖 — 成績上傳（Google Apps Script）
 *
 * 使用方式：
 * 1. 新增一份 Google 試算表，選「擴充功能 → Apps Script」。
 * 2. 把這個檔案的內容貼到 Code.gs。
 * 3. 按「檔案」旁的「＋ → HTML」，命名為「index」（不用加 .html），
 *    刪掉預設內容，貼上網頁檔（index.html，即「Scratch清單旋律拼圖.html」）的全部內容，然後儲存。
 * 4.「部署 → 新增部署作業 → 網頁應用程式」
 *    執行身分：我
 *    存取權：「（學校網域）中的所有人」
 * 5. 第一次部署要授權。完成後把網址給學生，學生用學校帳號開啟。
 *
 * 之後如果修改程式：「部署 → 管理部署作業 → 編輯 → 版本：新版本 → 部署」，網址不會變。
 * 學生過關時才會上傳，答錯時不會；還沒過關的錯誤次數暫存在學生的瀏覽器。
 * 要讓某位學生重考：先請學生關閉網頁，再刪除「成績」工作表中該生那一列。
 */

const SHEET_NAME = '成績';
const LEVEL_NAMES = ['播放旋律1', '播放旋律2', '全班唱名', '坦克大戰', '憤怒鳥'];

// 計分規則，要和網頁裡的 POINTS、PENALTY、MIN_POINTS 相同
const POINTS = 20;
const PENALTY = 2;
const MIN_POINTS = 10;

const N = LEVEL_NAMES.length;
const HEADER = ['上傳時間', '帳號', '完成關數', '總分']
  .concat(LEVEL_NAMES.map(function (name, i) { return '第' + (i + 1) + '關 ' + name; }))
  .concat(LEVEL_NAMES.map(function (_, i) { return '第' + (i + 1) + '關 錯誤次數'; }));
const SCORE_COL = 4;          // 各關得分從第幾欄開始（從 0 算）
const WRONG_COL = 4 + N;      // 錯誤次數從第幾欄開始（從 0 算）

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Scratch清單程式闖關')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 讀取學生的帳號和之前的進度（同網域的使用者才取得到帳號） */
function getProgress() {
  const email = Session.getActiveUser().getEmail();
  if (!email) return { email: '', levels: emptyLevels_() };
  const found = findRow_(getSheet_(false), email);
  return { email: email, levels: found ? found.levels : emptyLevels_() };
}

/**
 * 儲存進度。每位學生一列，以帳號辨識。
 * levels = [{ wrong: 錯誤次數, solved: 是否過關 }, …]
 * 已過關的關卡分數固定，錯誤次數只會增加不會減少，分數由這裡計算。
 */
function saveProgress(levels) {
  const email = Session.getActiveUser().getEmail();   // 帳號以伺服器取得的為準
  if (!email) throw new Error('未取得學校帳號');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_(true);
    const found = findRow_(sheet, email);
    const old = found ? found.levels : emptyLevels_();
    const merged = old.map(function (o, i) {
      if (o.solved) return o;
      const v = (Array.isArray(levels) && levels[i]) || {};
      const wrong = Math.max(0, Math.floor(Number(v.wrong)) || 0);
      return { wrong: Math.max(o.wrong, wrong), solved: v.solved === true };
    });

    const scores = merged.map(function (v) {
      return v.solved ? Math.max(MIN_POINTS, POINTS - PENALTY * v.wrong) : '';
    });
    const total = scores.reduce(function (a, v) { return a + (Number(v) || 0); }, 0);
    const solved = merged.filter(function (v) { return v.solved; }).length;
    const row = [new Date(), email, solved, total]
      .concat(scores)
      .concat(merged.map(function (v) { return v.wrong; }));

    if (found) sheet.getRange(found.rowNum, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
    SpreadsheetApp.flush();                            // 確定寫入後才解除鎖定
    return { email: email, levels: merged };
  } finally {
    lock.releaseLock();
  }
}

function emptyLevels_() {
  return LEVEL_NAMES.map(function () { return { wrong: 0, solved: false }; });
}

/** 取得「成績」工作表；create 為 true 時，沒有就建立並寫入標題列 */
function getSheet_(create) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    if (!create) return null;
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    if (!create) return null;
    sheet.appendRow(HEADER);
    sheet.setFrozenRows(1);
    return sheet;
  }
  // 避免寫進其他教材的成績表
  const header = sheet.getRange(1, 1, 1, HEADER.length).getValues()[0];
  if (header.join('|') !== HEADER.join('|')) {
    throw new Error('「' + SHEET_NAME + '」工作表的標題列不符，請老師改用新的試算表');
  }
  return sheet;
}

/** 找出學生那一列，回傳列號和各關進度；沒有就回傳 null */
function findRow_(sheet, email) {
  const last = sheet ? sheet.getLastRow() : 0;
  if (last < 2) return null;
  const rows = sheet.getRange(2, 1, last - 1, HEADER.length).getValues();
  for (let r = 0; r < rows.length; r++) {
    if (rows[r][1] !== email) continue;
    return {
      rowNum: r + 2,
      levels: LEVEL_NAMES.map(function (_, i) {
        return { wrong: Number(rows[r][WRONG_COL + i]) || 0, solved: rows[r][SCORE_COL + i] !== '' };
      })
    };
  }
  return null;
}
