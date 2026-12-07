/**
 * EBC AI 影像製作點數消耗紀錄與查詢系統 - Google Apps Script 後端
 * 支援帳號登入驗證（帳號管理分頁）、權限控管、下拉選單設定與試算表讀寫
 */

const CONFIG_SHEET_NAME = '選項設定';
const USERS_SHEET_NAME = '帳號管理';
const SESSION_TTL_SEC = 21600; // 6 小時

const DEFAULT_OPTIONS = {
  '需求單位': ['新聞台', '財經台', '幼幼台', '戲劇台', '超視', '綜合台', '創新內容處', '其他'],
  '使用帳號': ['ebcppr_01', 'ebcppr_02', 'ebcppr_03'],
  '使用平台': ['Higgsfield AI', 'Runway', 'Kling', 'Midjourney', 'Sora', 'Veo', 'Luma', '其他（請於備註說明）'],
  '使用模型': [
    'Seedance 2.5',
    'Seedance 2.5 Flash',
    'Higgsfield Genjutsu',
    'Higgsfield Isekai',
    'MAGI-2',
    'Higgsfield Soul 2.0',
    'Higgsfield Soul Cinema',
    'Nano Banana 2.1',
    'GPT Image 2.6 Sunburst',
    'Seedream 5.5',
    'Kling 2.0',
    'Runway Gen-3 / Gen-4',
    'Midjourney',
    'Sora',
    'Veo 2 / 3',
    'Luma',
    '其他（請於備註說明）'
  ],
  '用途分類': ['正式製作（節目/新聞/Promo）', '客戶商案', '內部測試/試錯', '教育訓練'],
  '生成類型': ['文生影', '圖生影', '文生圖', '圖生圖', '配音/音效', '畫質修復/放大', '其他']
};

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'getData') {
    const token = e.parameter.token || '';
    const sessionUser = verifySession_(token);
    if (!sessionUser) {
      return jsonResponse_({ ok: false, authError: true, error: '登入已過期或尚未登入' });
    }
    return jsonResponse_({ ok: true, data: getDashboardData(), user: sessionUser });
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('EBC AI Studio | 點數消耗紀錄與使用一覽')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action || '';

    if (action === 'login') {
      return jsonResponse_(loginUser(body.username, body.password));
    }
    if (action === 'logout') {
      if (body.token) CacheService.getScriptCache().remove('sess_' + body.token);
      return jsonResponse_({ ok: true });
    }

    const sessionUser = verifySession_(body.token);
    if (!sessionUser) {
      return jsonResponse_({ ok: false, authError: true, error: '登入已過期或無效，請重新登入' });
    }

    if (action === 'submitRecord') {
      return jsonResponse_({ ok: true, data: submitRecord(body.payload, sessionUser) });
    }
    if (action === 'saveDropdownCategory') {
      if (sessionUser.role !== 'admin') {
        return jsonResponse_({ ok: false, error: '僅管理員可修改下拉清單' });
      }
      return jsonResponse_({ ok: true, options: saveDropdownCategory(body.category, body.items) });
    }
    if (action === 'getUsers') {
      if (sessionUser.role !== 'admin') {
        return jsonResponse_({ ok: false, error: '僅管理員可查看帳號清單' });
      }
      return jsonResponse_({ ok: true, users: getUsersList_() });
    }
    if (action === 'saveUser') {
      if (sessionUser.role !== 'admin') {
        return jsonResponse_({ ok: false, error: '僅管理員可管理帳號' });
      }
      return jsonResponse_({ ok: true, users: upsertUser_(body.user) });
    }
    if (action === 'deleteUser') {
      if (sessionUser.role !== 'admin') {
        return jsonResponse_({ ok: false, error: '僅管理員可刪除帳號' });
      }
      return jsonResponse_({ ok: true, users: deleteUser_(body.username, sessionUser.username) });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== 帳號與 Session 管理 =====

function getOrInitUsersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.getRange(1, 1, 1, 6).setValues([['帳號', '密碼', '姓名', '預設單位', '角色(admin/user)', '狀態(啟用/停用)']]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#18181b').setFontColor('#d2ff00');
    // 預設管理員帳號（請登入後儘速修改密碼）
    sheet.getRange(2, 1, 1, 6).setValues([['admin', 'ebc2026', '系統管理員', '創新內容處', 'admin', '啟用']]);
  }
  return sheet;
}

function loginUser(username, password) {
  const u = String(username || '').trim();
  const p = String(password || '').trim();
  if (!u || !p) return { ok: false, error: '請輸入帳號與密碼' };

  const sheet = getOrInitUsersSheet_();
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    const rowU = String(data[r][0] || '').trim();
    const rowP = String(data[r][1] || '').trim();
    const rowName = String(data[r][2] || '').trim();
    const rowUnit = String(data[r][3] || '').trim();
    const rowRole = String(data[r][4] || 'user').trim().toLowerCase();
    const rowStatus = String(data[r][5] || '啟用').trim();

    if (rowU === u && rowP === p) {
      if (rowStatus !== '啟用') {
        return { ok: false, error: '此帳號已停用，請聯繫管理員' };
      }
      const token = Utilities.getUuid().replace(/-/g, '');
      const userObj = {
        username: rowU,
        name: rowName || rowU,
        unit: rowUnit,
        role: rowRole === 'admin' ? 'admin' : 'user'
      };
      CacheService.getScriptCache().put('sess_' + token, JSON.stringify(userObj), SESSION_TTL_SEC);
      return { ok: true, token: token, user: userObj };
    }
  }
  return { ok: false, error: '帳號或密碼錯誤' };
}

function verifySession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess_' + token);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function getUsersList_() {
  const sheet = getOrInitUsersSheet_();
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let r = 1; r < data.length; r++) {
    const u = String(data[r][0] || '').trim();
    if (!u) continue;
    list.push({
      username: u,
      password: String(data[r][1] || '').trim(),
      name: String(data[r][2] || '').trim(),
      unit: String(data[r][3] || '').trim(),
      role: String(data[r][4] || 'user').trim().toLowerCase() === 'admin' ? 'admin' : 'user',
      status: String(data[r][5] || '啟用').trim()
    });
  }
  return list;
}

function upsertUser_(userObj) {
  const sheet = getOrInitUsersSheet_();
  const u = String(userObj.username || '').trim();
  const p = String(userObj.password || '').trim();
  if (!u || !p) throw new Error('帳號與密碼不可為空');

  const rowValues = [
    u,
    p,
    String(userObj.name || u).trim(),
    String(userObj.unit || '').trim(),
    userObj.role === 'admin' ? 'admin' : 'user',
    userObj.status === '停用' ? '停用' : '啟用'
  ];

  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0] || '').trim() === u) {
      sheet.getRange(r + 1, 1, 1, 6).setValues([rowValues]);
      return getUsersList_();
    }
  }
  sheet.appendRow(rowValues);
  return getUsersList_();
}

function deleteUser_(username, currentAdmin) {
  const u = String(username || '').trim();
  if (u === currentAdmin) throw new Error('無法刪除目前登入中的管理員帳號');
  const sheet = getOrInitUsersSheet_();
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0] || '').trim() === u) {
      sheet.deleteRow(r + 1);
      break;
    }
  }
  return getUsersList_();
}

// ===== GAS HtmlService 直接呼叫包裝（含 Token 驗證） =====

function gasLogin(username, password) {
  return loginUser(username, password);
}

function gasGetDashboard(token) {
  const user = verifySession_(token);
  if (!user) return { ok: false, authError: true, error: '請先登入系統' };
  return { ok: true, data: getDashboardData(), user: user };
}

function gasSubmitRecord(token, payload) {
  const user = verifySession_(token);
  if (!user) return { ok: false, authError: true, error: '請先登入系統' };
  return { ok: true, data: submitRecord(payload, user) };
}

function gasSaveDropdown(token, category, items) {
  const user = verifySession_(token);
  if (!user) return { ok: false, authError: true, error: '請先登入系統' };
  if (user.role !== 'admin') return { ok: false, error: '僅管理員可修改下拉清單' };
  return { ok: true, options: saveDropdownCategory(category, items) };
}

function gasGetUsers(token) {
  const user = verifySession_(token);
  if (!user || user.role !== 'admin') return { ok: false, error: '無管理員權限' };
  return { ok: true, users: getUsersList_() };
}

function gasSaveUser(token, userObj) {
  const user = verifySession_(token);
  if (!user || user.role !== 'admin') return { ok: false, error: '無管理員權限' };
  return { ok: true, users: upsertUser_(userObj) };
}

function gasDeleteUser(token, username) {
  const user = verifySession_(token);
  if (!user || user.role !== 'admin') return { ok: false, error: '無管理員權限' };
  return { ok: true, users: deleteUser_(username, user.username) };
}

// ===== 試算表資料讀寫 =====

function getResponsesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const name = sheets[i].getName();
    if (name !== CONFIG_SHEET_NAME && name !== USERS_SHEET_NAME) {
      return sheets[i];
    }
  }
  return sheets[0];
}

function getOrInitOptionsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    const categories = Object.keys(DEFAULT_OPTIONS);
    sheet.getRange(1, 1, 1, categories.length).setValues([categories]);
    const maxLen = Math.max(...categories.map(c => DEFAULT_OPTIONS[c].length));
    const grid = [];
    for (let r = 0; r < maxLen; r++) {
      grid.push(categories.map(c => DEFAULT_OPTIONS[c][r] || ''));
    }
    if (grid.length > 0) {
      sheet.getRange(2, 1, grid.length, categories.length).setValues(grid);
    }
    sheet.getRange(1, 1, 1, categories.length).setFontWeight('bold').setBackground('#18181b').setFontColor('#d2ff00');
  }
  return sheet;
}

function getDropdownOptions_() {
  const sheet = getOrInitOptionsSheet_();
  const data = sheet.getDataRange().getValues();
  if (data.length === 0) return DEFAULT_OPTIONS;

  const headers = data[0];
  const result = {};
  for (let c = 0; c < headers.length; c++) {
    const key = String(headers[c]).trim();
    if (!key) continue;
    const list = [];
    for (let r = 1; r < data.length; r++) {
      const val = String(data[r][c] || '').trim();
      if (val) list.push(val);
    }
    result[key] = list.length > 0 ? list : (DEFAULT_OPTIONS[key] || []);
  }
  return result;
}

function getDashboardData() {
  const sheet = getResponsesSheet_();
  const lastRow = sheet.getLastRow();
  const options = getDropdownOptions_();

  const records = [];
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 13)).getValues();
    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rawDate = row[1] || row[0];
      if (!rawDate && !row[4]) continue;

      let dateStr = '';
      let monthStr = '';
      if (rawDate instanceof Date && !isNaN(rawDate)) {
        dateStr = Utilities.formatDate(rawDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        monthStr = dateStr.slice(0, 7);
      } else {
        const s = String(rawDate || '').trim();
        dateStr = s.slice(0, 10);
        monthStr = dateStr.length >= 7 ? dateStr.slice(0, 7).replace(/\//g, '-') : '';
      }

      records.push({
        rowIndex: i + 2,
        timestamp: row[0] instanceof Date ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(row[0] || ''),
        date: dateStr,
        month: monthStr,
        user: String(row[2] || '').trim(),
        unit: String(row[3] || '').trim(),
        project: String(row[4] || '').trim(),
        account: String(row[5] || '').trim(),
        platform: String(row[6] || '').trim(),
        model: String(row[7] || '').trim(),
        purpose: String(row[8] || '').trim(),
        genType: String(row[9] || '').trim(),
        credits: Number(row[10]) || 0,
        outputCount: String(row[11] || '').trim(),
        note: String(row[12] || '').trim()
      });
    }
  }

  records.sort((a, b) => (b.date + b.timestamp).localeCompare(a.date + a.timestamp));

  return {
    records: records,
    options: options
  };
}

function submitRecord(payload, sessionUser) {
  const sheet = getResponsesSheet_();
  const now = new Date();
  const dateObj = payload.date ? new Date(payload.date + 'T00:00:00') : now;
  const filler = String(payload.user || (sessionUser && sessionUser.name) || '').trim();

  sheet.appendRow([
    now,
    dateObj,
    filler,
    String(payload.unit || '').trim(),
    String(payload.project || '').trim(),
    String(payload.account || '').trim(),
    String(payload.platform || '').trim(),
    String(payload.model || '').trim(),
    String(payload.purpose || '').trim(),
    String(payload.genType || '').trim(),
    Number(payload.credits) || 0,
    String(payload.outputCount || '').trim(),
    String(payload.note || '').trim()
  ]);

  return getDashboardData();
}

function saveDropdownCategory(category, items) {
  const sheet = getOrInitOptionsSheet_();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let colIdx = -1;
  for (let c = 0; c < headers.length; c++) {
    if (String(headers[c]).trim() === category) {
      colIdx = c + 1;
      break;
    }
  }
  if (colIdx === -1) {
    colIdx = headers.length + 1;
    sheet.getRange(1, colIdx).setValue(category);
  }

  const maxRows = Math.max(sheet.getLastRow(), items.length + 1);
  if (maxRows > 1) {
    sheet.getRange(2, colIdx, maxRows - 1, 1).clearContent();
  }
  const cleanItems = items.map(x => String(x).trim()).filter(Boolean);
  if (cleanItems.length > 0) {
    sheet.getRange(2, colIdx, cleanItems.length, 1).setValues(cleanItems.map(x => [x]));
  }
  return getDropdownOptions_();
}
