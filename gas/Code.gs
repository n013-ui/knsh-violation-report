/**
 * 康軒模擬測驗 — 違規記點扣分申請收件
 * 115學年度桃連區免試入學模擬測驗（第1-4冊）
 *
 * ・網頁表單（HTML）放在 GitHub Pages：docs/index.html
 * ・這支 GAS 只當收件後端：
 *     doGet()  回傳表單標題設定
 *     doPost() 收件 → 檔案存雲端硬碟、一筆資料寫入「違規申請」
 * ・實際內容以上傳的申請檔案為主。
 *
 * 第一次使用：在 Apps Script 編輯器執行 setup()，授權後再「部署 > 網頁應用程式」
 * （執行身分：我；存取權：所有人），把部署網址填到 docs/index.html 的 API 常數。
 */

const CONFIG = {
  TITLE: '115學年度桃連區免試入學模擬測驗（第1-4冊）',
  SUBTITLE: '違規記點扣分申請・檔案上傳',
  EXAM_DATE: '2026年12月17、18日',
  FOLDER_NAME: '康軒違規申請_上傳檔案',
  MAX_FILE_MB: 10,
  SHEET_RECORDS: '違規申請',
  HEADERS: ['送出時間', '學校代碼', '學校名稱', '承辦人姓名', '承辦人職稱', '聯絡電話', '分機',
            '備註', '檔案類型', '檔案數', '檔案連結'],
};

// ===== API =====
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const { TITLE, SUBTITLE, EXAM_DATE, MAX_FILE_MB } = CONFIG;
  return json_({ ok: true, config: { TITLE, SUBTITLE, EXAM_DATE, MAX_FILE_MB } });
}

/** POST（Content-Type: text/plain，內容為 JSON） */
function doPost(e) {
  try {
    return json_(submitReport(JSON.parse(e.postData.contents)));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// ===== 初始化 =====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  getRecordSheet_(ss);
  getFolder_();
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  Logger.log('完成。試算表：' + ss.getUrl());
}

function getRecordSheet_(ss) {
  const H = CONFIG.HEADERS;
  let sh = ss.getSheetByName(CONFIG.SHEET_RECORDS);
  if (!sh) sh = ss.insertSheet(CONFIG.SHEET_RECORDS, 0);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, H.length).setValues([H])
      .setFontWeight('bold').setBackground('#7a2e2e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    [150, 80, 180, 100, 90, 120, 60, 240, 100, 60, 360].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  return sh;
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 被刪除則重建 */ }
  }
  const folder = DriveApp.createFolder(CONFIG.FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

// ===== 收件 =====
const KIND_ = { pdf: 'PDF', doc: 'Word', docx: 'Word', odt: 'ODT', jpg: '圖片', jpeg: '圖片', png: '圖片', heic: '圖片' };

/**
 * @param {Object} data {code, school, name, title, phone, ext, note, files:[{name, type, base64}]}
 */
function submitReport(data) {
  const s = v => String(v == null ? '' : v).trim();
  if (!data) throw new Error('沒有收到資料');
  const required = { code: '學校代碼', school: '學校名稱', name: '承辦人姓名', title: '承辦人職稱', phone: '聯絡電話' };
  Object.keys(required).forEach(k => { if (!s(data[k])) throw new Error('請填寫' + required[k]); });
  const files = data.files || [];
  if (!files.length) throw new Error('請上傳違規記點扣分申請檔案');

  const folder = getFolder_();
  const now = new Date();
  const stamp = Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMMddHHmmss');
  const safe = v => s(v).replace(/[\\/:*?"<>|]/g, '_');
  const kinds = [];
  const links = files.map((f, i) => {
    const bytes = Utilities.base64Decode(f.base64);
    if (bytes.length > CONFIG.MAX_FILE_MB * 1024 * 1024) {
      throw new Error(`檔案「${f.name}」超過 ${CONFIG.MAX_FILE_MB} MB`);
    }
    // 檔名：學校代碼_學校名稱_西元年月日時分秒.副檔名（多個檔案時加 _1、_2…）
    const m = String(f.name || '').match(/\.([A-Za-z0-9]{1,5})$/);
    const ext = m ? m[1].toLowerCase() : (f.type === 'application/pdf' ? 'pdf' : 'jpg');
    const kind = KIND_[ext] || ext.toUpperCase();
    if (kinds.indexOf(kind) < 0) kinds.push(kind);
    const seq = files.length > 1 ? `_${i + 1}` : '';
    const fname = `${safe(data.code)}_${safe(data.school)}_${stamp}${seq}.${ext}`;
    return folder.createFile(Utilities.newBlob(bytes, f.type || 'application/octet-stream', fname)).getUrl();
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getRecordSheet_(SpreadsheetApp.getActiveSpreadsheet());
    sh.appendRow([
      now, "'" + s(data.code), s(data.school), s(data.name), s(data.title),
      "'" + s(data.phone), "'" + s(data.ext), s(data.note),
      kinds.join('、'), links.length, links.join('\n'),
    ]);
  } finally {
    lock.releaseLock();
  }
  // 回傳收件證明（伺服器時間，台北時區）
  const t = n => Utilities.formatDate(now, 'Asia/Taipei', n);
  return {
    ok: true, files: links.length, kinds: kinds.join('、'),
    code: s(data.code), school: s(data.school), title: s(data.title),
    time: `${t('yyyy')}年${+t('M')}月${+t('d')}日 ${t('HH:mm')}`,
  };
}
