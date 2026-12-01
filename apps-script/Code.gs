/**
 * 讀報九宮格｜作答收件程式（Google Apps Script）
 *
 * 使用方式：
 * 1. 建立一份新的 Google 試算表 → 選單「擴充功能」→「Apps Script」
 * 2. 刪掉原本的程式碼，把這整份貼上 → 按「儲存」
 * 3. 右上角「部署」→「新增部署作業」→ 齒輪選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：任何人
 * 4. 按「部署」→ 授權 → 複製「網頁應用程式網址」（.../exec）
 *
 * 試算表會自動產生兩個工作表：
 * - 「總表」：一位學生一列，九格內容並排，方便批閱
 * - 「作答紀錄」：每次儲存都記一筆（含修改歷程）
 * - 「錄音」：聲歷其境的朗讀錄音（一人一列，重錄會換成新的）
 * - 「留言」：知音相惜的同學稱讚（不當留言可以直接刪掉那一列）
 * - 「雲端進度」：每位學生做到哪裡（下次上課可接續；刪掉那一列＝讓他從頭開始）
 * 手寫圖片會存到你雲端硬碟的「讀報九宮格_手寫圖片」資料夾；
 * 朗讀錄音存在「讀報九宮格_朗讀錄音」資料夾（不公開，學生透過網頁播放）。
 *
 * ※ 改過這份程式後：部署 → 管理部署作業 → 鉛筆（編輯）→ 版本選「新版本」→ 部署。網址不會變。
 */

const FOLDER_NAME = '讀報九宮格_手寫圖片';
const AUDIO_FOLDER = '讀報九宮格_朗讀錄音';
const TASK_TITLES = ['標題製造機', '關鍵字 Tag', '知音相惜', '影像支援', '聲歷其境',
                     '記者 OS', '靈魂拷問', '畫重點', '生活連線'];

function doGet() {
  return ContentService.createTextOutput('讀報九宮格收件中 ✓');
}

function doPost(e) {
  let d0 = {};
  try { d0 = JSON.parse(e.postData.contents); } catch (_) {}
  if (d0.action) return handleAction_(d0);
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cls = String(d.cls || '').trim();
    const seat = String(d.seat || '').trim();
    const name = String(d.name || '').trim();
    const taskId = Number(d.taskId) || 0;

    let content = String(d.content || '');
    let imageUrl = '';
    if (d.image) {
      imageUrl = saveImage_(d, cls, seat, name);
      content = imageUrl;
    }

    // 作答紀錄
    const log = getSheet_(ss, '作答紀錄', ['收到時間', '班級', '座號', '姓名', '格子', '任務', '內容']);
    log.appendRow([new Date(), cls, "'" + seat, name, taskId || '—', d.title || '', content]);

    // 總表
    const head = ['班級', '座號', '姓名', '完成格數', '已繳交 Padlet', '最後更新']
      .concat(TASK_TITLES.map((t, i) => (i + 1) + ' ' + t));
    const sum = getSheet_(ss, '總表', head);
    const row = findOrCreateRow_(sum, cls, seat, name);

    if (taskId >= 1 && taskId <= 9) {
      const cell = sum.getRange(row, 6 + taskId);
      const audio = taskId === 5 ? findAudio_(ss, cls, seat) : null;
      if (imageUrl) cell.setFormula('=HYPERLINK("' + imageUrl + '","看手寫圖")');
      else if (audio) cell.setFormula(audioLinkFormula_(audio));
      else cell.setValue(safe_(content));
      cell.setWrap(true);
    }
    if (taskId === 0) sum.getRange(row, 5).setValue('✓ ' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'MM/dd HH:mm'));

    const vals = sum.getRange(row, 7, 1, 9).getValues()[0];
    sum.getRange(row, 4).setValue(vals.filter(v => v !== '' && v !== null).length);
    sum.getRange(row, 3).setValue(name);
    sum.getRange(row, 6).setValue(new Date());

    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

function getSheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#f8f4ea');
    if (name === '總表') {
      sh.setColumnWidths(7, 9, 180);
      sh.getRange('B:B').setNumberFormat('@');
    }
  }
  return sh;
}

function findOrCreateRow_(sh, cls, seat, name) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 2).getDisplayValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === cls && String(keys[i][1]) === seat) return i + 2;
    }
  }
  sh.appendRow([cls, "'" + seat, name]);
  return sh.getLastRow();
}

function saveImage_(d, cls, seat, name) {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  const ext = d.mime === 'image/png' ? 'png' : 'jpg';
  const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd-HHmmss');
  const fname = cls + '-' + seat + '_' + name + '_' + d.title + '_' + stamp + '.' + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(d.image), d.mime || 'image/jpeg', fname);
  return folder.createFile(blob).getUrl();
}

/* =========================================================
   聲音展示牆：錄音上傳、列出、播放、同學留言
   ========================================================= */
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function safe_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function clip_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function fmtSecs_(s) { s = Math.round(Number(s) || 0); return Math.floor(s / 60) + ':' + ('0' + (s % 60)).slice(-2); }

function handleAction_(d) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    switch (d.action) {
      case 'audio':    return json_(saveAudio_(ss, d));
      case 'wall':     return json_(wall_(ss, clip_(d.cls, 4)));
      case 'audioGet': return json_(audioGet_(ss, clip_(d.id, 80)));
      case 'comment':  return json_(comment_(ss, d));
      case 'draftSave': return json_(draftSave_(ss, d));
      case 'draftLoad': return json_(draftLoad_(ss, d));
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function audioSheet_(ss) { return getSheet_(ss, '錄音', ['上傳時間', '班級', '座號', '姓名', '長度', '秒數', '檔案ID', '連結']); }
function commentSheet_(ss) { return getSheet_(ss, '留言', ['時間', '班級', '給 座號', '給 姓名', '留言者 座號', '留言者 姓名', '內容']); }

function readAudios_(ss) {
  const sh = audioSheet_(ss), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 8).getDisplayValues().map((r, i) => ({
    row: i + 2, time: r[0], cls: r[1], seat: r[2], name: r[3], secs: Number(r[5]) || 0, id: r[6], url: r[7]
  }));
}
function findAudio_(ss, cls, seat) {
  return readAudios_(ss).filter(a => a.cls === cls && a.seat === seat)[0] || null;
}
function audioLinkFormula_(a) {
  return '=HYPERLINK("' + a.url + '","▶ 聽錄音（' + fmtSecs_(a.secs) + '）")';
}

function saveAudio_(ss, d) {
  const cls = clip_(d.cls, 4), seat = clip_(d.seat, 2), name = clip_(d.name, 10);
  if (!/^\d{3,4}$/.test(cls) || !/^\d{1,2}$/.test(seat) || !name) return { ok: false, error: 'bad identity' };
  if (!d.audio) return { ok: false, error: 'no audio' };
  const mime = /^audio\/[\w.+-]+$/.test(d.mime || '') ? d.mime : 'audio/mp4';
  const ext = /mp4|aac|m4a/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'webm';
  const secs = Math.max(0, Math.min(600, Number(d.secs) || 0));

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const it = DriveApp.getFoldersByName(AUDIO_FOLDER);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(AUDIO_FOLDER);
    const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd-HHmmss');
    const blob = Utilities.newBlob(Utilities.base64Decode(d.audio), mime, cls + '-' + seat + '_' + name + '_讀報錄音_' + stamp + '.' + ext);
    const file = folder.createFile(blob);

    const sh = audioSheet_(ss);
    const old = findAudio_(ss, cls, seat);
    const row = [new Date(), cls, "'" + seat, safe_(name), fmtSecs_(secs), secs, file.getId(), file.getUrl()];
    if (old) {
      try { DriveApp.getFileById(old.id).setTrashed(true); } catch (_) {}
      sh.getRange(old.row, 1, 1, 8).setValues([row]);
    } else sh.appendRow(row);

    // 總表「5 聲歷其境」放可點的連結
    const head = ['班級', '座號', '姓名', '完成格數', '已繳交 Padlet', '最後更新']
      .concat(TASK_TITLES.map((t, i) => (i + 1) + ' ' + t));
    const sum = getSheet_(ss, '總表', head);
    const r = findOrCreateRow_(sum, cls, seat, name);
    sum.getRange(r, 6 + 5).setFormula(audioLinkFormula_({ url: file.getUrl(), secs: secs }));
    const vals = sum.getRange(r, 7, 1, 9).getValues()[0];
    sum.getRange(r, 4).setValue(vals.filter(v => v !== '' && v !== null).length);
    sum.getRange(r, 6).setValue(new Date());
    return { ok: true, id: file.getId() };
  } finally {
    lock.releaseLock();
  }
}

function wall_(ss, cls) {
  const audios = readAudios_(ss);
  const classes = Array.from(new Set(audios.map(a => a.cls))).sort();
  if (!cls) return { ok: true, classes: classes, items: [] };
  const csh = commentSheet_(ss), last = csh.getLastRow();
  const comments = last < 2 ? [] : csh.getRange(2, 1, last - 1, 7).getDisplayValues()
    .filter(r => r[1] === cls)
    .map(r => ({ to: r[2], seat: r[4], name: r[5], text: r[6], time: r[0] }));
  const items = audios.filter(a => a.cls === cls)
    .sort((a, b) => Number(a.seat) - Number(b.seat))
    .map(a => ({ seat: a.seat, name: a.name, secs: a.secs, id: a.id, time: a.time,
                 comments: comments.filter(c => c.to === a.seat).map(c => ({ seat: c.seat, name: c.name, text: c.text })) }));
  return { ok: true, classes: classes, items: items };
}

function audioGet_(ss, id) {
  // 只能播放「錄音」表裡登記過的檔案，不能拿來讀雲端硬碟的其他檔案
  if (!id || !readAudios_(ss).some(a => a.id === id)) return { ok: false, error: 'not found' };
  const blob = DriveApp.getFileById(id).getBlob();
  return { ok: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

function comment_(ss, d) {
  const cls = clip_(d.cls, 4), seat = clip_(d.seat, 2), name = clip_(d.name, 10);
  const to = clip_(d.toSeat, 2), text = clip_(d.text, 150);
  if (!/^\d{3,4}$/.test(cls) || !/^\d{1,2}$/.test(seat) || !name || !/^\d{1,2}$/.test(to) || text.length < 2)
    return { ok: false, error: 'bad input' };
  const target = findAudio_(ss, cls, to);
  if (!target) return { ok: false, error: 'no such recording' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    commentSheet_(ss).appendRow([new Date(), cls, "'" + to, safe_(target.name), "'" + seat, safe_(name), safe_(text)]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/* =========================================================
   雲端進度：做一半，下次（換一台 iPad 也可以）接著做
   一列一位學生；進度 JSON 切成每格 45,000 字（每段前面加 ~ 避免被當成公式）
   ========================================================= */
const DRAFT_HEAD = ['班級', '座號', '姓名', '完成格數', '更新時間', 'upd', '段數'];
const DRAFT_MAX_CHUNKS = 40, DRAFT_CHUNK = 45000;
function draftSheet_(ss) { return getSheet_(ss, '雲端進度', DRAFT_HEAD); }
function findDraftRow_(sh, cls, seat) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const keys = sh.getRange(2, 1, last - 1, 2).getDisplayValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === cls && keys[i][1] === seat) return i + 2;
  return 0;
}
function draftSave_(ss, d) {
  const cls = clip_(d.cls, 4), seat = clip_(d.seat, 2), name = clip_(d.name, 10);
  if (!/^\d{3,4}$/.test(cls) || !/^\d{1,2}$/.test(seat) || !name) return { ok: false, error: 'bad identity' };
  const json = String(d.json || '');
  const n = Math.ceil(json.length / DRAFT_CHUNK);
  if (!n || n > DRAFT_MAX_CHUNKS) return { ok: false, error: 'too big' };
  const upd = Number(d.upd) || Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = draftSheet_(ss);
    let row = findDraftRow_(sh, cls, seat);
    if (row) {
      const cur = sh.getRange(row, 1, 1, 7).getDisplayValues()[0];
      if (cur[2] !== name) return { ok: false, error: 'name mismatch' };
      if (Number(cur[5]) > upd) return { ok: true, skipped: true };
      const oldN = Number(cur[6]) || 0;
      if (oldN > n) sh.getRange(row, 8 + n, 1, oldN - n).clearContent();
    } else {
      sh.appendRow([cls, "'" + seat, name]);
      row = sh.getLastRow();
    }
    const chunks = [];
    for (let i = 0; i < n; i++) chunks.push('~' + json.slice(i * DRAFT_CHUNK, (i + 1) * DRAFT_CHUNK));
    sh.getRange(row, 1, 1, 7).setValues([[cls, "'" + seat, safe_(name), Number(d.count) || 0, new Date(), upd, n]]);
    sh.getRange(row, 8, 1, n).setValues([chunks]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
function draftLoad_(ss, d) {
  const cls = clip_(d.cls, 4), seat = clip_(d.seat, 2), name = clip_(d.name, 10);
  const sh = draftSheet_(ss);
  const row = findDraftRow_(sh, cls, seat);
  if (!row) return { ok: true, found: false };
  const cur = sh.getRange(row, 1, 1, 7).getDisplayValues()[0];
  if (cur[2] !== name) return { ok: true, found: false, mismatch: true };
  const n = Number(cur[6]) || 0;
  if (!n) return { ok: true, found: false };
  const json = sh.getRange(row, 8, 1, n).getValues()[0].map(c => String(c).replace(/^~/, '')).join('');
  return { ok: true, found: true, upd: Number(cur[5]) || 0, json: json };
}
