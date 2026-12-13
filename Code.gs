/**
 * KARAOKE TABLET V2 — Server Side (Google Apps Script)
 * เชื่อมต่อ Google Sheet SONG_V2 และโฟลเดอร์ VIDEO_V2 พร้อมระบบคิวเสถียร (LockService + CacheService)
 */

const CONFIG = {
  SONG_SHEET_ID: "1qVLZLkylnXbGPPSqWPl2vJufmheHmsPCM6EP_OmsEUY",
  VIDEO_FOLDER_ID: "17ZWuerKFPGUPZ6-qrG--basD9EDVOezi",
  ADMIN_PIN: "2026",
  CACHE_TTL_SEC: 600,
  FILEMAP_NAME: "คาราโอเกะ_v2_filemap.json"
};

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : "index";
  const templateName = (page === "remote") ? "remote" : "index";
  const tpl = HtmlService.createTemplateFromFile(templateName);
  tpl.role = (e && e.parameter && e.parameter.role) ? e.parameter.role : "guest";
  tpl.pin = (e && e.parameter && e.parameter.pin) ? e.parameter.pin : "";

  return tpl.evaluate()
    .setTitle("Karaoke Tablet V2")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** รันครั้งแรกเพื่อขอสิทธิ์เข้าถึง Drive, Sheet และ YouTube */
function authorize() {
  SpreadsheetApp.openById(CONFIG.SONG_SHEET_ID).getName();
  DriveApp.getFolderById(CONFIG.VIDEO_FOLDER_ID).getName();
  Logger.log("Authorize V2 Success!");
}

/** สร้างดัชนีไฟล์วิดีโอใน VIDEO_V2 เพื่อให้เปิดเพลงเร็วขึ้น */
function linkFilesNow() {
  const folder = DriveApp.getFolderById(CONFIG.VIDEO_FOLDER_ID);
  const files = folder.getFiles();
  const map = {};
  while (files.hasNext()) {
    const f = files.next();
    const code = f.getName().split(".")[0].trim();
    map[code] = { id: f.getId(), name: f.getName(), mimeType: f.getMimeType() };
  }
  const existing = DriveApp.getFilesByName(CONFIG.FILEMAP_NAME);
  if (existing.hasNext()) {
    existing.next().setContent(JSON.stringify(map));
  } else {
    DriveApp.createFile(CONFIG.FILEMAP_NAME, JSON.stringify(map), MimeType.PLAIN_TEXT);
  }
  CacheService.getScriptCache().remove("filemap_v2");
  Logger.log("Linked " + Object.keys(map).length + " video files.");
}

function getRoomLinks() {
  const baseUrl = ScriptApp.getService().getUrl();
  return {
    tablet: baseUrl,
    guest: baseUrl + "?page=remote&role=guest",
    admin: baseUrl + "?page=remote&role=admin&pin=" + CONFIG.ADMIN_PIN
  };
}

function getSongDatabase() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("song_db_v2");
  if (cached) return JSON.parse(cached);

  const ss = SpreadsheetApp.openById(CONFIG.SONG_SHEET_ID);
  const sheet = ss.getSheetByName("SONG") || ss.getSheets()[0];
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const headers = rows[0].map(h => String(h).trim().toUpperCase());
  const idIdx = Math.max(0, headers.indexOf("ID") !== -1 ? headers.indexOf("ID") : headers.indexOf("CODE"));
  const titleIdx = headers.indexOf("TITLE") !== -1 ? headers.indexOf("TITLE") : (headers.indexOf("NAME") !== -1 ? headers.indexOf("NAME") : 1);
  const artistIdx = headers.indexOf("ARTIST") !== -1 ? headers.indexOf("ARTIST") : 2;
  const typeIdx = headers.indexOf("TYPE");

  const songs = [];
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][idIdx] || "").trim();
    if (!id) continue;
    songs.push({
      id: id,
      title: String(rows[i][titleIdx] || ""),
      artist: String(rows[i][artistIdx] || ""),
      type: typeIdx !== -1 ? String(rows[i][typeIdx] || "VCD") : "VCD"
    });
  }

  try {
    cache.put("song_db_v2", JSON.stringify(songs.slice(0, 1500)), CONFIG.CACHE_TTL_SEC);
  } catch (e) {}
  return songs;
}

function getQueue() {
  const raw = PropertiesService.getScriptProperties().getProperty("KARAOKE_QUEUE_V2") || "[]";
  return JSON.parse(raw);
}

function addToQueue(songItem, playNext) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, message: "Server busy" };
  try {
    const props = PropertiesService.getScriptProperties();
    const queue = JSON.parse(props.getProperty("KARAOKE_QUEUE_V2") || "[]");
    songItem.queueId = "Q_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
    if (playNext) queue.unshift(songItem);
    else queue.push(songItem);
    props.setProperty("KARAOKE_QUEUE_V2", JSON.stringify(queue));
    return { success: true, queue: queue };
  } finally {
    lock.releaseLock();
  }
}

function removeFirstFromQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, queue: [] };
  try {
    const props = PropertiesService.getScriptProperties();
    const queue = JSON.parse(props.getProperty("KARAOKE_QUEUE_V2") || "[]");
    const played = queue.length > 0 ? queue.shift() : null;
    props.setProperty("KARAOKE_QUEUE_V2", JSON.stringify(queue));
    return { success: !!played, played: played, queue: queue };
  } finally {
    lock.releaseLock();
  }
}

function updateQueueOrder(newQueue) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false };
  try {
    PropertiesService.getScriptProperties().setProperty("KARAOKE_QUEUE_V2", JSON.stringify(newQueue || []));
    return { success: true, queue: newQueue };
  } finally {
    lock.releaseLock();
  }
}

function getVideoFileUrl(songId) {
  const folder = DriveApp.getFolderById(CONFIG.VIDEO_FOLDER_ID);
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getName().indexOf(String(songId)) === 0) {
      return {
        id: f.getId(),
        name: f.getName(),
        downloadUrl: "https://drive.google.com/uc?export=download&id=" + f.getId(),
        mimeType: f.getMimeType()
      };
    }
  }
  return null;
}