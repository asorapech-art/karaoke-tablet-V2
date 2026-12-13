/**
 * KARAOKE TABLET V2.2 PRO — Server Side (Google Apps Script)
 * รองรับ: อ่านคลังเพลงจาก FOLDER_ID (หลายโฟลเดอร์) หรือ SHEET_ID, YouTube Search API,
 *       Central Queue + Requester Name + Schedule, Admin Remote Commands, Room Session Reset
 */

const CONFIG = {
  SONG_SHEET_ID: "1qVLZLkylnXbGPPSqWPl2vJufmheHmsPCM6EP_OmsEUY",
  VIDEO_FOLDER_ID: "17ZWuerKFPGUPZ6-qrG--basD9EDVOezi",
  SONG_LIBRARY_FOLDER_ID: "1a5wlAQb0qTPGbibrTpoeI__QkQjAzCqO",
  DEFAULT_FOLDER_IDS: [
    "17ZWuerKFPGUPZ6-qrG--basD9EDVOezi",
    "1a5wlAQb0qTPGbibrTpoeI__QkQjAzCqO"
  ],
  ADMIN_PIN: "2026",
  CACHE_TTL_SEC: 600,
  FILEMAP_NAME: "คาราโอเกะ_v2_filemap.json"
};

function getLibraryConfig() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty("LIBRARY_CONFIG_V2");
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed.folderIds) && parsed.folderIds.indexOf(CONFIG.SONG_LIBRARY_FOLDER_ID) === -1) {
        parsed.folderIds.push(CONFIG.SONG_LIBRARY_FOLDER_ID);
      }
      return parsed;
    } catch (e) {}
  }
  return {
    mode: "BOTH",
    sheetId: CONFIG.SONG_SHEET_ID,
    folderIds: CONFIG.DEFAULT_FOLDER_IDS.slice()
  };
}

function saveLibraryConfig(cfg) {
  const clean = {
    mode: (cfg && cfg.mode) ? String(cfg.mode) : "BOTH",
    sheetId: (cfg && cfg.sheetId) ? String(cfg.sheetId).trim() : CONFIG.SONG_SHEET_ID,
    folderIds: Array.isArray(cfg && cfg.folderIds) ? cfg.folderIds.filter(Boolean) : [CONFIG.VIDEO_FOLDER_ID]
  };
  PropertiesService.getScriptProperties().setProperty("LIBRARY_CONFIG_V2", JSON.stringify(clean));
  CacheService.getScriptCache().remove("song_db_v2");
  return { success: true, config: clean };
}

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : "index";
  const templateName = (page === "remote") ? "remote" : "index";
  const tpl = HtmlService.createTemplateFromFile(templateName);
  tpl.role = (e && e.parameter && e.parameter.role) ? e.parameter.role : "guest";
  tpl.pin = (e && e.parameter && e.parameter.pin) ? e.parameter.pin : "";
  tpl.sid = (e && e.parameter && e.parameter.sid) ? e.parameter.sid : "";

  return tpl.evaluate()
    .setTitle("Karaoke Tablet V2.2 Pro")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** รันครั้งแรกเพื่อขอสิทธิ์เข้าถึง Drive, Sheet และ YouTube */
function authorize() {
  SpreadsheetApp.openById(CONFIG.SONG_SHEET_ID).getName();
  CONFIG.DEFAULT_FOLDER_IDS.forEach(fid => {
    try { DriveApp.getFolderById(fid).getName(); } catch (e) {}
  });
  getOrCreateSessionId();
  Logger.log("Authorize V2.2 Pro Success!");
}

function getOrCreateSessionId() {
  const props = PropertiesService.getScriptProperties();
  let sid = props.getProperty("ROOM_SESSION_ID");
  if (!sid) {
    sid = "S" + Math.floor(100000 + Math.random() * 900000);
    props.setProperty("ROOM_SESSION_ID", sid);
  }
  return sid;
}

/** รีเซ็ตห้องใหม่ (ล้างคิว + เปลี่ยนรหัสห้องให้ QR เก่าใช้ไม่ได้) */
function resetRoomSession() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return null;
  try {
    const props = PropertiesService.getScriptProperties();
    const sid = "S" + Math.floor(100000 + Math.random() * 900000);
    props.setProperty("ROOM_SESSION_ID", sid);
    props.setProperty("KARAOKE_QUEUE_V2", "[]");
    props.setProperty("REMOTE_CMDS_V2", "[]");
    return getRoomLinks();
  } finally {
    lock.releaseLock();
  }
}

/** สร้างดัชนีไฟล์วิดีโอจากทุก Folder ID ที่ตั้งค่าไว้ */
function linkFilesNow() {
  const cfg = getLibraryConfig();
  const map = {};
  (cfg.folderIds || [CONFIG.VIDEO_FOLDER_ID]).forEach(fid => {
    try {
      const folder = DriveApp.getFolderById(fid);
      const files = folder.getFiles();
      while (files.hasNext()) {
        const f = files.next();
        const code = f.getName().split(".")[0].trim();
        map[code] = { id: f.getId(), name: f.getName(), mimeType: f.getMimeType() };
      }
    } catch (e) {}
  });
  const existing = DriveApp.getFilesByName(CONFIG.FILEMAP_NAME);
  if (existing.hasNext()) {
    existing.next().setContent(JSON.stringify(map));
  } else {
    DriveApp.createFile(CONFIG.FILEMAP_NAME, JSON.stringify(map), MimeType.PLAIN_TEXT);
  }
  CacheService.getScriptCache().remove("filemap_v2");
  CacheService.getScriptCache().remove("song_db_v2");
  Logger.log("Linked " + Object.keys(map).length + " video files.");
}

function getRoomLinks() {
  const baseUrl = ScriptApp.getService().getUrl();
  const sid = getOrCreateSessionId();
  return {
    sessionId: sid,
    tablet: baseUrl,
    guest: baseUrl + "?page=remote&role=guest&sid=" + sid,
    admin: baseUrl + "?page=remote&role=admin&pin=" + CONFIG.ADMIN_PIN + "&sid=" + sid
  };
}

function getSongDatabase() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("song_db_v2");
  if (cached) return JSON.parse(cached);

  const cfg = getLibraryConfig();
  const songs = [];
  const seen = {};

  if ((cfg.mode === "SHEET" || cfg.mode === "BOTH") && cfg.sheetId) {
    try {
      const ss = SpreadsheetApp.openById(cfg.sheetId);
      const sheet = ss.getSheetByName("SONG") || ss.getSheets()[0];
      const rows = sheet.getDataRange().getValues();
      if (rows.length > 1) {
        const headers = rows[0].map(h => String(h).trim().toUpperCase());
        const idIdx = Math.max(0, headers.indexOf("ID") !== -1 ? headers.indexOf("ID") : headers.indexOf("CODE"));
        const titleIdx = headers.indexOf("TITLE") !== -1 ? headers.indexOf("TITLE") : (headers.indexOf("NAME") !== -1 ? headers.indexOf("NAME") : 1);
        const artistIdx = headers.indexOf("ARTIST") !== -1 ? headers.indexOf("ARTIST") : 2;
        const typeIdx = headers.indexOf("TYPE");

        for (let i = 1; i < rows.length; i++) {
          const id = String(rows[i][idIdx] || "").trim();
          if (!id || seen[id]) continue;
          seen[id] = true;
          songs.push({
            id: id,
            title: String(rows[i][titleIdx] || ""),
            artist: String(rows[i][artistIdx] || ""),
            type: typeIdx !== -1 ? String(rows[i][typeIdx] || "VCD") : "VCD"
          });
        }
      }
    } catch (e) {
      Logger.log("Sheet read error: " + e.message);
    }
  }

  if ((cfg.mode === "FOLDER" || cfg.mode === "BOTH") && cfg.folderIds && cfg.folderIds.length > 0) {
    const scanFolder = (folder, depth) => {
      const folderName = folder.getName();
      const files = folder.getFiles();
      while (files.hasNext()) {
        const f = files.next();
        const name = f.getName();
        const lower = name.toLowerCase();
        if (!/\.(mp4|dat|mpg|mpeg|mp3|webm|mkv|avi|wmv)$/.test(lower)) continue;
        const baseName = name.replace(/\.[^.]+$/, "").trim();
        if (seen[baseName] || seen[f.getId()]) continue;
        seen[baseName] = true;
        const parts = baseName.split(" - ");
        songs.push({
          id: baseName,
          fileId: f.getId(),
          title: parts.length > 1 ? parts[0].trim() : baseName,
          artist: parts.length > 1 ? parts.slice(1).join(" - ").trim() : folderName,
          type: "VCD"
        });
      }
      if (depth < 2) {
        const subs = folder.getFolders();
        while (subs.hasNext()) {
          scanFolder(subs.next(), depth + 1);
        }
      }
    };

    cfg.folderIds.forEach(fid => {
      try {
        scanFolder(DriveApp.getFolderById(fid), 0);
      } catch (e) {
        Logger.log("Folder scan error (" + fid + "): " + e.message);
      }
    });
  }

  try {
    cache.put("song_db_v2", JSON.stringify(songs.slice(0, 1500)), CONFIG.CACHE_TTL_SEC);
  } catch (e) {}
  return songs;
}

function searchYouTube(query) {
  if (!query) return [];
  try {
    const res = YouTube.Search.list("id,snippet", {
      q: String(query).trim() + " karaoke",
      type: "video",
      maxResults: 12
    });
    return (res.items || []).map(item => ({
      id: item.id.videoId,
      ytId: item.id.videoId,
      title: item.snippet.title,
      artist: item.snippet.channelTitle,
      type: "YOUTUBE"
    }));
  } catch (e) {
    Logger.log("YouTube Search Error: " + e.message);
    return [];
  }
}

function getQueue() {
  const raw = PropertiesService.getScriptProperties().getProperty("KARAOKE_QUEUE_V2") || "[]";
  return JSON.parse(raw);
}

function addToQueue(songItem, playNext, sid) {
  const currentSid = getOrCreateSessionId();
  if (sid && sid !== currentSid) {
    return { success: false, message: "รหัสห้องหมดอายุ กรุณาสแกน QR ใหม่" };
  }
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

function sendRemoteCommand(cmdObj, pin, sid) {
  if (String(pin) !== CONFIG.ADMIN_PIN) return { success: false, message: "ไม่มีสิทธิ์ผู้ควบคุม" };
  if (sid && sid !== getOrCreateSessionId()) return { success: false, message: "รหัสห้องหมดอายุ" };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false };
  try {
    const props = PropertiesService.getScriptProperties();
    const cmds = JSON.parse(props.getProperty("REMOTE_CMDS_V2") || "[]");
    cmds.push({ ...cmdObj, ts: Date.now() });
    props.setProperty("REMOTE_CMDS_V2", JSON.stringify(cmds.slice(-10)));
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function pollTabletState() {
  const props = PropertiesService.getScriptProperties();
  const queue = JSON.parse(props.getProperty("KARAOKE_QUEUE_V2") || "[]");
  const rawCmds = props.getProperty("REMOTE_CMDS_V2") || "[]";
  let cmds = [];
  if (rawCmds !== "[]") {
    const lock = LockService.getScriptLock();
    if (lock.tryLock(3000)) {
      try {
        cmds = JSON.parse(props.getProperty("REMOTE_CMDS_V2") || "[]");
        props.setProperty("REMOTE_CMDS_V2", "[]");
      } finally {
        lock.releaseLock();
      }
    }
  }
  return { queue: queue, commands: cmds, sessionId: getOrCreateSessionId() };
}

function getVideoFileUrl(songId, directFileId) {
  const buildResult = (f) => {
    const name = f.getName();
    const lower = name.toLowerCase();
    return {
      id: f.getId(),
      name: name,
      isVcd: lower.endsWith(".dat") || lower.endsWith(".mpg") || lower.endsWith(".mpeg"),
      isHtml5: lower.endsWith(".mp4") || lower.endsWith(".webm") || lower.endsWith(".mp3"),
      downloadUrl: "https://drive.google.com/uc?export=download&id=" + f.getId(),
      previewUrl: "https://drive.google.com/file/d/" + f.getId() + "/preview",
      mimeType: f.getMimeType()
    };
  };

  if (directFileId) {
    try { return buildResult(DriveApp.getFileById(directFileId)); } catch (e) {}
  }

  const cfg = getLibraryConfig();
  const folders = (cfg.folderIds && cfg.folderIds.length) ? cfg.folderIds : [CONFIG.VIDEO_FOLDER_ID];
  for (let i = 0; i < folders.length; i++) {
    try {
      const folder = DriveApp.getFolderById(folders[i]);
      const files = folder.getFiles();
      while (files.hasNext()) {
        const f = files.next();
        if (f.getName().indexOf(String(songId)) === 0) {
          return buildResult(f);
        }
      }
    } catch (e) {}
  }
  return null;
}