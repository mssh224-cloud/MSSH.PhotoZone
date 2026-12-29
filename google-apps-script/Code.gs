/**
 * 馬祖高中教務處海島校園記憶島 — Google Apps Script 後端 API
 *
 * 【初次安裝步驟】
 * 1. 新增一份 Google 試算表，點選上方選單「擴充功能」→「Apps Script」。
 * 2. 將此檔案完整內容貼入編輯器（覆蓋原本的 Code.gs），按儲存（Ctrl+S）。
 * 3. 在上方函式下拉選單選擇「setupIslandSheet」，按一次「執行」並完成授權。
 *    （會自動建立 Events / Settings 工作表，並設定預設教師通行碼 JiaoWuChu）
 * 4. 點選右上角「部署」→「新增部署作業」：
 *    - 類型：網頁應用程式
 *    - 執行身分：我（您的帳號）
 *    - 誰可以存取：所有人
 * 5. 複製產生的「網頁應用程式網址（.../exec）」，貼回網站 index.html 頂部的 GAS_API_URL。
 *
 * 【修改教師通行碼】
 * 到 Apps Script 左側「專案設定」→「指令碼屬性」修改 TEACHER_PASS 即可，無需重改程式碼。
 *
 * 【Google Drive 相簿權限建議】
 * 每個活動建立一個獨立資料夾，將「資料夾共用」設為「知道連結的任何人 → 檢視者」；
 * 學生端只會看到已驗證密碼後的縮圖連結，若要避免學生猜到網址，也可將資料夾維持「僅限本人」，
 * 縮圖與下載可透過 getPhotoData 由您的帳號安全讀取（下方預設提供縮圖網址 + getPhotoData 安全下載）。
 */

const SHEET_EVENTS = "Events";
const SHEET_SETTINGS = "Settings";
const PROP_TEACHER_PASS = "TEACHER_PASS";
const DEFAULT_TEACHER_PASS_INIT = "JiaoWuChu";
const ALLOWED_STYLES = ["tent", "stone", "cabin", "gazebo"];
const ALLOWED_SATELLITES = ["east", "west", "south", "north", "abroad"];
const DEFAULT_SEMESTER = "115-1";
const DEFAULT_SEMESTERS = ["115-1", "115-2"];
const MAX_DRIVE_FILES = 120;
const MAX_DOWNLOAD_BYTES = 12 * 1024 * 1024; // 12 MB per photo safety cap

// ============================================================================
// 一鍵初始化函式（部署前請手動執行一次）
// ============================================================================
function setupIslandSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Events 工作表
  let evSheet = ss.getSheetByName(SHEET_EVENTS);
  if (!evSheet) {
    evSheet = ss.insertSheet(SHEET_EVENTS);
  }
  const headers = [
    "id",
    "title",
    "group",
    "date",
    "password",
    "style",
    "x",
    "z",
    "tags",
    "driveFolderId",
    "updatedAt",
    "semester",
    "coverImage",
  ];
  if (evSheet.getLastRow() === 0) {
    evSheet.appendRow(headers);
    evSheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    evSheet.setFrozenRows(1);

    // 寫入 2 筆範例列（密碼請自行更改，並補上您的 Google Drive 資料夾 ID）
    const now = new Date().toISOString();
    evSheet.appendRow([
      "demo-matsu-fieldtrip",
      "閩東聚落寫生與攝影日",
      "教學",
      "2026-05-16",
      "matsu",
      "stone",
      -5.5,
      2.5,
      "教學,閩東語,地方學",
      "",
      now,
      DEFAULT_SEMESTER,
      "",
    ]);
    evSheet.appendRow([
      "demo-camp-bluetears",
      "海洋生態營與藍眼淚夜訪",
      "實習",
      "2026-06-08",
      "ocean",
      "tent",
      6.0,
      -1.0,
      "實習,地方學,學習歷程",
      "",
      now,
      DEFAULT_SEMESTER,
      "",
    ]);
  } else {
    if (evSheet.getLastColumn() < 12) {
      evSheet.getRange(1, 12).setValue("semester").setFontWeight("bold");
    }
    if (evSheet.getLastColumn() < 13) {
      evSheet.getRange(1, 13).setValue("coverImage").setFontWeight("bold");
    }
  }

  // 2. Settings 工作表（儲存已擴建的衛星小島與學年度群島清單）
  let setSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_SETTINGS);
  }
  if (setSheet.getLastRow() === 0) {
    setSheet.appendRow(["key", "value"]);
    setSheet.getRange(1, 1, 1, 2).setFontWeight("bold");
    setSheet.setFrozenRows(1);
    setSheet.appendRow(["unlockedSatellites", JSON.stringify(["east"])]);
    setSheet.appendRow(["semesters", JSON.stringify(DEFAULT_SEMESTERS)]);
  }

  // 3. 初始化教師通行碼於 Script Properties
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP_TEACHER_PASS)) {
    props.setProperty(PROP_TEACHER_PASS, DEFAULT_TEACHER_PASS_INIT);
  }

  Logger.log("初始化完成！已建立 Events / Settings 工作表與教師通行碼設定。");
}

// ============================================================================
// HTTP 入口
// ============================================================================
function doGet() {
  return jsonOut({
    ok: true,
    service: "馬祖高中教務處海島校園記憶島 API",
    timestamp: new Date().toISOString(),
  });
}

function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const body = JSON.parse(rawBody);
    const action = String(body.action || "").trim();

    switch (action) {
      case "listEvents":
        return jsonOut({
          ok: true,
          events: readAllEvents_(false),
          unlockedSatellites: readUnlockedSatellites_(),
          semesters: readSemesters_(),
          semestersVersion: 2,
        });

      case "unlock":
        return jsonOut(handleUnlock_(body.eventId, body.password));

      case "getPhotoData":
        return jsonOut(handleGetPhotoData_(body.eventId, body.password, body.fileId));

      case "verifyTeacher":
        return jsonOut({ ok: verifyTeacherPass_(body.teacherPass) });

      case "addEvent":
        assertTeacher_(body.teacherPass);
        return jsonOut(handleAddEvent_(body.event));

      case "updateEvent":
        assertTeacher_(body.teacherPass);
        return jsonOut(handleUpdateEvent_(body.event));

      case "deleteEvent":
        assertTeacher_(body.teacherPass);
        return jsonOut(handleDeleteEvent_(body.eventId));

      case "saveSatellites":
        assertTeacher_(body.teacherPass);
        return jsonOut(handleSaveSatellites_(body.satellites));

      case "saveSemesters":
        assertTeacher_(body.teacherPass);
        return jsonOut(handleSaveSemesters_(body.semesters));

      default:
        return jsonOut({ ok: false, message: "未知的操作指令" });
    }
  } catch (err) {
    return jsonOut({
      ok: false,
      message: err && err.message ? String(err.message) : "伺服器發生錯誤",
    });
  }
}

// ============================================================================
// 學生端動作
// ============================================================================
function handleUnlock_(eventId, password) {
  const id = String(eventId || "").trim();
  const pass = String(password || "").trim();
  if (!id || !pass) {
    return { ok: false, message: "請輸入活動密碼" };
  }

  const row = findEventRowById_(id);
  if (!row) {
    return { ok: false, message: "找不到此活動" };
  }
  if (!safeEquals_(pass, String(row.event.password || ""))) {
    return { ok: false, message: "密碼不正確，請再試一次" };
  }

  const folderId = extractDriveFolderId_(row.event.driveFolderId);
  const coverImage = String(row.event.coverImage || "").trim();
  if (!folderId) {
    return {
      ok: true,
      driveFolderUrl: "",
      coverImage: coverImage,
      photos: [],
      message: "尚未設定 Google Drive 資料夾 ID",
    };
  }

  let photos = [];
  try {
    photos = listDriveImages_(folderId);
  } catch (e) {
    photos = [];
  }
  return {
    ok: true,
    driveFolderUrl: "https://drive.google.com/drive/folders/" + encodeURIComponent(folderId),
    coverImage: coverImage,
    photos: photos,
  };
}

function handleGetPhotoData_(eventId, password, fileId) {
  const id = String(eventId || "").trim();
  const pass = String(password || "").trim();
  const targetFileId = String(fileId || "").trim();
  if (!id || !pass || !targetFileId) {
    return { ok: false, message: "參數不完整" };
  }

  const row = findEventRowById_(id);
  if (!row || !safeEquals_(pass, String(row.event.password || ""))) {
    return { ok: false, message: "密碼驗證失敗" };
  }

  const folderId = extractDriveFolderId_(row.event.driveFolderId);
  if (!folderId) {
    return { ok: false, message: "此活動未設定 Drive 資料夾" };
  }

  // 安全檢查（依序）：
  // 1. 快取的該資料夾已驗證檔案清單（最快，且與解鎖時列出的清單 100% 一致）
  // 2. 檔案 getParents() 比對 folderId
  // 3. 重新掃描 folder.getFiles()（相容共用雲端硬碟 Shared Drive / 跨網域資料夾 / 捷徑）
  let belongs = isFileIdInFolderCache_(folderId, targetFileId);
  let file = null;

  try {
    file = DriveApp.getFileById(targetFileId);
  } catch (e) {
    return { ok: false, message: "找不到此照片檔案（可能已被刪除或無讀取權限）" };
  }

  if (!belongs) {
    try {
      const parents = file.getParents();
      while (parents.hasNext()) {
        if (String(parents.next().getId() || "").trim() === folderId) {
          belongs = true;
          break;
        }
      }
    } catch (e) {}
  }

  if (!belongs) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      const files = folder.getFiles();
      const verifiedIds = [];
      while (files.hasNext() && verifiedIds.length < MAX_DRIVE_FILES * 2) {
        const f = files.next();
        const fid = String(f.getId() || "").trim();
        verifiedIds.push(fid);
        if (fid === targetFileId) {
          belongs = true;
          file = f;
        }
      }
      saveFolderFileCache_(folderId, verifiedIds);
    } catch (e) {
      return { ok: false, message: "無法讀取該活動的 Google Drive 資料夾" };
    }
  }

  if (!belongs) {
    return { ok: false, message: "無權存取此檔案（檔案不屬於此活動資料夾）" };
  }

  const mime = String(file.getMimeType() || "");
  if (mime.indexOf("image/") !== 0) {
    return { ok: false, message: "非圖片檔案" };
  }
  if (file.getSize() > MAX_DOWNLOAD_BYTES) {
    return { ok: false, message: "圖片檔案過大（超過 12 MB）" };
  }

  const blob = file.getBlob();
  return {
    ok: true,
    name: file.getName(),
    mimeType: blob.getContentType() || mime,
    base64: Utilities.base64Encode(blob.getBytes()),
  };
}

function listDriveImages_(folderId) {
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();
  const items = [];
  const verifiedIds = [];
  while (files.hasNext() && items.length < MAX_DRIVE_FILES) {
    const f = files.next();
    const mime = String(f.getMimeType() || "");
    if (mime.indexOf("image/") !== 0) continue;
    const fid = String(f.getId() || "").trim();
    verifiedIds.push(fid);
    const caption = f.getName().replace(/\.[^.]+$/, "");
    items.push({
      id: fid,
      driveFileId: fid,
      caption: caption,
      mimeType: mime,
      // 使用縮圖網址供拍立得牆與燈箱快速載入，原圖直接導向 Google Drive 檢視/下載
      url: "https://drive.google.com/thumbnail?id=" + encodeURIComponent(fid) + "&sz=w1200",
      viewUrl: "https://drive.google.com/file/d/" + encodeURIComponent(fid) + "/view",
    });
  }
  saveFolderFileCache_(folderId, verifiedIds);
  items.sort(function (a, b) {
    return a.caption.localeCompare(b.caption, "zh-Hant");
  });
  return items;
}

function saveFolderFileCache_(folderId, fileIds) {
  try {
    const cache = CacheService.getScriptCache();
    cache.put("drv_" + folderId, JSON.stringify(fileIds || []), 600);
  } catch (e) {}
}

function isFileIdInFolderCache_(folderId, targetFileId) {
  try {
    const raw = CacheService.getScriptCache().get("drv_" + folderId);
    if (!raw) return false;
    const list = JSON.parse(raw);
    return Array.isArray(list) && list.indexOf(targetFileId) !== -1;
  } catch (e) {
    return false;
  }
}

// ============================================================================
// 教師端動作（CRUD + 衛星小島同步）
// ============================================================================
function handleAddEvent_(ev) {
  if (!ev || !String(ev.title || "").trim()) {
    return { ok: false, message: "請填寫活動名稱" };
  }
  const pass = String(ev.password || "").trim();
  if (!pass) {
    return { ok: false, message: "請設定學生解鎖密碼" };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getEventsSheet_();
    const id = String(ev.id || "").trim() || ("ev-" + Date.now());
    const clean = normalizeEventPayload_(id, ev, pass);
    sheet.appendRow(eventToRow_(clean));
    return { ok: true, event: stripPassword_(clean) };
  } finally {
    lock.releaseLock();
  }
}

function handleUpdateEvent_(ev) {
  if (!ev || !String(ev.id || "").trim()) {
    return { ok: false, message: "缺少活動 ID" };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const found = findEventRowById_(String(ev.id).trim());
    if (!found) {
      return { ok: false, message: "找不到要更新的活動" };
    }
    const incomingPass = String(ev.password || "").trim();
    const finalPass = incomingPass || String(found.event.password || "");
    const finalCover = (typeof ev.coverImage === "string")
      ? ev.coverImage
      : String(found.event.coverImage || "");
    const clean = normalizeEventPayload_(found.event.id, Object.assign({}, ev, { coverImage: finalCover }), finalPass);
    const sheet = getEventsSheet_();
    if (sheet.getLastColumn() < 13) {
      sheet.getRange(1, 13).setValue("coverImage").setFontWeight("bold");
    }
    sheet.getRange(found.rowIndex, 1, 1, 13).setValues([eventToRow_(clean)]);
    return { ok: true, event: stripPassword_(clean) };
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteEvent_(eventId) {
  const id = String(eventId || "").trim();
  if (!id) return { ok: false, message: "缺少活動 ID" };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const found = findEventRowById_(id);
    if (!found) {
      return { ok: false, message: "找不到要刪除的活動" };
    }
    getEventsSheet_().deleteRow(found.rowIndex);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveSatellites_(list) {
  const incoming = Array.isArray(list) ? list : [];
  const clean = [];
  for (let i = 0; i < incoming.length; i++) {
    const sid = String(incoming[i] || "").trim();
    if (ALLOWED_SATELLITES.indexOf(sid) !== -1 && clean.indexOf(sid) === -1) {
      clean.push(sid);
    }
  }
  if (clean.indexOf("east") === -1) clean.unshift("east");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSettingsSheet_();
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][0]) === "unlockedSatellites") {
        sheet.getRange(r + 1, 2).setValue(JSON.stringify(clean));
        return { ok: true, unlockedSatellites: clean };
      }
    }
    sheet.appendRow(["unlockedSatellites", JSON.stringify(clean)]);
    return { ok: true, unlockedSatellites: clean };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveSemesters_(list) {
  const incoming = Array.isArray(list) ? list : [];
  const merged = {};
  DEFAULT_SEMESTERS.forEach(function (s) { merged[s] = true; });
  for (let i = 0; i < incoming.length; i++) {
    const clean = normalizeSemester_(incoming[i]);
    merged[clean] = true;
  }
  const result = Object.keys(merged).sort(compareSemesters_);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSettingsSheet_();
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][0]) === "semesters_v2") {
        sheet.getRange(r + 1, 2).setValue(JSON.stringify(result));
        return { ok: true, semesters: result };
      }
    }
    sheet.appendRow(["semesters_v2", JSON.stringify(result)]);
    return { ok: true, semesters: result };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 工具函式
// ============================================================================
function getEventsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_EVENTS);
  if (!sheet) {
    setupIslandSheet();
    sheet = ss.getSheetByName(SHEET_EVENTS);
  }
  return sheet;
}

function getSettingsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) {
    setupIslandSheet();
    sheet = ss.getSheetByName(SHEET_SETTINGS);
  }
  return sheet;
}

function readAllEvents_(includePassword) {
  const sheet = getEventsSheet_();
  const data = sheet.getDataRange().getValues();
  const out = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const id = String(row[0] || "").trim();
    if (!id) continue;
    const rawDate = row[3];
    const dateStr = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, Session.getScriptTimeZone() || "Asia/Taipei", "yyyy-MM-dd")
      : String(rawDate || "").replace(/^'/, "").trim();
    const tagsStr = String(row[8] || "").replace(/^'/, "").trim();
    const tags = tagsStr
      ? tagsStr.split(/[\s,，、;；#]+/).map(function (t) { return t.trim(); }).filter(Boolean)
      : [];
    const ev = {
      id: id,
      semester: normalizeSemester_(row[11]),
      title: String(row[1] || "").replace(/^'/, "").trim(),
      group: String(row[2] || "教學").trim(),
      date: dateStr,
      style: ALLOWED_STYLES.indexOf(String(row[5] || "").trim()) !== -1 ? String(row[5]).trim() : "tent",
      x: clampNum_(row[6], -40, 40, 0),
      z: clampNum_(row[7], -40, 40, 0),
      tags: tags,
      driveFolderId: extractDriveFolderId_(row[9]),
      coverImage: String(row[12] || "").replace(/^'/, "").trim(),
      photos: [],
    };
    if (includePassword) {
      ev.password = String(row[4] || "").replace(/^'/, "").trim();
    }
    out.push(ev);
  }
  return out;
}

function findEventRowById_(id) {
  const sheet = getEventsSheet_();
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0] || "").trim() === id) {
      const row = data[r];
      return {
        rowIndex: r + 1,
        event: {
          id: id,
          title: String(row[1] || "").replace(/^'/, "").trim(),
          group: String(row[2] || "教學").trim(),
          date: String(row[3] || "").replace(/^'/, "").trim(),
          password: String(row[4] || "").replace(/^'/, "").trim(),
          style: String(row[5] || "tent").trim(),
          x: clampNum_(row[6], -40, 40, 0),
          z: clampNum_(row[7], -40, 40, 0),
          tags: String(row[8] || "").replace(/^'/, "").trim(),
          driveFolderId: String(row[9] || "").replace(/^'/, "").trim(),
          semester: normalizeSemester_(row[11]),
          coverImage: String(row[12] || "").replace(/^'/, "").trim(),
        },
      };
    }
  }
  return null;
}

function readUnlockedSatellites_() {
  try {
    const sheet = getSettingsSheet_();
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][0]) === "unlockedSatellites") {
        const parsed = JSON.parse(String(data[r][1] || '["east"]'));
        if (Array.isArray(parsed)) {
          const valid = parsed.filter(function (s) { return ALLOWED_SATELLITES.indexOf(s) !== -1; });
          if (valid.indexOf("abroad") === -1) valid.push("abroad");
          return valid;
        }
      }
    }
  } catch (e) {}
  return ["east", "abroad"];
}

function readSemesters_() {
  const merged = {};
  DEFAULT_SEMESTERS.forEach(function (s) { merged[s] = true; });
  try {
    const sheet = getSettingsSheet_();
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][0]) === "semesters_v2") {
        const parsed = JSON.parse(String(data[r][1] || "[]"));
        if (Array.isArray(parsed)) {
          parsed.forEach(function (s) { merged[normalizeSemester_(s)] = true; });
        }
      }
    }
  } catch (e) {}
  return Object.keys(merged).sort(compareSemesters_);
}

function normalizeSemester_(raw) {
  const s = String(raw || "").replace(/^'/, "").trim();
  const m = s.match(/^(\d{2,3})\s*[-_/]\s*([12])$/);
  if (m) return m[1] + "-" + m[2];
  return DEFAULT_SEMESTER;
}

function compareSemesters_(a, b) {
  const pa = normalizeSemester_(a).split("-");
  const pb = normalizeSemester_(b).split("-");
  return (Number(pa[0]) - Number(pb[0])) || (Number(pa[1]) - Number(pb[1]));
}

function normalizeEventPayload_(id, ev, finalPass) {
  const tagsArr = Array.isArray(ev.tags)
    ? ev.tags
    : String(ev.tags || "").split(/[\s,，、;；#]+/);
  const cleanTags = [];
  for (let i = 0; i < tagsArr.length; i++) {
    const t = String(tagsArr[i] || "").replace(/^#+/, "").trim();
    if (t && cleanTags.indexOf(t) === -1) cleanTags.push(t.slice(0, 20));
  }
  const style = ALLOWED_STYLES.indexOf(String(ev.style || "")) !== -1 ? String(ev.style) : "tent";
  return {
    id: id,
    semester: normalizeSemester_(ev.semester),
    title: String(ev.title || "").trim().slice(0, 80),
    group: String(ev.group || "教學").trim().slice(0, 12),
    date: String(ev.date || "").trim().slice(0, 20),
    password: String(finalPass || "").trim().slice(0, 64),
    style: style,
    x: Math.round(clampNum_(ev.x, -70, 70, 0) * 2) / 2,
    z: Math.round(clampNum_(ev.z, -70, 70, 0) * 2) / 2,
    tags: cleanTags,
    driveFolderId: extractDriveFolderId_(ev.driveFolderId),
    coverImage: sanitizeCoverImage_(ev.coverImage),
    photos: [],
  };
}

function sanitizeCoverImage_(raw) {
  let s = String(raw || "").trim();
  if (!s) return "";
  if (s.indexOf("data:image/") === 0) {
    return s.length <= 48000 ? s : "";
  }
  if (!/drive\.google\.com\/drive\/folders\//i.test(s)) {
    const fileMatch = s.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/i);
    const paramMatch = s.match(/drive\.google\.com\/(?:thumbnail|open|uc)\?[^#]*\bid=([a-zA-Z0-9_-]+)/i);
    const lh3Match = s.match(/lh3\.googleusercontent\.com\/d\/([a-zA-Z0-9_-]+)/i);
    const fid = (fileMatch && fileMatch[1])
      || (paramMatch && paramMatch[1])
      || (lh3Match && lh3Match[1])
      || (/^[a-zA-Z0-9_-]{25,}$/.test(s) ? s : "");
    if (fid) {
      return "https://lh3.googleusercontent.com/d/" + encodeURIComponent(fid) + "=w1000";
    }
  }
  if (s.indexOf("https://") === 0) {
    // Google Sheets 單一儲存格上限為 50,000 字元
    return s.length <= 48000 ? s : "";
  }
  return "";
}

function eventToRow_(ev) {
  return [
    safeCell_(ev.id),
    safeCell_(ev.title),
    safeCell_(ev.group),
    safeCell_(ev.date),
    safeCell_(ev.password),
    safeCell_(ev.style),
    ev.x,
    ev.z,
    safeCell_(ev.tags.join(",")),
    safeCell_(ev.driveFolderId),
    new Date().toISOString(),
    safeCell_(ev.semester || DEFAULT_SEMESTER),
    safeCell_(ev.coverImage || ""),
  ];
}

function stripPassword_(ev) {
  return {
    id: ev.id,
    semester: ev.semester || DEFAULT_SEMESTER,
    title: ev.title,
    group: ev.group,
    date: ev.date,
    style: ev.style,
    x: ev.x,
    z: ev.z,
    tags: ev.tags,
    driveFolderId: ev.driveFolderId,
    coverImage: ev.coverImage || "",
    photos: [],
  };
}

function extractDriveFolderId_(raw) {
  const s = String(raw || "").trim();
  if (!s) return "";
  const urlMatch = s.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (urlMatch) return urlMatch[1];
  const idMatch = s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (idMatch) return idMatch[1];
  return /^[a-zA-Z0-9_-]{10,}$/.test(s) ? s : "";
}

function verifyTeacherPass_(input) {
  const expected = PropertiesService.getScriptProperties().getProperty(PROP_TEACHER_PASS) || "";
  if (!expected) return false;
  return safeEquals_(String(input || "").trim(), expected);
}

function assertTeacher_(input) {
  if (!verifyTeacherPass_(input)) {
    throw new Error("教師通行碼驗證失敗");
  }
}

function safeEquals_(a, b) {
  if (typeof a !== "string" || typeof b !== "string") return false;
  let diff = a.length ^ b.length;
  const maxLen = Math.max(a.length, b.length);
  for (let i = 0; i < maxLen; i++) {
    diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function safeCell_(val) {
  const s = String(val || "");
  return /^[=+\-@\t\r]/.test(s) ? ("'" + s) : s;
}

function clampNum_(val, min, max, fallback) {
  const n = Number(val);
  if (isNaN(n)) return fallback;
  return Math.max(min, Math.min(max, n));
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
