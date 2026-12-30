// ============================================================================
// BE IT Sem 3 Study Hub — Google Sheets + Google Drive Backend (Apps Script)
// ============================================================================

const DEFAULT_ADMIN_PASS = "vedant2712";
const CHUNK_SIZE = 40000;
const DEFAULT_SHEET_ID = "1hVBsdj8b8IIDlFRzDpfdkaIXGaaePuKlaolLupTJg64";

function getSS() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(DEFAULT_SHEET_ID);
}

function getOrCreateSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function getConfig(ss, key, fallback) {
  const cfg = getOrCreateSheet(ss, "Config");
  if (cfg.getLastRow() === 0) {
    cfg.appendRow(["Key", "Value"]);
    cfg.appendRow(["adminPassword", DEFAULT_ADMIN_PASS]);
  }
  const rows = cfg.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key && rows[i][1] !== "") return String(rows[i][1]);
  }
  return fallback;
}

function setConfig(ss, key, val) {
  const cfg = getOrCreateSheet(ss, "Config");
  if (cfg.getLastRow() === 0) cfg.appendRow(["Key", "Value"]);
  const rows = cfg.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      cfg.getRange(i + 1, 2).setValue(val);
      return;
    }
  }
  cfg.appendRow([key, val]);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSubfolder(rootFolder, name) {
  const it = rootFolder.getFoldersByName(name);
  return it.hasNext() ? it.next() : rootFolder.createFolder(name);
}

function formatBytes(bytes) {
  if (!bytes) return "File";
  if (bytes >= 1048576) return (bytes / 1048576).toFixed(1) + " MB";
  return Math.round(bytes / 1024) + " KB";
}

function collectDriveFolder(folder, bucket) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const id = f.getId();
    const mime = f.getMimeType() || "";
    const name = f.getName();
    if (name.toLowerCase() === "reader.html") continue;
    if (mime.startsWith("image/")) {
      bucket.images.push({
        name: name,
        driveId: id,
        url: "https://drive.google.com/thumbnail?id=" + id + "&sz=w1600"
      });
    } else {
      const isHtm = /\.html?$/i.test(name) || mime === "text/html";
      bucket.pdfs.push({
        name: name,
        driveId: id,
        url: "https://drive.google.com/file/d/" + id + "/preview" + (isHtm ? "#html" : ""),
        size: formatBytes(f.getSize()),
        type: isHtm ? "html" : "pdf"
      });
    }
  }
  const subs = folder.getFolders();
  while (subs.hasNext()) collectDriveFolder(subs.next(), bucket);
}

function scanDriveIntoMap(folderId) {
  const root = DriveApp.getFolderById(folderId);
  const result = {};
  const folders = root.getFolders();
  while (folders.hasNext()) {
    const sub = folders.next();
    const subName = sub.getName();
    result[subName] = { pdfs: [], images: [] };
    collectDriveFolder(sub, result[subName]);
  }
  return result;
}

function saveStateToSheet(ss, data) {
  const sh = getOrCreateSheet(ss, "SiteState");
  const raw = JSON.stringify(data);
  const now = new Date().toISOString();
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([["updatedAt", now]]);
  const chunks = [];
  for (let i = 0; i < raw.length; i += CHUNK_SIZE) {
    chunks.push([raw.slice(i, i + CHUNK_SIZE)]);
  }
  if (chunks.length > 0) sh.getRange(2, 1, chunks.length, 1).setValues(chunks);
  return now;
}

function readStateFromSheet(ss) {
  const sh = getOrCreateSheet(ss, "SiteState");
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  const updatedAt = sh.getRange(1, 2).getValue() || "";
  const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  const raw = vals.map(r => r[0]).join("");
  if (!raw) return null;
  return { updatedAt: String(updatedAt), data: JSON.parse(raw) };
}

function mergeDriveIntoState(state, folders) {
  const palette = [
    { bg: "#C7D2FE", dark: "#312E81" }, { bg: "#BAE6FD", dark: "#0C4A6E" },
    { bg: "#BEF264", dark: "#365314" }, { bg: "#FDBA74", dark: "#7C2D12" },
    { bg: "#E9D5FF", dark: "#581C87" }, { bg: "#FECDD3", dark: "#881337" }
  ];
  state.subjects = state.subjects || [];
  Object.keys(folders).sort().forEach((subName, idx) => {
    let subj = state.subjects.find(s => s.short_dir === subName);
    if (!subj) {
      const pal = palette[idx % palette.length];
      subj = {
        id: "drv_" + subName,
        short_dir: subName,
        code: subName.toUpperCase(),
        short: subName.toUpperCase().slice(0, 6),
        name: subName,
        exam: "",
        exam_label: "",
        bg: pal.bg,
        darkBg: pal.dark,
        topics: "Auto-imported from Google Drive",
        guideUrl: "",
        mindmapUrl: "",
        readerUrl: "",
        extraButtons: [],
        originals: [],
        images: []
      };
      state.subjects.push(subj);
    }
    const f = folders[subName];
    const m = f.pdfs.find(p => /^mindmap\./i.test(p.name));
    if (m) subj.mindmapUrl = m.url;
    subj.originals = f.pdfs.filter(p => !/^mindmap\./i.test(p.name));
    subj.images = f.images || [];
  });
  return state;
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.getFile) {
      const f = DriveApp.getFileById(String(e.parameter.getFile));
      return jsonOut({
        ok: true,
        name: f.getName(),
        mime: f.getMimeType(),
        content: f.getBlob().getDataAsString()
      });
    }
    const ss = getSS();
    let stateObj = readStateFromSheet(ss);
    if (!stateObj) return jsonOut({ ok: true, empty: true });

    // Optional automatic Drive sync every 5 minutes if enabled in settings
    const autoSync = stateObj.data && stateObj.data.settings && stateObj.data.settings.autoSyncDrive;
    const folderId = stateObj.data && stateObj.data.settings && stateObj.data.settings.driveFolderId;
    if (autoSync && folderId) {
      const lastSync = Number(getConfig(ss, "lastDriveAutoSync", "0"));
      const nowMs = Date.now();
      if (nowMs - lastSync > 5 * 60 * 1000) {
        setConfig(ss, "lastDriveAutoSync", String(nowMs));
        const folders = scanDriveIntoMap(folderId);
        stateObj.data = mergeDriveIntoState(stateObj.data, folders);
        stateObj.updatedAt = saveStateToSheet(ss, stateObj.data);
      }
    }
    return jsonOut({ ok: true, updatedAt: stateObj.updatedAt, data: stateObj.data });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const ss = getSS();
    const expectedPass = getConfig(ss, "adminPassword", DEFAULT_ADMIN_PASS);

    if (!body.password || body.password !== expectedPass) {
      return jsonOut({ ok: false, error: "Invalid admin password" });
    }
    if (body.action === "verify") return jsonOut({ ok: true, verified: true });

    if (body.action === "changePassword" && body.newPassword) {
      setConfig(ss, "adminPassword", String(body.newPassword));
      logAudit(ss, "PASSWORD_CHANGED", "Updated");
      return jsonOut({ ok: true });
    }

    if (body.action === "save" && body.data) {
      if (body.data.settings && body.data.settings.driveFolderId) {
        setConfig(ss, "driveFolderId", body.data.settings.driveFolderId);
      }
      const now = saveStateToSheet(ss, body.data);
      logAudit(ss, "SAVE_STATE", "Panels: " + (body.data.subjects ? body.data.subjects.length : 0));
      return jsonOut({ ok: true, updatedAt: now });
    }

    if (body.action === "uploadDrive") {
      const folderId = body.folderId || getConfig(ss, "driveFolderId", "");
      if (!folderId) return jsonOut({ ok: false, error: "Missing Drive Folder ID" });
      const root = DriveApp.getFolderById(folderId);
      const sub = getOrCreateSubfolder(root, body.subfolder || "uploads");
      // Smart duplicate replacement: trash existing file with the same name in this subfolder
      const oldIt = sub.getFilesByName(body.fileName);
      while (oldIt.hasNext()) oldIt.next().setTrashed(true);
      const bytes = Utilities.base64Decode(body.base64);
      const blob = Utilities.newBlob(bytes, body.mimeType || "application/octet-stream", body.fileName);
      const file = sub.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const fileId = file.getId();
      const isHtm = /\.html?$/i.test(body.fileName || "") || (body.mimeType || "") === "text/html";
      const viewUrl = (body.mimeType || "").startsWith("image/")
        ? "https://drive.google.com/thumbnail?id=" + fileId + "&sz=w1600"
        : "https://drive.google.com/file/d/" + fileId + "/preview" + (isHtm ? "#html" : "");
      logAudit(ss, "DRIVE_UPLOAD", body.subfolder + "/" + body.fileName);
      return jsonOut({ ok: true, fileId: fileId, url: viewUrl, size: formatBytes(file.getSize()) });
    }

    if (body.action === "scanDrive") {
      const folderId = body.folderId || getConfig(ss, "driveFolderId", "");
      if (!folderId) return jsonOut({ ok: false, error: "Missing Drive Folder ID" });
      setConfig(ss, "driveFolderId", folderId);
      const result = scanDriveIntoMap(folderId);
      logAudit(ss, "SCAN_DRIVE", Object.keys(result).join(", "));
      return jsonOut({ ok: true, folders: result });
    }

    if (body.action === "renameDriveFile" && body.fileId && body.newName) {
      DriveApp.getFileById(body.fileId).setName(body.newName);
      logAudit(ss, "DRIVE_RENAME", body.newName);
      return jsonOut({ ok: true });
    }

    if (body.action === "deleteDriveFile" && body.fileId) {
      DriveApp.getFileById(body.fileId).setTrashed(true);
      logAudit(ss, "DRIVE_DELETE", body.fileId);
      return jsonOut({ ok: true });
    }

    return jsonOut({ ok: false, error: "Unknown action" });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function logAudit(ss, action, detail) {
  const log = getOrCreateSheet(ss, "AuditLog");
  if (log.getLastRow() === 0) log.appendRow(["Timestamp", "Action", "Detail"]);
  log.appendRow([new Date().toISOString(), action, detail]);
}
