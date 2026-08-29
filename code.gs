/**
 * BACKEND PENGURUSAN FAIL & PENJANA OPR (Google Apps Script)
 * Gabungan Sistem Drive Virtual File System (VFS) & Groq AI
 */

var MODELS = ["llama-3.3-70b-versatile", "llama-3.1-8b-instant", "openai/gpt-oss-120b"];
var MAX_PERCUBAAN = 6;
var VERSI_SKRIP = "10.0-PengurusanFail-3D";

// FOLDER UTAMA SISTEM FAIL DI GOOGLE DRIVE (Akan dicipta secara automatik)
var NAMA_FOLDER_ROOT = "SISTEM_FAIL_SEKOLAH_PINTAR";

// FOLDER KHAS UNTUK VIDEO OPR (Boleh guna yang sedia ada atau auto-create)
var FOLDER_VIDEO_ID = "1l1RNAGy9jyVnFkxDvk9UMt4cTdqcDW_c"; // Ganti jika perlu, atau biarkan skrip guna Root

function getRootFolder() {
  var iter = DriveApp.getFoldersByName(NAMA_FOLDER_ROOT);
  if (iter.hasNext()) return iter.next();
  var folderRoot = DriveApp.createFolder(NAMA_FOLDER_ROOT);
  folderRoot.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folderRoot;
}

function getFolderContents(data) {
  try {
    var folderId = data.folderId;
    var folder = folderId ? DriveApp.getFolderById(folderId) : getRootFolder();
    var res = { id: folder.getId(), name: folder.getName(), parentId: null, items: [] };

    try {
      var parents = folder.getParents();
      if (parents.hasNext()) {
        var parent = parents.next();
        res.parentId = parent.getId();
      }
    } catch(e) {}

    var folders = folder.getFolders();
    while (folders.hasNext()) {
      var f = folders.next();
      res.items.push({ id: f.getId(), name: f.getName(), type: 'folder' });
    }

    var files = folder.getFiles();
    while (files.hasNext()) {
      var f = files.next();
      res.items.push({ id: f.getId(), name: f.getName(), type: 'file', url: f.getUrl(), mime: f.getMimeType() });
    }
    return respond({ success: true, data: res });
  } catch(err) {
    return respond({ success: false, error: err.message });
  }
}

function createDriveFolder(data) {
  try {
    var parent = data.parentId ? DriveApp.getFolderById(data.parentId) : getRootFolder();
    var f = parent.createFolder(data.name || "Folder Baru");
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return respond({ success: true, id: f.getId(), name: f.getName(), type: 'folder' });
  } catch(err) { return respond({ success: false, error: err.message }); }
}

function renameDriveItem(data) {
  try {
    if (data.isFolder) {
      DriveApp.getFolderById(data.id).setName(data.name);
    } else {
      DriveApp.getFileById(data.id).setName(data.name);
    }
    return respond({ success: true });
  } catch(err) { return respond({ success: false, error: err.message }); }
}

function deleteDriveItem(data) {
  try {
    if (data.isFolder) {
      DriveApp.getFolderById(data.id).setTrashed(true);
    } else {
      DriveApp.getFileById(data.id).setTrashed(true);
    }
    return respond({ success: true });
  } catch(err) { return respond({ success: false, error: err.message }); }
}

function uploadBahanDrive(data) {
  try {
    var b64 = String(data.fileData || "");
    if (b64.indexOf("base64,") !== -1) b64 = b64.split("base64,")[1];
    if (!b64) return respond({ success: false, error: "Tiada data video/bahan diterima." });

    var namaFail = String(data.fileName || ("bahan_" + new Date().getTime()));
    var jenis = String(data.mimeType || "application/pdf");
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), jenis, namaFail);

    var parent = data.parentId ? DriveApp.getFolderById(data.parentId) : getRootFolder();
    var fail = parent.createFile(blob);
    kongsiAwam(fail.getId());

    return respond({
      success: true,
      fileId: fail.getId(),
      name: fail.getName(),
      url: "https://drive.google.com/file/d/" + fail.getId() + "/view"
    });
  } catch (err) {
    return respond({ success: false, error: "Gagal memuat naik bahan: " + err });
  }
}

function kongsiAwam(fileId) {
  try {
    UrlFetchApp.fetch("https://www.googleapis.com/drive/v3/files/" + fileId + "/permissions?supportsAllDrives=true", {
      method: "post",
      contentType: "application/json; charset=UTF-8",
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      payload: JSON.stringify({ role: "reader", type: "anyone" }),
      muteHttpExceptions: true
    });
  } catch (e) {}
  try {
    DriveApp.getFileById(fileId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
}


// --- BAHAGIAN OPR & GROQ AI (DIKEKALKAN DARIPADA KOD ASAL) ---

function mulaSesiVideo(data) { /* Sila salin function ini dari kod asal anda jika mahu upload video OPR chunking */ 
  try {
    var namaFail = String(data.fileName || ("video_" + new Date().getTime() + ".mp4"));
    var jenis = String(data.mimeType || "video/mp4");
    var res = UrlFetchApp.fetch(
      "https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true",
      {
        method: "post",
        contentType: "application/json; charset=UTF-8",
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken(), "X-Upload-Content-Type": jenis },
        payload: JSON.stringify({ name: namaFail, mimeType: jenis, parents: [FOLDER_VIDEO_ID] }),
        muteHttpExceptions: true
      }
    );
    var headers = res.getAllHeaders();
    var uploadUrl = headers["Location"] || headers["location"];
    if (!uploadUrl) return respond({ success: false, error: "Drive tidak memulangkan URL muat naik." });
    return respond({ success: true, uploadUrl: uploadUrl });
  } catch (err) { return respond({ success: false, error: "Gagal memulakan sesi muat naik: " + err }); }
}

function terimaPotonganVideo(data) { /* Salin dari kod asal */
  try {
    var uploadUrl = String(data.uploadUrl || "");
    var b64 = String(data.chunk || "");
    if (b64.indexOf("base64,") !== -1) b64 = b64.split("base64,")[1];
    var bait = Utilities.base64Decode(b64);
    var mula = Number(data.start || 0), jumlah = Number(data.total || 0), hujung = mula + bait.length - 1;

    var res = UrlFetchApp.fetch(uploadUrl, {
      method: "put",
      contentType: "application/octet-stream",
      headers: { "Content-Range": "bytes " + mula + "-" + hujung + "/" + jumlah },
      payload: bait,
      muteHttpExceptions: true
    });
    var kod = res.getResponseCode();
    if (kod === 308) {
      var julat = res.getAllHeaders()["Range"] || res.getAllHeaders()["range"] || "";
      var seterusnya = julat ? parseInt(String(julat).split("-")[1], 10) + 1 : hujung + 1;
      return respond({ success: true, done: false, next: seterusnya });
    }
    if (kod === 200 || kod === 201) {
      var maklumat = {}; try { maklumat = JSON.parse(res.getContentText()); } catch (e) {}
      return respond({ success: true, done: true, fileId: maklumat.id || "" });
    }
    return respond({ success: false, error: "Drive menolak: " + res.getContentText().slice(0, 300) });
  } catch (err) { return respond({ success: false, error: "Ralat: " + err }); }
}

function siapkanVideo(data) {
  try {
    var fileId = String(data.fileId || "");
    kongsiAwam(fileId);
    return respond({ success: true, fileId: fileId, url: "https://drive.google.com/file/d/" + fileId + "/view" });
  } catch (err) { return respond({ success: false, error: err.message }); }
}

function panggilGroq(apiKey, payload, maxWords) { /* Salin function asal */
  var options = { "method": "post", "headers": { "Authorization": "Bearer " + apiKey, "Content-Type": "application/json" }, "payload": JSON.stringify(payload), "muteHttpExceptions": true };
  var response = UrlFetchApp.fetch("https://api.groq.com/openai/v1/chat/completions", options);
  var json; try { json = JSON.parse(response.getContentText()); } catch (e) { json = null; }
  if (response.getResponseCode() != 200 || !json || !json.choices) return { ok: false, error: (json && json.error && json.error.message) ? json.error.message : "Ralat API" };
  
  var teks = String(json.choices[0].message.content || "");
  teks = teks.replace(/<\s*think[^>]*>[\s\S]*?<\s*\/\s*think[^>]*>/gi, "").replace(/[*#_`>]+/g, ""); // Clean
  return { ok: true, teks: teks.trim() };
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var tindakan = String(data.action || "");

    // PENGURUSAN FAIL ROUTING
    if (tindakan === "getFolderContents") return getFolderContents(data);
    if (tindakan === "createFolder") return createDriveFolder(data);
    if (tindakan === "renameItem") return renameDriveItem(data);
    if (tindakan === "deleteItem") return deleteDriveItem(data);
    if (tindakan === "uploadBahan" || tindakan === "uploadVideo") return uploadBahanDrive(data);

    // OPR VIDEO ROUTING
    if (tindakan === "startVideoUpload") return mulaSesiVideo(data);
    if (tindakan === "finishVideoUpload") return siapkanVideo(data);
    if (tindakan === "putVideoChunk") return terimaPotonganVideo(data);
    if (tindakan === "ping") return respond({ success: true, version: VERSI_SKRIP });

    // JANA OPR (GROQ API)
    if (tindakan === "generate") {
      var prompt = String(data.prompt || "").trim();
      var maxWords = parseInt(data.maxWords, 10) || 200;
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName("apieky") || ss.getSheetByName("apikey");
      if (!sheet) return respond({ success: false, error: "Sheet 'apieky' tidak dijumpai." });
      var keys = sheet.getRange("A1:A" + sheet.getLastRow()).getValues().flat().filter(String);

      var systemPrompt = "Anda pegawai pelapor sekolah di Malaysia. Tulis laporan OPR 1 muka surat. DILARANG GUNA BAHASA INGGERIS. Tanpa format, tanpa tajuk, tanpa markdown. Tulis laporan kemas sahaja bersambung.";
      var payload = {
        "model": MODELS[0],
        "messages": [ { "role": "system", "content": systemPrompt }, { "role": "user", "content": prompt } ],
        "temperature": 0.2, "max_completion_tokens": 1500
      };

      for (var i = 0; i < keys.length; i++) {
        var hasil = panggilGroq(keys[i], payload, maxWords);
        if (hasil.ok) return respond({ success: true, text: hasil.teks });
      }
      return respond({ success: false, error: "Semua API Key gagal/habis kuota." });
    }

    return respond({ success: false, error: "Tindakan tidak dikenali." });
  } catch (error) {
    return respond({ success: false, error: error.message });
  }
}

function respond(responseObject) {
  return ContentService.createTextOutput(JSON.stringify(responseObject)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return respond({ success: true, text: "Backend Sistem Fail 3D Aktif." });
}
function doOptions(e) {
  return ContentService.createTextOutput("").setMimeType(ContentService.MimeType.TEXT);
}
