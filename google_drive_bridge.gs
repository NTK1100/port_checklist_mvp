/**
 * ============================================================================
 * PORTCALL DOCS - GOOGLE APPS SCRIPT WEB APP BRIDGE (google_drive_bridge.gs)
 * ============================================================================
 * CẬP NHẬT v3.1 (ES5 STRICT):
 * 1. Lưu file Database (port_checklist_backup.db) vào thư mục hệ thống ẩn riêng biệt:
 *    ".PortCall_System_DB_DoNotDelete".
 * 2. Hỗ trợ Đồng bộ 2 chiều (SYNC_FOLDER_FROM_DRIVE) + Trả về drive_owner_email & capabilities.
 * 3. Tối ưu Google Drive OCR (OCR_EXTRACT): Tạo Google Doc tạm qua Drive API v3 (create) / v2 (insert),
 *    ưu tiên xuất văn bản trực tiếp qua Drive.Files.export / UrlFetchApp (không phụ thuộc cứng vào DocumentApp),
 *    fallback sang DocumentApp nếu cần và đưa file tạm vào thùng rác trong khối finally.
 * 4. Hỗ trợ Thùng rác 2 chiều (RESTORE_FROM_TRASH & PERMANENT_DELETE).
 * ============================================================================
 */

var BRIDGE_SECRET_KEY = "PORTCALL_SECRET_2026";
var ROOT_FOLDER_NAME = "PortCall_Checklist_Storage";
var SYSTEM_DB_FOLDER_NAME = ".PortCall_System_DB_DoNotDelete";
var DB_BACKUP_FILENAME = "port_checklist_backup.db";
var BRIDGE_CAPABILITIES = ["OCR_EXTRACT", "RESTORE_FROM_TRASH", "PERMANENT_DELETE"];

/**
 * Kiểm tra trạng thái hoạt động khi mở link Web App trên trình duyệt
 */
function doGet(e) {
  var root = getOrCreateRootFolder_();
  var sysFolder = getOrCreateSystemDbFolder_();
  return jsonResponse_({
    ok: true,
    service: "PortCall Docs - Google Drive 2-Way Bridge v3.1 (OCR + Trash)",
    rootFolderName: root.getName(),
    rootFolderId: root.getId(),
    rootFolderUrl: root.getUrl(),
    systemDbFolderName: sysFolder.getName(),
    drive_owner_email: getDriveOwnerEmail_(root),
    ocrSupported: (typeof Drive !== "undefined" && Drive && Drive.Files) ? true : false,
    capabilities: BRIDGE_CAPABILITIES,
    message: "Bridge v3.1 (2-Way Sync, Drive OCR & Trash Sync) đang hoạt động."
  });
}

/**
 * Xử lý các yêu cầu đồng bộ từ FastAPI Backend
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: "Empty request body" });
    }

    var data = JSON.parse(e.postData.contents);

    // 1. Kiểm tra khóa bảo mật BRIDGE_SECRET_KEY (không phân biệt hoa thường)
    if (!data.secretKey || String(data.secretKey).trim().toUpperCase() !== BRIDGE_SECRET_KEY.toUpperCase()) {
      return jsonResponse_({ ok: false, error: "Unauthorized: Invalid BRIDGE_SECRET_KEY" });
    }

    var action = String(data.action || "").toUpperCase();
    var rootFolder = getOrCreateRootFolder_();

    // 2. Action: PING
    if (action === "PING") {
      var sysDbFolder = getOrCreateSystemDbFolder_();
      cleanupLegacyDbInRootFolder_(rootFolder);
      return jsonResponse_({
        ok: true,
        rootFolderId: rootFolder.getId(),
        rootFolderUrl: rootFolder.getUrl(),
        rootFolderName: rootFolder.getName(),
        systemDbFolderId: sysDbFolder.getId(),
        drive_owner_email: getDriveOwnerEmail_(rootFolder),
        ocrSupported: (typeof Drive !== "undefined" && Drive && Drive.Files) ? true : false,
        capabilities: BRIDGE_CAPABILITIES
      });
    }

    // 3. Action: SYNC_DB (Lưu port_checklist_backup.db vào thư mục ẩn .PortCall_System_DB_DoNotDelete)
    if (action === "SYNC_DB") {
      if (!data.dbBase64) {
        return jsonResponse_({ ok: false, error: "Missing dbBase64" });
      }
      var sysFolder = getOrCreateSystemDbFolder_();
      cleanupLegacyDbInRootFolder_(rootFolder);

      var bytes = Utilities.base64Decode(data.dbBase64);
      var blob = Utilities.newBlob(bytes, "application/x-sqlite3", DB_BACKUP_FILENAME);

      var existingFiles = sysFolder.getFilesByName(DB_BACKUP_FILENAME);
      while (existingFiles.hasNext()) {
        var oldFile = existingFiles.next();
        if (!oldFile.isTrashed()) {
          oldFile.setTrashed(true);
        }
      }

      var dbFile = sysFolder.createFile(blob);
      return jsonResponse_({
        ok: true,
        action: "SYNC_DB",
        dbFileId: dbFile.getId(),
        systemDbFolderName: SYSTEM_DB_FOLDER_NAME,
        drive_owner_email: getDriveOwnerEmail_(rootFolder),
        updatedAt: new Date().toISOString()
      });
    }

    // 4. Action: LOAD_DB (Tải port_checklist_backup.db từ .PortCall_System_DB_DoNotDelete, có fallback)
    if (action === "LOAD_DB") {
      var ownerEmailLoad = getDriveOwnerEmail_(rootFolder);
      var sysFolderLoad = getOrCreateSystemDbFolder_();
      var files = sysFolderLoad.getFilesByName(DB_BACKUP_FILENAME);
      while (files.hasNext()) {
        var f = files.next();
        if (!f.isTrashed()) {
          var dbBytes = f.getBlob().getBytes();
          var b64 = Utilities.base64Encode(dbBytes);
          return jsonResponse_({
            ok: true,
            exists: true,
            dbFileId: f.getId(),
            dbBase64: b64,
            drive_owner_email: ownerEmailLoad,
            updatedAt: f.getLastUpdated().toISOString()
          });
        }
      }

      // Nếu trong thư mục hệ thống mới chưa có nhưng thư mục gốc cũ có thì di chuyển sang thư mục ẩn
      var legacyFiles = rootFolder.getFilesByName(DB_BACKUP_FILENAME);
      while (legacyFiles.hasNext()) {
        var lf = legacyFiles.next();
        if (!lf.isTrashed()) {
          var lBytes = lf.getBlob().getBytes();
          var lB64 = Utilities.base64Encode(lBytes);
          var lBlob = Utilities.newBlob(lBytes, "application/x-sqlite3", DB_BACKUP_FILENAME);
          var migratedFile = sysFolderLoad.createFile(lBlob);
          lf.setTrashed(true);
          return jsonResponse_({
            ok: true,
            exists: true,
            dbFileId: migratedFile.getId(),
            dbBase64: lB64,
            drive_owner_email: ownerEmailLoad,
            updatedAt: migratedFile.getLastUpdated().toISOString()
          });
        }
      }

      return jsonResponse_({ ok: true, exists: false, drive_owner_email: ownerEmailLoad });
    }

    // 5. Action: CREATE_VESSEL_FOLDER
    if (action === "CREATE_VESSEL_FOLDER") {
      var folderName = data.vesselFolderName || "UNKNOWN_VESSEL";
      var vesselFolder = getOrCreateSubFolder_(rootFolder, folderName);
      return jsonResponse_({
        ok: true,
        folderId: vesselFolder.getId(),
        folderUrl: vesselFolder.getUrl(),
        folderName: vesselFolder.getName()
      });
    }

    // 6. Action: RENAME_VESSEL_FOLDER (Khi sửa tên tàu hoặc ngày ETA)
    if (action === "RENAME_VESSEL_FOLDER") {
      var targetFolder = null;
      if (data.folderId) {
        try {
          targetFolder = DriveApp.getFolderById(data.folderId);
        } catch (err) {}
      }
      if (!targetFolder && data.oldFolderName) {
        targetFolder = findSubFolder_(rootFolder, data.oldFolderName);
      }
      if (targetFolder && data.newFolderName) {
        targetFolder.setName(data.newFolderName);
        return jsonResponse_({
          ok: true,
          folderId: targetFolder.getId(),
          folderUrl: targetFolder.getUrl(),
          folderName: targetFolder.getName()
        });
      }
      return jsonResponse_({ ok: false, error: "Folder not found" });
    }

    // 7. Action: UPLOAD_DOC (Hỗ trợ subFolderName = "Hồ sơ bổ sung" giữ nguyên tên file gốc)
    if (action === "UPLOAD_DOC") {
      var vFolderName = data.vesselFolderName || "UNKNOWN_VESSEL";
      var fileName = data.fileName || "document.pdf";
      var mimeType = data.mimeType || "application/octet-stream";
      var subFolderName = data.subFolderName ? String(data.subFolderName).trim() : "";

      if (!data.fileBase64) {
        return jsonResponse_({ ok: false, error: "Missing fileBase64" });
      }

      var vFolder = getOrCreateSubFolder_(rootFolder, vFolderName);
      var targetUploadFolder = subFolderName ? getOrCreateSubFolder_(vFolder, subFolderName) : vFolder;

      var existingDocs = targetUploadFolder.getFilesByName(fileName);
      while (existingDocs.hasNext()) {
        var oldDoc = existingDocs.next();
        if (!oldDoc.isTrashed()) {
          oldDoc.setTrashed(true);
        }
      }

      var docBytes = Utilities.base64Decode(data.fileBase64);
      var docBlob = Utilities.newBlob(docBytes, mimeType, fileName);
      var savedFile = targetUploadFolder.createFile(docBlob);

      return jsonResponse_({
        ok: true,
        fileId: savedFile.getId(),
        viewUrl: savedFile.getUrl(),
        folderId: vFolder.getId(),
        folderUrl: vFolder.getUrl(),
        subFolderId: targetUploadFolder.getId(),
        subFolderUrl: targetUploadFolder.getUrl(),
        subFolderName: subFolderName
      });
    }

    // 8. Action: SYNC_FOLDER_FROM_DRIVE (Quét cả thư mục tàu và thư mục con "Hồ sơ bổ sung")
    if (action === "SYNC_FOLDER_FROM_DRIVE") {
      var syncSub = null;
      if (data.folderId) {
        try {
          syncSub = DriveApp.getFolderById(data.folderId);
          if (syncSub.isTrashed()) syncSub = null;
        } catch (err) {
          syncSub = null;
        }
      }
      if (!syncSub && data.vesselFolderName) {
        syncSub = getOrCreateSubFolder_(rootFolder, data.vesselFolderName);
      }
      if (!syncSub) {
        return jsonResponse_({ ok: false, error: "Vessel folder not found on Google Drive" });
      }

      var knownIds = data.knownFileIds || [];
      var knownMap = {};
      for (var k = 0; k < knownIds.length; k++) {
        knownMap[String(knownIds[k])] = true;
      }

      var resultFiles = [];
      var scanTargets = [{ folder: syncSub, subFolderName: "" }];
      var suppSub = findSubFolder_(syncSub, "Hồ sơ bổ sung");
      if (suppSub) {
        scanTargets.push({ folder: suppSub, subFolderName: "Hồ sơ bổ sung" });
      }

      for (var sIdx = 0; sIdx < scanTargets.length; sIdx++) {
        var targetObj = scanTargets[sIdx];
        var folderFiles = targetObj.folder.getFiles();
        while (folderFiles.hasNext()) {
          var df = folderFiles.next();
          if (df.isTrashed()) continue;
          var fId = df.getId();
          var fName = df.getName();
          var fSize = df.getSize();
          var item = {
            fileId: fId,
            fileName: fName,
            mimeType: df.getMimeType(),
            size: fSize,
            viewUrl: df.getUrl(),
            subFolderName: targetObj.subFolderName,
            updatedAt: df.getLastUpdated().toISOString()
          };

          if (!knownMap[fId] && fSize <= 15 * 1024 * 1024) {
            try {
              item.fileBase64 = Utilities.base64Encode(df.getBlob().getBytes());
            } catch (readErr) {
              item.readError = String(readErr);
            }
          }
          resultFiles.push(item);
        }
      }

      return jsonResponse_({
        ok: true,
        folderId: syncSub.getId(),
        folderUrl: syncSub.getUrl(),
        folderName: syncSub.getName(),
        files: resultFiles
      });
    }

    // 9. Action: DOWNLOAD_DOC
    if (action === "DOWNLOAD_DOC") {
      if (!data.fileId) {
        return jsonResponse_({ ok: false, error: "Missing fileId" });
      }
      var dlFile = DriveApp.getFileById(data.fileId);
      var dlB64 = Utilities.base64Encode(dlFile.getBlob().getBytes());
      return jsonResponse_({
        ok: true,
        fileId: dlFile.getId(),
        fileName: dlFile.getName(),
        viewUrl: dlFile.getUrl(),
        fileBase64: dlB64
      });
    }

    // 10. Action: RENAME_DOC (Đổi tên và/hoặc chuyển vào thư mục con "Hồ sơ bổ sung" trên Drive)
    if (action === "RENAME_DOC") {
      if (!data.fileId || !data.newFileName) {
        return jsonResponse_({ ok: false, error: "Missing fileId or newFileName" });
      }
      var rnFile = DriveApp.getFileById(data.fileId);
      var targetSubName = data.targetSubFolderName ? String(data.targetSubFolderName).trim() : "";

      if (targetSubName) {
        var parentVesselFolder = null;
        if (data.vesselFolderName) {
          parentVesselFolder = getOrCreateSubFolder_(rootFolder, data.vesselFolderName);
        } else {
          var curParents = rnFile.getParents();
          if (curParents.hasNext()) parentVesselFolder = curParents.next();
        }
        if (parentVesselFolder) {
          var destSubFolder = getOrCreateSubFolder_(parentVesselFolder, targetSubName);
          if (data.replaceExistingInFolder) {
            var existingInSub = destSubFolder.getFilesByName(data.newFileName);
            while (existingInSub.hasNext()) {
              var subDup = existingInSub.next();
              if (subDup.getId() !== rnFile.getId() && !subDup.isTrashed()) {
                subDup.setTrashed(true);
              }
            }
          }
          if (typeof rnFile.moveTo === "function") {
            rnFile.moveTo(destSubFolder);
          }
        }
      } else if (data.replaceExistingInFolder) {
        var parents = rnFile.getParents();
        while (parents.hasNext()) {
          var pFolder = parents.next();
          var dupFiles = pFolder.getFilesByName(data.newFileName);
          while (dupFiles.hasNext()) {
            var dup = dupFiles.next();
            if (dup.getId() !== rnFile.getId() && !dup.isTrashed()) {
              dup.setTrashed(true);
            }
          }
        }
      }

      rnFile.setName(data.newFileName);
      return jsonResponse_({
        ok: true,
        fileId: rnFile.getId(),
        fileName: rnFile.getName(),
        viewUrl: rnFile.getUrl()
      });
    }

    // 11. Action: DELETE_DOC
    if (action === "DELETE_DOC") {
      if (data.fileId) {
        try {
          DriveApp.getFileById(data.fileId).setTrashed(true);
          return jsonResponse_({ ok: true, deletedFileId: data.fileId });
        } catch (err) {}
      }
      if (data.vesselFolderName && data.fileName) {
        var subDel = findSubFolder_(rootFolder, data.vesselFolderName);
        if (subDel) {
          var searchFolder = subDel;
          if (data.subFolderName) {
            var nestedSub = findSubFolder_(subDel, data.subFolderName);
            if (nestedSub) searchFolder = nestedSub;
          }
          var delFiles = searchFolder.getFilesByName(data.fileName);
          while (delFiles.hasNext()) {
            delFiles.next().setTrashed(true);
          }
        }
      }
      return jsonResponse_({ ok: true });
    }

    // 12. Action: CLEAR_VESSEL_FOLDER (Xóa file trong thư mục tàu và thư mục con Hồ sơ bổ sung)
    if (action === "CLEAR_VESSEL_FOLDER") {
      var subClear = data.folderId
        ? DriveApp.getFolderById(data.folderId)
        : findSubFolder_(rootFolder, data.vesselFolderName || "");
      if (subClear) {
        var cFiles = subClear.getFiles();
        while (cFiles.hasNext()) {
          cFiles.next().setTrashed(true);
        }
        var childFolders = subClear.getFolders();
        while (childFolders.hasNext()) {
          var cf = childFolders.next();
          var cfFiles = cf.getFiles();
          while (cfFiles.hasNext()) {
            cfFiles.next().setTrashed(true);
          }
        }
      }
      return jsonResponse_({ ok: true });
    }

    // 13. Action: DELETE_VESSEL_FOLDER (Đưa vào Thùng rác Drive - Soft Delete)
    if (action === "DELETE_VESSEL_FOLDER") {
      if (data.folderId) {
        try {
          DriveApp.getFolderById(data.folderId).setTrashed(true);
          return jsonResponse_({ ok: true });
        } catch (err) {}
      }
      if (data.vesselFolderName) {
        var subFolderDel = findSubFolder_(rootFolder, data.vesselFolderName);
        if (subFolderDel) {
          subFolderDel.setTrashed(true);
        }
      }
      return jsonResponse_({ ok: true });
    }

    // 14. Action: OCR_EXTRACT (Google Drive OCR v3/v2 - Đọc text qua export không phụ thuộc cứng DocumentApp)
    if (action === "OCR_EXTRACT") {
      var ocrB64 = data.fileBase64 || data.file_base64 || "";
      var ocrName = data.fileName || data.filename || "ocr_input.jpg";
      var ocrMime = data.mimeType || data.mime_type || "image/jpeg";

      if (!ocrB64) {
        return jsonResponse_({ ok: false, action: "OCR_EXTRACT", error: "Missing file_base64 for OCR_EXTRACT" });
      }
      if (typeof Drive === "undefined" || !Drive || !Drive.Files) {
        return jsonResponse_({
          ok: false,
          action: "OCR_EXTRACT",
          error: "Drive Advanced Service (Google Drive API) chưa được bật trong Apps Script Services (+)."
        });
      }

      var ocrBytes = Utilities.base64Decode(ocrB64);
      var ocrBlob = Utilities.newBlob(ocrBytes, ocrMime, ocrName);
      var tmpDocName = "__PortCall_OCR_Tmp_" + (new Date().getTime()) + "_" + ocrName;
      var createdDoc = null;
      var createdDocId = "";
      var ocrApiVersion = "unknown";

      try {
        if (typeof Drive.Files.create === "function") {
          ocrApiVersion = "v3";
          createdDoc = Drive.Files.create(
            { name: tmpDocName, mimeType: "application/vnd.google-apps.document" },
            ocrBlob,
            { ocrLanguage: "vi" }
          );
        } else if (typeof Drive.Files.insert === "function") {
          ocrApiVersion = "v2";
          createdDoc = Drive.Files.insert(
            { title: tmpDocName, mimeType: "application/vnd.google-apps.document" },
            ocrBlob,
            { ocr: true, ocrLanguage: "vi" }
          );
        } else {
          return jsonResponse_({
            ok: false,
            action: "OCR_EXTRACT",
            error: "Drive.Files không hỗ trợ create (v3) hoặc insert (v2)."
          });
        }

        createdDocId = createdDoc && createdDoc.id ? String(createdDoc.id) : "";
        if (!createdDocId) {
          return jsonResponse_({
            ok: false,
            action: "OCR_EXTRACT",
            error: "Không tạo được Google Doc tạm để chạy OCR."
          });
        }

        var readRes = readGoogleDocPlainText_(createdDocId);
        var extractedText = readRes.text || "";

        return jsonResponse_({
          ok: true,
          action: "OCR_EXTRACT",
          engine: "google_drive_ocr",
          apiVersion: ocrApiVersion,
          readMethod: readRes.method || "drive_export",
          text: extractedText,
          char_count: extractedText.length,
          charCount: extractedText.length
        });
      } catch (ocrErr) {
        var ocrErrMsg = (ocrErr && ocrErr.message) ? String(ocrErr.message) : String(ocrErr);
        return jsonResponse_({
          ok: false,
          action: "OCR_EXTRACT",
          error: ocrErrMsg
        });
      } finally {
        if (createdDocId) {
          try {
            DriveApp.getFileById(createdDocId).setTrashed(true);
          } catch (trashTmpErr) {
            permanentlyRemoveOrTrashById_(createdDocId, false);
          }
        }
      }
    }

    // 15. Action: RESTORE_FROM_TRASH (Khôi phục file hoặc thư mục tàu từ Thùng rác Drive)
    if (action === "RESTORE_FROM_TRASH") {
      var restoredIds = [];
      var restoredUrl = "";

      if (data.folderId) {
        try {
          var rfFolder = DriveApp.getFolderById(data.folderId);
          rfFolder.setTrashed(false);
          restoredIds.push(rfFolder.getId());
          restoredUrl = rfFolder.getUrl();
        } catch (rfErr) {}
      }

      if (data.fileId) {
        try {
          var rfFile = DriveApp.getFileById(data.fileId);
          rfFile.setTrashed(false);
          restoredIds.push(rfFile.getId());
          if (!restoredUrl) restoredUrl = rfFile.getUrl();
        } catch (rfFileErr) {}
      }

      if (data.fileIds && data.fileIds.length) {
        for (var rIdx = 0; rIdx < data.fileIds.length; rIdx++) {
          var cid = String(data.fileIds[rIdx] || "").trim();
          if (!cid) continue;
          try {
            DriveApp.getFileById(cid).setTrashed(false);
            restoredIds.push(cid);
          } catch (rcErr) {}
        }
      }

      return jsonResponse_({
        ok: true,
        action: "RESTORE_FROM_TRASH",
        restoredIds: restoredIds,
        viewUrl: restoredUrl
      });
    }

    // 16. Action: PERMANENT_DELETE (Xóa vĩnh viễn file/thư mục khỏi Google Drive; fallback giữ trong Trash nếu chưa bật Drive API)
    if (action === "PERMANENT_DELETE") {
      var targetIds = [];
      if (data.folderId) targetIds.push({ id: String(data.folderId), isFolder: true });
      if (data.fileId) targetIds.push({ id: String(data.fileId), isFolder: false });
      if (data.folderIds && data.folderIds.length) {
        for (var pfi = 0; pfi < data.folderIds.length; pfi++) {
          if (data.folderIds[pfi]) targetIds.push({ id: String(data.folderIds[pfi]), isFolder: true });
        }
      }
      if (data.fileIds && data.fileIds.length) {
        for (var pdi = 0; pdi < data.fileIds.length; pdi++) {
          if (data.fileIds[pdi]) targetIds.push({ id: String(data.fileIds[pdi]), isFolder: false });
        }
      }

      var permCount = 0;
      var fallbackCount = 0;
      for (var tIdx = 0; tIdx < targetIds.length; tIdx++) {
        var entry = targetIds[tIdx];
        var removedHard = permanentlyRemoveOrTrashById_(entry.id, entry.isFolder);
        if (removedHard) {
          permCount++;
        } else {
          fallbackCount++;
        }
      }

      return jsonResponse_({
        ok: true,
        action: "PERMANENT_DELETE",
        permanentlyDeleted: permCount,
        fallbackTrashed: fallbackCount
      });
    }

    return jsonResponse_({ ok: false, error: "Unsupported action: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tìm hoặc tạo thư mục gốc PortCall_Checklist_Storage trên Google Drive
 */
function getOrCreateRootFolder_() {
  var folders = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  while (folders.hasNext()) {
    var f = folders.next();
    if (!f.isTrashed()) {
      return f;
    }
  }
  return DriveApp.createFolder(ROOT_FOLDER_NAME);
}

/**
 * Tìm hoặc tạo thư mục hệ thống ẩn .PortCall_System_DB_DoNotDelete để lưu port_checklist_backup.db
 */
function getOrCreateSystemDbFolder_() {
  var folders = DriveApp.getFoldersByName(SYSTEM_DB_FOLDER_NAME);
  while (folders.hasNext()) {
    var f = folders.next();
    if (!f.isTrashed()) {
      return f;
    }
  }
  return DriveApp.createFolder(SYSTEM_DB_FOLDER_NAME);
}

/**
 * Dọn dẹp file port_checklist_backup.db cũ nếu còn nằm trong PortCall_Checklist_Storage
 */
function cleanupLegacyDbInRootFolder_(rootFolder) {
  try {
    var oldDbs = rootFolder.getFilesByName(DB_BACKUP_FILENAME);
    while (oldDbs.hasNext()) {
      var f = oldDbs.next();
      if (!f.isTrashed()) {
        f.setTrashed(true);
      }
    }
  } catch (e) {}
}

/**
 * Tìm thư mục con theo tên trong thư mục gốc
 */
function findSubFolder_(parentFolder, subName) {
  if (!subName) return null;
  var folders = parentFolder.getFoldersByName(subName);
  while (folders.hasNext()) {
    var f = folders.next();
    if (!f.isTrashed()) {
      return f;
    }
  }
  return null;
}

/**
 * Tìm hoặc tạo thư mục con theo tên tàu (VD: 2026-10-27_MV_BINH_HOA)
 */
function getOrCreateSubFolder_(parentFolder, subName) {
  var existing = findSubFolder_(parentFolder, subName);
  if (existing) return existing;
  return parentFolder.createFolder(subName);
}

/**
 * Xóa vĩnh viễn file/thư mục qua Drive Advanced Service (v3 delete / v2 remove).
 * Nếu chưa bật Drive API, fallback an toàn sang setTrashed(true).
 */
function permanentlyRemoveOrTrashById_(itemId, isFolder) {
  if (!itemId) return false;
  try {
    if (typeof Drive !== "undefined" && Drive && Drive.Files) {
      if (typeof Drive.Files.delete === "function") {
        Drive.Files.delete(itemId);
        return true;
      }
      if (typeof Drive.Files.remove === "function") {
        Drive.Files.remove(itemId);
        return true;
      }
    }
  } catch (hardErr) {}

  try {
    if (isFolder) {
      DriveApp.getFolderById(itemId).setTrashed(true);
    } else {
      DriveApp.getFileById(itemId).setTrashed(true);
    }
  } catch (trashErr) {}
  return false;
}

/**
 * Đọc nội dung văn bản thuần (text/plain) từ Google Doc tạm sau khi Drive OCR chuyển đổi:
 * - Ưu tiên 1: Drive.Files.export(docId, "text/plain") (không cần quyền DocumentApp).
 * - Ưu tiên 2: UrlFetchApp gọi trực tiếp Drive REST v3 export?mimeType=text/plain bằng OAuth token.
 * - Fallback cuối: DocumentApp.openById(docId).getBody().getText().
 * Nếu cả 3 cách đều lỗi thì ném lỗi cụ thể ra ngoài (không nuốt lỗi trả chuỗi rỗng).
 */
function readGoogleDocPlainText_(docId) {
  var errors = [];

  // Cách 1: Drive Advanced Service export trực tiếp
  if (typeof Drive !== "undefined" && Drive && Drive.Files && typeof Drive.Files.export === "function") {
    try {
      var expRes = Drive.Files.export(docId, "text/plain");
      var expText = "";
      if (typeof expRes === "string") {
        expText = expRes;
      } else if (expRes && typeof expRes.getDataAsString === "function") {
        expText = expRes.getDataAsString("UTF-8");
      } else if (expRes !== null && expRes !== undefined) {
        expText = String(expRes);
      }
      expText = expText.replace(/^\uFEFF/, "");
      return { text: expText, method: "drive_files_export" };
    } catch (e1) {
      errors.push("Drive.Files.export: " + ((e1 && e1.message) ? e1.message : String(e1)));
    }
  }

  // Cách 2: UrlFetchApp gọi thẳng Drive v3 export endpoint (không cần scope DocumentApp)
  try {
    var exportUrl = "https://www.googleapis.com/drive/v3/files/" + encodeURIComponent(docId) + "/export?mimeType=text%2Fplain";
    var resp = UrlFetchApp.fetch(exportUrl, {
      method: "get",
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code >= 200 && code < 300) {
      var fetchedText = String(resp.getContentText("UTF-8") || "").replace(/^\uFEFF/, "");
      return { text: fetchedText, method: "urlfetch_drive_export" };
    }
    errors.push("UrlFetchApp export HTTP " + code + ": " + String(resp.getContentText("UTF-8") || "").slice(0, 180));
  } catch (e2) {
    errors.push("UrlFetchApp export: " + ((e2 && e2.message) ? e2.message : String(e2)));
  }

  // Cách 3: Fallback DocumentApp (chỉ chạy nếu 2 cách trên đều thất bại)
  try {
    var gdoc = DocumentApp.openById(docId);
    var bodyText = String(gdoc.getBody().getText() || "").replace(/^\uFEFF/, "");
    return { text: bodyText, method: "document_app_fallback" };
  } catch (e3) {
    errors.push("DocumentApp: " + ((e3 && e3.message) ? e3.message : String(e3)));
  }

  throw new Error("Không đọc được nội dung Google Doc OCR (" + errors.join(" | ") + ")");
}

/**
 * Lấy email chủ sở hữu Google Drive đang kết nối (Session user hoặc chủ sở hữu rootFolder)
 */
function getDriveOwnerEmail_(rootFolder) {
  var email = "";
  try {
    email = String(Session.getEffectiveUser().getEmail() || "").trim();
  } catch (e1) {}
  if (!email && rootFolder) {
    try {
      var owner = rootFolder.getOwner();
      if (owner && typeof owner.getEmail === "function") {
        email = String(owner.getEmail() || "").trim();
      }
    } catch (e2) {}
  }
  if (!email) {
    try {
      email = String(Session.getActiveUser().getEmail() || "").trim();
    } catch (e3) {}
  }
  return email;
}

/**
 * Trả về JSON Output chuẩn cho FastAPI
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
