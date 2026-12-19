/**
 * ToolSlide — Thư viện Online Google Drive (Google Apps Script Web App)
 * Sử dụng thuần DriveApp (không cần bật Advanced Drive Service).
 *
 * HƯỚNG DẪN TRIỂN KHAI (5 BƯỚC):
 * 1. Tạo một thư mục gốc trên Google Drive (vd: "ToolSlide_Library"). Script sẽ tự động tạo/nhận diện cấu trúc:
 *    - Word/Songs (bài lẻ .docx) và Word/List (file ghép .docx)
 *    - Powerpoint/Songs (slide bài lẻ .pptx) và Powerpoint/List (slide ghép .pptx)
 *    Mở thư mục gốc trên trình duyệt, copy ID ở cuối đường dẫn URL (phần sau /folders/) và dán vào ROOT_FOLDER_ID bên dưới.
 * 2. Đặt mã PIN bảo vệ ghi file vào WRITE_PIN bên dưới (vd: "246810") rồi bấm Lưu (Ctrl+S).
 * 3. Bấm "Deploy" (Triển khai) -> "New deployment" (Tạo bản triển khai mới) -> chọn loại "Web app" (Ứng dụng web).
 * 4. Ở mục "Execute as" (Thực thi với tư cách) chọn "Me" (Tôi); ở mục "Who has access" (Ai có quyền truy cập) chọn "Anyone" (Bất kỳ ai).
 * 5. Bấm "Deploy", cấp quyền truy cập Drive cho script, copy "Web app URL" (/exec) và dán vào app_config.json (online_library_url) hoặc Cài đặt -> Thư viện Online trong ToolSlide.
 */

const ROOT_FOLDER_ID = "1-1FGbQnmvfBW8M3fLVHbVKS9XL2WhLR5";
const WRITE_PIN = "PASTE_WRITE_PIN_HERE";

const MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const MIME_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

function _jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function _getServiceUrl() {
  try {
    return ScriptApp.getService().getUrl() || "";
  } catch (err) {
    return "";
  }
}

function _normalizeName(name) {
  return String(name || "").trim().normalize("NFC").toLowerCase();
}

function _getKindConfig(kind) {
  const normalized = String(kind || "").trim().toLowerCase();
  if (normalized === "word") {
    return { kind: "word", folderName: "Word", ext: ".docx", mimeType: MIME_DOCX };
  }
  if (normalized === "ppt") {
    return { kind: "ppt", folderName: "Powerpoint", ext: ".pptx", mimeType: MIME_PPTX };
  }
  throw new Error("Loại thư viện không hợp lệ: " + kind);
}

function _normalizeBucket(bucket) {
  const normalized = String(bucket || "songs").trim().toLowerCase();
  if (normalized === "list") {
    return { bucket: "list", folderName: "List" };
  }
  return { bucket: "songs", folderName: "Songs" };
}

function _getRootFolder() {
  if (!ROOT_FOLDER_ID || ROOT_FOLDER_ID === "PASTE_ROOT_FOLDER_ID_HERE") {
    throw new Error("Chưa cấu hình ROOT_FOLDER_ID trong Google Apps Script.");
  }
  return DriveApp.getFolderById(ROOT_FOLDER_ID);
}

function _getOrCreateSubfolder(parent, name) {
  const targetLower = String(name || "").trim().toLowerCase();
  const folders = parent.getFolders();
  while (folders.hasNext()) {
    const folder = folders.next();
    if (!folder.isTrashed() && folder.getName().trim().toLowerCase() === targetLower) {
      return folder;
    }
  }
  return parent.createFolder(name);
}

function _getBucketFolder(kind, bucket) {
  const cfg = _getKindConfig(kind);
  const bucketCfg = _normalizeBucket(bucket);
  const kindFolder = _getOrCreateSubfolder(_getRootFolder(), cfg.folderName);
  return _getOrCreateSubfolder(kindFolder, bucketCfg.folderName);
}

function _serializeFile(file, bucket) {
  const id = file.getId();
  const bucketCfg = _normalizeBucket(bucket);
  return {
    id: id,
    name: file.getName(),
    bucket: bucketCfg.bucket,
    size: file.getSize(),
    modified_time: file.getLastUpdated().toISOString(),
    download_url: "https://drive.google.com/uc?export=download&id=" + encodeURIComponent(id),
    thumbnail_url: "https://drive.google.com/thumbnail?id=" + encodeURIComponent(id) + "&sz=w640"
  };
}

function _countBucketFiles(kind, bucket) {
  const cfg = _getKindConfig(kind);
  const folder = _getBucketFolder(cfg.kind, bucket);
  const files = folder.getFiles();
  let count = 0;

  while (files.hasNext()) {
    const file = files.next();
    if (!file.isTrashed() && file.getName().toLowerCase().endsWith(cfg.ext)) {
      count += 1;
    }
  }
  return count;
}

function _listBucketFiles(kind, bucket) {
  const cfg = _getKindConfig(kind);
  const bucketCfg = _normalizeBucket(bucket);
  const folder = _getBucketFolder(cfg.kind, bucketCfg.bucket);
  const files = folder.getFiles();
  const result = [];

  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed()) {
      continue;
    }
    const name = file.getName();
    if (!name.toLowerCase().endsWith(cfg.ext)) {
      continue;
    }
    result.push(_serializeFile(file, bucketCfg.bucket));
  }

  result.sort(function (a, b) {
    return a.name.localeCompare(b.name, "vi", { sensitivity: "base" });
  });
  return result;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || "").trim();

    if (action === "ping") {
      const wordSongsCount = _countBucketFiles("word", "songs");
      const wordListCount = _countBucketFiles("word", "list");
      const pptSongsCount = _countBucketFiles("ppt", "songs");
      const pptListCount = _countBucketFiles("ppt", "list");
      return _jsonResponse({
        ok: true,
        word_count: wordSongsCount + wordListCount,
        ppt_count: pptSongsCount + pptListCount,
        word_songs_count: wordSongsCount,
        word_list_count: wordListCount,
        ppt_songs_count: pptSongsCount,
        ppt_list_count: pptListCount
      });
    }

    if (action === "list") {
      const kind = String(params.kind || "word").trim().toLowerCase();
      const bucketCfg = _normalizeBucket(params.bucket);
      return _jsonResponse({
        ok: true,
        files: _listBucketFiles(kind, bucketCfg.bucket)
      });
    }

    if (action === "download") {
      const fileId = String(params.id || "").trim();
      if (!fileId) {
        return _jsonResponse({ ok: false, error: "Thiếu tham số id." });
      }
      const file = DriveApp.getFileById(fileId);
      if (file.isTrashed()) {
        return _jsonResponse({ ok: false, error: "File đã bị xóa." });
      }
      const blob = file.getBlob();
      return _jsonResponse({
        ok: true,
        name: file.getName(),
        mime_type: blob.getContentType(),
        content_base64: Utilities.base64Encode(blob.getBytes())
      });
    }

    if (action === "thumbnail") {
      const fileId = String(params.id || "").trim();
      if (!fileId) {
        return _jsonResponse({ ok: false, error: "Thiếu tham số id." });
      }
      const file = DriveApp.getFileById(fileId);
      if (file.isTrashed()) {
        return _jsonResponse({ ok: false, error: "no_thumbnail" });
      }
      const thumbBlob = file.getThumbnail();
      if (!thumbBlob) {
        return _jsonResponse({ ok: false, error: "no_thumbnail" });
      }
      return _jsonResponse({
        ok: true,
        mime_type: thumbBlob.getContentType() || "image/png",
        content_base64: Utilities.base64Encode(thumbBlob.getBytes())
      });
    }

    return _jsonResponse({ ok: false, error: "Action không hợp lệ: " + action });
  } catch (err) {
    return _jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(rawBody);
    const action = String(payload.action || "").trim();

    if (action !== "upload") {
      return _jsonResponse({ ok: false, error: "Action không hợp lệ: " + action });
    }

    const pin = String(payload.pin || "");
    if (!WRITE_PIN || WRITE_PIN === "PASTE_WRITE_PIN_HERE" || pin !== WRITE_PIN) {
      return _jsonResponse({
        ok: false,
        code: "invalid_pin",
        error: "Sai mã ghi file (PIN)."
      });
    }

    const cfg = _getKindConfig(payload.kind);
    const bucketCfg = _normalizeBucket(payload.bucket);
    const rawName = String(payload.filename || "").trim();
    const filename = rawName.split(/[\\/]/).pop();
    if (!filename || !filename.toLowerCase().endsWith(cfg.ext)) {
      return _jsonResponse({
        ok: false,
        error: "Tên file không hợp lệ (cần đuôi " + cfg.ext + ")."
      });
    }

    const contentBase64 = String(payload.content_base64 || "").trim();
    if (!contentBase64) {
      return _jsonResponse({ ok: false, error: "Thiếu nội dung file (content_base64)." });
    }

    const overwrite = Boolean(payload.overwrite);
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      return _jsonResponse({
        ok: false,
        error: "Hệ thống đang bận xử lý tải lên khác, vui lòng thử lại sau."
      });
    }

    try {
      const folder = _getBucketFolder(cfg.kind, bucketCfg.bucket);
      const targetNorm = _normalizeName(filename);
      const matches = [];
      const existingFiles = folder.getFiles();

      while (existingFiles.hasNext()) {
        const f = existingFiles.next();
        if (!f.isTrashed() && _normalizeName(f.getName()) === targetNorm) {
          matches.push(f);
        }
      }

      if (matches.length > 0 && !overwrite) {
        const existing = matches[0];
        return _jsonResponse({
          ok: false,
          code: "exists",
          existing: {
            id: existing.getId(),
            name: existing.getName(),
            bucket: bucketCfg.bucket,
            size: existing.getSize(),
            modified_time: existing.getLastUpdated().toISOString()
          }
        });
      }

      matches.forEach(function (f) {
        f.setTrashed(true);
      });

      const bytes = Utilities.base64Decode(contentBase64);
      const blob = Utilities.newBlob(bytes, cfg.mimeType, filename);
      const created = folder.createFile(blob);

      return _jsonResponse({
        ok: true,
        file: _serializeFile(created, bucketCfg.bucket)
      });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return _jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}
