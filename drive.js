const crypto = require("node:crypto");
const { setTimeout: pause } = require("node:timers/promises");
const { increment } = require("./monitor");

const hosts = ["sharepoint.com", "1drv.com", "onedrive.com", "sharepointonline.com", "files.1drv.com"];
const sources = hosts.map(host => "https://*." + host);
const chunkSize = 2621440;
const invalid = (message, statusCode = 400) => Object.assign(Error(message), { statusCode, publicMessage: message });

function trustedUrl(url, thumbnail = false) {
  let parsed;
  try { parsed = new URL(url); } catch { /* fail closed */ }
  if (parsed?.protocol !== "https:" || parsed.username || parsed.password || parsed.port ||
      !(thumbnail && /^[a-z0-9-]+-mediap\.svc\.ms$/.test(parsed.hostname)) &&
      !hosts.some(host => parsed.hostname.endsWith("." + host))) {
    throw invalid("OneDrive returned an unsupported file address.", 502);
  }
  return parsed.href;
}

function retryDelay(header, attempt) {
  if (header) {
    const ms = /^\d+$/.test(header) ? Number(header) * 1000 : Date.parse(header) - Date.now();
    if (Number.isFinite(ms)) return Math.max(0, ms);
  }
  return (250 + Math.random() * 250) * 2 ** attempt;
}

async function microsoftFetch(url, options = {}) {
  const read = !options.method || options.method === "GET";
  for (let attempt = 0; ; attempt++) {
    let response;
    try {
      response = await fetch(url, {
        ...options, redirect: "error", cache: "no-store", signal: AbortSignal.timeout(15000)
      });
      if (response.ok) return response;
    } catch {
      if (!read || attempt >= 2) {
        increment("graphFailures");
        throw invalid("Microsoft storage is temporarily unavailable. Please retry.", 502);
      }
    }
    increment("graphFailures");
    const delay = retryDelay(response?.headers.get("retry-after"), attempt);
    if (response?.status === 429 && (attempt >= 2 || delay > 3000)) {
      await response.body?.cancel();
      throw Object.assign(invalid("OneDrive is busy. Please retry later.",429), {
        retryAfter:String(Math.max(1,Math.ceil(delay/1000)))
      });
    }
    if (response && (attempt >= 2 || delay > 3000 ||
      !(response.status === 429 || (read && [408,500,502,503,504].includes(response.status))))) return response;
    await response?.body?.cancel();
    increment("retries");
    await pause(delay);
  }
}

// Validate bytes from storage, never a client-supplied sample. This is a file
// signature check, not antivirus or full Office-container validation.
function matchesType(data, type) {
  const starts = hex => data.subarray(0, hex.length / 2).equals(Buffer.from(hex, "hex"));
  const text = data.toString("latin1");
  switch (type) {
    case "image/jpeg": return starts("ffd8ff");
    case "image/png": return starts("89504e470d0a1a0a");
    case "image/webp": return /^RIFF....WEBP/s.test(text);
    case "image/gif": return /^GIF8[79]a/.test(text);
    case "image/heic": return /^....ftyp(heic|heix|hevc|hevx|mif1|msf1)/s.test(text);
    case "application/pdf": return text.startsWith("%PDF-");
    case "text/plain":
    case "text/csv": return !!text && !/[\x00-\x08\x0e-\x1f]|<\s*(!doctype|html|script|svg)/i.test(text);
    case "application/msword":
    case "application/vnd.ms-excel":
    case "application/vnd.ms-powerpoint": return starts("d0cf11e0a1b11ae1");
    default: return type.startsWith("application/vnd.openxmlformats-officedocument.") && starts("504b0304");
  }
}

async function verifySignature(item, type) {
  const url = trustedUrl(item["@microsoft.graph.downloadUrl"]);
  const file = await microsoftFetch(url, { headers: { Range: "bytes=0-511" } });
  if (!file.ok || !file.body) throw invalid("Cannot check the uploaded file. Please retry.", 502);
  const reader = file.body.getReader();
  const bytes = Buffer.alloc(512);
  let length = 0;
  try {
    while (length < Math.min(bytes.length, Number(item.size))) {
      const { done, value } = await reader.read();
      if (done) break;
      length += Buffer.from(value).copy(bytes, length);
    }
  } finally {
    await reader.cancel();
  }
  if (!matchesType(bytes.subarray(0, length), type)) throw invalid("The uploaded content does not match its file type.");
}

function storage({ db, graph, secret }) {
  const key = crypto.createHash("sha256").update("upload-storage:" + secret).digest();
  const mode = process.env.ONEDRIVE_UPLOAD_MODE || "auto";
  if (!["auto","direct","proxy"].includes(mode)) throw Error("Invalid ONEDRIVE_UPLOAD_MODE");

  function seal(session, id) {
    const iv = crypto.randomBytes(12);
    const cipher = crypto.createCipheriv("aes-256-gcm", key, iv);
    cipher.setAAD(Buffer.from(id));
    return Buffer.concat([iv, cipher.update(JSON.stringify(session)), cipher.final(), cipher.getAuthTag()]).toString("base64url");
  }

  function unseal(row) {
    const bytes = Buffer.from(row.details, "base64url");
    const cipher = crypto.createDecipheriv("aes-256-gcm", key, bytes.subarray(0,12));
    cipher.setAAD(Buffer.from(row.id));
    cipher.setAuthTag(bytes.subarray(-16));
    return JSON.parse(Buffer.concat([cipher.update(bytes.subarray(12,-16)), cipher.final()]));
  }

  const digest = token => crypto.createHash("sha256").update(token).digest("hex");
  async function remember(kind, session, token = crypto.randomBytes(32).toString("base64url")) {
    const id = digest(token);
    const uploadUrl = trustedUrl(session.uploadUrl);
    await db.prepare("INSERT INTO upload_sessions(id,user_id,kind,expires_at,details) VALUES(?,?,?,?,?) ON CONFLICT(id) DO NOTHING")
      .run(id, session.userId, kind, session.expiresAt, seal(session, id));
    return {
      uploadToken: token, chunkSize, expiresAt: session.expiresAt,
      ...(mode === "proxy" ? {} : {uploadUrl}), fallback: mode !== "direct"
    };
  }

  async function load(token, kind, userId) {
    if (typeof token !== "string" || token.length > 12000) throw invalid("Invalid upload session.");
    // Accept already-issued HMAC sessions until their original expiry.
    if (token.includes(".")) {
      const [body, signature, extra] = token.split(".");
      const expected = crypto.createHmac("sha256", secret).update(body).digest();
      const actual = Buffer.from(signature || "", "base64url");
      if (extra !== undefined || signature !== actual.toString("base64url") || actual.length !== expected.length || !crypto.timingSafeEqual(actual, expected)) throw invalid("Invalid upload session.");
      const legacy = JSON.parse(Buffer.from(body, "base64url"));
      if (legacy.userId !== userId || (kind === "visitations") !== Boolean(legacy.driveId) ||
          !(legacy.expiresAt > Date.now())) throw invalid("Invalid upload session.", 403);
      await remember(kind, legacy, token);
    }
    const row = await db.prepare("SELECT id,user_id,kind,state,expires_at,details FROM upload_sessions WHERE id = ?").get(digest(token));
    if (!row || row.kind !== kind || row.user_id !== userId) throw invalid("Invalid upload session.", 403);
    if (row.state !== "pending") throw invalid("This upload has already been used or cancelled.", 409);
    if (row.expires_at <= Date.now()) throw invalid("Upload expired. Select the file again.", 410);
    const session = unseal(row);
    return { ...session, id: row.id, kind, uploadUrl: trustedUrl(session.uploadUrl) };
  }

  const base = s => s.driveId ? "/drives/" + encodeURIComponent(s.driveId) : "/me/drive";
  async function itemFor(session, fileId) {
    if (fileId !== undefined && (typeof fileId !== "string" || !fileId || fileId.length > 1024 || /[\/\\?#\x00-\x1f]|^\.\.?$/.test(fileId))) {
      throw invalid("Invalid uploaded file ID.");
    }
    const itemPath = fileId ? encodeURIComponent(fileId) :
      encodeURIComponent(session.folderId) + ":/" + encodeURIComponent(session.fileName);
    const response = await graph(session, base(session) + "/items/" + itemPath +
      "?$select=id,name,size,parentReference,file,eTag,malware,@microsoft.graph.downloadUrl");
    if (response.status === 404 && !fileId) return null;
    if (!response.ok) throw invalid("Unable to verify the OneDrive upload.", 502);
    const item = await response.json();
    if (!item.id || (fileId && item.id !== fileId) || !item.file || item.name !== session.fileName ||
        item.parentReference?.id !== session.folderId ||
        (session.driveId && item.parentReference.driveId !== session.driveId)) {
      throw invalid("The uploaded file does not match its OneDrive destination.");
    }
    return item;
  }

  async function complete(token, kind, fileId, userId, receiptId, unitId) {
    const s = await load(token, kind, userId);
    if (s.receiptId !== receiptId || !fileId) throw invalid("This upload does not match the record.");
    if (s.organizationUnitId !== undefined && s.organizationUnitId !== unitId) throw invalid("Your organization assignment changed. Upload again.", 403);
    const item = await itemFor(s, fileId);
    const mime = item.file.mimeType;
    const generic = !mime || mime === "application/octet-stream" || mime === "binary/octet-stream";
    if (!generic && s.type.startsWith("image/") && mime !== s.type &&
        !(s.type === "image/heic" && mime === "image/heif")) throw invalid("Image type mismatch.");
    if (item.malware || Number(item.size) !== s.size) throw invalid("Unexpected file size or unsafe file.");
    await verifySignature(item, s.type);
    return { sessionId: s.id, fileId, driveId: s.driveId, name: s.originalName, accountEmail: s.accountEmail,
      size: s.size, type: s.type, webUrl: null, organizationUnitId: s.organizationUnitId };
  }

  async function status(session) {
    const response = await microsoftFetch(session.uploadUrl);
    if ([404,410].includes(response.status)) {
      // The final PUT may have committed even when its response was lost.
      const item = await itemFor(session);
      if (item) return { complete:true, fileId:item.id };
      throw invalid("Upload session unavailable. Try again.", 410);
    }
    if (!response.ok) throw invalid("Unable to resume upload.", 502);
    const { nextExpectedRanges } = await response.json();
    if (!nextExpectedRanges?.length) throw invalid("Missing upload progress.", 502);
    return { nextExpectedRanges };
  }

  async function chunk(req, res, session) {
    if (mode === "direct") throw invalid("Upload proxy disabled.", 403);
    const range = req.get("content-range");
    const match = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(range);
    const [,start,end,size] = match?.map(Number) || [];
    const length = end - start + 1;
    if (!match || !Buffer.isBuffer(req.body) || size !== session.size || start % 327680 ||
        end >= size || length <= 0 || length !== req.body.length || length > chunkSize ||
        (end !== size - 1 && length % 327680)) throw invalid("Invalid upload range.");
    const response = await microsoftFetch(session.uploadUrl, {
      method: "PUT", body: req.body, headers: { "Content-Length": String(length), "Content-Range": range }
    });
    if (!response.ok) {
      if (response.headers.has("retry-after")) res.set("Retry-After", response.headers.get("retry-after"));
      throw invalid("OneDrive rejected the chunk.", [416,429].includes(response.status) ? response.status : 502);
    }
    const result = await response.json();
    res.json({ complete: !!result.id, fileId: result.id || null, nextExpectedRanges: result.nextExpectedRanges });
  }

  async function cancel(session) {
    // This transition competes atomically with the INSERT transaction's claim.
    // Never delete an item supplied by the browser.
    const result = await db.prepare("UPDATE upload_sessions SET state='cancelled' WHERE id=? AND state='pending'").run(session.id);
    if (!result.changes) return;
    const response = await microsoftFetch(session.uploadUrl, { method:"DELETE" });
    if (![204,404,410].includes(response.status)) throw invalid("Could not cancel upload.", 502);
  }

  async function sweep(execute) {
    const rows = await db.prepare("SELECT * FROM upload_sessions WHERE expires_at < ? AND state IN ('pending','cancelled') ORDER BY expires_at LIMIT 100")
      .all(Date.now() - 86400000);
    const counts = { examined: rows.length, eligible: 0, cleaned: 0, retained: 0 };
    for (const row of rows) {
      try {
        const s = unseal(row);
        const item = await itemFor(s);
        if (item) {
          if (!item.eTag || !/^\d+-[a-f0-9-]{36}-/.test(s.fileName) || item.size !== s.size ||
              await db.prepare("SELECT 1 FROM receipts WHERE onedrive_file_id=? UNION ALL SELECT 1 FROM client_visitation_attachments WHERE file_id=? LIMIT 1").get(item.id,item.id)) {
            counts.retained++;
            continue;
          }
          counts.eligible++;
        }
        if (!execute) continue;
        const claim = await db.prepare("UPDATE upload_sessions SET state='cancelled' WHERE id=? AND state IN ('pending','cancelled')").run(row.id);
        if (!claim.changes) continue;
        if (item) {
          const response = await graph(s, base(s) + "/items/" + encodeURIComponent(item.id),
            {method:"DELETE",headers:{"If-Match":item.eTag}});
          if (!response.ok) throw Error();
        }
        await db.prepare("DELETE FROM upload_sessions WHERE id=? AND state='cancelled'").run(row.id);
        counts.cleaned++;
      } catch { counts.retained++; }
    }
    return counts;
  }

  async function download(req, res, session, fileId) {
    const thumbnail = req.query.thumbnail === "1";
    const path = base(session) + "/items/" + encodeURIComponent(fileId);
    const response = await graph(session, path + (thumbnail ? "/thumbnails?$select=c480x480" : "?$select=id,@microsoft.graph.downloadUrl"));
    if (!response.ok) throw invalid("Attachment unavailable. Open the attachment again to retry.", response.status === 404 ? 404 : 502);
    const item = await response.json();
    const url = thumbnail ? item.value?.[0]?.c480x480?.url : item.id === fileId && item["@microsoft.graph.downloadUrl"];
    if (!url) throw invalid("Preview unavailable. Open the original instead.", 404);
    res.set("Referrer-Policy", "no-referrer").set("Location", trustedUrl(url,thumbnail)).status(302).end();
  }

  return { remember, load, complete, status, chunk, cancel, sweep, download };
}

module.exports = { storage, microsoftFetch, sources, trustedUrl, matchesType, invalid, retryDelay };
