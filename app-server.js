require("dotenv").config();

const crypto = require("node:crypto");
const path = require("node:path");
const ExcelJS = require("exceljs");
const express = require("express");
const { rateLimit } = require("express-rate-limit");
const helmet = require("helmet");
let ReceiptDatabase;

const app = express();
// Vercel's API function imports this app; local development uses start().
const port = Number(process.env.PORT || 3000);
const bootstrapPassword = process.env.ACCOUNTING_PASSWORD;
const sessionSecret = process.env.SESSION_SECRET;
const isRender = process.env.RENDER === "true";
const isProduction = isRender || process.env.NODE_ENV === "production" || Boolean(process.env.VERCEL);
const sessionCookie = "receipt_session";
const bootstrapUsername = (process.env.ADMIN_USERNAME || "admin").trim();
const permissions = [
  { key: "receipts:create", label: "Create receipts" },
  { key: "receipts:read_own", label: "View own receipts" },
  { key: "receipts:read_all", label: "View all receipts" },
  { key: "receipts:edit_own", label: "Edit own receipts" },
  { key: "receipts:edit_all", label: "Edit all receipts" },
  { key: "receipts:delete_own", label: "Delete own receipts" },
  { key: "receipts:delete_all", label: "Delete all receipts" },
  { key: "receipts:export", label: "Export receipts to Excel" },
  { key: "users:manage", label: "Manage user accounts" },
  { key: "groups:manage", label: "Manage user groups and permissions" },
  { key: "fields:manage", label: "Manage custom receipt fields" },
  { key: "particulars:manage", label: "Manage receipt particulars" },
  { key: "visitations:create", label: "Create client visitation proofs" },
  { key: "visitations:read_own", label: "View own client visitation proofs" },
  { key: "visitations:read_all", label: "View all client visitation proofs" },
  { key: "visitations:filter", label: "Filter client visitation proofs" },
  { key: "visitations:delete_own", label: "Delete own client visitation proofs" },
  { key: "visitations:delete_all", label: "Delete any client visitation proof" },
  { key: "visitations:settings_manage", label: "Manage client visitation setup" }
];
const validPermissionKeys = new Set(permissions.map((permission) => permission.key));

let database;
let storageInitialization;
let startupError = null;

try {
  if (!bootstrapPassword) throw new Error("ACCOUNTING_PASSWORD must be set to the initial admin password.");
  if (!sessionSecret || sessionSecret.length < 32) throw new Error("SESSION_SECRET must be set to a value at least 32 characters long.");
  if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error("PORT must be an integer between 0 and 65535.");
  if (!/^[A-Za-z0-9._-]{3,40}$/.test(bootstrapUsername)) {
    throw new Error("ADMIN_USERNAME must be 3-40 characters: letters, numbers, dots, dashes, or underscores.");
  }
  ({ ReceiptDatabase } = require("./db"));
  database = new ReceiptDatabase();
} catch (error) {
  startupError = error;
  console.error("Receipt Recorder configuration failed.");
}
if (process.env.VERCEL) app.set("trust proxy", 1);

const defaultGroups = [
  {
    name: "System Admin",
    description: "Manage all users, groups, settings, and receipt records.",
    permissions: permissions.map((permission) => permission.key),
    isSystem: true
  },
  {
    name: "Field Officer",
    description: "Create receipts and client visitation proofs, and view records entered by this user.",
    permissions: [
      "receipts:create", "receipts:read_own",
      "visitations:create", "visitations:read_own", "visitations:delete_own"
    ],
    isSystem: true
  },
  {
    name: "Accounting",
    description: "View all receipts and export filtered reports to Excel.",
    permissions: ["receipts:read_all", "receipts:export"],
    isSystem: true
  }
];

const scrypt = require("node:util").promisify(crypto.scrypt);
async function hashPassword(password, salt = crypto.randomBytes(16).toString("hex")) {
  const hash = (await scrypt(password, salt, 64)).toString("hex");
  return { salt, hash };
}

function findUserById(userId) {
  return database.prepare(`
    SELECT u.id, u.username, u.display_name, u.group_id, u.active,
      u.must_change_password, u.session_version,
      g.name AS group_name, g.permissions_json
    FROM users u JOIN groups g ON g.id = u.group_id
    WHERE u.id = ?
  `).get(userId);
}

async function initializeStorage(migrate = false) {
  if (database.remote && !migrate) return;
  await database.initialize();
  await database.prepare(`
    INSERT OR IGNORE INTO organization_units (name, unit_type)
    VALUES ('Head Office', 'head_office')
  `).run();
  for (const [sortOrder, label] of ["Repairs", "Meals", "Registration", "Others"].entries()) {
    await database.prepare(`
      INSERT OR IGNORE INTO receipt_particulars (label, sort_order)
      VALUES (?, ?)
    `).run(label, sortOrder);
  }
  for (const group of defaultGroups) {
    await database.prepare(`
      INSERT OR IGNORE INTO groups (name, description, permissions_json, is_system)
      VALUES (@name, @description, @permissions_json, @is_system)
    `).run({
      name: group.name,
      description: group.description,
      permissions_json: JSON.stringify(group.permissions),
      is_system: group.isSystem ? 1 : 0
    });
  }
  const adminGroup = await database.prepare(
    "SELECT id FROM groups WHERE name = 'System Admin'"
  ).get();
  const visitationSettings = await database.prepare(
    "SELECT id FROM client_visitation_settings WHERE id = 1"
  ).get();
  if (!visitationSettings) {
    await database.prepare(
      "INSERT INTO client_visitation_settings (id, share_url, drive_id, folder_id, folder_name) VALUES (1, '', '', '', '')"
    ).run();
  }
  for (const [sortOrder, label] of ["Head Office", "Branch 1", "Branch 2"].entries()) {
    await database.prepare(`
      INSERT OR IGNORE INTO client_visitation_branches (name, sort_order)
      VALUES (?, ?)
    `).run(label, sortOrder);
  }
  if (!await database.prepare("SELECT id FROM users WHERE username = ? COLLATE NOCASE").get(bootstrapUsername)) {
    const password = await hashPassword(bootstrapPassword);
    await database.prepare(`
      INSERT INTO users (username, display_name, password_salt, password_hash, group_id)
      VALUES (?, 'System Administrator', ?, ?, ?)
    `).run(bootstrapUsername, password.salt, password.hash, adminGroup.id);
  }
}

function safeUser(row) {
  return {
    id: row.id,
    username: row.username,
    displayName: row.display_name,
    groupId: row.group_id,
    groupName: row.group_name,
    active: Boolean(row.active),
    mustChangePassword: Boolean(row.must_change_password),
    permissions: JSON.parse(row.permissions_json)
  };
}

function ensureStorageInitialized() {
  if (startupError) return Promise.reject(startupError);
  if (!storageInitialization) {
    storageInitialization = initializeStorage().catch((error) => {
      storageInitialization = undefined;
      startupError = error;
      console.error("Receipt Recorder storage initialization failed.");
      throw error;
    });
  }
  return storageInitialization;
}

function signSession(userId, expiry, sessionVersion) {
  return crypto.createHmac("sha256", sessionSecret)
    .update(`${userId}.${expiry}.${sessionVersion}`)
    .digest("base64url");
}

async function authenticate(request, _response, next) {
  const token = request.cookies?.[sessionCookie];
  if (token) {
    const [userIdText, expiryText, sessionVersionText, signature] = token.split(".");
    const userId = Number(userIdText);
    const expiry = Number(expiryText);
    const sessionVersion = Number(sessionVersionText);
    if (Number.isSafeInteger(userId) && Number.isSafeInteger(expiry) &&
        Number.isSafeInteger(sessionVersion) && expiry > Date.now() && signature) {
      const expected = Buffer.from(signSession(userId, expiry, sessionVersion));
      const actual = Buffer.from(signature);
      if (actual.length === expected.length && crypto.timingSafeEqual(actual, expected)) {
        const row = await findUserById(userId);
        if (row?.active && row.session_version === sessionVersion) { request.user = safeUser(row); request.sessionVersion = sessionVersion; }
      }
    }
  }
  next();
}

function requireAuth(request, response, next) {
  if (!request.user) return response.status(401).json({ error: "Sign in to continue." });
  next();
}

function requirePermission(permission) {
  return (request, response, next) => {
    if (!request.user) return response.status(401).json({ error: "Sign in to continue." });
    if (!request.user.permissions.includes(permission)) {
      return response.status(403).json({ error: "Your user group does not have permission to do that." });
    }
    next();
  };
}


// Use the least-privileged delegated file scope without tenant-wide file access.
const MICROSOFT_SCOPES = "offline_access User.Read Files.ReadWrite";
const MICROSOFT_AUTHORITY = "https://login.microsoftonline.com/organizations/oauth2/v2.0";
const MAX_RECEIPT_IMAGE_BYTES = 15 * 1024 * 1024;
const MAX_RECEIPT_IMAGE_CHUNK_BYTES = 2.5 * 1024 * 1024;
const MAX_LEGACY_RECEIPT_IMAGE_BYTES = 3 * 1024 * 1024;
const receiptAttachmentTypes = new Map([
  [".jpg", { type: "image/jpeg", acceptedTypes: ["image/jpeg"] }],
  [".jpeg", { type: "image/jpeg", acceptedTypes: ["image/jpeg"] }],
  [".png", { type: "image/png", acceptedTypes: ["image/png"] }],
  [".webp", { type: "image/webp", acceptedTypes: ["image/webp"] }],
  [".gif", { type: "image/gif", acceptedTypes: ["image/gif"] }],
  [".pdf", { type: "application/pdf", acceptedTypes: ["application/pdf"] }],
  [".doc", { type: "application/msword", acceptedTypes: ["application/msword"] }],
  [".docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    acceptedTypes: ["application/vnd.openxmlformats-officedocument.wordprocessingml.document"]
  }],
  [".xls", { type: "application/vnd.ms-excel", acceptedTypes: ["application/vnd.ms-excel"] }],
  [".xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    acceptedTypes: [
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "application/vnd.ms-excel"
    ]
  }],
  [".ppt", { type: "application/vnd.ms-powerpoint", acceptedTypes: ["application/vnd.ms-powerpoint"] }],
  [".pptx", {
    type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    acceptedTypes: ["application/vnd.openxmlformats-officedocument.presentationml.presentation"]
  }],
  [".txt", { type: "text/plain", acceptedTypes: ["text/plain"] }],
  [".csv", { type: "text/csv", acceptedTypes: ["text/csv", "application/vnd.ms-excel"] }]
]);
const receiptAttachmentExtensions = [...receiptAttachmentTypes.keys()];

function validateReceiptAttachment(name, type, size) {
  if (!Number.isSafeInteger(size) || size < 1 || size > MAX_RECEIPT_IMAGE_BYTES) {
    throw imageInputError("Receipt attachments must be 15 MB or smaller.");
  }
  if (typeof name !== "string" || !name.trim() || name.length > 255) {
    throw imageInputError("Choose a valid attachment file.");
  }
  const extension = path.extname(name).toLowerCase();
  const supported = receiptAttachmentTypes.get(extension);
  if (!supported || (type && !supported.acceptedTypes.includes(type))) {
    throw imageInputError(
      `Choose a supported attachment (${receiptAttachmentExtensions.join(", ")}).`
    );
  }
  return supported;
}
function imageInputError(message, statusCode = 400) {
  return invalid(message, statusCode);
}
function microsoftRedirectUri(request) {
  const base = (process.env.APP_URL || `${request.protocol}://${request.get("host")}`).replace(/\/$/, "");
  return `${base}/api/onedrive/callback`;
}
async function getOneDriveAuth() {
  return database.prepare("SELECT access_token, refresh_token, expires_at, account_email FROM onedrive_auth WHERE id = 1").get();
}
function normalizeOneDriveAccountEmail(accountEmail) {
  return String(accountEmail || "").trim().toLowerCase();
}
async function getOneDriveAccountAuth(accountEmail) {
  return database.prepare(`
    SELECT access_token, refresh_token, expires_at, account_email
    FROM onedrive_accounts WHERE account_email = ?
  `).get(normalizeOneDriveAccountEmail(accountEmail));
}
async function saveOneDriveAccountTokens(tokens, accountEmail, fallbackRefreshToken = null) {
  const normalizedEmail = normalizeOneDriveAccountEmail(accountEmail);
  const existing = await getOneDriveAccountAuth(normalizedEmail);
  const values = {
    account_email: normalizedEmail,
    access_token: tokens.access_token,
    refresh_token: tokens.refresh_token || fallbackRefreshToken || existing?.refresh_token,
    expires_at: tokens.expires_at || Date.now() + Number(tokens.expires_in || 3600) * 1000
  };
  if (!normalizedEmail || !values.refresh_token) {
    throw new Error("Microsoft did not return a refresh token. Reconnect and approve offline access.");
  }
  await database.prepare(`
    INSERT INTO onedrive_accounts (account_email, access_token, refresh_token, expires_at)
    VALUES (@account_email, @access_token, @refresh_token, @expires_at)
    ON CONFLICT (account_email) DO UPDATE SET
      access_token = excluded.access_token,
      refresh_token = excluded.refresh_token,
      expires_at = excluded.expires_at,
      updated_at = CURRENT_TIMESTAMP
    RETURNING account_email
  `).get(values);
  return values;
}
async function storeOneDriveTokens(tokens, accountEmail, preserveExistingRefreshToken = true) {
  const existing = await getOneDriveAuth();
  const normalizedEmail = normalizeOneDriveAccountEmail(accountEmail);
  if (existing && normalizeOneDriveAccountEmail(existing.account_email) !== normalizedEmail) {
    await database.prepare(`
      INSERT INTO onedrive_accounts (account_email, access_token, refresh_token, expires_at)
      VALUES (LOWER(@account_email), @access_token, @refresh_token, @expires_at)
      ON CONFLICT (account_email) DO NOTHING
      RETURNING account_email
    `).get(existing);
  }
  const currentAccount = normalizeOneDriveAccountEmail(existing?.account_email) === normalizedEmail;
  const accountValues = await saveOneDriveAccountTokens(
    tokens,
    normalizedEmail,
    preserveExistingRefreshToken && currentAccount ? existing?.refresh_token : null
  );
  const values = { ...accountValues, account_email: normalizedEmail };
  if (existing) {
    await database.prepare("UPDATE onedrive_auth SET access_token=@access_token, refresh_token=@refresh_token, expires_at=@expires_at, account_email=@account_email, updated_at=CURRENT_TIMESTAMP WHERE id=1").run(values);
  } else {
    await database.prepare("INSERT INTO onedrive_auth (id,access_token,refresh_token,expires_at,account_email) VALUES (1,@access_token,@refresh_token,@expires_at,@account_email)").run(values);
  }
}
const refreshes = new Map();
function refreshOnce(key, task) {
  if (!refreshes.has(key)) refreshes.set(key, task().finally(() => refreshes.delete(key)));
  return refreshes.get(key);
}

async function getOneDriveAccessToken(accountEmail = null) {
  const active = await getOneDriveAuth();
  const requestedEmail = normalizeOneDriveAccountEmail(accountEmail || active?.account_email);
  const saved = active && normalizeOneDriveAccountEmail(active.account_email) === requestedEmail
    ? active
    : await getOneDriveAccountAuth(requestedEmail);
  if (!saved) {
    throw new Error(requestedEmail
      ? `The OneDrive account ${requestedEmail} is not connected. Switch to that account to access this attachment.`
      : "OneDrive is not connected. Ask an administrator to connect it first.");
  }
  if (saved.access_token && Number(saved.expires_at) > Date.now() + 60000) return saved.access_token;
  return refreshOnce("receipt:" + requestedEmail, async () => {
    const body = new URLSearchParams({ client_id: process.env.MICROSOFT_CLIENT_ID || "",
      client_secret: process.env.MICROSOFT_CLIENT_SECRET || "", grant_type: "refresh_token",
      refresh_token: saved.refresh_token, scope: MICROSOFT_SCOPES });
    const response = await microsoftFetch(`${MICROSOFT_AUTHORITY}/token`, { method:"POST",
      headers:{"Content-Type":"application/x-www-form-urlencoded"}, body, cache:"no-store" });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error_description || data.error || "Could not refresh Microsoft access.");
    const refreshed = await saveOneDriveAccountTokens(data, saved.account_email, saved.refresh_token);
    if (active && normalizeOneDriveAccountEmail(active.account_email) === requestedEmail) {
      await database.prepare("UPDATE onedrive_auth SET access_token=@access_token, refresh_token=@refresh_token, expires_at=@expires_at, updated_at=CURRENT_TIMESTAMP WHERE id=1 AND LOWER(account_email)=@account_email").run(refreshed);
    }
    return data.access_token;
  });
}
async function graphRequest(pathname, options = {}, accountEmail = null) {
  const token = await requestToken("receipt:" + accountEmail, () => getOneDriveAccessToken(accountEmail));
  const headers = new Headers(options.headers || {});
  headers.set("Authorization", `Bearer ${token}`);
  return microsoftFetch(`https://graph.microsoft.com/v1.0${pathname}`, {...options, headers, cache:"no-store"});
}
async function ensureOneDriveReceiptFolder(accountEmail = null) {
  const path = "/me/drive/root:/Receipt%20Uploads?$select=id,name,folder";
  let check = await graphRequest(path, {}, accountEmail);
  if (check.status === 404) {
    const created = await graphRequest("/me/drive/root/children", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        name: "Receipt Uploads",
        folder: {},
        "@microsoft.graph.conflictBehavior": "fail"
      })
    }, accountEmail);
    if (created.status !== 409 && !created.ok) {
      throw new Error(`Could not create Receipt Uploads folder: ${await created.text()}`);
    }
    check = created.status === 409 ? await graphRequest(path, {}, accountEmail) : created;
  }
  const folder = await check.json().catch(() => ({}));
  if (!check.ok || typeof folder.id !== "string" || !folder.folder) {
    throw new Error(`Could not access the OneDrive Receipt Uploads folder: Invalid folder.`);
  }
  return folder.id;
}
function oneDriveFolderName(displayName) {
  const safeName = displayName
    .replace(/[~"#%&*:<>?\/\\{|}]/g, "-")
    .replace(/[. ]+$/g, "")
    .trim();
  if (!safeName) throw imageInputError("Your full name cannot be used as a OneDrive folder name.");
  return safeName.slice(0, 80);
}
async function ensureOneDriveUserReceiptFolder(displayName, accountEmail = null) {
  const rootFolderId = await ensureOneDriveReceiptFolder(accountEmail);
  const folderName = oneDriveFolderName(displayName);
  const folderPath = `/me/drive/root:/Receipt%20Uploads/${encodeURIComponent(folderName)}?$select=id,name,folder`;
  let check = await graphRequest(folderPath, {}, accountEmail);
  if (check.status === 404) {
    const created = await graphRequest(`/me/drive/items/${encodeURIComponent(rootFolderId)}/children`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        name: folderName,
        folder: {},
        "@microsoft.graph.conflictBehavior": "fail"
      })
    }, accountEmail);
    if (created.status !== 409 && !created.ok) {
      throw new Error(`Could not create the OneDrive folder for ${displayName}: ${await created.text()}`);
    }
    check = created.status === 409 ? await graphRequest(folderPath, {}, accountEmail) : created;
  }
  const folder = await check.json().catch(() => ({}));
  if (!check.ok || typeof folder.id !== "string" || !folder.folder || folder.name !== folderName) {
    throw new Error(`Could not access the OneDrive folder for ${displayName}: ${folder.error?.message || "Microsoft did not return the expected folder."}`);
  }
  return { id: folder.id, name: folderName };
}
async function deleteOneDriveReceiptFile(fileId, accountEmail = null, notFoundIsSuccess = true) {
  const response = await graphRequest(`/me/drive/items/${encodeURIComponent(fileId)}`, { method: "DELETE" }, accountEmail);
  if (response.status === 404 && !notFoundIsSuccess) {
    throw new Error("This attachment was not found in the connected OneDrive account. The receipt was kept; reconnect the account that originally stored the file and try again.");
  }
  if (!response.ok && !(response.status === 404 && notFoundIsSuccess)) {
    throw new Error(`Could not remove the unused OneDrive attachment: ${await response.text()}`);
  }
}
const { requestToken } = require("./monitor");
const { storage, microsoftFetch, sources, matchesType, invalid } = require("./drive");
const drive = storage({
  db: database, secret: sessionSecret,
  graph: (session, url, options) => session.driveId
    ? visitationGraphRequest(url, options, null, session.accountEmail)
    : graphRequest(url, options, session.accountEmail)
});
app.sweep = drive.sweep;

async function createReceiptImageUploadSession(request) {
  const { name, type, size } = request.body || {};
  const receiptId = request.body?.receiptId === null || request.body?.receiptId === undefined
    ? null
    : Number(request.body.receiptId);
  const attachment = validateReceiptAttachment(name, type, size);
  let unitId;
  if (receiptId === null) {
    if (!request.user.permissions.includes("receipts:create")) {
      throw imageInputError("Your user group cannot create receipts.", 403);
    }
    unitId = (await getEntryUnit(request.user.id, request.body?.organizationUnitId)).id;
  } else {
    if (!Number.isSafeInteger(receiptId) || receiptId <= 0) {
      throw imageInputError("Select a valid receipt.", 400);
    }
    const receipt = await database.prepare(
      "SELECT id, created_by, organization_unit_id FROM receipts WHERE id = ?"
    ).get(receiptId);
    if (!receipt) throw imageInputError("Receipt not found.", 404);
    if (!await userCanAccessOrganizationUnit(request.user.id, receipt.organization_unit_id)) {
      throw imageInputError("This receipt is outside your organization scope.", 403);
    }
    if (!userCan("receipts:edit_own", receipt, request.user)) {
      throw imageInputError("Your user group cannot edit this receipt.", 403);
    }
  }
  if (!process.env.MICROSOFT_CLIENT_ID || !process.env.MICROSOFT_CLIENT_SECRET) {
    throw imageInputError("Microsoft OneDrive credentials are not configured on the server.", 503);
  }
  const accountEmail = (await database.prepare("SELECT account_email FROM onedrive_auth WHERE id=1").get())?.account_email;
  if (!accountEmail) throw invalid("Connect the receipt OneDrive account first.",503);
  const folder = await ensureOneDriveUserReceiptFolder(request.user.displayName, accountEmail);
  const safeName = name.replace(/[^A-Za-z0-9._-]/g, "_").slice(-90) || "receipt-image";
  const filename = `${Date.now()}-${crypto.randomUUID()}-${safeName}`;
  const sessionResponse = await graphRequest(
    `/me/drive/items/${encodeURIComponent(folder.id)}:/${encodeURIComponent(filename)}:/createUploadSession`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "fail" } })
    },
    accountEmail
  );
  const session = await sessionResponse.json().catch(() => ({}));
  if (!sessionResponse.ok || typeof session.uploadUrl !== "string") {
    throw new Error(session.error?.message || "Could not start a OneDrive attachment upload.");
  }
  const expiresAt = Date.parse(session.expirationDateTime);
  if (!Number.isSafeInteger(expiresAt) || expiresAt <= Date.now()) {
    throw new Error("Microsoft returned an invalid OneDrive upload session.");
  }
  return drive.remember("receipts", {
    organizationUnitId: unitId,
    uploadUrl: session.uploadUrl,
    fileName: filename,
    originalName: name.trim(),
    folderId: folder.id,
    size,
    type: attachment.type,
    userId: request.user.id,
    receiptId,
    accountEmail,
    expiresAt
  });

}
async function uploadReceiptImage(dataUrl, originalName, displayName) {
  if (typeof dataUrl !== "string") return null;
  const match = dataUrl.match(/^data:(image\/(?:jpeg|png|webp|gif));base64,([A-Za-z0-9+/=]+)$/);
  if (!match) throw imageInputError("Choose a valid JPG, PNG, WebP, or GIF image.");
  const buffer = Buffer.from(match[2], "base64");
  if (!buffer.length || buffer.length > MAX_LEGACY_RECEIPT_IMAGE_BYTES) throw imageInputError("Receipt images sent by older app versions must be 3 MB or smaller.");
  if (!process.env.MICROSOFT_CLIENT_ID || !process.env.MICROSOFT_CLIENT_SECRET) {
    throw imageInputError("Microsoft OneDrive credentials are not configured on the server.", 503);
  }
  const accountEmail = (await database.prepare("SELECT account_email FROM onedrive_auth WHERE id=1").get())?.account_email;
  if (!accountEmail) throw invalid("Connect the receipt OneDrive account first.",503);
  const folder = await ensureOneDriveUserReceiptFolder(displayName, accountEmail);
  if (!matchesType(buffer, match[1])) throw invalid("Invalid image content.");
  const ext = match[1] === "image/jpeg" ? ".jpg" : "." + match[1].split("/")[1];
  const safeName = path.parse(String(originalName || "receipt-image")).name.replace(/[^A-Za-z0-9_-]/g, "_").slice(-90) + ext;
  const filename = `${Date.now()}-${crypto.randomUUID()}-${safeName}`;
  const upload = await graphRequest(`/me/drive/items/${encodeURIComponent(folder.id)}:/${encodeURIComponent(filename)}:/content`,
    {method:"PUT",headers:{"Content-Type":match[1]},body:buffer}, accountEmail);
  const file = await upload.json();
  if (!upload.ok || !file.id || file.name !== filename || file.size !== buffer.length || file.parentReference?.id !== folder.id) throw invalid("OneDrive attachment verification failed.",502);
  return { fileId: file.id, webUrl: null, name: safeName, type: match[1], accountEmail };
}

const ZURICH_MICROSOFT_DOMAIN = "@zurichfinance.com.ph";
const MAX_VISITATION_FILE_BYTES = 15 * 1024 * 1024;

const MAX_VISITATION_FILES = 10;
const visitationImageTypes = new Map([
  [".jpg", { type: "image/jpeg", acceptedTypes: ["image/jpeg"] }],
  [".jpeg", { type: "image/jpeg", acceptedTypes: ["image/jpeg"] }],
  [".png", { type: "image/png", acceptedTypes: ["image/png"] }],
  [".webp", { type: "image/webp", acceptedTypes: ["image/webp"] }],
  [".gif", { type: "image/gif", acceptedTypes: ["image/gif"] }],
  [".heic", { type: "image/heic", acceptedTypes: ["image/heic"] }]
]);

function validateVisitationImage(name, type, size) {
  if (!Number.isSafeInteger(size) || size < 1 || size > MAX_VISITATION_FILE_BYTES) {
    throw imageInputError("Client visitation images must be 15 MB or smaller.");
  }
  if (typeof name !== "string" || !name.trim() || name.length > 255) {
    throw imageInputError("Choose a valid image file.");
  }
  const extension = path.extname(name).toLowerCase();
  const supported = visitationImageTypes.get(extension);
  if (!supported || (type && !supported.acceptedTypes.includes(type))) {
    throw imageInputError("Choose a JPG, JPEG, PNG, WebP, GIF, or HEIC image.");
  }
  return supported;
}

async function getVisitationSettings() {
  return (await database.prepare(
    "SELECT id, share_url, drive_id, folder_id, folder_name, storage_account_email FROM client_visitation_settings WHERE id = 1"
  ).get()) || {
    id: 1, share_url: "", drive_id: "", folder_id: "", folder_name: "", storage_account_email: ""
  };
}

function normalizeVisitationEmail(accountEmail) {
  return String(accountEmail || "").trim().toLowerCase();
}

async function getVisitationUserConnection(userId) {
  return database.prepare(`
    SELECT user_id, account_email, connected_at
    FROM client_visitation_user_connections WHERE user_id = ?
  `).get(userId);
}

async function getVisitationAccountAuth(accountEmail) {
  return database.prepare(`
    SELECT account_email, access_token, refresh_token, expires_at
    FROM client_visitation_microsoft_accounts WHERE account_email = ?
  `).get(normalizeVisitationEmail(accountEmail));
}

async function saveVisitationAccountTokens(tokens, accountEmail) {
  const normalizedEmail = normalizeVisitationEmail(accountEmail);
  const existing = await getVisitationAccountAuth(normalizedEmail);
  const values = {
    account_email: normalizedEmail,
    access_token: tokens.access_token,
    refresh_token: tokens.refresh_token || existing?.refresh_token,
    expires_at: tokens.expires_at || Date.now() + Number(tokens.expires_in || 3600) * 1000
  };
  if (!normalizedEmail || !values.refresh_token) {
    throw new Error("Microsoft did not return a refresh token. Reconnect and approve offline access.");
  }
  await database.prepare(`
    INSERT INTO client_visitation_microsoft_accounts (account_email, access_token, refresh_token, expires_at)
    VALUES (@account_email, @access_token, @refresh_token, @expires_at)
    ON CONFLICT (account_email) DO UPDATE SET
      access_token = excluded.access_token,
      refresh_token = excluded.refresh_token,
      expires_at = excluded.expires_at,
      updated_at = CURRENT_TIMESTAMP
    RETURNING account_email
  `).get(values);
  return values;
}

async function getVisitationAccessToken(userId = null, accountEmail = null) {
  const requestedEmail = accountEmail
    ? normalizeVisitationEmail(accountEmail)
    : normalizeVisitationEmail((await getVisitationUserConnection(userId))?.account_email);
  const saved = await getVisitationAccountAuth(requestedEmail);
  if (!saved) {
    throw new Error(requestedEmail
      ? `The Microsoft account ${requestedEmail} is not connected. Ask an administrator to reconnect it.`
      : "The client-visitation OneDrive is not connected. Ask an administrator to connect it.");
  }
  if (saved.access_token && Number(saved.expires_at) > Date.now() + 60000) return saved.access_token;
  return refreshOnce("proof:" + requestedEmail, async () => {
    const body = new URLSearchParams({
      client_id: process.env.MICROSOFT_CLIENT_ID || "",
      client_secret: process.env.MICROSOFT_CLIENT_SECRET || "",
      grant_type: "refresh_token",
      refresh_token: saved.refresh_token,
      scope: MICROSOFT_SCOPES
    });
    const response = await microsoftFetch(`${MICROSOFT_AUTHORITY}/token`, {
      method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body, cache: "no-store"
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error_description || data.error || "Could not refresh Microsoft access.");
    await saveVisitationAccountTokens(data, saved.account_email);
    return data.access_token;
  });
}

async function visitationGraphRequest(pathname, options = {}, userId = null, accountEmail = null) {
  const token = await requestToken("proof:" + (accountEmail || userId), () => getVisitationAccessToken(userId, accountEmail));
  const headers = new Headers(options.headers || {});
  headers.set("Authorization", `Bearer ${token}`);
  return microsoftFetch(`https://graph.microsoft.com/v1.0${pathname}`, { ...options, headers, cache: "no-store" });
}

const VISITATION_ONEDRIVE_FOLDER_NAME = "Client Proof of Visitation";

async function ensureVisitationDriveFolder(driveId, parentId, name, accountEmail) {
  const encodedName = encodeURIComponent(name);
  const checkPath = `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(parentId)}:/${encodedName}?$select=id,name,folder`;
  let check = await visitationGraphRequest(checkPath, {}, null, accountEmail);
  if (check.status === 404) {
    const created = await visitationGraphRequest(
      `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(parentId)}/children`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          name,
          folder: {},
          "@microsoft.graph.conflictBehavior": "fail"
        })
      }, null, accountEmail
    );
    if (created.status !== 409 && !created.ok) {
      throw imageInputError(
        `Could not create the OneDrive folder "${name}" (HTTP ${created.status}): ${created.status === 403 ? "Access denied" : "Microsoft rejected the request."}`,
        created.status === 403 ? 403 : 502
      );
    }
    check = created.status === 409 ? await visitationGraphRequest(checkPath, {}, null, accountEmail) : created;
  }
  const folder = await check.json().catch(() => ({}));
  if (!check.ok || !folder.folder || typeof folder.id !== "string" || folder.name !== name) {
    throw imageInputError(
      `Could not access the OneDrive folder "${name}" (HTTP ${check.status}): ${check.status === 403 ? "Access denied" : "Invalid folder."}`,
      check.status === 403 ? 403 : 502
    );
  }
  return folder.id;
}

async function ensureVisitationUserFolder(displayName, accountEmail) {
  const driveResponse = await visitationGraphRequest("/me/drive?$select=id", {}, null, accountEmail);
  const drive = await driveResponse.json().catch(() => ({}));
  if (!driveResponse.ok || typeof drive.id !== "string") {
    throw imageInputError(
      `Could not access the proof OneDrive (HTTP ${driveResponse.status}): Invalid drive.`,
      driveResponse.status === 403 ? 403 : 502
    );
  }
  const rootResponse = await visitationGraphRequest("/me/drive/root?$select=id,name,folder", {}, null, accountEmail);
  const root = await rootResponse.json().catch(() => ({}));
  if (!rootResponse.ok || typeof root.id !== "string" || !root.folder) {
    throw imageInputError(
      `Could not access the proof OneDrive root (HTTP ${rootResponse.status}): Invalid root.`,
      rootResponse.status === 403 ? 403 : 502
    );
  }
  const rootFolderId = await ensureVisitationDriveFolder(
    drive.id, root.id, VISITATION_ONEDRIVE_FOLDER_NAME, accountEmail
  );
  const staffFolderName = oneDriveFolderName(displayName);
  const staffFolderId = await ensureVisitationDriveFolder(
    drive.id, rootFolderId, staffFolderName, accountEmail
  );
  return {
    driveId: drive.id,
    folderId: staffFolderId,
    path: `${VISITATION_ONEDRIVE_FOLDER_NAME}/${staffFolderName}`
  };
}

async function createVisitationUploadSession(request) {
  const { name, type, size } = request.body || {};
  if (!request.user.permissions.includes("visitations:create")) {
    throw imageInputError("Your user group cannot create client visitation proofs.", 403);
  }
  const unit = await getEntryUnit(request.user.id, request.body?.organizationUnitId);
  const attachment = validateVisitationImage(name, type, size);
  if (!process.env.MICROSOFT_CLIENT_ID || !process.env.MICROSOFT_CLIENT_SECRET) {
    throw imageInputError("Microsoft credentials are not configured on the server.", 503);
  }
  const settings = await getVisitationSettings();
  const accountEmail = normalizeVisitationEmail(settings.storage_account_email);
  if (!accountEmail) {
    throw imageInputError("Ask an administrator to connect the dedicated client-visitation OneDrive account.", 503);
  }
  const folder = await ensureVisitationUserFolder(
    request.user.displayName,
    accountEmail
  );
  const safeName = name.replace(/[^A-Za-z0-9._-]/g, "_").slice(-90) || "visitation-image";
  const filename = `${Date.now()}-${crypto.randomUUID()}-${safeName}`;
  const sessionResponse = await visitationGraphRequest(
    `/drives/${encodeURIComponent(folder.driveId)}/items/${encodeURIComponent(folder.folderId)}:/${encodeURIComponent(filename)}:/createUploadSession`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "fail" } })
    },
    null,
    accountEmail
  );
  const session = await sessionResponse.json().catch(() => ({}));
  if (!sessionResponse.ok || typeof session.uploadUrl !== "string") {
    throw imageInputError(
      `Could not start the OneDrive upload session (HTTP ${sessionResponse.status}): Missing upload session.`,
      sessionResponse.status === 403 ? 403 : 502
    );
  }
  const expiresAt = Date.parse(session.expirationDateTime);
  if (!Number.isSafeInteger(expiresAt) || expiresAt <= Date.now()) {
    throw new Error("Microsoft returned an invalid OneDrive upload session.");
  }
  return drive.remember("visitations", {
    uploadUrl: session.uploadUrl,
    fileName: filename,
    originalName: name.trim(),
    folderId: folder.folderId,
    driveId: folder.driveId,
    folderPath: folder.path,
    size,
    type: attachment.type,
    userId: request.user.id,
    organizationUnitId: unit.id,
    accountEmail,
    expiresAt
  });

}

async function deleteVisitationFile(fileId, driveId, accountEmail, notFoundIsSuccess = true) {
  const response = await visitationGraphRequest(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(fileId)}`,
    { method: "DELETE" },
    null,
    accountEmail
  );
  if (!response.ok && !(response.status === 404 && notFoundIsSuccess)) {
    throw new Error(`Could not remove the unused OneDrive image: ${await response.text()}`);
  }
}

function isAdmin(row) {
  const groupPermissions = row?.permissions_json ? JSON.parse(row.permissions_json) : [];
  return row?.active && groupPermissions.includes("users:manage") && groupPermissions.includes("groups:manage");
}

async function hasActiveAdministrator(excludeUserId = null, changedGroupId = null, replacementPermissions = null) {
  const activeUsers = await database.prepare(`
    SELECT u.id, u.group_id, u.active, g.permissions_json
    FROM users u JOIN groups g ON g.id = u.group_id
    WHERE u.active = 1 AND u.id != COALESCE(?, -1)
      AND (? IS NULL OR u.group_id != ?)
  `).all(excludeUserId, changedGroupId, changedGroupId);
  if (changedGroupId !== null && replacementPermissions !== null) {
    const affectedUsers = await database.prepare("SELECT id FROM users WHERE active = 1 AND group_id = ?").all(changedGroupId);
    for (const user of affectedUsers) {
      if (user.id === excludeUserId) continue;
      if (replacementPermissions.includes("users:manage") && replacementPermissions.includes("groups:manage")) {
        return true;
      }
    }
  }
  return activeUsers.some(isAdmin);
}

function validDate(value) {
  return typeof value === "string" &&
    /^\d{4}-\d{2}-\d{2}$/.test(value) &&
    !Number.isNaN(Date.parse(`${value}T00:00:00Z`)) &&
    new Date(`${value}T00:00:00Z`).toISOString().slice(0, 10) === value;
}

function readDateRange(request, response) {
  const fromDate = typeof request.query.from === "string" ? request.query.from : "";
  const toDate = typeof request.query.to === "string" ? request.query.to : "";
  if ((fromDate && !validDate(fromDate)) || (toDate && !validDate(toDate))) {
    response.status(400).json({ error: "Dates must be valid YYYY-MM-DD values." });
    return null;
  }
  if (fromDate && toDate && fromDate > toDate) {
    response.status(400).json({ error: "The start date must not be after the end date." });
    return null;
  }
  return { fromDate, toDate };
}

function escapeLike(value) {
  return value.replace(/[\\%_]/g, "\\$&");
}

function escapeExcelText(value) {
  return typeof value === "string" && /^[=+\-@\t\r]/.test(value) ? `'${value}` : value;
}

async function validateParticularsInput(body, existingCategory = "") {
  if (body?.particularsCategory === undefined) {
    const particulars = body?.particulars;
    if (typeof particulars !== "string" || !particulars.trim() || particulars.trim().length > 1000) {
      return { error: "Particulars are required and must be 1,000 characters or fewer." };
    }
    return { category: "", detail: "", particulars: particulars.trim() };
  }

  const requestedCategory = body.particularsCategory;
  if (typeof requestedCategory !== "string" || !requestedCategory.trim() || requestedCategory.trim().length > 60) {
    return { error: "Choose a valid particulars category." };
  }
  const category = await database.prepare(`
    SELECT label, active FROM receipt_particulars
    WHERE label = ? COLLATE NOCASE
  `).get(requestedCategory.trim());
  if (!category || (!category.active && category.label.toLowerCase() !== existingCategory.toLowerCase())) {
    return { error: "Choose an active particulars category." };
  }

  const detail = category.label.toLowerCase() === "others"
    ? typeof body.particularsDetail === "string" ? body.particularsDetail.trim() : ""
    : "";
  if (category.label.toLowerCase() === "others" && (!detail || detail.length > 1000)) {
    return { error: "Enter particulars for Others (1,000 characters or fewer)." };
  }
  const particulars = detail ? `${category.label}: ${detail}` : category.label;
  if (particulars.length > 1000) {
    return { error: "Particulars are required and must be 1,000 characters or fewer." };
  }
  return { category: category.label, detail, particulars };
}

function getFilters(request, fields, response) {
  const range = readDateRange(request, response);
  if (!range) return null;
  const clauses = [];
  const values = {
    from_date: range.fromDate,
    to_date: range.toDate,
    scope_org_user_id: request.user.id
  };
  clauses.push(`(
    r.organization_unit_id IS NULL OR r.organization_unit_id IN (
      WITH RECURSIVE accessible_units(id) AS (
        SELECT organization_unit_id
        FROM user_organization_units
        WHERE user_id = @scope_org_user_id
        UNION
        SELECT child.id
        FROM organization_units child
        JOIN accessible_units parent ON child.parent_id = parent.id
      )
      SELECT id FROM accessible_units
    )
  )`);
  if (range.fromDate) clauses.push("r.receipt_date >= @from_date");
  if (range.toDate) clauses.push("r.receipt_date <= @to_date");

  for (const [queryName, column] of [["siOrNumber", "r.si_or_number"], ["particulars", "r.particulars"]]) {
    const queryValue = request.query[queryName];
    if (typeof queryValue === "string" && queryValue.trim()) {
      const parameter = `filter_${queryName}`;
      values[parameter] = `%${escapeLike(queryValue.trim())}%`;
      clauses.push(`${column} LIKE @${parameter} ESCAPE char(92) COLLATE NOCASE`);
    }
  }

  const particularCategory = request.query.particularCategory;
  if (particularCategory !== undefined && particularCategory !== "") {
    if (typeof particularCategory !== "string" || particularCategory.trim().length > 60) {
      response.status(400).json({ error: "Select a valid particulars category." });
      return null;
    }
    values.filter_particular_category = particularCategory.trim();
    clauses.push("r.particulars_category = @filter_particular_category");
  }

  const amountMin = request.query.amountMin;
  const amountMax = request.query.amountMax;
  if (amountMin !== undefined && amountMin !== "") {
    const amount = Number(amountMin);
    if (!Number.isFinite(amount) || amount < 0 || amount > 1000000000) {
      response.status(400).json({ error: "Minimum amount must be a number between 0 and 1,000,000,000." });
      return null;
    }
    values.amount_min = Math.round(amount * 100);
    clauses.push("r.amount_cents >= @amount_min");
  }
  if (amountMax !== undefined && amountMax !== "") {
    const amount = Number(amountMax);
    if (!Number.isFinite(amount) || amount < 0 || amount > 1000000000) {
      response.status(400).json({ error: "Maximum amount must be a number between 0 and 1,000,000,000." });
      return null;
    }
    values.amount_max = Math.round(amount * 100);
    clauses.push("r.amount_cents <= @amount_max");
  }
  if (amountMin !== undefined && amountMin !== "" && amountMax !== undefined && amountMax !== "" &&
    Number(amountMin) > Number(amountMax)) {
    response.status(400).json({ error: "The minimum amount must not be greater than the maximum amount." });
    return null;
  }

  const userId = request.query.userId;
  if (userId !== undefined && userId !== "") {
    if (!request.user.permissions.includes("receipts:read_all")) {
      response.status(403).json({ error: "Your user group cannot filter receipts by user." });
      return null;
    }
    if (!/^\d+$/.test(String(userId))) {
      response.status(400).json({ error: "Select a valid user." });
      return null;
    }
    values.filter_user_id = Number(userId);
    clauses.push("r.created_by = @filter_user_id");
  }

  const groupId = request.query.groupId;
  if (groupId !== undefined && groupId !== "") {
    if (!request.user.permissions.includes("receipts:read_all")) {
      response.status(403).json({ error: "Your user group cannot filter receipts by user group." });
      return null;
    }
    if (!/^\d+$/.test(String(groupId))) {
      response.status(400).json({ error: "Select a valid user group." });
      return null;
    }
    values.filter_group_id = Number(groupId);
    clauses.push("u.group_id = @filter_group_id");
  }

  const rawKeys = Object.keys(request.query).filter((key) => key.startsWith("cf_"));
  if (rawKeys.length > 50) {
    response.status(400).json({ error: "Use no more than 50 custom field filters at a time." });
    return null;
  }
  const activeIds = new Set(fields.map((field) => field.id));
  for (const key of rawKeys) {
    const idText = key.slice(3);
    const id = Number(idText);
    const filterValue = request.query[key];
    if (!/^\d+$/.test(idText) || !activeIds.has(id) || typeof filterValue !== "string" || filterValue.length > 500) {
      response.status(400).json({ error: "A custom field filter is invalid or no longer available." });
      return null;
    }
    values[`field_id_${id}`] = String(id);
    values[`field_value_${id}`] = `%${escapeLike(filterValue)}%`;
    clauses.push(`EXISTS (
      SELECT 1 FROM json_each(r.custom_values) custom
      WHERE custom.key = @field_id_${id}
        AND CAST(custom.value AS TEXT) LIKE @field_value_${id} ESCAPE char(92) COLLATE NOCASE
    )`);
  }

  if (!request.user.permissions.includes("receipts:read_all")) {
    if (!request.user.permissions.includes("receipts:read_own")) {
      response.status(403).json({ error: "Your user group cannot view receipts." });
      return null;
    }
    values.scope_user_id = request.user.id;
    clauses.push("r.created_by = @scope_user_id");
  }

  return { values, clauses };
}

function pageOptions(query, defaultSize) {
  const limit = Number(query.limit ?? defaultSize);
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 100) throw invalid("Page size must be 1 to 100.");
  const options = { limit };
  if (query.cursor !== undefined) {
    const match = typeof query.cursor === "string" && /^(\d{4}-\d\d-\d\d)\.(\d+)$/.exec(query.cursor);
    if (!match || !validDate(match[1]) || !Number.isSafeInteger(Number(match[2])) || Number(match[2]) < 1) {
      throw invalid("Invalid page cursor.");
    }
    options.date = match[1];
    options.id = Number(match[2]);
  }
  if (query.recordId !== undefined) {
    options.recordId = Number(query.recordId);
    if (!Number.isSafeInteger(options.recordId) || options.recordId < 1 || options.id) throw invalid("Invalid record.");
  }
  return options;
}

function pageFilter({clauses,values}, page, alias, date) {
  const where = [...clauses];
  const params = {...values, page_size:page.limit + 1};
  if (page.date) {
    where.push(`(${alias}.${date}, ${alias}.id) < (@page_date, @page_id)`);
    Object.assign(params,{page_date:page.date,page_id:page.id});
  }
  if (page.recordId) {
    where.push(alias + ".id = @record_id");
    params.record_id = page.recordId;
  }
  return { where:where.join(" AND "), params };
}

function finishPage(rows, page, date) {
  const hasMore = rows.length > page.limit;
  if (hasMore) rows.pop();
  const last = rows.at(-1);
  return {hasMore, nextCursor:hasMore ? last[date] + "." + last.id : null};
}

async function getReceiptRows(db, filters, page) {
  const { where, params } = pageFilter(filters, page, "r", "receipt_date");
  return db.prepare(`
    SELECT r.id, CAST(r.receipt_date AS TEXT) AS receipt_date,
      r.si_or_number, r.particulars, r.particulars_category, r.particulars_detail, r.amount_cents,
      r.custom_values, r.created_by, r.created_at, r.revision, r.onedrive_file_id,
      r.attachment_name, r.attachment_type,
      COALESCE(u.display_name, r.created_by_name) AS creator_name,
      CASE
        WHEN organization_units.unit_type = 'branch'
          THEN organization_parent.name || ' / ' || organization_units.name
        ELSE organization_units.name
      END AS organization_unit_name
    FROM receipts r
    LEFT JOIN users u ON u.id = r.created_by
    LEFT JOIN organization_units ON organization_units.id = r.organization_unit_id
    LEFT JOIN organization_units organization_parent ON organization_parent.id = organization_units.parent_id
    WHERE ${where}
    ORDER BY r.receipt_date DESC, r.id DESC LIMIT @page_size
  `).all(params);
}

async function visibleFields() {
  return (await database.prepare(`
    SELECT id, label, field_type, required, options_json, active, sort_order
    FROM receipt_fields WHERE active = 1 ORDER BY sort_order, id
  `).all()).map((row) => ({
    id: row.id,
    label: row.label,
    type: row.field_type,
    required: Boolean(row.required),
    options: JSON.parse(row.options_json),
    sortOrder: row.sort_order
  }));
}

function validateCustomValues(input, fields) {
  if (!input || typeof input !== "object" || Array.isArray(input)) {
    return { error: "Custom field values must be an object." };
  }
  const availableIds = new Set(fields.map((field) => String(field.id)));
  for (const key of Object.keys(input)) {
    if (!availableIds.has(key)) return { error: "A custom field was changed or removed. Refresh the form and try again." };
  }
  const values = {};
  for (const field of fields) {
    const rawValue = input[String(field.id)];
    const value = rawValue === undefined || rawValue === null ? "" : String(rawValue).trim();
    if (field.required && !value) return { error: `${field.label} is required.` };
    if (!value) continue;
    if (value.length > 1000) return { error: `${field.label} must be 1,000 characters or fewer.` };
    if (field.type === "number" && (!Number.isFinite(Number(value)) || value.length > 40)) {
      return { error: `${field.label} must be a valid number.` };
    }
    if (field.type === "date" && !validDate(value)) return { error: `${field.label} must be a valid date.` };
    if (field.type === "select" && !field.options.includes(value)) {
      return { error: `Choose a valid option for ${field.label}.` };
    }
    values[String(field.id)] = value;
  }
  return { values };
}

function userCan(permission, receipt, user) {
  return user.permissions.includes(permission.replace("_own", "_all")) ||
    (user.permissions.includes(permission) && receipt.created_by === user.id);
}

// Entries require a direct assignment. Descendant access is for viewing existing records.
// Older clients omit the unit and continue to use the administrator's default.
async function getEntryUnit(userId, unitId) {
  const usePrimary = unitId === undefined;
  if (!usePrimary && (!Number.isSafeInteger(unitId) || unitId <= 0)) {
    throw invalid("Choose a valid area or branch.");
  }
  const unit = await database.prepare(`
    SELECT u.id, u.name
    FROM user_organization_units a
    JOIN organization_units u ON u.id = a.organization_unit_id
    WHERE a.user_id = ? AND ${usePrimary ? "a.is_primary = 1" : "a.organization_unit_id = ?"}
  `).get(...(usePrimary ? [userId] : [userId, unitId]));
  if (!unit) {
    throw invalid(usePrimary
      ? "Ask an administrator to assign your primary organization unit before creating entries."
      : "You are no longer assigned to this area or branch. Refresh your assignments and try again.", 403);
  }
  return unit;
}

async function userCanAccessOrganizationUnit(userId, organizationUnitId) {
  if (organizationUnitId === null || organizationUnitId === undefined) return true;
  const access = await database.prepare(`
    WITH RECURSIVE accessible_units(id) AS (
      SELECT organization_unit_id
      FROM user_organization_units
      WHERE user_id = ?
      UNION
      SELECT child.id
      FROM organization_units child
      JOIN accessible_units parent ON child.parent_id = parent.id
    )
    SELECT 1 AS allowed FROM accessible_units WHERE id = ? LIMIT 1
  `).get(userId, organizationUnitId);
  return Boolean(access);
}

function validatedPermissions(input) {
  if (!Array.isArray(input) || input.some((permission) => typeof permission !== "string" || !validPermissionKeys.has(permission))) {
    return null;
  }
  return [...new Set(input)];
}

function validateFieldInput(input) {
  const label = typeof input?.label === "string" ? input.label.trim() : "";
  const type = input?.type;
  if (!label || label.length > 60) return { error: "Field labels are required and must be 60 characters or fewer." };
  if (!["text", "number", "date", "select"].includes(type)) {
    return { error: "Choose a text, number, date, or dropdown field type." };
  }
  const options = type === "select" && Array.isArray(input.options)
    ? [...new Set(input.options.map((option) => typeof option === "string" ? option.trim() : "").filter(Boolean))]
    : [];
  if (type === "select" && (options.length < 2 || options.length > 50 || options.some((option) => option.length > 100))) {
    return { error: "Dropdown fields need 2–50 options, each no more than 100 characters." };
  }
  return {
    field: {
      label,
      type,
      required: Boolean(input.required),
      options,
      sortOrder: Number.isInteger(input.sortOrder) && input.sortOrder >= 0 ? input.sortOrder : 0
    }
  };
}

async function queryPermissionsForGroup(groupId) {
  return JSON.parse((await database.prepare("SELECT permissions_json FROM groups WHERE id = ?").get(groupId))?.permissions_json || "[]");
}

app.disable("x-powered-by");

function healthDetails() {
  return { status: startupError ? "degraded" : "ok", service: "receipt-recorder" };
}

app.use(helmet({
  contentSecurityPolicy: {
    directives: {
      defaultSrc: ["'self'"],
      scriptSrc: ["'self'"],
      styleSrc: ["'self'"],
      imgSrc: ["'self'", "data:", ...sources, "https://*.svc.ms"],
      connectSrc: ["'self'", ...sources],
      objectSrc: ["'none'"],
      baseUri: ["'self'"],
      frameAncestors: ["'none'"],
      upgradeInsecureRequests: isProduction ? [] : null
    }
  }
}));
app.get("/", (_request, response) => response.redirect(302, "/index.html"));
const serveStatic = express.static(path.join(__dirname, "public"), {
  etag: true,
  setHeaders(res, file) {
    res.set("Cache-Control", /\.(js|css)$/.test(file) && res.req.query.v
      ? "public, max-age=31536000, immutable" : "no-cache");
  }
});
app.use((req,res,next) => req.path.startsWith("/api/") ? next() : serveStatic(req,res,next));

function isSameOriginSubmission(req) {
  const site = req.get("sec-fetch-site");
  if (site === "cross-site" || site === "same-site") return false;
  const origin = req.get("origin");
  if (origin === undefined) return true; // Non-browser clients can omit Origin.
  if (!origin || origin === "null") return false;

  // Never take a client-supplied X-Forwarded-Host as an additional trusted origin.
  const host = req.get("host");
  if (!host || /[\s,\\/@?#]/.test(host)) return false;
  try {
    // Render terminates public HTTPS and forwards HTTP to Node. Use the service's
    // own hostname without extending Express proxy trust to other request headers.
    const target = new URL((isRender ? "https" : req.protocol) + "://" + host);
    if (isRender && target.host === process.env.RENDER_EXTERNAL_HOSTNAME) {
      return origin === target.origin;
    }
    if (!isProduction || !process.env.APP_URL) return origin === target.origin;
    // The browser and the HTTPS request must agree, even on an alternate domain.
    if (req.secure && site === "same-origin") return origin === target.origin;
    // Older clients and TLS-terminating proxies fall back to the configured site.
    const canonical = new URL(process.env.APP_URL);
    return canonical.protocol === "https:" && canonical.host === target.host && origin === canonical.origin;
  } catch {
    return false;
  }
}

app.use("/api", require("./monitor").monitor, (req, res, next) => {
  res.set("Cache-Control", "private, no-store");
  res.set("Referrer-Policy", "no-referrer");
  if (!["GET","HEAD","OPTIONS"].includes(req.method) && !isSameOriginSubmission(req)) {
    return res.status(403).json({error:"Cross-origin submission rejected."});
  }
  next();
});

app.get("/api/health", (_request, response) => response.status(startupError ? 503 : 200).json(healthDetails()));

app.get("/api/health/db", async (_request, response) => {
  if (startupError) return response.status(503).json(healthDetails());
  try {
    await ensureStorageInitialized();
    await database.prepare("SELECT 1 FROM upload_sessions LIMIT 1").get();
    return response.json(healthDetails());
  } catch (_error) {
    return response.status(503).json(healthDetails());
  }
});

app.use((_request, _response, next) => {
  ensureStorageInitialized().then(() => next(), next);
});
const parseJson = express.json({limit:"256kb"});
const parseLegacyReceipt = express.json({limit:"4300kb"});
app.use("/api", (req,res,next) => {
  const receipt = /^\/receipts(?:\/\d+)?\/?$/.test(req.path) && ["PUT","POST"].includes(req.method);
  return (receipt ? parseLegacyReceipt : parseJson)(req,res,next);
});
app.use((request, _response, next) => {
  const cookieHeader = request.headers.cookie || "";
  request.cookies = Object.fromEntries(cookieHeader.split(";").map((part) => {
    const separator = part.indexOf("=");
    if (separator < 0) return ["", ""];
    return [part.slice(0, separator).trim(), part.slice(separator + 1).trim()];
  }).filter(([key]) => key));
  next();
});
app.use(authenticate);
app.use("/api", (request, response, next) => {
  if (request.user?.mustChangePassword &&
      !["/auth/me", "/auth/logout", "/auth/change-password"].includes(request.path)) {
    return response.status(403).json({ error: "Change your temporary password before using the workspace." });
  }
  next();
});


const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  skipSuccessfulRequests: true,
  keyGenerator: req => require("express-rate-limit").ipKeyGenerator(req.ip) + ":" +
    crypto.createHash("sha256").update(String(req.body?.username || "").trim().toLowerCase()).digest("hex"),
  standardHeaders: "draft-8",
  legacyHeaders: false,
  message: { error: "Too many sign-in attempts. Please try again in 15 minutes." }
});

app.get("/api/auth/me", requireAuth, (request, response) => response.json({ user: request.user }));

app.get("/api/organization/assignments", requireAuth, async (request, response) => {
  const rows = await database.prepare(`
    SELECT u.id, u.name, u.unit_type, parent.name AS area_name, a.is_primary
    FROM user_organization_units a
    JOIN organization_units u ON u.id = a.organization_unit_id
    LEFT JOIN organization_units parent ON parent.id = u.parent_id AND u.unit_type = 'branch'
    WHERE a.user_id = ?
    ORDER BY a.is_primary DESC, parent.name COLLATE NOCASE, u.name COLLATE NOCASE
  `).all(request.user.id);
  response.json({ units: rows.map(row => ({
    id: row.id, name: row.name, type: row.unit_type, areaName: row.area_name, isPrimary: Boolean(row.is_primary)
  })) });
});

app.get("/api/onedrive/status", requirePermission("users:manage"), async (_request, response) => {
  const saved = await database.prepare("SELECT account_email FROM onedrive_auth WHERE id=1").get();
  response.json({
    configured: Boolean(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET),
    connected: Boolean(saved),
    accountEmail: saved?.account_email || null
  });
});
app.get("/api/onedrive/connect", requirePermission("users:manage"), (request, response) => {
  if (!process.env.MICROSOFT_CLIENT_ID || !process.env.MICROSOFT_CLIENT_SECRET) return response.status(503).send("Set Microsoft client credentials in the server environment first.");
  const state = crypto.randomBytes(24).toString("hex");
  const url = new URL(`${MICROSOFT_AUTHORITY}/authorize`);
  url.searchParams.set("client_id", process.env.MICROSOFT_CLIENT_ID);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", microsoftRedirectUri(request));
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", MICROSOFT_SCOPES);
  url.searchParams.set("prompt", "select_account");
  url.searchParams.set("state", state);
  response.setHeader("Set-Cookie", [`onedrive_oauth_state=${state}; Max-Age=600; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`]);
  response.redirect(url.toString());
});
app.get("/api/admin/visitations/connect", requirePermission("visitations:settings_manage"), (request, response) => {
  if (!process.env.MICROSOFT_CLIENT_ID || !process.env.MICROSOFT_CLIENT_SECRET) {
    return response.status(503).send("Set Microsoft client credentials in the server environment first.");
  }
  const state = crypto.randomBytes(24).toString("hex");
  const url = new URL(`${MICROSOFT_AUTHORITY}/authorize`);
  url.searchParams.set("client_id", process.env.MICROSOFT_CLIENT_ID);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", microsoftRedirectUri(request));
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", MICROSOFT_SCOPES);
  url.searchParams.set("prompt", "select_account");
  url.searchParams.set("state", state);
  response.setHeader("Set-Cookie", [
    `visitation_storage_oauth_state=${state}; Max-Age=600; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
  ]);
  response.redirect(url.toString());
});
app.get("/api/onedrive/callback", async (request, response) => {
  const state = typeof request.query.state === "string" ? request.query.state : "";
  const visitationStorageState = request.cookies?.visitation_storage_oauth_state || "";
  const receiptStorageState = request.cookies?.onedrive_oauth_state || "";
  const isVisitationStorageFlow = Boolean(state && visitationStorageState && state === visitationStorageState);
  const savedState = isVisitationStorageFlow ? visitationStorageState : receiptStorageState;
  const code = typeof request.query.code === "string" ? request.query.code : "";
  const oauthError = typeof request.query.error_description === "string" ? request.query.error_description :
    typeof request.query.error === "string" ? request.query.error : "";
  const clearCookies = [
    `onedrive_oauth_state=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`,
    `visitation_storage_oauth_state=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
  ];
  response.setHeader("Set-Cookie", clearCookies);
  if (oauthError) return response.status(400).type("text").send("Microsoft sign-in failed.");
  if (!isVisitationStorageFlow && !request.user?.permissions.includes("users:manage")) {
    return response.status(request.user ? 403 : 401).send("Administrator sign-in required.");
  }
  if (!code || !state || !savedState || state !== savedState) {
    return response.status(400).send("Invalid OneDrive sign-in state. Try connecting again.");
  }
  if (isVisitationStorageFlow && (!request.user ||
      !request.user.permissions.includes("visitations:settings_manage"))) {
    return response.status(request.user ? 403 : 401).send("Sign in with client-visitation settings permission to connect proof storage.");
  }
  try {
    const body = new URLSearchParams({client_id:process.env.MICROSOFT_CLIENT_ID || "",
      client_secret:process.env.MICROSOFT_CLIENT_SECRET || "", grant_type:"authorization_code", code,
      redirect_uri:microsoftRedirectUri(request), scope:MICROSOFT_SCOPES});
    const tokenResponse = await microsoftFetch(`${MICROSOFT_AUTHORITY}/token`, {method:"POST",
      headers:{"Content-Type":"application/x-www-form-urlencoded"},body,cache:"no-store"});
    const tokens = await tokenResponse.json();
    if (!tokenResponse.ok) throw new Error(tokens.error_description || tokens.error || "Microsoft token exchange failed.");
    const profileResponse = await microsoftFetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName",
      {headers:{Authorization:`Bearer ${tokens.access_token}`},cache:"no-store"});
    const profile = await profileResponse.json();
    if (!profileResponse.ok) throw new Error(profile.error?.message || "Could not verify Microsoft account.");
    const email = normalizeOneDriveAccountEmail(profile.mail || profile.userPrincipalName);
    if (!email) throw new Error("Microsoft did not return an account email.");
    if (isVisitationStorageFlow) {
      if (!email.endsWith(ZURICH_MICROSOFT_DOMAIN)) {
        return response.status(403).send("Only @zurichfinance.com.ph corporate accounts can store client-visitation proofs.");
      }
      const receiptAccount = await getOneDriveAuth();
      if (normalizeOneDriveAccountEmail(receiptAccount?.account_email) === email) {
        return response.status(400).send("Choose a different Microsoft account from the one used for receipt attachments.");
      }
      await saveVisitationAccountTokens(tokens, email);
      await database.prepare(`
        UPDATE client_visitation_settings
        SET storage_account_email = ?, updated_at = CURRENT_TIMESTAMP
        WHERE id = 1
      `).run(email);
      response.redirect("/?visitationStorage=connected");
    } else {
      const visitationSettings = await getVisitationSettings();
      if (normalizeOneDriveAccountEmail(visitationSettings.storage_account_email) === email) {
        return response.status(400).send("Choose a different Microsoft account from the one used for client-visitation proofs.");
      }
      await storeOneDriveTokens(tokens, email, false);
      response.redirect("/?onedrive=connected");
    }
  } catch (error) {
    response.status(502).send("Could not connect OneDrive. Check the account and application settings.");
  }
});

for (const kind of ["receipts", "visitations"]) {
  const route = "/api/" + kind + "/image-upload-";
  const receipt = kind === "receipts";
  app.post(route + "sessions", requireAuth, async (req, res) => {
    const create = receipt ? createReceiptImageUploadSession : createVisitationUploadSession;
    res.status(201).json(await create(req));
  });
  async function sessionFor(req) {
    const token = req.get(receipt ? "x-receipt-upload-token" : "x-visitation-upload-token") ||
      req.body?.uploadToken || req.body?.imageUploadToken;
    const session = await drive.load(token, kind, req.user.id);
    if (session.receiptId) {
      const row = await database.prepare("SELECT created_by,organization_unit_id FROM receipts WHERE id=?").get(session.receiptId);
      if (!row || !userCan("receipts:edit_own", row, req.user) ||
          !await userCanAccessOrganizationUnit(req.user.id, row.organization_unit_id)) throw invalid("Permission denied.", 403);
    } else {
      if (!req.user.permissions.includes(kind + ":create")) throw invalid("Upload permission changed.", 403);
      await getEntryUnit(req.user.id, session.organizationUnitId);
    }
    return session;
  }
  app.post(route + "status", requireAuth, async (req,res) => res.json(await drive.status(await sessionFor(req))));
  app.put(route + "chunks", requireAuth, express.raw({ type:"application/octet-stream", limit: MAX_RECEIPT_IMAGE_CHUNK_BYTES }),
    async (req,res) => drive.chunk(req, res, await sessionFor(req)));
  app.delete(route + "sessions", requireAuth, async (req,res) => {
    await drive.cancel(await sessionFor(req));
    res.json({ cancelled:true });
  });
}

app.get("/api/visitations/branches", requireAuth, async (_request, response) => {
  const branches = await database.prepare(`
    SELECT id, name FROM client_visitation_branches
    WHERE active = 1 ORDER BY sort_order, name COLLATE NOCASE
  `).all();
  response.json({ branches });
});

app.post("/api/visitations/branches", requirePermission("visitations:settings_manage"), async (request, response) => {
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  if (!name || name.length > 80) return response.status(400).json({ error: "Branch name is required and must be 80 characters or fewer." });
  const existing = await database.prepare(
    "SELECT id FROM client_visitation_branches WHERE name = ? COLLATE NOCASE"
  ).get(name);
  if (existing) return response.status(409).json({ error: "That branch already exists." });
  const result = await database.prepare(`
    INSERT INTO client_visitation_branches (name, sort_order)
    VALUES (?, (SELECT COALESCE(MAX(sort_order), -1) + 1 FROM client_visitation_branches))
  `).run(name);
  response.status(201).json({ id: Number(result.lastInsertRowid), name });
});

app.put("/api/visitations/branches/:id", requirePermission("visitations:settings_manage"), async (request, response) => {
  const branchId = Number(request.params.id);
  if (!Number.isSafeInteger(branchId) || branchId <= 0) return response.status(400).json({ error: "Select a valid branch." });
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  if (!name || name.length > 80) return response.status(400).json({ error: "Branch name is required and must be 80 characters or fewer." });
  const branch = await database.prepare("SELECT id, name FROM client_visitation_branches WHERE id = ?").get(branchId);
  if (!branch) return response.status(404).json({ error: "Branch not found." });
  const duplicate = await database.prepare(
    "SELECT id FROM client_visitation_branches WHERE name = ? COLLATE NOCASE AND id != ?"
  ).get(name, branchId);
  if (duplicate) return response.status(409).json({ error: "That branch already exists." });
  await database.prepare("UPDATE client_visitation_branches SET name = ? WHERE id = ?").run(name, branchId);
  response.json({ updated: true });
});

app.delete("/api/visitations/branches/:id", requirePermission("visitations:settings_manage"), async (request, response) => {
  const branchId = Number(request.params.id);
  if (!Number.isSafeInteger(branchId) || branchId <= 0) return response.status(400).json({ error: "Select a valid branch." });
  const branch = await database.prepare("SELECT id, name FROM client_visitation_branches WHERE id = ?").get(branchId);
  if (!branch) return response.status(404).json({ error: "Branch not found." });
  const inUse = await database.prepare(
    "SELECT id FROM client_visitations WHERE branch = ? LIMIT 1"
  ).get(branch.name);
  if (inUse) {
    await database.prepare("UPDATE client_visitation_branches SET active = 0 WHERE id = ?").run(branchId);
    return response.json({ archived: true });
  }
  await database.prepare("DELETE FROM client_visitation_branches WHERE id = ?").run(branchId);
  response.json({ deleted: true });
});

app.get("/api/admin/visitations/settings", requirePermission("visitations:settings_manage"), async (_request, response) => {
  const settings = await getVisitationSettings();
  const storageAccountEmail = normalizeVisitationEmail(settings.storage_account_email);
  const storageAccount = storageAccountEmail ? await getVisitationAccountAuth(storageAccountEmail) : null;
  response.json({
    configured: Boolean(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET),
    connected: Boolean(storageAccount),
    storageAccountEmail: storageAccount?.account_email || null
  });
});

app.delete("/api/admin/visitations/storage-connection", requirePermission("visitations:settings_manage"), async (_request, response) => {
  await database.prepare(`
    UPDATE client_visitation_settings
    SET storage_account_email = '', updated_at = CURRENT_TIMESTAMP
    WHERE id = 1
  `).run();
  response.json({ connected: false });
});

async function getVisitationFilterUnits(userId) {
  const rows = await database.prepare(`
    WITH RECURSIVE accessible_units(id) AS (
      SELECT organization_unit_id
      FROM user_organization_units
      WHERE user_id = ?
      UNION
      SELECT child.id
      FROM organization_units child
      JOIN accessible_units parent ON child.parent_id = parent.id
    ),
    available_units(id) AS (
      SELECT id FROM accessible_units
      UNION
      SELECT unit.parent_id
      FROM organization_units unit
      JOIN accessible_units accessible ON accessible.id = unit.id
      WHERE unit.unit_type = 'branch' AND unit.parent_id IS NOT NULL
    )
    SELECT id, name, unit_type, parent_id
    FROM organization_units
    WHERE id IN (SELECT id FROM available_units)
      AND unit_type IN ('area', 'branch')
    ORDER BY unit_type, name COLLATE NOCASE
  `).all(userId);
  return {
    areas: rows.filter((unit) => unit.unit_type === "area").map((unit) => ({
      id: Number(unit.id),
      name: unit.name
    })),
    branches: rows.filter((unit) => unit.unit_type === "branch").map((unit) => ({
      id: Number(unit.id),
      name: unit.name,
      parentId: Number(unit.parent_id)
    }))
  };
}

app.get("/api/visitations", requireAuth, async (request, response) => {
  const canReadAll = request.user.permissions.includes("visitations:read_all");
  const canReadOwn = request.user.permissions.includes("visitations:read_own");
  const canFilter = request.user.permissions.includes("visitations:filter");
  if (!canReadAll && !canReadOwn) {
    return response.status(403).json({ error: "Your user group cannot view client visitation proofs." });
  }
  const hasFilters = ["areaId", "branchId", "from", "to"].some((key) =>
    request.query[key] !== undefined && request.query[key] !== ""
  );
  if (hasFilters && !canFilter) {
    return response.status(403).json({ error: "Your user group cannot filter client visitation proofs." });
  }
  const dateRange = readDateRange(request, response);
  if (!dateRange) return;
  const filters = canFilter ? await getVisitationFilterUnits(request.user.id) : {areas:[], branches:[]};
  let selectedArea = null;
  if (request.query.areaId !== undefined && request.query.areaId !== "") {
    const areaId = request.query.areaId;
    if (typeof areaId !== "string" || !/^\d+$/.test(areaId) ||
        !Number.isSafeInteger(Number(areaId)) || Number(areaId) <= 0) {
      return response.status(400).json({ error: "Select a valid area." });
    }
    selectedArea = filters.areas.find((area) => area.id === Number(areaId));
    if (!selectedArea) return response.status(403).json({ error: "You cannot filter by an area outside your organization scope." });
  }
  let selectedBranch = null;
  if (request.query.branchId !== undefined && request.query.branchId !== "") {
    const branchId = request.query.branchId;
    if (typeof branchId !== "string" || !/^\d+$/.test(branchId) ||
        !Number.isSafeInteger(Number(branchId)) || Number(branchId) <= 0) {
      return response.status(400).json({ error: "Select a valid branch." });
    }
    selectedBranch = filters.branches.find((branch) => branch.id === Number(branchId));
    if (!selectedBranch) return response.status(403).json({ error: "You cannot filter by a branch outside your organization scope." });
    if (selectedArea && selectedBranch.parentId !== selectedArea.id) {
      return response.status(400).json({ error: "Select a branch within the selected area." });
    }
  }
  const clauses = [`
    (
      v.organization_unit_id IS NULL OR v.organization_unit_id IN (
        WITH RECURSIVE accessible_units(id) AS (
          SELECT organization_unit_id
          FROM user_organization_units
          WHERE user_id = @scope_org_user_id
          UNION
          SELECT child.id
          FROM organization_units child
          JOIN accessible_units parent ON child.parent_id = parent.id
        )
        SELECT id FROM accessible_units
      )
    )
  `];
  const values = { scope_org_user_id: request.user.id };
  if (!canReadAll) {
    values.scope_creator_user_id = request.user.id;
    clauses.push("v.created_by = @scope_creator_user_id");
  }
  if (dateRange.fromDate) {
    values.from_date = dateRange.fromDate;
    clauses.push("v.visit_date >= @from_date");
  }
  if (dateRange.toDate) {
    values.to_date = dateRange.toDate;
    clauses.push("v.visit_date <= @to_date");
  }
  if (selectedArea) {
    values.filter_area_id = selectedArea.id;
    clauses.push(`(
      v.organization_unit_id = @filter_area_id OR EXISTS (
        SELECT 1 FROM organization_units filter_branch
        WHERE filter_branch.id = v.organization_unit_id
          AND filter_branch.parent_id = @filter_area_id
          AND filter_branch.unit_type = 'branch'
      )
    )`);
  }
  if (selectedBranch) {
    values.filter_branch_id = selectedBranch.id;
    clauses.push("v.organization_unit_id = @filter_branch_id");
  }
  const page = pageOptions(request.query, 25);
  const { where, params } = pageFilter({clauses, values}, page, "v", "visit_date");
  const { rows, stats, totals, files } = await database.snapshot(async db => {
    const totals = await db.prepare(`
      SELECT COUNT(DISTINCT v.id) AS count, COUNT(a.id) AS images
      FROM client_visitations v LEFT JOIN client_visitation_attachments a ON a.visitation_id=v.id
      WHERE ${clauses.join(" AND ")}
    `).get(values);
    const rows = await db.prepare(`
    SELECT v.id, CAST(v.visit_date AS TEXT) AS visit_date,
      v.client_name, v.branch, v.contact_person, v.location, v.notes,
      v.created_by, v.created_by_name, v.created_at,
      CASE
        WHEN organization_units.unit_type = 'branch'
          THEN organization_parent.name || ' / ' || organization_units.name
        ELSE organization_units.name
      END AS organization_unit_name
    FROM client_visitations v
    LEFT JOIN organization_units ON organization_units.id = v.organization_unit_id
    LEFT JOIN organization_units organization_parent ON organization_parent.id = organization_units.parent_id
    WHERE ${where}
    ORDER BY v.visit_date DESC, v.id DESC LIMIT @page_size
    `).all(params);
    const stats = finishPage(rows, page, "visit_date");
    const files = rows.length ? await db.prepare(`
      SELECT visitation_id, id, name, mime_type, file_size FROM client_visitation_attachments
      WHERE visitation_id IN (${rows.map(() => "?").join(",")}) ORDER BY visitation_id,id
    `).all(...rows.map(row => row.id)) : [];
    return {rows, stats, totals, files};
  });
  const grouped = new Map();
  for (const file of files) {
    if (!grouped.has(file.visitation_id)) grouped.set(file.visitation_id, []);
    grouped.get(file.visitation_id).push(file);
  }
  const visitations = [];
  for (const row of rows) {
    const attachments = grouped.get(row.id) || [];
    visitations.push({
      id: row.id,
      date: row.visit_date,
      clientName: row.client_name,
      branch: row.organization_unit_name || row.branch,
      contactPerson: row.contact_person,
      location: row.location,
      notes: row.notes,
      creatorName: row.created_by_name,
      createdAt: row.created_at,
      attachments: attachments.map((attachment) => ({
        id: attachment.id,
        name: attachment.name,
        mimeType: attachment.mime_type,
        size: Number(attachment.file_size),
        path: `/api/visitations/${row.id}/attachments/${attachment.id}`
      })),
      canDelete: request.user.permissions.includes(row.created_by === request.user.id ? "visitations:delete_own" : "visitations:delete_all")
    });
  }
  response.json({
    visitations, ...stats, totalCount: Number(totals.count), totalImages: Number(totals.images),
    filters: canFilter ? filters : { areas: [], branches: [] }
  });
});

// Record an authorized removal in the same commit as the record change.
// A partial Microsoft outage cannot leave a live proof pointing at a deleted file.
function* queueRemovals(tx,files) {
  const pending = [];
  for (const file of files) {
    const id = crypto.randomUUID();
    yield tx.prepare("INSERT INTO file_removals(id,file_id,drive_id,account_email) VALUES(?,?,?,?)")
      .run(id,file.file_id,file.drive_id || null,file.account_email);
    pending.push(id);
  }
  return pending;
}

async function processRemoval(id) {
  const file = await database.prepare("SELECT file_id,drive_id,account_email FROM file_removals WHERE id=?").get(id);
  if (!file) return;
  if (!file.account_email) throw Error("Storage account not configured.");
  if (!await fileReferenced(file.file_id)) {
    if (file.drive_id) await deleteVisitationFile(file.file_id,file.drive_id,file.account_email);
    else await deleteOneDriveReceiptFile(file.file_id,file.account_email);
  }
  await database.prepare("DELETE FROM file_removals WHERE id=?").run(id);
}

async function finishRemoval(res,ids) {
  try {
    for (const id of ids) await processRemoval(id);
    res.json({deleted:true});
  } catch {
    res.json({deleted:true,warning:"Record deleted. OneDrive cleanup is pending administrator review."});
  }
}

app.reviewRemovals = async execute => {
  const rows = await database.prepare("SELECT id FROM file_removals ORDER BY id LIMIT 100").all();
  let completed = 0;
  if (execute) for (const row of rows) {
    try { await processRemoval(row.id); completed++; } catch { /* leave queued */ }
  }
  return {reviewed:rows.length,completed};
};

async function fileReferenced(fileId) {
  return database.prepare(`
    SELECT id FROM receipts WHERE onedrive_file_id=?
    UNION ALL
    SELECT id FROM client_visitation_attachments WHERE file_id=? LIMIT 1
  `).get(fileId,fileId);
}

async function receiptFiles(req, id, unit) {
  const { imageUploadToken, imageFileId, imageData, imageName } = req.body;
  if (imageUploadToken) return [await drive.complete(imageUploadToken, "receipts", imageFileId, req.user.id, id, unit)];
  if (imageData) return [await uploadReceiptImage(imageData, imageName, req.user.displayName)];
  return [];
}

// One key per user, operation and logical submission. Store only the digest and ID.
// Verify external files before taking a database connection or any write lock.
async function submit(req, unit, verify, persist) {
  const key = req.get("Idempotency-Key");
  if (key !== undefined && !/^[\w.-]{8,128}$/.test(key)) throw invalid("Invalid idempotency key.");
  const digest = value => crypto.createHash("sha256").update(value).digest("hex");
  const requestKey = key && digest([req.user.id, req.method, req.path, key].join(":"));
  const fingerprint = key && digest(JSON.stringify(req.body));
  const previous = db => db.prepare("SELECT fingerprint,record_id FROM submissions WHERE request_key=?").get(requestKey);
  const replay = row => {
    if (row.fingerprint !== fingerprint) throw invalid("Submission key already used for different data.", 409);
    return {id:row.record_id, replay:true};
  };
  if (key) {
    const row = await previous(database);
    if (row) return replay(row);
  }
  let files;
  try { files = await verify(); }
  catch (error) {
    const row = key && await previous(database);
    if (row) return replay(row);
    throw error;
  }
  return database.atomic(function* (tx) {
    if (key) {
      const inserted = yield tx.prepare(`INSERT INTO submissions(request_key,fingerprint)
        VALUES(?,?) ON CONFLICT(request_key) DO NOTHING RETURNING request_key`).get(requestKey,fingerprint);
      if (!inserted) return replay(yield previous(tx));
    }
    const lock = tx.remote ? " FOR SHARE" : "";
    const current = yield tx.prepare(`SELECT u.session_version, g.permissions_json FROM users u
      JOIN groups g ON g.id=u.group_id WHERE u.id=? AND u.active=1${lock}`).get(req.user.id);
    if (!current || current.session_version !== req.sessionVersion ||
        JSON.stringify(JSON.parse(current.permissions_json)) !== JSON.stringify(req.user.permissions)) {
      throw invalid("Your session permissions changed. Refresh and try again.",403);
    }
    if (unit) {
      const primaryOnly = req.body.organizationUnitId === undefined ? " AND is_primary=1" : "";
      const assigned = yield tx.prepare(
        "SELECT 1 FROM user_organization_units WHERE user_id=? AND organization_unit_id=?" + primaryOnly + lock
      ).get(req.user.id, unit);
      if (!assigned) throw invalid("Your assignment changed. Refresh your assignments and try again.", 403);
    }
    for (const file of files) {
      if (file.sessionId) {
        const claim = yield tx.prepare("UPDATE upload_sessions SET state='attached',details='' WHERE id=? AND state='pending' AND expires_at>?").run(file.sessionId, Date.now());
        if (!claim.changes) throw invalid("Upload expired or already attached.",409);
      }
      const duplicate = yield tx.prepare(file.driveId
        ? "SELECT id FROM client_visitation_attachments WHERE file_id=? LIMIT 1"
        : "SELECT id FROM receipts WHERE onedrive_file_id=? LIMIT 1").get(file.fileId);
      if (duplicate) throw invalid("File already attached.",409);
    }
    const id = yield* persist(tx,files);
    if (key) yield tx.prepare("UPDATE submissions SET record_id=? WHERE request_key=?").run(id,requestKey);
    return {id, replay:false};
  });
}

// Direct transport cannot be observed by Express. Accept only bounded counters.
app.post("/api/transfers/outcome", requireAuth, (req,res) => {
  const { increment } = require("./monitor");
  const retries = Number(req.body?.retries);
  if (Number.isInteger(retries) && retries > 0 && retries <= 32) increment("retries",retries);
  if (req.body?.failed === true) increment("uploadFailures");
  res.status(204).end();
});

app.post("/api/visitations", requirePermission("visitations:create"), async (request, response) => {
  const unit = await getEntryUnit(request.user.id, request.body?.organizationUnitId);
  const requestedDate = request.body?.date;
  const visitDate = requestedDate || new Date().toISOString().slice(0, 10);
  const clientName = (typeof request.body?.clientName === "string" ? request.body.clientName.trim() : "") || "Proof upload";
  const branchName = unit.name;
  const contactPerson = typeof request.body?.contactPerson === "string" ? request.body.contactPerson.trim() : "";
  const location = typeof request.body?.location === "string" ? request.body.location.trim() : "";
  const notes = typeof request.body?.notes === "string" ? request.body.notes.trim() : "";
  const uploadInputs = Array.isArray(request.body?.attachments) ? request.body.attachments : [];
  if (!validDate(visitDate)) return response.status(400).json({ error: "Enter a valid visit date." });
  if (clientName.length > 160) return response.status(400).json({ error: "Client name must be 160 characters or fewer." });
  if (branchName.length > 80) return response.status(400).json({ error: "Organization unit name must be 80 characters or fewer." });
  if (contactPerson.length > 160 || location.length > 200 || notes.length > 2000) {
    return response.status(400).json({ error: "One or more visit details are too long." });
  }
  if (!uploadInputs.length) return response.status(400).json({ error: "Upload at least one proof image." });
  if (uploadInputs.length > MAX_VISITATION_FILES || new Set(uploadInputs.map(a => a?.fileId)).size !== uploadInputs.length) {
    throw invalid("Choose up to ten distinct proof images.");
  }
  const saved = await submit(request, unit.id, async () => {
    const attachments = [];
    for (const input of uploadInputs) {
      attachments.push(await drive.complete(input?.uploadToken, "visitations", input?.fileId, request.user.id, undefined, unit.id));
    }
    return attachments;
  }, function* (tx, attachments) {
    const visitationResult = yield tx.prepare(`
      INSERT INTO client_visitations (
        visit_date, client_name, branch, contact_person, location, notes,
        created_by, organization_unit_id, created_by_name
      )
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      visitDate, clientName, branchName || "General", contactPerson, location, notes,
      request.user.id, unit.id, request.user.displayName
    );
    const visitationId = Number(visitationResult.lastInsertRowid);
    for (const attachment of attachments) {
      yield tx.prepare(`
        INSERT INTO client_visitation_attachments (
          visitation_id, file_id, drive_id, web_url, name, mime_type, file_size, account_email
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        visitationId, attachment.fileId, attachment.driveId, attachment.webUrl,
        attachment.name, attachment.type, attachment.size, attachment.accountEmail
      );
    }
    return visitationId;
  });
  response.status(201).json({ id: saved.id, attachments: uploadInputs.length });
});

app.get("/api/visitations/:id/attachments/:attachmentId", requireAuth, async (request, response) => {
  const visitationId = Number(request.params.id);
  const attachmentId = Number(request.params.attachmentId);
  if (!Number.isSafeInteger(visitationId) || !Number.isSafeInteger(attachmentId)) {
    return response.status(400).json({ error: "Select a valid visitation image." });
  }
  const row = await database.prepare(`
    SELECT v.id, v.created_by, v.organization_unit_id, a.file_id, a.drive_id,
      a.account_email
    FROM client_visitations v
    JOIN client_visitation_attachments a ON a.visitation_id = v.id AND a.id = ?
    WHERE v.id = ?
  `).get(attachmentId, visitationId);
  if (!row) return response.status(404).json({ error: "Visitation image not found." });
  if (!await userCanAccessOrganizationUnit(request.user.id, row.organization_unit_id)) {
    return response.status(403).json({ error: "This visitation proof is outside your organization scope." });
  }
  const canRead = request.user.permissions.includes("visitations:read_all") ||
    (request.user.permissions.includes("visitations:read_own") && row.created_by === request.user.id);
  if (!canRead) return response.status(403).json({ error: "Your user group cannot view this visitation image." });
  await drive.download(request, response, {driveId:row.drive_id, accountEmail:row.account_email}, row.file_id);
});

app.delete("/api/visitations/:id", requireAuth, async (request, response) => {
  const visitationId = Number(request.params.id);
  if (!Number.isSafeInteger(visitationId) || visitationId <= 0) {
    return response.status(400).json({ error: "Select a valid visitation record." });
  }
  const visitation = await database.prepare(
    "SELECT id, created_by, organization_unit_id FROM client_visitations WHERE id = ?"
  ).get(visitationId);
  if (!visitation) return response.status(404).json({ error: "Visitation record not found." });
  if (!await userCanAccessOrganizationUnit(request.user.id, visitation.organization_unit_id)) {
    return response.status(403).json({ error: "This visitation proof is outside your organization scope." });
  }
  const permission = visitation.created_by === request.user.id ? "visitations:delete_own" : "visitations:delete_all";
  if (!request.user.permissions.includes(permission)) {
    return response.status(403).json({ error: "Your user group cannot delete this visitation record." });
  }
  const attachments = await database.prepare(`
    SELECT id, file_id, drive_id, account_email
    FROM client_visitation_attachments WHERE visitation_id = ?
  `).all(visitationId);
  const pending = await database.atomic(function* (tx) {
    const removed = yield tx.prepare("DELETE FROM client_visitations WHERE id = ?").run(visitationId);
    if (!removed.changes) throw invalid("Visitation already removed.",409);
    return yield* queueRemovals(tx,attachments);
  });
  await finishRemoval(response,pending);
});

const ipLimiter = rateLimit({
  windowMs: 15 * 60 * 1000, limit: 500, skipSuccessfulRequests: true,
  standardHeaders: "draft-8", legacyHeaders: false,
  message: { error:"Too many attempts. Try again later." }
});
app.post("/api/auth/login", ipLimiter, loginLimiter, async (request, response) => {
  const username = typeof request.body?.username === "string" ? request.body.username.trim() : "";
  const password = typeof request.body?.password === "string" ? request.body.password : "";
  const row = await database.prepare(`
    SELECT u.id, u.password_salt, u.password_hash, u.session_version, u.active,
      u.username, u.display_name, u.group_id, u.must_change_password, g.name AS group_name, g.permissions_json
    FROM users u JOIN groups g ON g.id=u.group_id WHERE u.username = ? COLLATE NOCASE
  `).get(username);
  if (password.length > 1024) throw invalid("Invalid password.",401);
  const passwordHash = await scrypt(password, row?.password_salt || "receipt-recorder-invalid-user", 64);
  const expectedHash = Buffer.from(row?.password_hash || "0".repeat(128), "hex");
  const valid = passwordHash.length === expectedHash.length && crypto.timingSafeEqual(passwordHash, expectedHash);
  if (!row?.active || !valid) return response.status(401).json({ error: "Incorrect username or password, or this account is disabled." });

  const expiry = Date.now() + 8 * 60 * 60 * 1000;
  const sessionValue = `${row.id}.${expiry}.${row.session_version}.${signSession(row.id, expiry, row.session_version)}`;
  response.setHeader("Set-Cookie", [
    `${sessionCookie}=${sessionValue}; Max-Age=28800; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
  ]);
  response.json({ user: safeUser(row) });
});

app.post("/api/auth/logout", (_request, response) => {
  response.setHeader("Set-Cookie", [
    `${sessionCookie}=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
  ]);
  response.json({ authenticated: false });
});

app.post("/api/auth/change-password", requireAuth, async (request, response) => {
  if (!request.user.mustChangePassword) {
    return response.status(400).json({ error: "This account does not need a first-sign-in password change." });
  }
  const password = typeof request.body?.password === "string" ? request.body.password : "";
  if (password.length < 10 || password.length > 200) {
    return response.status(400).json({ error: "New passwords must be at least 10 characters and no more than 200 characters." });
  }
  const current = await database.prepare("SELECT password_salt, password_hash FROM users WHERE id = ?").get(request.user.id);
  if (!current) throw invalid("Sign in again.",401);
  const candidateHash = await scrypt(password, current.password_salt, 64);
  const currentHash = Buffer.from(current.password_hash, "hex");
  if (candidateHash.length === currentHash.length && crypto.timingSafeEqual(candidateHash, currentHash)) {
    return response.status(400).json({ error: "Choose a password different from your temporary password." });
  }
  const credentials = await hashPassword(password);
  const changed = await database.prepare(`
    UPDATE users
    SET password_salt = ?, password_hash = ?, must_change_password = 0,
      session_version = session_version + 1
    WHERE id = ? AND session_version = ? AND must_change_password = 1
  `).run(credentials.salt, credentials.hash, request.user.id, request.sessionVersion);
  if (!changed.changes) throw invalid("This password was already changed. Sign in again.",409);
  response.setHeader("Set-Cookie", [
    `${sessionCookie}=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
  ]);
  response.json({ updated: true, username: request.user.username });
});

app.get("/api/groups", requireAuth, async (_request, response) => {
  const groups = (await database.prepare(`
    SELECT g.id, g.name, g.description, g.permissions_json, g.is_system,
      COUNT(u.id) AS user_count
    FROM groups g LEFT JOIN users u ON u.group_id = g.id AND u.active = 1
    GROUP BY g.id ORDER BY g.name COLLATE NOCASE
  `).all()).map((group) => ({
    id: group.id,
    name: group.name,
    description: group.description,
    permissions: JSON.parse(group.permissions_json),
    isSystem: Boolean(group.is_system),
    userCount: group.user_count
  }));
  response.json({ groups });
});

app.get("/api/users/directory", requirePermission("receipts:read_all"), async (_request, response) => {
  const users = (await database.prepare(`
    SELECT u.id, u.username, u.display_name, u.group_id, u.active, g.name AS group_name
    FROM users u JOIN groups g ON g.id = u.group_id
    ORDER BY u.display_name COLLATE NOCASE
  `).all()).map((user) => ({
    id: user.id,
    username: user.username,
    displayName: user.display_name,
    groupId: user.group_id,
    groupName: user.group_name,
    active: Boolean(user.active)
  }));
  response.json({ users });
});

app.get("/api/fields", requireAuth, async (_request, response) => response.json({ fields: await visibleFields() }));
app.get("/api/particulars", requireAuth, async (_request, response) => {
  const particulars = await database.prepare(`
    SELECT id, label, active, sort_order
    FROM receipt_particulars WHERE active = 1 ORDER BY sort_order, id
  `).all();
  response.json({ particulars: particulars.map((item) => ({
    id: item.id,
    label: item.label,
    sortOrder: item.sort_order
  })) });
});

app.get("/api/receipts", requireAuth, async (request, response) => {
  const fields = Object.keys(request.query).some(k => k.startsWith("cf_")) ? await visibleFields() : [];
  const filters = getFilters(request, fields, response);
  if (!filters) return;
  const page = pageOptions(request.query, 50);
  const {totals, rows} = await database.snapshot(async db => {
    const totals = await db.prepare(`
      SELECT COUNT(*) AS count, COALESCE(SUM(r.amount_cents),0) AS cents
      FROM receipts r ${filters.values.filter_group_id !== undefined ? "LEFT JOIN users u ON u.id=r.created_by" : ""}
      WHERE ${filters.clauses.join(" AND ")}
    `).get(filters.values);
    return {totals, rows:await getReceiptRows(db, filters, page)};
  });
  const stats = finishPage(rows, page, "receipt_date");
  const receipts = rows.map((row) => ({
    id: row.id,
    date: row.receipt_date,
    siOrNumber: row.si_or_number,
    particulars: row.particulars,
    particularsCategory: row.particulars_category,
    particularsDetail: row.particulars_detail,
    amount: row.amount_cents / 100,
    customValues: JSON.parse(row.custom_values),
    revision: row.revision,
    imageUrl: row.onedrive_file_id ? "/api/receipts/" + row.id + "/image" : null,
    hasImage: Boolean(row.onedrive_file_id),
    hasAttachment: Boolean(row.onedrive_file_id),
    attachmentName: row.attachment_name,
    attachmentType: row.attachment_type,
    organizationUnitName: row.organization_unit_name,
    createdBy: row.created_by,
    creatorName: row.creator_name,
    createdAt: row.created_at,
    canEdit: userCan("receipts:edit_own", row, request.user),
    canDelete: userCan("receipts:delete_own", row, request.user)
  }));
  response.json({receipts, ...stats, totalCount:Number(totals.count), totalAmount:Number(totals.cents)/100});
});

app.post("/api/receipts", requirePermission("receipts:create"), async (request, response) => {
  const unit = await getEntryUnit(request.user.id, request.body?.organizationUnitId);
  const { date, siOrNumber, amount } = request.body || {};
  const amountNumber = typeof amount === "number" || typeof amount === "string" ? Number(amount) : NaN;
  if (!validDate(date)) return response.status(400).json({ error: "Enter a valid receipt date." });
  if (typeof siOrNumber !== "string" || !siOrNumber.trim() || siOrNumber.trim().length > 80) {
    return response.status(400).json({ error: "SI/OR number is required and must be 80 characters or fewer." });
  }
  const particularsResult = await validateParticularsInput(request.body);
  if (particularsResult.error) return response.status(400).json({ error: particularsResult.error });
  if (!Number.isFinite(amountNumber) || Math.round(amountNumber * 100) < 1 || amountNumber > 1000000000) {
    return response.status(400).json({ error: "Amount must be greater than zero and no more than 1,000,000,000." });
  }
  const customResult = validateCustomValues(request.body?.customValues || {}, await visibleFields());
  if (customResult.error) return response.status(400).json({ error: customResult.error });

  const saved = await submit(request, unit.id, () => receiptFiles(request, null, unit.id), function* (tx, [uploadedImage]) {
    const result = yield tx.prepare(`
      INSERT INTO receipts (
        receipt_date, si_or_number, particulars, particulars_category, particulars_detail,
        amount_cents, custom_values, created_by, organization_unit_id, created_by_name, image_url, onedrive_file_id,
        onedrive_account_email, attachment_name, attachment_type
      )
      VALUES (
        @date, @si_or_number, @particulars, @particulars_category, @particulars_detail,
        @amount_cents, @custom_values, @created_by, @organization_unit_id, @created_by_name, @image_url, @onedrive_file_id,
        @onedrive_account_email, @attachment_name, @attachment_type
      )
    `).run({
      date, si_or_number: siOrNumber.trim(), particulars: particularsResult.particulars,
      particulars_category: particularsResult.category, particulars_detail: particularsResult.detail,
      amount_cents: Math.round(amountNumber * 100), custom_values: JSON.stringify(customResult.values),
      created_by: request.user.id, organization_unit_id: unit.id,
      created_by_name: request.user.displayName,
      image_url: uploadedImage?.webUrl || null,
      onedrive_file_id: uploadedImage?.fileId || null,
      onedrive_account_email: uploadedImage?.accountEmail || null,
      attachment_name: uploadedImage?.name || null,
      attachment_type: uploadedImage?.type || null
    });
    return Number(result.lastInsertRowid);
  });
  response.status(201).json({ id:saved.id, imageUrl:null });
});

app.get("/api/receipts/:id/image", requireAuth, async (request, response) => {
  const id = Number(request.params.id);
  if (!Number.isSafeInteger(id) || id <= 0) return response.status(400).json({error:"Select a valid receipt."});
  const receipt = await database.prepare(`
    SELECT id, created_by, organization_unit_id, onedrive_file_id, onedrive_account_email
    FROM receipts WHERE id = ?
  `).get(id);
  if (!receipt) return response.status(404).json({error:"Receipt not found."});
  if (!await userCanAccessOrganizationUnit(request.user.id, receipt.organization_unit_id)) {
    return response.status(403).json({error:"This receipt is outside your organization scope."});
  }
  if (!receipt.onedrive_file_id) return response.status(404).json({error:"No attachment is attached to this receipt."});
  if (!userCan("receipts:read_own", receipt, request.user)) {
    return response.status(403).json({error:"Your user group cannot view this receipt attachment."});
  }
  await drive.download(request, response, {accountEmail:receipt.onedrive_account_email}, receipt.onedrive_file_id);
});

app.put("/api/receipts/:id", requireAuth, async (request, response) => {
  const receiptId = Number(request.params.id);
  if (!Number.isSafeInteger(receiptId) || receiptId <= 0) return response.status(400).json({ error: "Select a valid receipt." });
  const receipt = await database.prepare(`
    SELECT id, created_by, revision, onedrive_file_id, onedrive_account_email,
      custom_values, particulars_category, organization_unit_id
    FROM receipts WHERE id = ?
  `).get(receiptId);
  if (!receipt) return response.status(404).json({ error: "Receipt not found." });
  if (!await userCanAccessOrganizationUnit(request.user.id, receipt.organization_unit_id)) {
    return response.status(403).json({error:"This receipt is outside your organization scope."});
  }
  if (!userCan("receipts:edit_own", receipt, request.user)) {
    return response.status(403).json({ error: "Your user group cannot edit this receipt." });
  }
  const { date, siOrNumber, amount } = request.body || {};
  const amountNumber = typeof amount === "number" || typeof amount === "string" ? Number(amount) : NaN;
  if (!validDate(date)) return response.status(400).json({ error: "Enter a valid receipt date." });
  if (typeof siOrNumber !== "string" || !siOrNumber.trim() || siOrNumber.trim().length > 80) {
    return response.status(400).json({ error: "SI/OR number is required and must be 80 characters or fewer." });
  }
  const particularsResult = await validateParticularsInput(request.body, receipt.particulars_category || "");
  if (particularsResult.error) return response.status(400).json({ error: particularsResult.error });
  if (!Number.isFinite(amountNumber) || Math.round(amountNumber * 100) < 1 || amountNumber > 1000000000) {
    return response.status(400).json({ error: "Amount must be greater than zero and no more than 1,000,000,000." });
  }
  const activeFields = await visibleFields();
  const customResult = validateCustomValues(request.body?.customValues || {}, activeFields);
  if (customResult.error) return response.status(400).json({ error: customResult.error });
  const archived = JSON.parse(receipt.custom_values);
  for (const field of activeFields) delete archived[field.id];
  Object.assign(customResult.values, archived);
  let pendingRemoval;
  const saved = await submit(request, undefined, () => receiptFiles(request, receiptId), function* (tx, [uploadedImage]) {
    if (request.body.revision != null && request.body.revision !== receipt.revision) {
      throw invalid("This receipt changed. Refresh before editing it again.",409);
    }
    if (receipt.organization_unit_id != null) {
      const allowed = yield tx.prepare(`
        WITH RECURSIVE scope(id) AS (
          SELECT organization_unit_id FROM user_organization_units WHERE user_id=?
          UNION SELECT o.id FROM organization_units o JOIN scope s ON o.parent_id=s.id
        ) SELECT 1 FROM scope WHERE id=?
      `).get(request.user.id, receipt.organization_unit_id);
      if (!allowed) throw invalid("Your organization assignment changed.", 403);
    }
    const result = yield tx.prepare(`
      UPDATE receipts
      SET receipt_date = @date, si_or_number = @si_or_number, particulars = @particulars,
        particulars_category = @particulars_category, particulars_detail = @particulars_detail,
        amount_cents = @amount_cents, custom_values = @custom_values,
        image_url = CASE WHEN @replace_image = 1 THEN NULL ELSE image_url END,
        onedrive_file_id = COALESCE(@onedrive_file_id, onedrive_file_id),
        onedrive_account_email = COALESCE(@onedrive_account_email, onedrive_account_email),
        attachment_name = COALESCE(@attachment_name, attachment_name),
        attachment_type = COALESCE(@attachment_type, attachment_type),
        revision = revision + 1, updated_at = CURRENT_TIMESTAMP
      WHERE id = @id AND revision = @revision
    `).run({
      id: receiptId, revision: receipt.revision,
      date,
      si_or_number: siOrNumber.trim(),
      particulars: particularsResult.particulars,
      particulars_category: particularsResult.category,
      particulars_detail: particularsResult.detail,
      amount_cents: Math.round(amountNumber * 100),
      custom_values: JSON.stringify(customResult.values),
      replace_image: uploadedImage ? 1 : 0,
      onedrive_file_id: uploadedImage?.fileId || null,
      onedrive_account_email: uploadedImage?.accountEmail || null,
      attachment_name: uploadedImage?.name || null,
      attachment_type: uploadedImage?.type || null
    });
    if (!result.changes) throw invalid("This receipt changed. Refresh before editing it again.", 409);
    if (uploadedImage && receipt.onedrive_file_id) {
      const email = receipt.onedrive_account_email || (yield tx.prepare("SELECT account_email FROM onedrive_auth WHERE id=1").get())?.account_email;
      if (email) [pendingRemoval] = yield* queueRemovals(tx,[{file_id:receipt.onedrive_file_id,account_email:email}]);
    }
    return receiptId;
  });
  const changed = Boolean(request.body.imageUploadToken || request.body.imageData);
  let warning = null;
  if (!saved.replay && changed && receipt.onedrive_file_id) {
    try {
      if (!pendingRemoval) throw Error("Unassigned storage account.");
      await processRemoval(pendingRemoval);
    } catch {
      warning = "the previous OneDrive photo could not be deleted. Contact an administrator to review it.";
    }
  }
  response.json({ updated:true, attachmentUpdated:changed, imageUpdated:changed, warning });
});

app.delete("/api/receipts/:id", requireAuth, async (request, response) => {
  const receiptId = Number(request.params.id);
  if (!Number.isSafeInteger(receiptId) || receiptId <= 0) return response.status(400).json({ error: "Select a valid receipt." });
  const receipt = await database.prepare(`
    SELECT id, revision, created_by, organization_unit_id, onedrive_file_id, onedrive_account_email
    FROM receipts WHERE id = ?
  `).get(receiptId);
  if (!receipt) return response.status(404).json({ error: "Receipt not found." });
  if (!await userCanAccessOrganizationUnit(request.user.id, receipt.organization_unit_id)) {
    return response.status(403).json({error:"This receipt is outside your organization scope."});
  }
  if (!userCan("receipts:delete_own", receipt, request.user)) {
    return response.status(403).json({ error: "Your user group cannot delete this receipt." });
  }
  if (request.get("X-Receipt-Revision") !== undefined && Number(request.get("X-Receipt-Revision")) !== receipt.revision) {
    throw invalid("The receipt has changed. Refresh before deleting.",409);
  }
  const files = [];
  if (receipt.onedrive_file_id) {
    let email = receipt.onedrive_account_email;
    if (!email) {
      email = (await getOneDriveAuth())?.account_email;
      const check = email && await graphRequest("/me/drive/items/" + encodeURIComponent(receipt.onedrive_file_id),{},email);
      if (!check?.ok) throw invalid("File not found in the connected account. The receipt was kept.",502);
    }
    files.push({file_id:receipt.onedrive_file_id, account_email:email});
  }
  const pending = await database.atomic(function* (tx) {
    const removed = yield tx.prepare("DELETE FROM receipts WHERE id=? AND revision=?").run(receiptId,receipt.revision);
    if (!removed.changes) throw invalid("The receipt has changed. Refresh the register.",409);
    return yield* queueRemovals(tx,files);
  });
  await finishRemoval(response,pending);
});

app.get("/api/admin/permissions", requirePermission("groups:manage"), (_request, response) => response.json({ permissions }));

app.get("/api/admin/organization", requirePermission("users:manage"), async (_request, response) => {
  const units = (await database.prepare(`
    SELECT id, name, unit_type, parent_id
    FROM organization_units
    ORDER BY CASE unit_type WHEN 'head_office' THEN 0 WHEN 'area' THEN 1 ELSE 2 END,
      parent_id, name COLLATE NOCASE
  `).all()).map((unit) => ({
    id: Number(unit.id),
    name: unit.name,
    type: unit.unit_type,
    parentId: unit.parent_id === null ? null : Number(unit.parent_id)
  }));
  const userRows = await database.prepare(`
    SELECT u.id AS user_id, u.display_name, u.username, g.name AS group_name,
      user_organization_units.organization_unit_id, user_organization_units.is_primary
    FROM users u
    JOIN groups g ON g.id = u.group_id
    LEFT JOIN user_organization_units ON user_organization_units.user_id = u.id
    ORDER BY u.display_name COLLATE NOCASE, user_organization_units.organization_unit_id
  `).all();
  const usersById = new Map();
  for (const row of userRows) {
    let user = usersById.get(Number(row.user_id));
    if (!user) {
      user = {
        id: Number(row.user_id),
        displayName: row.display_name,
        username: row.username,
        groupName: row.group_name,
        unitIds: [],
        primaryUnitId: null
      };
      usersById.set(user.id, user);
    }
    if (row.organization_unit_id !== null) {
      const unitId = Number(row.organization_unit_id);
      user.unitIds.push(unitId);
      if (row.is_primary) user.primaryUnitId = unitId;
    }
  }
  response.json({ units, users: [...usersById.values()] });
});

app.post("/api/admin/organization/units", requirePermission("users:manage"), async (request, response) => {
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  const type = request.body?.type;
  const parentId = Number(request.body?.parentId);
  if (!name || name.length > 80) {
    return response.status(400).json({ error: "Organization unit names must be 1–80 characters." });
  }
  if (!["area", "branch"].includes(type)) {
    return response.status(400).json({ error: "Organization units must be an area or branch." });
  }
  if (!Number.isSafeInteger(parentId) || parentId <= 0) {
    return response.status(400).json({ error: "Choose a valid parent organization unit." });
  }
  const parent = await database.prepare(
    "SELECT id, unit_type FROM organization_units WHERE id = ?"
  ).get(parentId);
  const expectedParentType = type === "area" ? "head_office" : "area";
  if (!parent || parent.unit_type !== expectedParentType) {
    return response.status(400).json({
      error: type === "area" ? "Areas must be under Head Office." : "Branches must be under an area."
    });
  }
  const duplicate = await database.prepare(`
    SELECT id FROM organization_units
    WHERE parent_id = ? AND name = ? COLLATE NOCASE
  `).get(parentId, name);
  if (duplicate) return response.status(409).json({ error: "A unit with this name already exists under that parent." });
  try {
    const result = await database.prepare(`
      INSERT INTO organization_units (name, unit_type, parent_id)
      VALUES (?, ?, ?)
    `).run(name, type, parentId);
    response.status(201).json({ id: Number(result.lastInsertRowid) });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") {
      return response.status(409).json({ error: "A unit with this name already exists under that parent." });
    }
    throw error;
  }
});

app.patch("/api/admin/organization/units/:id", requirePermission("users:manage"), async (request, response) => {
  const unitId = Number(request.params.id);
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  if (!Number.isSafeInteger(unitId) || unitId <= 0) {
    return response.status(400).json({ error: "Select a valid organization unit." });
  }
  if (!name || name.length > 80) {
    return response.status(400).json({ error: "Organization unit names must be 1–80 characters." });
  }
  const unit = await database.prepare(
    "SELECT id, unit_type, parent_id FROM organization_units WHERE id = ?"
  ).get(unitId);
  if (!unit || unit.unit_type === "head_office") {
    return response.status(404).json({ error: "This organization unit cannot be renamed." });
  }
  const duplicate = await database.prepare(`
    SELECT id FROM organization_units
    WHERE parent_id = ? AND name = ? COLLATE NOCASE AND id <> ?
  `).get(unit.parent_id, name, unitId);
  if (duplicate) return response.status(409).json({ error: "A unit with this name already exists under that parent." });
  try {
    await database.prepare("UPDATE organization_units SET name = ? WHERE id = ?").run(name, unitId);
    response.json({ updated: true });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") {
      return response.status(409).json({ error: "A unit with this name already exists under that parent." });
    }
    throw error;
  }
});

app.delete("/api/admin/organization/units/:id", requirePermission("users:manage"), async (request, response) => {
  const unitId = Number(request.params.id);
  if (!Number.isSafeInteger(unitId) || unitId <= 0) {
    return response.status(400).json({ error: "Select a valid organization unit." });
  }
  const unit = await database.prepare(
    "SELECT id, unit_type FROM organization_units WHERE id = ?"
  ).get(unitId);
  if (!unit || unit.unit_type === "head_office") {
    return response.status(404).json({ error: "Head Office cannot be removed." });
  }
  const hasChildren = await database.prepare(
    "SELECT id FROM organization_units WHERE parent_id = ? LIMIT 1"
  ).get(unitId);
  const hasMembers = await database.prepare(
    "SELECT user_id FROM user_organization_units WHERE organization_unit_id = ? LIMIT 1"
  ).get(unitId);
  const hasReceipts = await database.prepare(
    "SELECT id FROM receipts WHERE organization_unit_id = ? LIMIT 1"
  ).get(unitId);
  const hasVisitations = await database.prepare(
    "SELECT id FROM client_visitations WHERE organization_unit_id = ? LIMIT 1"
  ).get(unitId);
  if (hasChildren || hasMembers || hasReceipts || hasVisitations) {
    return response.status(409).json({
      error: "This unit still has child units, assigned users, or records. Reassign or remove those first."
    });
  }
  await database.prepare("DELETE FROM organization_units WHERE id = ?").run(unitId);
  response.json({ deleted: true });
});

app.put("/api/admin/organization/users/:id/units", requirePermission("users:manage"), async (request, response) => {
  const userId = Number(request.params.id);
  const unitIds = request.body?.unitIds;
  const primaryUnitId = Number(request.body?.primaryUnitId);
  if (!Number.isSafeInteger(userId) || userId <= 0) {
    return response.status(400).json({ error: "Select a valid user." });
  }
  if (!await database.prepare("SELECT id FROM users WHERE id = ?").get(userId)) {
    return response.status(404).json({ error: "User not found." });
  }
  if (!Array.isArray(unitIds) || unitIds.length < 1 || unitIds.length > 100 ||
      unitIds.some((id) => !Number.isSafeInteger(id) || id <= 0) ||
      new Set(unitIds).size !== unitIds.length ||
      !Number.isSafeInteger(primaryUnitId) || !unitIds.includes(primaryUnitId)) {
    return response.status(400).json({
      error: "Assign at least one valid organization unit and select one of them as primary."
    });
  }
  const placeholders = unitIds.map(() => "?").join(", ");
  const validUnits = await database.prepare(
    `SELECT id FROM organization_units WHERE id IN (${placeholders})`
  ).all(...unitIds);
  if (validUnits.length !== unitIds.length) {
    return response.status(400).json({ error: "One or more selected organization units no longer exist." });
  }
  const deleteUnselectedSql = `
    DELETE FROM user_organization_units
    WHERE user_id = ? AND organization_unit_id NOT IN (${placeholders})
  `;
  if (database.remote) {
    await database.transaction(async (transaction) => {
      await transaction.query(
        "UPDATE user_organization_units SET is_primary = 0 WHERE user_id = ?",
        [userId]
      );
      for (const unitId of unitIds) {
        await transaction.query(`
          INSERT INTO user_organization_units (user_id, organization_unit_id, is_primary)
          VALUES (?, ?, 0)
          ON CONFLICT (user_id, organization_unit_id) DO NOTHING
        `, [userId, unitId]);
      }
      await transaction.query(deleteUnselectedSql, [userId, ...unitIds]);
      await transaction.query(`
        UPDATE user_organization_units SET is_primary = 1
        WHERE user_id = ? AND organization_unit_id = ?
      `, [userId, primaryUnitId]);
    });
  } else {
    await database.transaction(() => {
      database.prepare(
        "UPDATE user_organization_units SET is_primary = 0 WHERE user_id = ?"
      ).run(userId);
      for (const unitId of unitIds) {
        database.prepare(`
          INSERT INTO user_organization_units (user_id, organization_unit_id, is_primary)
          VALUES (?, ?, 0)
          ON CONFLICT (user_id, organization_unit_id) DO NOTHING
        `).run(userId, unitId);
      }
      database.prepare(deleteUnselectedSql).run(userId, ...unitIds);
      database.prepare(`
        UPDATE user_organization_units SET is_primary = 1
        WHERE user_id = ? AND organization_unit_id = ?
      `).run(userId, primaryUnitId);
    });
  }
  response.json({ updated: true });
});

app.get("/api/admin/users", requirePermission("users:manage"), async (_request, response) => {
  const users = (await database.prepare(`
    SELECT u.id, u.username, u.display_name, u.group_id, u.active, u.created_at,
      g.name AS group_name
    FROM users u JOIN groups g ON g.id = u.group_id
    ORDER BY u.display_name COLLATE NOCASE
  `).all()).map((user) => ({
    id: user.id,
    username: user.username,
    displayName: user.display_name,
    groupId: user.group_id,
    groupName: user.group_name,
    active: Boolean(user.active),
    createdAt: user.created_at
  }));
  response.json({ users });
});

app.post("/api/admin/users", requirePermission("users:manage"), async (request, response) => {
  const username = typeof request.body?.username === "string" ? request.body.username.trim() : "";
  const displayName = typeof request.body?.displayName === "string" ? request.body.displayName.trim() : "";
  const password = typeof request.body?.password === "string" ? request.body.password : "";
  const groupId = Number(request.body?.groupId);
  if (!/^[A-Za-z0-9._-]{3,40}$/.test(username)) return response.status(400).json({ error: "Username must be 3–40 characters: letters, numbers, dots, dashes, or underscores." });
  if (!displayName || displayName.length > 80) return response.status(400).json({ error: "Enter a display name of 1–80 characters." });
  if (await database.prepare("SELECT id FROM users WHERE username = ? COLLATE NOCASE").get(username)) {
    return response.status(409).json({ error: "A user with this username already exists." });
  }
  if (password.length < 10 || password.length > 200) return response.status(400).json({ error: "New passwords must be at least 10 characters and no more than 200 characters." });
  if (!Number.isSafeInteger(groupId) || !await database.prepare("SELECT id FROM groups WHERE id = ?").get(groupId)) {
    return response.status(400).json({ error: "Choose a valid user group." });
  }
  const credentials = await hashPassword(password);
  try {
    const result = await database.prepare(`
      INSERT INTO users (username, display_name, password_salt, password_hash, group_id)
      VALUES (?, ?, ?, ?, ?)
    `).run(username, displayName, credentials.salt, credentials.hash, groupId);
    response.status(201).json({ id: Number(result.lastInsertRowid) });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") {
      return response.status(409).json({ error: "A user with this username already exists." });
    }
    throw error;
  }
});

const bulkUserHeaders = ["username", "full name", "user group", "temporary password"];
const bulkUserLimit = 200;

app.get("/api/admin/users/template.xlsx", requirePermission("users:manage"), async (_request, response, next) => {
  try {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Users");
    sheet.columns = [
      { header: "Username", key: "username", width: 24 },
      { header: "Full Name", key: "fullName", width: 32 },
      { header: "User Group", key: "userGroup", width: 24 },
      { header: "Temporary Password", key: "temporaryPassword", width: 28 }
    ];
    sheet.getRow(1).font = { bold: true };
    const instructions = workbook.addWorksheet("Instructions");
    instructions.addRows([
      ["Bulk user upload"],
      ["Fill in one user per row on the Users sheet. Keep the column headers unchanged."],
      ["User Group must exactly match an existing group, such as Field Officer."],
      ["Temporary Password must be 10–200 characters. Each user must change it at first sign-in."],
      [`Upload a maximum of ${bulkUserLimit} users per file. Invalid rows are skipped and reported.`]
    ]);
    const buffer = await workbook.xlsx.writeBuffer();
    response.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    response.setHeader("Content-Disposition", 'attachment; filename="user-upload-template.xlsx"');
    response.send(Buffer.from(buffer));
  } catch (error) {
    next(error);
  }
});

app.post(
  "/api/admin/users/bulk",
  requirePermission("users:manage"),
  express.raw({
    type: [
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "application/octet-stream"
    ],
    limit: "2mb"
  }),
  async (request, response) => {
    if (!Buffer.isBuffer(request.body) || request.body.length === 0) {
      return response.status(400).json({ error: "Choose a non-empty .xlsx file to upload." });
    }

    let workbook;
    try {
      workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(request.body);
    } catch {
      return response.status(400).json({ error: "The uploaded file is not a readable Excel .xlsx workbook." });
    }

    const sheet = workbook.getWorksheet("Users") || workbook.worksheets[0];
    if (!sheet) return response.status(400).json({ error: "The workbook must contain a Users worksheet." });
    const headers = sheet.getRow(1).values.slice(1).map((value) =>
      typeof value === "string" ? value.trim().toLowerCase() : ""
    );
    if (!bulkUserHeaders.every((header) => headers.includes(header))) {
      return response.status(400).json({
        error: "The Users worksheet must include Username, Full Name, User Group, and Temporary Password columns."
      });
    }
    const headerIndexes = Object.fromEntries(bulkUserHeaders.map((header) => [
      header,
      headers.indexOf(header) + 1
    ]));
    const rows = [];
    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber > 1 && row.values.some((value) => value !== null && value !== undefined && value !== "")) {
        rows.push({ rowNumber, row });
      }
    });
    if (rows.length > bulkUserLimit) {
      return response.status(400).json({ error: `Upload no more than ${bulkUserLimit} user rows per file.` });
    }
    if (!rows.length) return response.status(400).json({ error: "The Users worksheet contains no user rows." });

    const groups = await database.prepare('SELECT id, name FROM groups').all();
    const groupsByName = new Map(groups.map((group) => [group.name.trim().toLowerCase(), group]));
    const existingUsers = await database.prepare("SELECT username FROM users").all();
    const usedUsernames = new Set(existingUsers.map((user) => user.username.toLowerCase()));
    const results = [];

    const cellText = (cell, trim = true) => {
      const value = cell.value;
      if (typeof value === "string") return trim ? value.trim() : value;
      if (typeof value === "number") return String(value);
      if (value && typeof value === "object" && Array.isArray(value.richText)) {
        const text = value.richText.map((part) => part.text).join("");
        return trim ? text.trim() : text;
      }
      return "";
    };

    for (const { rowNumber, row } of rows) {
      const username = cellText(row.getCell(headerIndexes["username"]));
      const displayName = cellText(row.getCell(headerIndexes["full name"]));
      const groupName = cellText(row.getCell(headerIndexes["user group"]));
      const temporaryPassword = cellText(row.getCell(headerIndexes["temporary password"]), false);
      let error = "";
      const group = groupsByName.get(groupName.toLowerCase());

      if (!/^[A-Za-z0-9._-]{3,40}$/.test(username)) {
        error = "Username must be 3–40 letters, numbers, dots, dashes, or underscores.";
      } else if (usedUsernames.has(username.toLowerCase())) {
        error = "A user with this username already exists or is duplicated in this file.";
      } else if (!displayName || displayName.length > 80) {
        error = "Full Name must be 1–80 characters.";
      } else if (!group) {
        error = "User Group must match an existing group name.";
      } else if (temporaryPassword.length < 10 || temporaryPassword.length > 200) {
        error = "Temporary Password must be 10–200 characters.";
      }

      if (!error) {
        const credentials = await hashPassword(temporaryPassword);
        try {
          await database.prepare(`
            INSERT INTO users (
              username, display_name, password_salt, password_hash, group_id, must_change_password
            ) VALUES (?, ?, ?, ?, ?, 1)
          `).run(username, displayName, credentials.salt, credentials.hash, group.id);
          usedUsernames.add(username.toLowerCase());
        } catch (insertError) {
          if (insertError.code === "SQLITE_CONSTRAINT_UNIQUE" || insertError.code === "23505") {
            error = "A user with this username already exists or is duplicated in this file.";
          } else {
            throw insertError;
          }
        }
      }
      results.push({
        row: rowNumber,
        username,
        status: error ? "skipped" : "created",
        message: error || "Created; user must change the temporary password at first sign-in."
      });
    }

    response.json({
      created: results.filter((result) => result.status === "created").length,
      skipped: results.filter((result) => result.status === "skipped").length,
      results
    });
  }
);

app.put("/api/admin/users/:id", requirePermission("users:manage"), async (request, response) => {
  const userId = Number(request.params.id);
  if (!Number.isSafeInteger(userId) || userId <= 0) return response.status(400).json({ error: "Select a valid user." });
  const current = await database.prepare("SELECT id, group_id, active FROM users WHERE id = ?").get(userId);
  if (!current) return response.status(404).json({ error: "User not found." });
  const username = typeof request.body?.username === "string" ? request.body.username.trim() : "";
  const displayName = typeof request.body?.displayName === "string" ? request.body.displayName.trim() : "";
  const password = typeof request.body?.password === "string" ? request.body.password : "";
  const groupId = Number(request.body?.groupId);
  const active = request.body?.active === undefined ? Boolean(current.active) : request.body.active === true;
  if (!/^[A-Za-z0-9._-]{3,40}$/.test(username)) return response.status(400).json({ error: "Username must be 3–40 characters: letters, numbers, dots, dashes, or underscores." });
  if (!displayName || displayName.length > 80) return response.status(400).json({ error: "Enter a display name of 1–80 characters." });
  if (password && (password.length < 10 || password.length > 200)) return response.status(400).json({ error: "New passwords must be at least 10 characters and no more than 200 characters." });
  if (!Number.isSafeInteger(groupId) || !await database.prepare("SELECT id FROM groups WHERE id = ?").get(groupId)) {
    return response.status(400).json({ error: "Choose a valid user group." });
  }
  if (userId === request.user.id && (!active || groupId !== current.group_id)) {
    return response.status(400).json({ error: "You cannot disable or move your own account to a different group." });
  }
  const oldPermissions = await queryPermissionsForGroup(current.group_id);
  const newPermissions = await queryPermissionsForGroup(groupId);
  const losesAdminAccess = oldPermissions.includes("users:manage") && oldPermissions.includes("groups:manage") &&
    !(newPermissions.includes("users:manage") && newPermissions.includes("groups:manage"));
  if (current.active && (!active || losesAdminAccess) && !await hasActiveAdministrator(userId)) {
    return response.status(400).json({ error: "You cannot remove or disable the last active system administrator." });
  }

  const credentials = password ? await hashPassword(password) : null;
  const accountStatusChanged = Boolean(current.active) !== active;
  try {
    await database.prepare(`
      UPDATE users
      SET username = @username, display_name = @display_name, group_id = @group_id,
        active = @active,
        password_salt = COALESCE(@password_salt, password_salt),
        password_hash = COALESCE(@password_hash, password_hash),
        must_change_password = CASE WHEN @session_version_increment = 1 THEN 1 ELSE must_change_password END,
        session_version = session_version + @session_version_increment
      WHERE id = @id
    `).run({
      id: userId,
      username,
      display_name: displayName,
      group_id: groupId,
      active: active ? 1 : 0,
      session_version_increment: credentials || accountStatusChanged ? 1 : 0,
      password_salt: credentials?.salt || null,
      password_hash: credentials?.hash || null
    });
    if (credentials && userId === request.user.id) {
      response.setHeader("Set-Cookie", [
        `${sessionCookie}=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax${isProduction ? "; Secure" : ""}`
      ]);
    }
    response.json({ updated: true, signedOut: Boolean(credentials && userId === request.user.id) });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") return response.status(409).json({ error: "That username is already in use." });
    throw error;
  }
});

app.delete("/api/admin/users/:id", requirePermission("users:manage"), async (request, response) => {
  const userId = Number(request.params.id);
  if (!Number.isSafeInteger(userId) || userId <= 0) return response.status(400).json({ error: "Select a valid user." });
  const target = await findUserById(userId);
  if (!target) return response.status(404).json({ error: "User not found." });
  if (userId === request.user.id) return response.status(400).json({ error: "You cannot delete your own account." });
  if (isAdmin(target) && !await hasActiveAdministrator(userId)) {
    return response.status(400).json({ error: "You cannot delete the last active system administrator." });
  }
  await database.prepare("DELETE FROM users WHERE id = ?").run(userId);
  response.json({ deleted: true });
});

app.post("/api/admin/groups", requirePermission("groups:manage"), async (request, response) => {
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  const description = typeof request.body?.description === "string" ? request.body.description.trim() : "";
  const groupPermissions = validatedPermissions(request.body?.permissions);
  if (!name || name.length > 60) return response.status(400).json({ error: "Group name is required and must be 60 characters or fewer." });
  if (description.length > 240) return response.status(400).json({ error: "Group description must be 240 characters or fewer." });
  if (!groupPermissions) return response.status(400).json({ error: "Choose valid group permissions." });
  try {
    const result = await database.prepare(`
      INSERT INTO groups (name, description, permissions_json, is_system)
      VALUES (?, ?, ?, 0)
    `).run(name, description, JSON.stringify(groupPermissions));
    response.status(201).json({ id: Number(result.lastInsertRowid) });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") return response.status(409).json({ error: "That group name is already in use." });
    throw error;
  }
});

app.put("/api/admin/groups/:id", requirePermission("groups:manage"), async (request, response) => {
  const groupId = Number(request.params.id);
  if (!Number.isSafeInteger(groupId) || groupId <= 0) return response.status(400).json({ error: "Select a valid group." });
  const group = await database.prepare("SELECT id, is_system FROM groups WHERE id = ?").get(groupId);
  if (!group) return response.status(404).json({ error: "Group not found." });
  const name = typeof request.body?.name === "string" ? request.body.name.trim() : "";
  const description = typeof request.body?.description === "string" ? request.body.description.trim() : "";
  const groupPermissions = validatedPermissions(request.body?.permissions);
  if (!name || name.length > 60) return response.status(400).json({ error: "Group name is required and must be 60 characters or fewer." });
  if (group.is_system) {
    const existingName = (await database.prepare("SELECT name FROM groups WHERE id = ?").get(groupId)).name;
    if (name.toLowerCase() !== existingName.toLowerCase()) {
      return response.status(400).json({ error: "Default system group names cannot be changed." });
    }
  }
  if (description.length > 240) return response.status(400).json({ error: "Group description must be 240 characters or fewer." });
  if (!groupPermissions) return response.status(400).json({ error: "Choose valid group permissions." });
  const currentPermissions = await queryPermissionsForGroup(groupId);
  const removesAdminAccess = currentPermissions.includes("users:manage") && currentPermissions.includes("groups:manage") &&
    !(groupPermissions.includes("users:manage") && groupPermissions.includes("groups:manage"));
  if (removesAdminAccess && !await hasActiveAdministrator(null, groupId, groupPermissions)) {
    return response.status(400).json({ error: "This change would remove the last active system administrator." });
  }
  try {
    await database.prepare(`
      UPDATE groups SET name = ?, description = ?, permissions_json = ? WHERE id = ?
    `).run(name, description, JSON.stringify(groupPermissions), groupId);
    response.json({ updated: true });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT_UNIQUE" || error.code === "23505") return response.status(409).json({ error: "That group name is already in use." });
    throw error;
  }
});

app.delete("/api/admin/groups/:id", requirePermission("groups:manage"), async (request, response) => {
  const groupId = Number(request.params.id);
  if (!Number.isSafeInteger(groupId) || groupId <= 0) return response.status(400).json({ error: "Select a valid group." });
  const group = await database.prepare("SELECT id, is_system FROM groups WHERE id = ?").get(groupId);
  if (!group) return response.status(404).json({ error: "Group not found." });
  if (group.is_system) return response.status(400).json({ error: "Default system groups cannot be deleted. Edit their permissions instead." });
  if (await database.prepare("SELECT id FROM users WHERE group_id = ? LIMIT 1").get(groupId)) {
    return response.status(400).json({ error: "Reassign or delete this group's user accounts before deleting it." });
  }
  await database.prepare("DELETE FROM groups WHERE id = ?").run(groupId);
  response.json({ deleted: true });
});

app.get("/api/admin/fields", requirePermission("fields:manage"), async (_request, response) => {
  const fields = (await database.prepare(`
    SELECT id, label, field_type, required, options_json, active, sort_order
    FROM receipt_fields ORDER BY sort_order, id
  `).all()).map((field) => ({
    id: field.id,
    label: field.label,
    type: field.field_type,
    required: Boolean(field.required),
    options: JSON.parse(field.options_json),
    active: Boolean(field.active),
    sortOrder: field.sort_order
  }));
  response.json({ fields });
});

app.get("/api/admin/particulars", requirePermission("particulars:manage"), async (_request, response) => {
  const particulars = await database.prepare(`
    SELECT id, label, active, sort_order
    FROM receipt_particulars ORDER BY sort_order, id
  `).all();
  response.json({ particulars: particulars.map((item) => ({
    id: item.id,
    label: item.label,
    active: Boolean(item.active),
    sortOrder: item.sort_order
  })) });
});

app.post("/api/admin/particulars", requirePermission("particulars:manage"), async (request, response) => {
  const label = typeof request.body?.label === "string" ? request.body.label.trim() : "";
  if (!label || label.length > 60) {
    return response.status(400).json({ error: "Particulars choices must be 1-60 characters." });
  }
  if (await database.prepare("SELECT id FROM receipt_particulars WHERE label = ? COLLATE NOCASE").get(label)) {
    return response.status(409).json({ error: "That particulars choice already exists." });
  }
  const result = await database.prepare(`
    INSERT INTO receipt_particulars (label, active, sort_order)
    VALUES (?, 1, (SELECT COALESCE(MAX(sort_order), -1) + 1 FROM receipt_particulars))
  `).run(label);
  response.status(201).json({ id: Number(result.lastInsertRowid) });
});

app.put("/api/admin/particulars/:id", requirePermission("particulars:manage"), async (request, response) => {
  const particularsId = Number(request.params.id);
  if (!Number.isSafeInteger(particularsId) || particularsId <= 0) {
    return response.status(400).json({ error: "Select a valid particulars choice." });
  }
  if (typeof request.body?.active !== "boolean") {
    return response.status(400).json({ error: "Choose whether the particulars choice should be active." });
  }
  const result = await database.prepare(`
    UPDATE receipt_particulars SET active = ? WHERE id = ?
  `).run(request.body.active ? 1 : 0, particularsId);
  if (!result.changes) return response.status(404).json({ error: "Particulars choice not found." });
  response.json({ updated: true });
});

app.post("/api/admin/fields", requirePermission("fields:manage"), async (request, response) => {
  const validated = validateFieldInput(request.body);
  if (validated.error) return response.status(400).json({ error: validated.error });
  const field = validated.field;
  const result = await database.prepare(`
    INSERT INTO receipt_fields (label, field_type, required, options_json, sort_order)
    VALUES (?, ?, ?, ?, ?)
  `).run(field.label, field.type, field.required ? 1 : 0, JSON.stringify(field.options), field.sortOrder);
  response.status(201).json({ id: Number(result.lastInsertRowid) });
});

app.put("/api/admin/fields/:id", requirePermission("fields:manage"), async (request, response) => {
  const fieldId = Number(request.params.id);
  if (!Number.isSafeInteger(fieldId) || fieldId <= 0) return response.status(400).json({ error: "Select a valid field." });
  if (!await database.prepare("SELECT id FROM receipt_fields WHERE id = ?").get(fieldId)) return response.status(404).json({ error: "Field not found." });
  const validated = validateFieldInput(request.body);
  if (validated.error) return response.status(400).json({ error: validated.error });
  const field = validated.field;
  await database.prepare(`
    UPDATE receipt_fields
    SET label = ?, field_type = ?, required = ?, options_json = ?, sort_order = ?
    WHERE id = ?
  `).run(field.label, field.type, field.required ? 1 : 0, JSON.stringify(field.options), field.sortOrder, fieldId);
  response.json({ updated: true });
});

app.delete("/api/admin/fields/:id", requirePermission("fields:manage"), async (request, response) => {
  const fieldId = Number(request.params.id);
  if (!Number.isSafeInteger(fieldId) || fieldId <= 0) return response.status(400).json({ error: "Select a valid field." });
  const result = await database.prepare("UPDATE receipt_fields SET active = 0 WHERE id = ? AND active = 1").run(fieldId);
  if (result.changes === 0) return response.status(404).json({ error: "Active field not found." });
  response.json({ deactivated: true });
});

app.get("/api/receipts/export.xlsx", requirePermission("receipts:export"), async (request, response, next) => {
  const filters = getFilters(request, await visibleFields(), response);
  if (!filters) return;
  try {
    const origin = process.env.APP_URL || (isProduction ? null : request.protocol + "://" + request.get("host"));
    if (!origin || (isProduction && new URL(origin).protocol !== "https:")) throw invalid("Configure the HTTPS APP_URL for Excel links.",503);
    const fields = await database.prepare(`
      SELECT id, label, active FROM receipt_fields ORDER BY sort_order, id
    `).all();
    const filename = `receipts-${new Date().toISOString().slice(0, 10)}.xlsx`;
    response.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    response.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream:response,useStyles:true,useSharedStrings:false});
    workbook.creator = "Zurich Finance Corporation";
    workbook.created = new Date();
    const sheet = workbook.addWorksheet("Receipts", {
      views: [{ state: "frozen", ySplit: 1 }]
    });
    const baseColumns = [
      { header: "Date", key: "date", width: 16 },
      { header: "SI/OR Number", key: "siOrNumber", width: 22 },
      { header: "Particulars", key: "particulars", width: 24 },
      { header: "Other Notes", key: "particularsDetail", width: 48 },
      { header: "Amount (PHP)", key: "amount", width: 18 },
      { header: "Entered By", key: "enteredBy", width: 24 }
    ];
    const customColumns = fields.map((field) => ({
      header: field.active ? field.label : `${field.label} (Archived)`,
      key: `custom_${field.id}`,
      width: Math.min(32, Math.max(16, field.label.length + 4))
    }));
    sheet.columns = [
      ...baseColumns,
      ...customColumns,
      { header: "Receipt Attachment", key: "imageLink", width: 24 }
    ];
    let count = 0;
    sheet.getColumn("date").numFmt = "yyyy-mm-dd";
    sheet.getColumn("amount").numFmt = '"₱"#,##0.00';
    sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    sheet.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF163B3A" } };
    await database.snapshot(async db => {
      let page = {limit:100};
      for (;;) {
        if (response.destroyed) throw Error("Export disconnected.");
        const receipts = await getReceiptRows(db, filters, page);
        const {hasMore,nextCursor} = finishPage(receipts,page,"receipt_date");
        for (const receipt of receipts) {
          const customValues = JSON.parse(receipt.custom_values);
          const row = {
            date: new Date(`${receipt.receipt_date}T00:00:00.000Z`),
            siOrNumber: escapeExcelText(receipt.si_or_number),
            particulars: escapeExcelText(receipt.particulars_category || receipt.particulars),
            particularsDetail: escapeExcelText(receipt.particulars_detail || ""),
            amount: receipt.amount_cents / 100,
            enteredBy: escapeExcelText(receipt.creator_name || "Former user"),
            imageLink: receipt.onedrive_file_id
              ? { text: "Open receipt attachment", hyperlink: new URL("/index.html?receiptAttachment=" + receipt.id, origin).href }
              : ""
          };
          for (const field of fields) row[`custom_${field.id}`] = escapeExcelText(customValues[String(field.id)] || "");
          sheet.addRow(row).commit();
          count++;
        }
        if (!hasMore) break;
        page = pageOptions({cursor:nextCursor},100);
        await new Promise(resolve => setImmediate(resolve));
      }
    });
    sheet.autoFilter = `A1:${sheet.getColumn(sheet.columns.length).letter}${count + 1}`;
    sheet.addRow({});
    const totalRow = sheet.addRow({
      particulars: "TOTAL",
      amount: {
        formula: `SUM(${sheet.getColumn("amount").letter}2:${sheet.getColumn("amount").letter}${Math.max(2, count + 1)})`
      }
    });
    totalRow.font = { bold: true };
    totalRow.getCell("amount").numFmt = '"₱"#,##0.00';
    totalRow.commit();
    sheet.commit();
    await workbook.commit();
  } catch (error) {
    next(error);
  }
});

app.use((error, _request, response, _next) => {
  if (response.headersSent) return response.destroy();
  if (error.code === "57014" || error.code === "53300") {
    return response.set("Retry-After","2").status(503).json({error:"Database busy. Please retry."});
  }
  if (error.retryAfter) response.set("Retry-After",error.retryAfter);
  if (error.publicMessage) return response.status(error.statusCode).json({ error: error.publicMessage });
  if (error.type === "entity.parse.failed") {
    return response.status(400).json({ error: "The request body must contain valid JSON." });
  }
  if (error.status === 413 || error.status === 415) {
    return response.status(error.status).json({ error: "The request body is too large or has an unsupported format." });
  }
  response.status(500).json({ error: "The request could not be completed. Please try again." });
});

let httpServer;
if (require.main === module) {
  start().catch((error) => {
    console.error("Receipt Recorder could not start.");
    process.exitCode = 1;
  });
}

async function start() {
  await ensureStorageInitialized();
  httpServer = app.listen(port, "0.0.0.0");
  httpServer.headersTimeout = 15000;
  httpServer.requestTimeout = 90000;
  await new Promise((resolve, reject) => {
    httpServer.once("listening", resolve);
    httpServer.once("error", reject);
  });
  console.log(`Receipt Recorder listening on http://localhost:${httpServer.address().port}`);
  console.log(database.remote
    ? "Database: Supabase PostgreSQL"
    : `Local SQLite database: ${database.sqlitePath}`);

  return httpServer;
}

app.app = app;
app.start = start;
app.database = database;
app.migrate = () => initializeStorage(true);
Object.defineProperty(app, "httpServer", {
  enumerable: true,
  get() {
    return httpServer;
  }
});

module.exports = app;
