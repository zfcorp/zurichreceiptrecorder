const assert = require("node:assert/strict");
const crypto = require("node:crypto");
const { once } = require("node:events");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const ExcelJS = require("exceljs");

process.env.ACCOUNTING_PASSWORD = "bootstrap-admin-password-test";
process.env.ADMIN_USERNAME = "admin";
process.env.SESSION_SECRET = "receipt-recorder-test-session-secret-32";
process.env.NODE_ENV = "test";
process.env.DATA_DIR = fs.mkdtempSync(path.join(os.tmpdir(), "receipt-recorder-test-"));
process.env.PORT = "0";
process.env.APP_URL = "";
process.env.SUPABASE_DB_URL = "";
process.env.DATABASE_URL = "";
process.env.SUPABASE_URL = "https://receipt-recorder-test.supabase.co";
process.env.MICROSOFT_CLIENT_ID = "receipt-recorder-test-client";
process.env.MICROSOFT_CLIENT_SECRET = "receipt-recorder-test-secret";

const { after, before, test } = require("node:test");
const server = require("../app-server");
assert.equal(require("../server"), server);
const dataDirectory = process.env.DATA_DIR;
let baseUrl;
let adminCookie;
let officerCookie;
let accountingCookie;
let bobCookie;
let customFieldId;
let bobReceiptId;
let aliceId;
let fieldOfficerGroupId;
let headOfficeId;

async function post(pathname, payload, cookie) {
  return fetch(`${baseUrl}${pathname}`, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      ...(cookie ? { cookie } : {})
    },
    body: JSON.stringify(payload)
  });
}

async function json(response) {
  const result = await response.json();
  if (!response.ok) throw new Error(`HTTP ${response.status}: ${JSON.stringify(result)}`);
  return result;
}

async function login(username, password) {
  const response = await post("/api/auth/login", { username, password });
  assert.equal(response.status, 200);
  return response.headers.get("set-cookie").split(";")[0];
}

async function assignOrganizationUnits(userId, unitIds, primaryUnitId, cookie = adminCookie) {
  const response = await fetch(`${baseUrl}/api/admin/organization/users/${userId}/units`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie },
    body: JSON.stringify({ unitIds, primaryUnitId })
  });
  assert.equal(response.status, 200, await response.clone().text());
}

before(async () => {
  await server.start();
  baseUrl = `http://127.0.0.1:${server.httpServer.address().port}`;
  adminCookie = await login("admin", process.env.ACCOUNTING_PASSWORD);
  const organization = await json(await fetch(`${baseUrl}/api/admin/organization`, {
    headers: { cookie: adminCookie }
  }));
  headOfficeId = organization.units.find((unit) => unit.type === "head_office").id;
  await assignOrganizationUnits(
    organization.users.find((user) => user.username === "admin").id,
    [headOfficeId],
    headOfficeId
  );
});

test("homepage redirects to the static app shell", async () => {
  const redirect = await fetch(baseUrl, { redirect: "manual" });
  assert.equal(redirect.status, 302);
  assert.equal(redirect.headers.get("location"), "/index.html");

  const response = await fetch(new URL(redirect.headers.get("location"), baseUrl));
  assert.equal(response.status, 200);
  assert.match(response.headers.get("content-type"), /text\/html/);
  const html = await response.text();
  assert.match(html, /Zurich Finance Corporation/);
  assert.match(html, /id="receipt-image"[^>]*required/);
  assert.match(html, /id="visitation-filter-form"[^>]*hidden/);
  assert.match(html, /id="visitation-filter-area"/);
  assert.match(html, /id="visitation-filter-branch"/);
  assert.match(html, /id="visitation-filter-from"/);
  assert.match(html, /id="visitation-filter-to"/);
  assert.match(html, /id="visitation-filter-preview"/);
  assert.match(html, /data-admin-open="organization"/);
  assert.match(html, /id="organization-assignment-form"/);
  for (const form of ["receipt", "visitation"]) {
    assert.ok(html.includes(`id="${form}-unit" name="organizationUnitId" required`));
  }
});

test("client visitation form collects proof images without requiring visit details", async () => {
  const response = await fetch(new URL("/index.html", baseUrl));
  const html = await response.text();
  assert.match(html, /id="visitation-images"[^>]*multiple required/);
  assert.match(html, /id="visitation-storage-connect-button"/);
  assert.doesNotMatch(html, /profile-visitation-connect-button/);
  assert.doesNotMatch(html, /id="visitation-connection-status"/);
  assert.doesNotMatch(html, /id="visitation-connect-button"/);
  for (const fieldId of [
    "visitation-date",
    "visitation-branch",
    "visitation-client",
    "visitation-contact",
    "visitation-location",
    "visitation-notes"
  ]) {
    assert.doesNotMatch(html, new RegExp(`id="${fieldId}"`));
  }
});

test("session cookie is available for Microsoft OAuth callback redirects", async () => {
  const response = await post("/api/auth/login", {
    username: "admin",
    password: process.env.ACCOUNTING_PASSWORD
  });
  assert.equal(response.status, 200);
  const setCookie = response.headers.get("set-cookie");
  assert.match(setCookie, /SameSite=Lax/);

  const cookie = setCookie.split(";")[0];
  const connection = await fetch(`${baseUrl}/api/admin/visitations/connect`, {
    headers: { cookie },
    redirect: "manual"
  });
  assert.equal(connection.status, 302);
  const loginUrl = new URL(connection.headers.get("location"));
  assert.equal(
    new URL(loginUrl.searchParams.get("redirect_uri")).pathname,
    "/api/onedrive/callback"
  );
  assert.match(connection.headers.get("set-cookie"), /visitation_storage_oauth_state=/);
});

test("client visitation submissions no longer require typed visit metadata", async () => {
  const response = await post("/api/visitations", { attachments: [] }, adminCookie);
  assert.equal(response.status, 400);
  assert.equal((await response.json()).error, "Upload at least one proof image.");
});

after(async () => {
  if (server.httpServer) {
    server.httpServer.closeAllConnections();
    server.httpServer.close();
    await once(server.httpServer, "close");
  }
  await server.database.close();
  fs.rmSync(dataDirectory, { recursive: true, force: true });
});

test("login is required and user-group permissions isolate field-officer receipts", async () => {
  const denied = await fetch(`${baseUrl}/api/receipts`);
  assert.equal(denied.status, 401);
  const incorrect = await post("/api/auth/login", { username: "admin", password: "incorrect" });
  assert.equal(incorrect.status, 401);

  const { groups } = await json(await fetch(`${baseUrl}/api/groups`, { headers: { cookie: adminCookie } }));
  const officerGroup = groups.find((group) => group.name === "Field Officer");
  const accountingGroup = groups.find((group) => group.name === "Accounting");
  assert.ok(officerGroup);
  fieldOfficerGroupId = officerGroup.id;
  assert.ok(accountingGroup);

  const field = await json(await post("/api/admin/fields", {
    label: "Department",
    type: "text",
    required: true
  }, adminCookie));
  customFieldId = field.id;

  for (const [username, displayName] of [["alice", "Alice Officer"], ["bob", "Bob Officer"]]) {
    const created = await post("/api/admin/users", {
      username,
      displayName,
      password: "Field-officer-password-01",
      groupId: officerGroup.id
    }, adminCookie);
    assert.equal(created.status, 201);
    const { id } = await created.json();
    if (username === "alice") aliceId = id;
    await assignOrganizationUnits(id, [headOfficeId], headOfficeId);
  }
  const duplicateUsername = await post("/api/admin/users", {
    username: "ALICE",
    displayName: "Duplicate Alice",
    password: "Field-officer-password-02",
    groupId: officerGroup.id
  }, adminCookie);
  assert.equal(duplicateUsername.status, 409);
  assert.equal((await duplicateUsername.json()).error, "A user with this username already exists.");

  const accountant = await post("/api/admin/users", {
    username: "accountant",
    displayName: "Accounting Officer",
    password: "Accounting-password-01",
    groupId: accountingGroup.id
  }, adminCookie);
  assert.equal(accountant.status, 201);
  const accountantUser = await accountant.json();
  await assignOrganizationUnits(accountantUser.id, [headOfficeId], headOfficeId);

  officerCookie = await login("alice", "Field-officer-password-01");
  const invalidReceipt = await post("/api/receipts", {
    date: "2026-10-07",
    siOrNumber: "INVALID-001",
    particulars: "Missing required custom field",
    amount: 12.34
  }, officerCookie);
  assert.equal(invalidReceipt.status, 400);

  const firstReceipt = await json(await post("/api/receipts", {
    date: "2026-10-07",
    siOrNumber: "FIELD-001",
    particulars: "Office supplies",
    amount: 123.45,
    customValues: { [customFieldId]: "Finance" }
  }, officerCookie));
  assert.ok(firstReceipt.id);

  bobCookie = await login("bob", "Field-officer-password-01");
  const bobReceipt = await json(await post("/api/receipts", {
    date: "2026-10-08",
    siOrNumber: "FIELD-002",
    particulars: "Travel costs",
    amount: 20,
    customValues: { [customFieldId]: "Operations" }
  }, bobCookie));
  bobReceiptId = bobReceipt.id;

  const officerList = await json(await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: officerCookie } }));
  assert.deepEqual(officerList.receipts.map((receipt) => receipt.siOrNumber), ["FIELD-001"]);
  assert.equal(officerList.receipts[0].customValues[String(customFieldId)], "Finance");
  const deniedEdit = await fetch(`${baseUrl}/api/receipts/${bobReceiptId}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: officerCookie },
    body: JSON.stringify({
      date: "2026-10-08",
      siOrNumber: "FIELD-002",
      particulars: "Attempt to edit another user's receipt",
      amount: 20,
      customValues: { [customFieldId]: "Operations" }
    })
  });
  assert.equal(deniedEdit.status, 403);
  const deniedDelete = await fetch(`${baseUrl}/api/receipts/${bobReceiptId}`, {
    method: "DELETE",
    headers: { cookie: officerCookie }
  });
  assert.equal(deniedDelete.status, 403);

  const accountantCookieValue = await login("accountant", "Accounting-password-01");
  accountingCookie = accountantCookieValue;
  const accountantList = await json(await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: accountingCookie } }));
  assert.equal(accountantList.receipts.length, 2);
  assert.equal(accountantList.receipts[0].creatorName, "Bob Officer");

  const group = await json(await post("/api/admin/groups", {
    name: "Read only",
    description: "May view own receipts.",
    permissions: ["receipts:read_own"]
  }, adminCookie));
  const updatedGroup = await fetch(`${baseUrl}/api/admin/groups/${group.id}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({
      name: "Read only",
      description: "May view or export own receipts.",
      permissions: ["receipts:read_own", "receipts:export"]
    })
  });
  assert.equal(updatedGroup.status, 200);
  const deleteInUse = await fetch(`${baseUrl}/api/admin/groups/${officerGroup.id}`, {
    method: "DELETE",
    headers: { cookie: adminCookie }
  });
  assert.equal(deleteInUse.status, 400);
});

test("particulars categories support Others details, report filters, and admin visibility controls", async () => {
  const { particulars } = await json(await fetch(`${baseUrl}/api/particulars`, {
    headers: { cookie: officerCookie }
  }));
  assert.deepEqual(particulars.map((item) => item.label), ["Repairs", "Meals", "Registration", "Others"]);

  const deniedSettings = await fetch(`${baseUrl}/api/admin/particulars`, {
    headers: { cookie: officerCookie }
  });
  assert.equal(deniedSettings.status, 403);

  const addedChoice = await json(await post("/api/admin/particulars", {
    label: "Transportation"
  }, adminCookie));
  assert.ok(addedChoice.id);
  const duplicateChoice = await post("/api/admin/particulars", {
    label: "transportation"
  }, adminCookie);
  assert.equal(duplicateChoice.status, 409);

  const missingDetail = await post("/api/receipts", {
    date: "2026-10-10",
    siOrNumber: "PARTICULARS-MISSING",
    particularsCategory: "Others",
    amount: 12,
    customValues: { [customFieldId]: "Finance" }
  }, officerCookie);
  assert.equal(missingDetail.status, 400);

  const repairs = await json(await post("/api/receipts", {
    date: "2026-10-10",
    siOrNumber: "PARTICULARS-REPAIRS",
    particularsCategory: "Repairs",
    particularsDetail: "",
    amount: 25,
    customValues: { [customFieldId]: "Finance" }
  }, officerCookie));
  const other = await json(await post("/api/receipts", {
    date: "2026-10-11",
    siOrNumber: "PARTICULARS-OTHER",
    particularsCategory: "Others",
    particularsDetail: "Replacement office chair",
    amount: 45,
    customValues: { [customFieldId]: "Finance" }
  }, officerCookie));
  const registration = await json(await post("/api/receipts", {
    date: "2026-10-12",
    siOrNumber: "PARTICULARS-REGISTRATION",
    particularsCategory: "Registration",
    particularsDetail: "",
    amount: 35,
    customValues: { [customFieldId]: "Finance" }
  }, officerCookie));
  assert.ok(repairs.id);
  assert.ok(other.id);
  assert.ok(registration.id);

  const otherReceipt = await json(await fetch(`${baseUrl}/api/receipts?particularCategory=Others`, {
    headers: { cookie: officerCookie }
  }));
  assert.deepEqual(otherReceipt.receipts.map((receipt) => receipt.particulars), ["Others: Replacement office chair"]);
  assert.equal(otherReceipt.receipts[0].particularsDetail, "Replacement office chair");
  const registrationReceipt = await json(await fetch(`${baseUrl}/api/receipts?particularCategory=Registration`, {
    headers: { cookie: officerCookie }
  }));
  assert.deepEqual(registrationReceipt.receipts.map((receipt) => receipt.siOrNumber), ["PARTICULARS-REGISTRATION"]);

  const filteredExport = await fetch(`${baseUrl}/api/receipts/export.xlsx?particularCategory=Repairs`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(filteredExport.status, 200);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(await filteredExport.arrayBuffer()));
  const sheet = workbook.getWorksheet("Receipts");
  assert.equal(sheet.getRow(1).getCell(3).value, "Particulars");
  assert.equal(sheet.getRow(1).getCell(4).value, "Other Notes");
  assert.equal(sheet.getRow(2).getCell(2).value, "PARTICULARS-REPAIRS");
  assert.equal(sheet.getRow(2).getCell(3).value, "Repairs");
  assert.equal(sheet.getRow(2).getCell(4).text, "");
  assert.equal(sheet.getRow(3).getCell(2).value, null);
  assert.equal(sheet.getRow(4).getCell(3).value, "TOTAL");

  const otherExport = await fetch(`${baseUrl}/api/receipts/export.xlsx?particularCategory=Others`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(otherExport.status, 200);
  const otherWorkbook = new ExcelJS.Workbook();
  await otherWorkbook.xlsx.load(Buffer.from(await otherExport.arrayBuffer()));
  const otherSheet = otherWorkbook.getWorksheet("Receipts");
  assert.equal(otherSheet.getRow(2).getCell(3).value, "Others");
  assert.equal(otherSheet.getRow(2).getCell(4).value, "Replacement office chair");

  const hiddenChoice = await fetch(`${baseUrl}/api/admin/particulars/${addedChoice.id}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({ active: false })
  });
  assert.equal(hiddenChoice.status, 200);
  const updatedOptions = await json(await fetch(`${baseUrl}/api/particulars`, {
    headers: { cookie: officerCookie }
  }));
  assert.equal(updatedOptions.particulars.some((item) => item.label === "Transportation"), false);
});

test("OneDrive connection uses organizational accounts and legacy image uploads remain size-limited", async () => {
  const status = await json(await fetch(`${baseUrl}/api/onedrive/status`, {
    headers: { cookie: adminCookie }
  }));
  assert.equal(status.configured, true);
  assert.equal(status.connected, false);
  assert.equal(status.accountEmail, null);

  const deniedStatus = await fetch(`${baseUrl}/api/onedrive/status`, {
    headers: { cookie: officerCookie }
  });
  assert.equal(deniedStatus.status, 403);

  const connection = await fetch(`${baseUrl}/api/onedrive/connect`, {
    headers: { cookie: adminCookie },
    redirect: "manual"
  });
  assert.equal(connection.status, 302);
  const loginUrl = new URL(connection.headers.get("location"));
  assert.equal(loginUrl.origin, "https://login.microsoftonline.com");
  assert.match(loginUrl.pathname, /\/organizations\/oauth2\/v2\.0\/authorize$/);
  assert.equal(loginUrl.searchParams.get("prompt"), "select_account");

  const state = loginUrl.searchParams.get("state");
  await server.database.prepare(`
    INSERT INTO onedrive_auth (id, access_token, refresh_token, expires_at, account_email)
    VALUES (1, ?, ?, ?, ?)
  `).run("previous-access-token", "previous-refresh-token", Date.now() + 3600000, "previous@example.test");
  const originalFetch = global.fetch;
  try {
    global.fetch = async (url, options) => {
      if (String(url).startsWith(baseUrl)) return originalFetch(url, options);
      if (String(url).endsWith("/token")) {
        return new Response(JSON.stringify({
          access_token: "replacement-access-token",
          refresh_token: "replacement-refresh-token",
          expires_in: 3600
        }), { status: 200, headers: { "content-type": "application/json" } });
      }
      if (String(url).startsWith("https://graph.microsoft.com/v1.0/me?")) {
        return new Response(JSON.stringify({
          mail: "replacement@example.test",
          userPrincipalName: "replacement@example.test"
        }), { status: 200, headers: { "content-type": "application/json" } });
      }
      throw new Error(`Unexpected request while switching OneDrive account: ${url}`);
    };
    const callback = await fetch(`${baseUrl}/api/onedrive/callback?code=replacement-code&state=${state}`, {
      headers: { cookie: `${adminCookie}; onedrive_oauth_state=${state}` },
      redirect: "manual"
    });
    assert.equal(callback.status, 302);
    assert.equal(callback.headers.get("location"), "/?onedrive=connected");
    const replacement = await server.database.prepare(
      "SELECT access_token, refresh_token, account_email FROM onedrive_auth WHERE id = 1"
    ).get();
    assert.deepEqual(replacement, {
      access_token: "replacement-access-token",
      refresh_token: "replacement-refresh-token",
      account_email: "replacement@example.test"
    });
    const previousAccount = await server.database.prepare(
      "SELECT access_token, refresh_token FROM onedrive_accounts WHERE account_email = ?"
    ).get("previous@example.test");
    assert.deepEqual(previousAccount, {
      access_token: "previous-access-token",
      refresh_token: "previous-refresh-token"
    });

    const admin = await server.database.prepare("SELECT id FROM users WHERE username = ?").get("admin");
    const receipt = await server.database.prepare(`
      INSERT INTO receipts (
        receipt_date, si_or_number, particulars, amount_cents, custom_values,
        created_by, created_by_name, onedrive_file_id, onedrive_account_email
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      "2026-10-23", "OLD-ACCOUNT-001", "Old OneDrive account receipt", 1000, "{}",
      admin.id, "System Administrator", "previous-account-file-id", "previous@example.test"
    );
    await server.database.prepare(
      "UPDATE onedrive_accounts SET expires_at = ? WHERE account_email = ?"
    ).run(Date.now() - 1000, "previous@example.test");
    const graphAuthorizations = [];
    global.fetch = async (url, options = {}) => {
      if (String(url).startsWith(baseUrl)) return originalFetch(url, options);
      if (String(url).endsWith("/token")) {
        return new Response(JSON.stringify({
          access_token: "refreshed-previous-access-token",
          refresh_token: "refreshed-previous-refresh-token",
          expires_in: 3600
        }), { status: 200, headers: { "content-type": "application/json" } });
      }
      assert.match(String(url), /^https:\/\/graph\.microsoft\.com\/v1\.0\/me\/drive\/items\//);
      graphAuthorizations.push(options.headers.get("Authorization"));
      if (String(url).endsWith("/legacy-unassigned-file-id")) {
        return new Response(JSON.stringify({ error: { code: "itemNotFound" } }), { status: 404 });
      }
      if (String(url).endsWith("/previous-account-file-id")) {
        return Response.json({id:"previous-account-file-id", "@microsoft.graph.downloadUrl":"https://sample.sharepoint.com/old"});
      }
      assert.equal(String(url), "https://graph.microsoft.com/v1.0/me/drive/items/previous-account-file-id");
      return new Response(null, { status: 204 });
    };
    const attachment = await fetch(`${baseUrl}/api/receipts/${receipt.lastInsertRowid}/image`, {
      redirect:"manual", headers:{cookie: adminCookie}
    });
    assert.equal(attachment.status,302);
    assert.equal(attachment.headers.get("location"),"https://sample.sharepoint.com/old");
    assert.equal(attachment.headers.get("cache-control"),"private, no-store");
    const deletedReceipt = await fetch(`${baseUrl}/api/receipts/${receipt.lastInsertRowid}`, {
      method: "DELETE",
      headers: { cookie: adminCookie }
    });
    assert.equal(deletedReceipt.status, 200);
    assert.deepEqual(graphAuthorizations, [
      "Bearer refreshed-previous-access-token",
      "Bearer refreshed-previous-access-token"
    ]);
    const refreshedPreviousAccount = await server.database.prepare(
      "SELECT access_token, refresh_token FROM onedrive_accounts WHERE account_email = ?"
    ).get("previous@example.test");
    assert.deepEqual(refreshedPreviousAccount, {
      access_token: "refreshed-previous-access-token",
      refresh_token: "refreshed-previous-refresh-token"
    });

    const legacyReceipt = await server.database.prepare(`
      INSERT INTO receipts (
        receipt_date, si_or_number, particulars, amount_cents, custom_values,
        created_by, created_by_name, onedrive_file_id
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      "2026-10-23", "LEGACY-ACCOUNT-001", "Legacy OneDrive receipt", 1000, "{}",
      admin.id, "System Administrator", "legacy-unassigned-file-id"
    );
    const refusedDelete = await fetch(`${baseUrl}/api/receipts/${legacyReceipt.lastInsertRowid}`, {
      method: "DELETE",
      headers: { cookie: adminCookie }
    });
    assert.equal(refusedDelete.status, 502);
    assert.match((await refusedDelete.json()).error, /receipt was kept/i);
    assert.ok(await server.database.prepare("SELECT id FROM receipts WHERE id = ?").get(legacyReceipt.lastInsertRowid));
  } finally {
    global.fetch = originalFetch;
    await server.database.prepare("DELETE FROM onedrive_auth WHERE id = 1").run();
    await server.database.prepare("DELETE FROM onedrive_accounts").run();
  }

  const imageBytes = 3 * 1024 * 1024 + 1;
  const oversizedImage = `data:image/jpeg;base64,${"A".repeat(4 * Math.ceil(imageBytes / 3))}`;
  const response = await post("/api/receipts", {
    date: "2026-10-09",
    siOrNumber: "IMAGE-TOO-LARGE",
    particulars: "Oversized receipt photo",
    amount: 12,
    customValues: { [customFieldId]: "Finance" },
    imageData: oversizedImage,
    imageName: "large-receipt.jpg"
  }, officerCookie);
  assert.equal(response.status, 400);
  assert.match((await response.json()).error, /older app versions.*3 MB or smaller/);
});

test("admin OneDrive callback connects separate proof storage without staff account linking", async () => {
  const connection = await fetch(`${baseUrl}/api/admin/visitations/connect`, {
    headers: { cookie: adminCookie },
    redirect: "manual"
  });
  assert.equal(connection.status, 302);
  const loginUrl = new URL(connection.headers.get("location"));
  const state = loginUrl.searchParams.get("state");
  const stateCookie = connection.headers.get("set-cookie").split(";")[0];
  const accountEmail = "proof-storage-oauth-test@zurichfinance.com.ph";
  const receiptAccountEmail = "receipt-storage-oauth-test@zurichfinance.com.ph";
  const previousReceiptAuth = await server.database.prepare(
    "SELECT access_token, refresh_token, expires_at, account_email FROM onedrive_auth WHERE id = 1"
  ).get();
  await server.database.prepare(`
    INSERT INTO onedrive_auth (id, access_token, refresh_token, expires_at, account_email)
    VALUES (1, 'receipt-access-token', 'receipt-refresh-token', ?, ?)
    ON CONFLICT (id) DO UPDATE SET
      access_token = excluded.access_token,
      refresh_token = excluded.refresh_token,
      expires_at = excluded.expires_at,
      account_email = excluded.account_email
  `).run(Date.now() + 3600000, receiptAccountEmail);
  let oauthAccountEmail = accountEmail;
  const originalFetch = global.fetch;

  try {
    global.fetch = async (url, options) => {
      if (String(url).startsWith(baseUrl)) return originalFetch(url, options);
      if (String(url).endsWith("/token")) {
        return new Response(JSON.stringify({
          access_token: "visitation-access-token",
          refresh_token: "visitation-refresh-token",
          expires_in: 3600
        }), { status: 200, headers: { "content-type": "application/json" } });
      }
      if (String(url).startsWith("https://graph.microsoft.com/v1.0/me?")) {
        return new Response(JSON.stringify({
          mail: oauthAccountEmail,
          userPrincipalName: oauthAccountEmail
        }), { status: 200, headers: { "content-type": "application/json" } });
      }
      throw new Error(`Unexpected request while connecting proof storage: ${url}`);
    };

    const callback = await fetch(
      `${baseUrl}/api/onedrive/callback?code=visitation-code&state=${state}`,
      {
        headers: { cookie: `${adminCookie}; ${stateCookie}` },
        redirect: "manual"
      }
    );
    assert.equal(callback.status, 302);
    assert.equal(callback.headers.get("location"), "/?visitationStorage=connected");
    const savedTokens = await server.database.prepare(`
      SELECT account_email, refresh_token
      FROM client_visitation_microsoft_accounts
      WHERE account_email = ?
    `).get(accountEmail);
    assert.deepEqual(savedTokens, {
      account_email: accountEmail,
      refresh_token: "visitation-refresh-token"
    });
    const settings = await server.database.prepare(`
      SELECT storage_account_email FROM client_visitation_settings WHERE id = 1
    `).get();
    assert.equal(settings.storage_account_email, accountEmail);
    const status = await json(await fetch(`${baseUrl}/api/admin/visitations/settings`, {
      headers: { cookie: adminCookie }
    }));
    assert.deepEqual(status, {
      configured: true,
      connected: true,
      storageAccountEmail: accountEmail
    });

    const sameReceiptAccountConnection = await fetch(`${baseUrl}/api/admin/visitations/connect`, {
      headers: { cookie: adminCookie },
      redirect: "manual"
    });
    const sameReceiptAccountState = new URL(sameReceiptAccountConnection.headers.get("location"))
      .searchParams.get("state");
    const sameReceiptAccountCookie = sameReceiptAccountConnection.headers.get("set-cookie").split(";")[0];
    oauthAccountEmail = receiptAccountEmail;
    const duplicateProofCallback = await fetch(
      `${baseUrl}/api/onedrive/callback?code=duplicate-proof-code&state=${sameReceiptAccountState}`,
      { headers: { cookie: `${adminCookie}; ${sameReceiptAccountCookie}` }, redirect: "manual" }
    );
    assert.equal(duplicateProofCallback.status, 400);
    assert.match(await duplicateProofCallback.text(), /different Microsoft account/);

    const sameProofAccountConnection = await fetch(`${baseUrl}/api/onedrive/connect`, {
      headers: { cookie: adminCookie },
      redirect: "manual"
    });
    const sameProofAccountState = new URL(sameProofAccountConnection.headers.get("location"))
      .searchParams.get("state");
    const sameProofAccountCookie = sameProofAccountConnection.headers.get("set-cookie").split(";")[0];
    oauthAccountEmail = accountEmail;
    const duplicateReceiptCallback = await fetch(
      `${baseUrl}/api/onedrive/callback?code=duplicate-receipt-code&state=${sameProofAccountState}`,
      { headers: { cookie: `${adminCookie}; ${sameProofAccountCookie}` }, redirect: "manual" }
    );
    assert.equal(duplicateReceiptCallback.status, 400);
    assert.match(await duplicateReceiptCallback.text(), /different Microsoft account/);

    const disconnected = await fetch(`${baseUrl}/api/admin/visitations/storage-connection`, {
      method: "DELETE",
      headers: { cookie: adminCookie }
    });
    assert.equal(disconnected.status, 200);
    assert.deepEqual(await disconnected.json(), { connected: false });
    const retainedTokens = await server.database.prepare(`
      SELECT account_email FROM client_visitation_microsoft_accounts WHERE account_email = ?
    `).get(accountEmail);
    assert.deepEqual(retainedTokens, { account_email: accountEmail });
  } finally {
    global.fetch = originalFetch;
    await server.database.prepare(
      "UPDATE client_visitation_settings SET storage_account_email = '' WHERE id = 1"
    ).run();
    await server.database.prepare(
      "DELETE FROM client_visitation_microsoft_accounts WHERE account_email = ?"
    ).run(accountEmail);
    if (previousReceiptAuth) {
      await server.database.prepare(`
        UPDATE onedrive_auth SET access_token = ?, refresh_token = ?, expires_at = ?, account_email = ?
        WHERE id = 1
      `).run(
        previousReceiptAuth.access_token,
        previousReceiptAuth.refresh_token,
        previousReceiptAuth.expires_at,
        previousReceiptAuth.account_email
      );
    } else {
      await server.database.prepare("DELETE FROM onedrive_auth WHERE id = 1").run();
    }
  }
});

test("custom field filters produce an Excel file with the matching records and columns", async () => {
  const unauthenticated = await fetch(`${baseUrl}/api/receipts/export.xlsx`);
  assert.equal(unauthenticated.status, 401);

  const invalidRange = await fetch(`${baseUrl}/api/receipts/export.xlsx?from=2026-10-08&to=2026-10-01`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(invalidRange.status, 400);

  const params = new URLSearchParams({
    from: "2026-10-01",
    to: "2026-10-31",
    siOrNumber: "FIELD-001",
    [`cf_${customFieldId}`]: "Finance",
    amountMin: "100",
    amountMax: "200",
    userId: String(aliceId),
    groupId: String(fieldOfficerGroupId)
  });
  const exported = await fetch(`${baseUrl}/api/receipts/export.xlsx?${params}`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(exported.status, 200);
  assert.equal(
    exported.headers.get("content-type"),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(await exported.arrayBuffer()));
  const sheet = workbook.getWorksheet("Receipts");
  const exportedDate = sheet.getRow(2).getCell(1).value;
  assert.equal(sheet.getRow(1).getCell(7).value, "Department");
  assert.ok(exportedDate instanceof Date);
  assert.equal(exportedDate.toISOString().slice(0, 10), "2026-10-07");
  assert.equal(sheet.getRow(2).getCell(2).value, "FIELD-001");
  assert.equal(sheet.getRow(2).getCell(7).value, "Finance");
  assert.equal(sheet.getRow(4).getCell(5).value.formula, "SUM(E2:E2)");

  const emptyFilter = await fetch(`${baseUrl}/api/receipts/export.xlsx?cf_${customFieldId}=DoesNotExist`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(emptyFilter.status, 200);
  const emptyWorkbook = new ExcelJS.Workbook();
  await emptyWorkbook.xlsx.load(Buffer.from(await emptyFilter.arrayBuffer()));
  assert.equal(emptyWorkbook.getWorksheet("Receipts").getRow(2).getCell(2).value, null);

  const imageReceipt = await server.database.prepare(`
    INSERT INTO receipts (
      receipt_date, si_or_number, particulars, amount_cents, custom_values,
      created_by, created_by_name, image_url, onedrive_file_id
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).run(
    "2026-10-09",
    "IMAGE-001",
    "Receipt with OneDrive image",
    5000,
    "{}",
    aliceId,
    "Alice Officer",
    "https://1drv.ms/i/s!public-receipt-link",
    "test-file-id"
  );
  const imageExport = await fetch(`${baseUrl}/api/receipts/export.xlsx?siOrNumber=IMAGE-001`, {
    headers: { cookie: accountingCookie }
  });
  assert.equal(imageExport.status, 200);
  const imageWorkbook = new ExcelJS.Workbook();
  await imageWorkbook.xlsx.load(Buffer.from(await imageExport.arrayBuffer()));
  const imageSheet = imageWorkbook.getWorksheet("Receipts");
  assert.equal(imageSheet.getRow(1).getCell(8).value, "Receipt Attachment");
  assert.deepEqual(imageSheet.getRow(2).getCell(8).value, {
    text: "Open receipt attachment",
    hyperlink: baseUrl + "/index.html?receiptAttachment=" + imageReceipt.lastInsertRowid
  });

  const receiptUpdate = {
    date: "2026-10-09",
    siOrNumber: "IMAGE-001",
    particulars: "Receipt with OneDrive image",
    amount: 50,
    customValues: { [customFieldId]: "Finance" }
  };
  const unchangedImage = await fetch(`${baseUrl}/api/receipts/${imageReceipt.lastInsertRowid}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify(receiptUpdate)
  });
  assert.equal(unchangedImage.status, 200);
  assert.equal((await unchangedImage.json()).imageUpdated, false);
  const originalImage = await server.database.prepare(
    "SELECT image_url, onedrive_file_id FROM receipts WHERE si_or_number = ?"
  ).get("IMAGE-001");
  assert.equal(originalImage.image_url, "https://1drv.ms/i/s!public-receipt-link");
  assert.equal(originalImage.onedrive_file_id, "test-file-id");

  await server.database.prepare(`
    INSERT INTO onedrive_auth (id, access_token, refresh_token, expires_at, account_email)
    VALUES (1, ?, ?, ?, ?)
  `).run("test-access-token", "test-refresh-token", Date.now() + 3600000, "admin@example.test");
  const originalFetch = global.fetch;
  const graphCalls = [];
  const uploadSessions = new Map();
  let userFolderCreated = false;
  let activeFileId = "replacement-file-id";
  const chunkRanges = [];
  const chunkSize = 2.5 * 1024 * 1024;
  let completedFileSize = 0;
  global.fetch = async (input, options = {}) => {
    const url = String(input);
    if (url.startsWith("https://sample.sharepoint.com/")) {
      assert.equal(options.headers.Range,"bytes=0-511");
      return new Response(url.endsWith("document-id") ? Buffer.from("%PDF-1.7") : Buffer.from([255,216,255]), {status:206});
    }
    if (!url.startsWith("https://graph.microsoft.com/v1.0/")) {
      if (url.startsWith("https://contoso.up.1drv.com/")) {
        if (options.method === "DELETE") return new Response(null, { status: 204 });
        const contentRange = options.headers["Content-Range"];
        chunkRanges.push(contentRange);
        const [, startText, endText, totalText] = contentRange.match(/^bytes (\d+)-(\d+)\/(\d+)$/);
        const total = Number(totalText);
        const uploadedSize = Number(endText) - Number(startText) + 1;
        if (Number(endText) === total - 1) {
          completedFileSize = total;
          return new Response(JSON.stringify({ id: activeFileId }), { status: 201 });
        }
        assert.equal(uploadedSize, Number(options.headers["Content-Length"]));
        return new Response(JSON.stringify({ nextExpectedRanges: [`${Number(endText) + 1}-`] }), { status: 202 });
      }
      return originalFetch(input, options);
    }
    graphCalls.push({ url, method: options.method || "GET" });
    if (url.endsWith("/Receipt%20Uploads?$select=id,name,folder")) {
      return new Response(JSON.stringify({ id: "receipt-folder", name: "Receipt Uploads", folder: {} }), { status: 200 });
    }
    if (url.endsWith("/Receipt%20Uploads/System%20Administrator?$select=id,name,folder")) {
      if (!userFolderCreated) return new Response(null, { status: 404 });
      return new Response(JSON.stringify({ id: "user-folder", name: "System Administrator", folder: {} }), { status: 200 });
    }
    if (url.endsWith("/drive/items/receipt-folder/children") && options.method === "POST") {
      const body = JSON.parse(options.body);
      assert.equal(body.name, "System Administrator");
      userFolderCreated = true;
      return new Response(JSON.stringify({ id: "user-folder", name: body.name, folder: {} }), { status: 201 });
    }
    if (url.endsWith("/createUploadSession")) {
      assert.match(url, /\/drive\/items\/user-folder:\//);
      const fileName = decodeURIComponent(url.split("/createUploadSession")[0].split("/").at(-1).replace(/:$/, ""));
      activeFileId = fileName.endsWith(".pdf") ? "replacement-document-id" : "replacement-file-id";
      uploadSessions.set("https://contoso.up.1drv.com/session", fileName);
      return new Response(JSON.stringify({
        uploadUrl: "https://contoso.up.1drv.com/session",
        expirationDateTime: new Date(Date.now() + 3600000).toISOString()
      }), { status: 200 });
    }
    if (url.includes(`/drive/items/${activeFileId}`)) {
      return new Response(JSON.stringify({
        id: activeFileId,
        file: {}, "@microsoft.graph.downloadUrl": "https://sample.sharepoint.com/" + activeFileId,
        name: uploadSessions.get("https://contoso.up.1drv.com/session"),
        size: completedFileSize,
        parentReference: { id: "user-folder", path: "/drive/root:/Receipt Uploads/System Administrator" }
      }), { status: 200 });
    }
    if (url.endsWith("/createLink")) {
      return new Response(JSON.stringify({
        link: { webUrl: "https://1drv.ms/i/s!replacement-link" }
      }), { status: 200 });
    }
    if ((options.method || "GET") === "DELETE") return new Response(null, { status: 204 });
    return new Response(null, { status: 200 });
  };
  try {
    const maximumSize = 15 * 1024 * 1024;
    const tooLarge = await post("/api/receipts/image-upload-sessions", {
      name: "too-large.jpg",
      type: "image/jpeg",
      size: maximumSize + 1,
      receiptId: imageReceipt.lastInsertRowid
    }, adminCookie);
    assert.equal(tooLarge.status, 400);

    const unsupportedType = await post("/api/receipts/image-upload-sessions", {
      name: "program.exe",
      type: "application/x-msdownload",
      size: 12,
      receiptId: imageReceipt.lastInsertRowid
    }, adminCookie);
    assert.equal(unsupportedType.status, 400);

    const maximumSessionResponse = await post("/api/receipts/image-upload-sessions", {
      name: "maximum.jpg",
      type: "image/jpeg",
      size: maximumSize,
      receiptId: imageReceipt.lastInsertRowid
    }, adminCookie);
    assert.equal(maximumSessionResponse.status, 201);
    const maximumSession = await maximumSessionResponse.json();
    assert.equal(maximumSession.chunkSize, chunkSize);
    const cancelMaximum = await fetch(`${baseUrl}/api/receipts/image-upload-sessions`, {
      method: "DELETE",
      headers: { "content-type": "application/json", cookie: adminCookie },
      body: JSON.stringify({ uploadToken: maximumSession.uploadToken })
    });
    assert.equal(cancelMaximum.status, 200);

    const replacementSize = maximumSession.chunkSize + 1;
    const uploadSession = await json(await post("/api/receipts/image-upload-sessions", {
      name: "replacement.jpg",
      type: "image/jpeg",
      size: replacementSize,
      receiptId: imageReceipt.lastInsertRowid
    }, adminCookie));
    const firstChunk = Buffer.alloc(uploadSession.chunkSize, 1);
    const finalChunk = Buffer.from([2]);
    for (const [start, chunk] of [[0, firstChunk], [uploadSession.chunkSize, finalChunk]]) {
      const end = start + chunk.length;
      const chunkResponse = await fetch(`${baseUrl}/api/receipts/image-upload-chunks`, {
        method: "PUT",
        headers: {
          "content-type": "application/octet-stream",
          "content-range": `bytes ${start}-${end - 1}/${replacementSize}`,
          "x-receipt-upload-token": uploadSession.uploadToken,
          cookie: adminCookie
        },
        body: chunk
      });
      assert.equal(chunkResponse.status, 200);
      const chunkResult = await chunkResponse.json();
      assert.equal(chunkResult.complete, end === replacementSize);
      if (end === replacementSize) assert.equal(chunkResult.fileId, "replacement-file-id");
    }

    const replacedImage = await fetch(`${baseUrl}/api/receipts/${imageReceipt.lastInsertRowid}`, {
      method: "PUT",
      headers: { "content-type": "application/json", cookie: adminCookie },
      body: JSON.stringify({
        ...receiptUpdate,
        imageUploadToken: uploadSession.uploadToken,
        imageFileId: "replacement-file-id"
      })
    });
    assert.equal(replacedImage.status, 200, await replacedImage.clone().text());
    assert.deepEqual(await replacedImage.json(), {
      updated: true,
      attachmentUpdated: true,
      imageUpdated: true,
      warning: null
    });

    const pdfSize = 13;
    const pdfSession = await json(await post("/api/receipts/image-upload-sessions", {
      name: "supporting-document.pdf",
      type: "application/pdf",
      size: pdfSize,
      receiptId: imageReceipt.lastInsertRowid
    }, adminCookie));
    assert.equal(activeFileId, "replacement-document-id");
    const pdfContent = Buffer.from("%PDF-1.7 test");
    assert.equal(pdfContent.length, pdfSize);
    const pdfChunk = await fetch(`${baseUrl}/api/receipts/image-upload-chunks`, {
      method: "PUT",
      headers: {
        "content-type": "application/octet-stream",
        "content-range": `bytes 0-${pdfSize - 1}/${pdfSize}`,
        "x-receipt-upload-token": pdfSession.uploadToken,
        cookie: adminCookie
      },
      body: pdfContent
    });
    assert.equal(pdfChunk.status, 200);
    assert.equal((await pdfChunk.json()).fileId, "replacement-document-id");
    const replacedWithPdf = await fetch(`${baseUrl}/api/receipts/${imageReceipt.lastInsertRowid}`, {
      method: "PUT",
      headers: { "content-type": "application/json", cookie: adminCookie },
      body: JSON.stringify({
        ...receiptUpdate,
        imageUploadToken: pdfSession.uploadToken,
        imageFileId: "replacement-document-id"
      })
    });
    assert.equal(replacedWithPdf.status, 200, await replacedWithPdf.clone().text());
    assert.deepEqual(await replacedWithPdf.json(), {
      updated: true,
      attachmentUpdated: true,
      imageUpdated: true,
      warning: null
    });
    const attachmentMetadata = await server.database.prepare(
      "SELECT attachment_name, attachment_type FROM receipts WHERE id = ?"
    ).get(imageReceipt.lastInsertRowid);
    assert.deepEqual(attachmentMetadata, {
      attachment_name: "supporting-document.pdf",
      attachment_type: "application/pdf"
    });
    const receiptWithAttachment = await json(await fetch(`${baseUrl}/api/receipts?siOrNumber=IMAGE-001`, {
      headers: { cookie: adminCookie }
    }));
    assert.equal(receiptWithAttachment.receipts[0].hasAttachment, true);
    assert.equal(receiptWithAttachment.receipts[0].attachmentName, "supporting-document.pdf");
    assert.equal(receiptWithAttachment.receipts[0].attachmentType, "application/pdf");
    const documentDownload = await fetch(`${baseUrl}/api/receipts/${imageReceipt.lastInsertRowid}/image`, {
      redirect:"manual", headers:{cookie: adminCookie}
    });
    assert.equal(documentDownload.status,302);
    assert.equal(documentDownload.headers.get("location"),"https://sample.sharepoint.com/replacement-document-id");
    assert.equal(documentDownload.headers.get("cache-control"),"private, no-store");
    const savedReplacement = await server.database.prepare(
      "SELECT image_url, onedrive_file_id FROM receipts WHERE si_or_number = ?"
    ).get("IMAGE-001");
    assert.equal(savedReplacement.image_url, null);
    assert.ok(graphCalls.every(call => !call.url.endsWith("/createLink")));
    assert.equal(savedReplacement.onedrive_file_id, "replacement-document-id");
    const deletedReceipt = await fetch(`${baseUrl}/api/receipts/${imageReceipt.lastInsertRowid}`, {
      method: "DELETE",
      headers: { cookie: adminCookie }
    });
    assert.equal(deletedReceipt.status, 200);
    assert.deepEqual(await deletedReceipt.json(), { deleted: true });
    assert.equal(await server.database.prepare("SELECT id FROM receipts WHERE id = ?").get(imageReceipt.lastInsertRowid), undefined);
  } finally {
    global.fetch = originalFetch;
  }
  assert.deepEqual(chunkRanges, [
    `bytes 0-${chunkSize - 1}/${chunkSize + 1}`,
    `bytes ${chunkSize}-${chunkSize}/${chunkSize + 1}`,
    "bytes 0-12/13"
  ]);
  assert.ok(graphCalls.some((call) => call.url.endsWith("/test-file-id") && call.method === "DELETE"));
  assert.ok(graphCalls.some((call) => call.url.endsWith("/replacement-document-id") && call.method === "DELETE"));
  assert.ok(graphCalls.some((call) => call.url.endsWith("/replacement-document-id") && call.method === "DELETE"));
});

test("administrators cannot remove their last active administrator access", async () => {
  const { user } = await json(await fetch(`${baseUrl}/api/auth/me`, { headers: { cookie: adminCookie } }));
  const groupUpdate = await fetch(`${baseUrl}/api/admin/groups/${user.groupId}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({
      name: "System Admin",
      description: "Remove all admin access",
      permissions: ["receipts:read_all"]
    })
  });
  assert.equal(groupUpdate.status, 400);

  const selfDisable = await fetch(`${baseUrl}/api/admin/users/${user.id}`, {
    method: "DELETE",
    headers: { cookie: adminCookie }
  });
  assert.equal(selfDisable.status, 400);
});

test("deleting a user revokes the account and preserves receipt attribution", async () => {
  const { users } = await json(await fetch(`${baseUrl}/api/admin/users`, { headers: { cookie: adminCookie } }));
  const bob = users.find((user) => user.username === "bob");
  assert.ok(bob);

  const deleted = await fetch(`${baseUrl}/api/admin/users/${bob.id}`, {
    method: "DELETE",
    headers: { cookie: adminCookie }
  });
  assert.equal(deleted.status, 200);
  const deniedLogin = await post("/api/auth/login", {
    username: "bob",
    password: "Field-officer-password-01"
  });
  assert.equal(deniedLogin.status, 401);

  const receipt = await json(await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: accountingCookie } }));
  const savedReceipt = receipt.receipts.find((entry) => entry.id === bobReceiptId);
  assert.equal(savedReceipt.creatorName, "Bob Officer");
});

test("bulk user template and partial import enforce a first-sign-in password change", async () => {
  const unauthenticatedTemplate = await fetch(`${baseUrl}/api/admin/users/template.xlsx`);
  assert.equal(unauthenticatedTemplate.status, 401);

  const templateResponse = await fetch(`${baseUrl}/api/admin/users/template.xlsx`, {
    headers: { cookie: adminCookie }
  });
  assert.equal(templateResponse.status, 200);
  assert.match(templateResponse.headers.get("content-disposition"), /user-upload-template\.xlsx/);
  const templateWorkbook = new ExcelJS.Workbook();
  await templateWorkbook.xlsx.load(Buffer.from(await templateResponse.arrayBuffer()));
  assert.deepEqual(templateWorkbook.getWorksheet("Users").getRow(1).values.slice(1), [
    "Username", "Full Name", "User Group", "Temporary Password"
  ]);

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Users");
  sheet.addRow(["Username", "Full Name", "User Group", "Temporary Password"]);
  sheet.addRow(["bulkstaff", "Bulk Staff", "Field Officer", "Temporary-password-01"]);
  sheet.addRow(["bulkstaff", "Duplicate Staff", "Field Officer", "Temporary-password-02"]);
  sheet.addRow(["badgroup", "Unknown Group", "Nonexistent Group", "Temporary-password-03"]);
  sheet.addRow(["bad name", "Invalid Username", "Field Officer", "Temporary-password-04"]);
  const upload = await fetch(`${baseUrl}/api/admin/users/bulk`, {
    method: "POST",
    headers: {
      "content-type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      cookie: adminCookie
    },
    body: Buffer.from(await workbook.xlsx.writeBuffer())
  });
  assert.equal(upload.status, 200);
  const importResult = await upload.json();
  assert.equal(importResult.created, 1);
  assert.equal(importResult.skipped, 3);
  assert.deepEqual(importResult.results.map((result) => result.status), [
    "created", "skipped", "skipped", "skipped"
  ]);
  assert.equal(importResult.results[0].row, 2);
  assert.equal(importResult.results[0].username, "bulkstaff");
  assert.ok(importResult.results[1].message.includes("already exists"));
  assert.ok(importResult.results[2].message.includes("existing group"));

  const importedLogin = await post("/api/auth/login", {
    username: "bulkstaff",
    password: "Temporary-password-01"
  });
  assert.equal(importedLogin.status, 200);
  const importedSession = importedLogin.headers.get("set-cookie").split(";")[0];
  const { user } = await json(await fetch(`${baseUrl}/api/auth/me`, {
    headers: { cookie: importedSession }
  }));
  assert.equal(user.mustChangePassword, true);

  const blocked = await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: importedSession } });
  assert.equal(blocked.status, 403);

  const rejectedPasswordChange = await post("/api/auth/change-password", {
    password: "Temporary-password-01"
  }, importedSession);
  assert.equal(rejectedPasswordChange.status, 400);
  const passwordChange = await post("/api/auth/change-password", {
    password: "Permanent-password-01"
  }, importedSession);
  assert.equal(passwordChange.status, 200);
  assert.equal((await passwordChange.json()).username, "bulkstaff");
  assert.match(passwordChange.headers.get("set-cookie"), /Max-Age=0/);
  const signedOut = await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: importedSession } });
  assert.equal(signedOut.status, 401);

  const newPassword = await post("/api/auth/login", {
    username: "bulkstaff",
    password: "Permanent-password-01"
  });
  assert.equal(newPassword.status, 200);
  const newSession = newPassword.headers.get("set-cookie").split(";")[0];
  const { user: updatedUser } = await json(await fetch(`${baseUrl}/api/auth/me`, {
    headers: { cookie: newSession }
  }));
  assert.equal(updatedUser.mustChangePassword, false);
  const allowed = await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: newSession } });
  assert.equal(allowed.status, 200);
});

test("disabling a user blocks sign-in and revokes sessions, including after re-enabling", async () => {
  const aliceSession = await login("alice", "Field-officer-password-01");
  const disable = await fetch(`${baseUrl}/api/admin/users/${aliceId}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({
      username: "alice",
      displayName: "Alice Officer",
      groupId: fieldOfficerGroupId,
      active: false
    })
  });
  assert.equal(disable.status, 200);

  const disabledList = await json(await fetch(`${baseUrl}/api/admin/users`, {
    headers: { cookie: adminCookie }
  }));
  assert.equal(disabledList.users.find((user) => user.id === aliceId).active, false);
  assert.equal((await fetch(`${baseUrl}/api/auth/me`, { headers: { cookie: aliceSession } })).status, 401);
  assert.equal((await post("/api/auth/login", {
    username: "alice",
    password: "Field-officer-password-01"
  })).status, 401);

  const enable = await fetch(`${baseUrl}/api/admin/users/${aliceId}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({
      username: "alice",
      displayName: "Alice Officer",
      groupId: fieldOfficerGroupId,
      active: true
    })
  });
  assert.equal(enable.status, 200);
  assert.equal((await fetch(`${baseUrl}/api/auth/me`, { headers: { cookie: aliceSession } })).status, 401);
  const enabledLogin = await post("/api/auth/login", {
    username: "alice",
    password: "Field-officer-password-01"
  });
  assert.equal(enabledLogin.status, 200);
});

test("administrator password reset forces a new password and revokes all account sessions", async () => {
  const secondAliceSession = await login("alice", "Field-officer-password-01");
  const reset = await fetch(`${baseUrl}/api/admin/users/${aliceId}`, {
    method: "PUT",
    headers: { "content-type": "application/json", cookie: adminCookie },
    body: JSON.stringify({
      username: "alice",
      displayName: "Alice Officer",
      groupId: fieldOfficerGroupId,
      password: "Temporary-admin-reset-01"
    })
  });
  assert.equal(reset.status, 200);

  for (const cookie of [officerCookie, secondAliceSession]) {
    const invalidated = await fetch(`${baseUrl}/api/auth/me`, { headers: { cookie } });
    assert.equal(invalidated.status, 401);
  }

  const temporaryLogin = await post("/api/auth/login", {
    username: "alice",
    password: "Temporary-admin-reset-01"
  });
  assert.equal(temporaryLogin.status, 200);
  const temporarySession = temporaryLogin.headers.get("set-cookie").split(";")[0];
  const { user } = await json(await fetch(`${baseUrl}/api/auth/me`, {
    headers: { cookie: temporarySession }
  }));
  assert.equal(user.mustChangePassword, true);
  const blocked = await fetch(`${baseUrl}/api/receipts`, { headers: { cookie: temporarySession } });
  assert.equal(blocked.status, 403);

  const passwordChange = await post("/api/auth/change-password", {
    password: "Alice-new-password-01"
  }, temporarySession);
  assert.equal(passwordChange.status, 200);
  const invalidatedTemporarySession = await fetch(`${baseUrl}/api/auth/me`, {
    headers: { cookie: temporarySession }
  });
  assert.equal(invalidatedTemporarySession.status, 401);

  const ownPasswordLogin = await post("/api/auth/login", {
    username: "alice",
    password: "Alice-new-password-01"
  });
  assert.equal(ownPasswordLogin.status, 200);
  const { user: alice } = await json(await fetch(`${baseUrl}/api/auth/me`, {
    headers: { cookie: ownPasswordLogin.headers.get("set-cookie").split(";")[0] }
  }));
  assert.equal(alice.mustChangePassword, false);
});

test("organization scope, primary defaults and direct assignment choices for receipts and visitations", async () => {
  const createUnit = async (name, type, parentId) => {
    const response = await post("/api/admin/organization/units", { name, type, parentId }, adminCookie);
    assert.equal(response.status, 201, await response.clone().text());
    return (await response.json()).id;
  };
  const areaNorthId = await createUnit("Area North", "area", headOfficeId);
  const areaSouthId = await createUnit("Area South", "area", headOfficeId);
  const branchNorthOneId = await createUnit("North Branch 1", "branch", areaNorthId);
  const branchNorthTwoId = await createUnit("North Branch 2", "branch", areaNorthId);
  const branchSouthOneId = await createUnit("South Branch 1", "branch", areaSouthId);
  const branchSouthTwoId = await createUnit("South Branch 2", "branch", areaSouthId);
  const invalidParent = await post("/api/admin/organization/units", {
    name: "Invalid Area",
    type: "area",
    parentId: branchNorthOneId
  }, adminCookie);
  assert.equal(invalidParent.status, 400);
  const duplicateArea = await post("/api/admin/organization/units", {
    name: "Area North",
    type: "area",
    parentId: headOfficeId
  }, adminCookie);
  assert.equal(duplicateArea.status, 409);

  const group = await json(await post("/api/admin/groups", {
    name: "Organization Scope Reader",
    description: "Test group with read-all and receipt-create permissions.",
    permissions: ["receipts:read_all", "receipts:create", "visitations:read_all", "visitations:create", "visitations:filter"]
  }, adminCookie));
  const createdUser = await json(await post("/api/admin/users", {
    username: "orgreader",
    displayName: "Organization Reader",
    password: "Org-reader-password-01",
    groupId: group.id
  }, adminCookie));
  const readerId = createdUser.id;
  await assignOrganizationUnits(readerId, [areaNorthId, branchSouthOneId], areaNorthId);
  const readerCookie = await login("orgreader", "Org-reader-password-01");
  const savedAssignment = (await json(await fetch(`${baseUrl}/api/admin/organization`, {
    headers: { cookie: adminCookie }
  }))).users.find((user) => user.id === readerId);
  assert.deepEqual(savedAssignment.unitIds, [areaNorthId, branchSouthOneId]);
  assert.equal(savedAssignment.primaryUnitId, areaNorthId);

  const myUnits = async cookie => (await json(await fetch(`${baseUrl}/api/organization/assignments`, {
    headers: { cookie }
  }))).units;
  assert.equal((await fetch(`${baseUrl}/api/organization/assignments`)).status, 401);
  assert.deepEqual(await myUnits(readerCookie), [
    {id: areaNorthId, name: "Area North", type: "area", areaName: null, isPrimary: true},
    {id: branchSouthOneId, name: "South Branch 1", type: "branch", areaName: "Area South", isPrimary: false}
  ]);
  for (const kind of ["receipts", "visitations"]) {
    for (const path of [`/api/${kind}`, `/api/${kind}/image-upload-sessions`]) {
      const file = {name: "proof.jpg", type: "image/jpeg", size: 3};
      for (const organizationUnitId of [branchNorthOneId, branchSouthTwoId, areaSouthId, headOfficeId]) {
        const denied = await post(path, {...file, organizationUnitId}, readerCookie);
        assert.equal(denied.status, 403, "Inherited access and unassigned units cannot be used for entry");
      }
      for (const organizationUnitId of [null, 0, "1", 1.5]) {
        assert.equal((await post(path, {...file, organizationUnitId}, readerCookie)).status, 400);
      }
    }
  }

  const insertReceipt = async (number, unitId, onedriveFileId = null) => {
    const result = await server.database.prepare(`
      INSERT INTO receipts (
        receipt_date, si_or_number, particulars, amount_cents, created_by,
        created_by_name, organization_unit_id, onedrive_file_id
      )
      VALUES ('2026-10-14', ?, 'Organization test', 1000, ?, 'Test User', ?, ?)
    `).run(number, readerId, unitId, onedriveFileId);
    return result.lastInsertRowid;
  };
  const northOneReceiptId = await insertReceipt("ORG-NORTH-1", branchNorthOneId);
  await insertReceipt("ORG-NORTH-2", branchNorthTwoId);
  await insertReceipt("ORG-SOUTH-1", branchSouthOneId);
  const outsideReceiptId = await insertReceipt("ORG-SOUTH-2", branchSouthTwoId, "outside-org-file");
  await insertReceipt("ORG-LEGACY", null);

  const receiptList = await json(await fetch(`${baseUrl}/api/receipts`, {
    headers: { cookie: readerCookie }
  }));
  const receiptNumbers = receiptList.receipts.map((receipt) => receipt.siOrNumber);
  for (const number of ["ORG-NORTH-1", "ORG-NORTH-2", "ORG-SOUTH-1", "ORG-LEGACY"]) {
    assert.ok(receiptNumbers.includes(number), `${number} should be visible in the combined assigned scopes`);
  }
  assert.ok(!receiptNumbers.includes("ORG-SOUTH-2"), "records outside assigned scopes must be hidden");
  const headOfficeReceiptList = await json(await fetch(`${baseUrl}/api/receipts`, {
    headers: { cookie: adminCookie }
  }));
  assert.ok(headOfficeReceiptList.receipts.some((receipt) => receipt.siOrNumber === "ORG-SOUTH-2"));

  for (const [method, suffix, body] of [
    ["GET", "/image", undefined],
    ["PUT", "", { date: "2026-10-14" }],
    ["DELETE", "", undefined]
  ]) {
    const response = await fetch(`${baseUrl}/api/receipts/${outsideReceiptId}${suffix}`, {
      method,
      headers: {
        cookie: readerCookie,
        ...(body ? { "content-type": "application/json" } : {})
      },
      ...(body ? { body: JSON.stringify(body) } : {})
    });
    assert.equal(response.status, 403);
  }
  assert.ok(await server.database.prepare("SELECT id FROM receipts WHERE id = ?").get(outsideReceiptId));

  const insertVisitation = async (name, unitId) => {
    const result = await server.database.prepare(`
      INSERT INTO client_visitations (
        visit_date, client_name, branch, created_by, created_by_name, organization_unit_id
      )
      VALUES ('2026-10-14', ?, '', ?, 'Test User', ?)
    `).run(name, readerId, unitId);
    return result.lastInsertRowid;
  };
  await insertVisitation("ORG-VISIT-NORTH-1", branchNorthOneId);
  await insertVisitation("ORG-VISIT-NORTH-2", branchNorthTwoId);
  await insertVisitation("ORG-VISIT-SOUTH-1", branchSouthOneId);
  const outsideVisitationId = await insertVisitation("ORG-VISIT-SOUTH-2", branchSouthTwoId);
  await insertVisitation("ORG-VISIT-LEGACY", null);
  const outsideAttachment = await server.database.prepare(`
    INSERT INTO client_visitation_attachments (
      visitation_id, file_id, drive_id, name, mime_type, account_email
    )
    VALUES (?, 'outside-file', 'outside-drive', 'outside.jpg', 'image/jpeg', 'orgreader@example.test')
  `).run(outsideVisitationId);
  const visitationList = await json(await fetch(`${baseUrl}/api/visitations`, {
    headers: { cookie: readerCookie }
  }));
  assert.ok(visitationList.filters.areas.some((area) => area.id === areaNorthId));
  assert.ok(visitationList.filters.areas.some((area) => area.id === areaSouthId));
  assert.ok(visitationList.filters.branches.some((branch) => branch.id === branchNorthOneId));
  assert.ok(visitationList.filters.branches.some((branch) => branch.id === branchSouthOneId));
  assert.ok(!visitationList.filters.branches.some((branch) => branch.id === branchSouthTwoId));
  const visitationNames = visitationList.visitations.map((visitation) => visitation.clientName);
  for (const name of ["ORG-VISIT-NORTH-1", "ORG-VISIT-NORTH-2", "ORG-VISIT-SOUTH-1", "ORG-VISIT-LEGACY"]) {
    assert.ok(visitationNames.includes(name), `${name} should be visible in the combined assigned scopes`);
  }
  assert.ok(!visitationNames.includes("ORG-VISIT-SOUTH-2"));
  const headOfficeVisitations = await json(await fetch(`${baseUrl}/api/visitations`, {
    headers: { cookie: adminCookie }
  }));
  assert.ok(headOfficeVisitations.visitations.some((visitation) => visitation.clientName === "ORG-VISIT-SOUTH-2"));
  const filteredVisitations = await json(await fetch(
    `${baseUrl}/api/visitations?areaId=${areaNorthId}&branchId=${branchNorthOneId}&from=2026-10-14&to=2026-10-14`,
    { headers: { cookie: readerCookie } }
  ));
  assert.deepEqual(filteredVisitations.visitations.map((visitation) => visitation.clientName), [
    "ORG-VISIT-NORTH-1"
  ]);
  assert.match(filteredVisitations.visitations[0].date, /^\d{4}-\d{2}-\d{2}$/);
  const filteredAreaVisitations = await json(await fetch(
    `${baseUrl}/api/visitations?areaId=${areaNorthId}`,
    { headers: { cookie: readerCookie } }
  ));
  assert.deepEqual(filteredAreaVisitations.visitations.map((visitation) => visitation.clientName), [
    "ORG-VISIT-NORTH-2",
    "ORG-VISIT-NORTH-1"
  ]);
  const inaccessibleBranch = await fetch(
    `${baseUrl}/api/visitations?branchId=${branchSouthTwoId}`,
    { headers: { cookie: readerCookie } }
  );
  assert.equal(inaccessibleBranch.status, 403);
  const invalidVisitationRange = await fetch(
    `${baseUrl}/api/visitations?from=2026-10-15&to=2026-10-14`,
    { headers: { cookie: readerCookie } }
  );
  assert.equal(invalidVisitationRange.status, 400);
  const ownReaderGroup = await json(await post("/api/admin/groups", {
    name: "Organization Own Reader",
    description: "Test group with own-only visitation access.",
    permissions: ["visitations:read_own"]
  }, adminCookie));
  const ownReader = await json(await post("/api/admin/users", {
    username: "orgownreader",
    displayName: "Organization Own Reader",
    password: "Org-own-reader-password-01",
    groupId: ownReaderGroup.id
  }, adminCookie));
  await assignOrganizationUnits(ownReader.id, [areaNorthId], areaNorthId);
  const ownReaderCookie = await login("orgownreader", "Org-own-reader-password-01");
  const ownReaderVisitations = await json(await fetch(`${baseUrl}/api/visitations`, {
    headers: { cookie: ownReaderCookie }
  }));
  assert.deepEqual(ownReaderVisitations.filters, { areas: [], branches: [] });
  const ownReaderFilteredVisitations = await fetch(
    `${baseUrl}/api/visitations?areaId=${areaNorthId}`,
    { headers: { cookie: ownReaderCookie } }
  );
  assert.equal(ownReaderFilteredVisitations.status, 403);
  const ownFilterGroup = await json(await post("/api/admin/groups", {
    name: "Organization Own Filter",
    description: "Test group with own-only visitation filter access.",
    permissions: ["visitations:read_own", "visitations:filter"]
  }, adminCookie));
  const ownFilterUser = await json(await post("/api/admin/users", {
    username: "orgownfilter",
    displayName: "Organization Own Filter",
    password: "Org-own-filter-password-01",
    groupId: ownFilterGroup.id
  }, adminCookie));
  await assignOrganizationUnits(ownFilterUser.id, [areaNorthId], areaNorthId);
  const ownFilterCookie = await login("orgownfilter", "Org-own-filter-password-01");
  const ownFilterVisitations = await json(await fetch(
    `${baseUrl}/api/visitations?areaId=${areaNorthId}`,
    { headers: { cookie: ownFilterCookie } }
  ));
  assert.deepEqual(ownFilterVisitations.visitations, []);
  assert.deepEqual(ownFilterVisitations.filters.areas.map((area) => area.id), [areaNorthId]);
  const ownFilterOutsideOrg = await fetch(
    `${baseUrl}/api/visitations?areaId=${areaSouthId}`,
    { headers: { cookie: ownFilterCookie } }
  );
  assert.equal(ownFilterOutsideOrg.status, 403);
  const outsideImage = await fetch(
    `${baseUrl}/api/visitations/${outsideVisitationId}/attachments/${outsideAttachment.lastInsertRowid}`,
    { headers: { cookie: readerCookie } }
  );
  assert.equal(outsideImage.status, 403);
  const outsideDelete = await fetch(`${baseUrl}/api/visitations/${outsideVisitationId}`, {
    method: "DELETE",
    headers: { cookie: readerCookie }
  });
  assert.equal(outsideDelete.status, 403);

  const unassignedCookie = await login("bulkstaff", "Permanent-password-01");
  assert.deepEqual(await myUnits(unassignedCookie), []);
  const unassignedCreate = await post("/api/receipts", {
    date: "2026-10-14",
    siOrNumber: "ORG-UNASSIGNED",
    particulars: "Repairs",
    amount: 1
  }, unassignedCookie);
  assert.equal(unassignedCreate.status, 403);
  assert.match((await unassignedCreate.json()).error, /assign your primary organization unit/i);

  const previousOneDriveAuth = await server.database.prepare(
    "SELECT access_token, refresh_token, expires_at, account_email FROM onedrive_auth WHERE id = 1"
  ).get();
  await server.database.prepare(`
    INSERT INTO onedrive_auth (id, access_token, refresh_token, expires_at, account_email)
    VALUES (1, 'org-test-access', 'org-test-refresh', ?, 'org-test@example.test')
    ON CONFLICT (id) DO UPDATE SET
      access_token = excluded.access_token,
      refresh_token = excluded.refresh_token,
      expires_at = excluded.expires_at,
      account_email = excluded.account_email
  `).run(Date.now() + 3600000);
  const originalFetch = global.fetch;
  let uploadFileId = "org-primary-receipt-file";
  const uploadUrl = "https://contoso.up.1drv.com/org-primary-upload";
  let uploadedFileName = "";
  const imageSize = 3;
  global.fetch = async (input, options = {}) => {
    const url = String(input);
    if (url.startsWith("https://sample.sharepoint.com/")) {
      assert.equal(options.headers.Range,"bytes=0-511");
      return new Response(url.endsWith("document-id") ? Buffer.from("%PDF-1.7") : Buffer.from([255,216,255]), {status:206});
    }
    if (url.startsWith(baseUrl)) return originalFetch(input, options);
    if (url.startsWith("https://graph.microsoft.com/v1.0/")) {
      if (url.endsWith("/Receipt%20Uploads?$select=id,name,folder")) {
        return new Response(JSON.stringify({ id: "receipt-root", name: "Receipt Uploads", folder: {} }), { status: 200 });
      }
      if (url.includes("/drive/root:/Receipt%20Uploads/")) {
        return new Response(JSON.stringify({ id: "user-folder", name: "Organization Reader", folder: {} }), { status: 200 });
      }
      if (url.endsWith("/createUploadSession")) {
        uploadedFileName = decodeURIComponent(url.match(/\/items\/user-folder:\/(.+):\/createUploadSession$/)[1]);
        return new Response(JSON.stringify({
          uploadUrl,
          expirationDateTime: new Date(Date.now() + 3600000).toISOString()
        }), { status: 200 });
      }
      if (url.includes(`/drive/items/${uploadFileId}`)) {
        return new Response(JSON.stringify({
          id: uploadFileId,
        file: {}, "@microsoft.graph.downloadUrl": "https://sample.sharepoint.com/" + uploadFileId,
          name: uploadedFileName,
          size: imageSize,
          parentReference: { id: "user-folder" }
        }), { status: 200 });
      }
      if (url.endsWith("/createLink")) {
        return new Response(JSON.stringify({ link: { webUrl: "https://1drv.ms/i/s!org-primary" } }), { status: 200 });
      }
    }
    if (url === uploadUrl && options.method === "PUT") {
      return new Response(JSON.stringify({ id: uploadFileId }), { status: 201 });
    }
    throw new Error(`Unexpected request during organization receipt upload: ${url}`);
  };
  try {
    const uploadSession = await json(await post("/api/receipts/image-upload-sessions", {
      name: "proof.jpg",
      type: "image/jpeg",
      size: imageSize
    }, readerCookie));
    const chunk = await fetch(`${baseUrl}/api/receipts/image-upload-chunks`, {
      method: "PUT",
      headers: {
        "content-type": "application/octet-stream",
        "content-range": `bytes 0-${imageSize - 1}/${imageSize}`,
        "x-receipt-upload-token": uploadSession.uploadToken,
        cookie: readerCookie
      },
      body: Buffer.from([1, 2, 3])
    });
    assert.equal(chunk.status, 200);
    const uploadResult = await chunk.json();
    assert.equal(uploadResult.fileId, uploadFileId);
    const receiptResponse = await post("/api/receipts", {
      date: "2026-10-14",
      siOrNumber: "ORG-PRIMARY-CREATE",
      particulars: "Repairs",
      amount: 5,
      customValues: { [customFieldId]: "Finance" },
      imageUploadToken: uploadSession.uploadToken,
      imageFileId: uploadFileId
    }, readerCookie);
    assert.equal(receiptResponse.status, 201, await receiptResponse.clone().text());
    const createdReceipt = await receiptResponse.json();
    const savedPrimaryReceipt = await server.database.prepare(`
      SELECT organization_unit_id FROM receipts WHERE id = ?
    `).get(createdReceipt.id);
    assert.equal(savedPrimaryReceipt.organization_unit_id, areaNorthId);

    uploadFileId = "org-branch-receipt-file";
    const branchSession = await json(await post("/api/receipts/image-upload-sessions", {
      name: "branch.jpg", type: "image/jpeg", size: imageSize, organizationUnitId: branchSouthOneId
    }, readerCookie));
    const branchPayload = {
      date: "2026-10-14", siOrNumber: "ORG-BRANCH-CREATE", particulars: "Repairs", amount: 10,
      customValues: { [customFieldId]: "Finance" }, organizationUnitId: branchSouthOneId,
      imageUploadToken: branchSession.uploadToken, imageFileId: uploadFileId
    };
    const wrongUnit = await post("/api/receipts", {...branchPayload, organizationUnitId: areaNorthId}, readerCookie);
    assert.equal(wrongUnit.status, 403, "An upload cannot be reused under another assigned unit");
    const branchEntry = await json(await post("/api/receipts", branchPayload, readerCookie));
    assert.equal((await server.database.prepare(
      "SELECT organization_unit_id FROM receipts WHERE id = ?"
    ).get(branchEntry.id)).organization_unit_id, branchSouthOneId);
    assert.equal((await myUnits(readerCookie)).find(unit => unit.isPrimary).id, areaNorthId);
  } finally {
    global.fetch = originalFetch;
    if (previousOneDriveAuth) {
      await server.database.prepare(`
        UPDATE onedrive_auth SET access_token = ?, refresh_token = ?, expires_at = ?,
          account_email = ? WHERE id = 1
      `).run(
        previousOneDriveAuth.access_token,
        previousOneDriveAuth.refresh_token,
        previousOneDriveAuth.expires_at,
        previousOneDriveAuth.account_email
      );
    } else {
      await server.database.prepare("DELETE FROM onedrive_auth WHERE id = 1").run();
    }
  }

  const rootDelete = await fetch(`${baseUrl}/api/admin/organization/units/${headOfficeId}`, {
    method: "DELETE",
    headers: { cookie: adminCookie }
  });
  assert.equal(rootDelete.status, 404);
  const assignedUnitDelete = await fetch(`${baseUrl}/api/admin/organization/units/${branchSouthTwoId}`, {
    method: "DELETE",
    headers: { cookie: adminCookie }
  });
  assert.equal(assignedUnitDelete.status, 409);
  const legacyRecord = await server.database.prepare(
    "SELECT organization_unit_id FROM receipts WHERE si_or_number = 'ORG-LEGACY'"
  ).get();
  assert.equal(legacyRecord.organization_unit_id, null);

  const visitationAccount = "orgreader@zurichfinance.com.ph";
  await server.database.prepare(`
    INSERT INTO client_visitation_microsoft_accounts (
      account_email, access_token, refresh_token, expires_at
    )
    VALUES (?, 'org-visitation-access', 'org-visitation-refresh', ?)
  `).run(visitationAccount, Date.now() + 3600000);
  const visitationPayload = {
    uploadUrl: "https://contoso.up.1drv.com/org-visitation-upload",
    fileName: "proof-upload.jpg",
    originalName: "proof-upload.jpg",
    folderId: "org-visitation-folder",
    driveId: "org-visitation-drive",
    folderPath: "Area North/Organization Reader",
    size: 3,
    type: "image/jpeg",
    userId: readerId,
    organizationUnitId: areaNorthId,
    accountEmail: visitationAccount,
    expiresAt: Date.now() + 3600000
  };
  const encodedVisitationPayload = Buffer.from(JSON.stringify(visitationPayload)).toString("base64url");
  const visitationSignature = crypto.createHmac("sha256", process.env.SESSION_SECRET)
    .update(encodedVisitationPayload).digest("base64url");
  const visitationUploadToken = `${encodedVisitationPayload}.${visitationSignature}`;
  const originalVisitationFetch = global.fetch;
  global.fetch = async (input, options = {}) => {
    const url = String(input);
    if (url.startsWith("https://sample.sharepoint.com/")) {
      assert.equal(options.headers.Range,"bytes=0-511");
      return new Response(url.endsWith("document-id") ? Buffer.from("%PDF-1.7") : Buffer.from([255,216,255]), {status:206});
    }
    if (url.startsWith(baseUrl)) return originalVisitationFetch(input, options);
    if (url.includes("/drives/org-visitation-drive/items/org-visitation-file")) {
      return new Response(JSON.stringify({
        id: "org-visitation-file",
        file: {}, "@microsoft.graph.downloadUrl": "https://sample.sharepoint.com/" + "org-visitation-file",
        name: visitationPayload.fileName,
        size: visitationPayload.size,
        parentReference: {
          driveId: visitationPayload.driveId,
          id: visitationPayload.folderId
        }
      }), { status: 200 });
    }
    throw new Error(`Unexpected request during organization visitation upload: ${url}`);
  };
  try {
    const visitationResponse = await post("/api/visitations", {
      attachments: [{
        uploadToken: visitationUploadToken,
        fileId: "org-visitation-file"
      }]
    }, readerCookie);
    assert.equal(visitationResponse.status, 201, await visitationResponse.clone().text());
    const savedVisitation = await server.database.prepare(`
      SELECT organization_unit_id, branch
      FROM client_visitations WHERE client_name = 'Proof upload'
      ORDER BY id DESC LIMIT 1
    `).get();
    assert.equal(savedVisitation.organization_unit_id, areaNorthId);
    assert.equal(savedVisitation.branch, "Area North");
  } finally {
    global.fetch = originalVisitationFetch;
    await server.database.prepare(
      "DELETE FROM client_visitation_microsoft_accounts WHERE account_email = ?"
    ).run(visitationAccount);
  }

  const previousSettings = await server.database.prepare(`
    SELECT storage_account_email FROM client_visitation_settings WHERE id = 1
  `).get();
  const uploadAccount = "proof-storage-upload@zurichfinance.com.ph";
  await server.database.prepare(`
    UPDATE client_visitation_settings SET storage_account_email = ? WHERE id = 1
  `).run(uploadAccount);
  const graphAccessToken = "proof-storage-upload-access-token";
  await server.database.prepare(`
    INSERT INTO client_visitation_microsoft_accounts (
      account_email, access_token, refresh_token, expires_at
    )
    VALUES (?, ?, 'org-upload-refresh', ?)
  `).run(uploadAccount, graphAccessToken, Date.now() + 3600000);
  const originalFolderFetch = global.fetch;
  const graphRequests = [];
  const visitationSessionUrl = "https://contoso.up.1drv.com/org-visitation-session";
  let uploadedVisitationFileName = null;
  let proofRootCreated = false;
  let staffFolderCreated = false;
  let denyStaffFolder = false;
  global.fetch = async (input, options = {}) => {
    const url = String(input);
    if (url.startsWith("https://sample.sharepoint.com/")) {
      assert.equal(options.headers.Range,"bytes=0-511");
      return new Response(url.endsWith("document-id") ? Buffer.from("%PDF-1.7") : Buffer.from([255,216,255]), {status:206});
    }
    if (url.startsWith(baseUrl)) return originalFolderFetch(input, options);
    if (url.startsWith("https://graph.microsoft.com/v1.0/")) {
      graphRequests.push(url);
      assert.equal(new Headers(options.headers).get("Authorization"), `Bearer ${graphAccessToken}`);
      if (url.endsWith("/me/drive?$select=id")) {
        return new Response(JSON.stringify({ id: "org-proof-drive" }), { status: 200 });
      }
      if (url.endsWith("/me/drive/root?$select=id,name,folder")) {
        return new Response(JSON.stringify({ id: "org-proof-root", name: "root", folder: {} }), { status: 200 });
      }
      if (url.includes("/items/org-proof-root:/Client%20Proof%20of%20Visitation?")) {
        return proofRootCreated
          ? new Response(JSON.stringify({ id: "org-proof-root-folder", name: "Client Proof of Visitation", folder: {} }), { status: 200 })
          : new Response(JSON.stringify({ error: { message: "Not found" } }), { status: 404 });
      }
      if (url.includes("/items/org-proof-root-folder:/Organization%20Reader?")) {
        if (denyStaffFolder) {
          return new Response(JSON.stringify({ error: { message: "Access denied" } }), { status: 403 });
        }
        return staffFolderCreated
          ? new Response(JSON.stringify({ id: "org-proof-staff-folder", name: "Organization Reader", folder: {} }), { status: 200 })
          : new Response(JSON.stringify({ error: { message: "Not found" } }), { status: 404 });
      }
      if (url.endsWith("/children") && options.method === "POST") {
        const newFolder = JSON.parse(options.body);
        if (newFolder.name === "Client Proof of Visitation") {
          proofRootCreated = true;
          return new Response(JSON.stringify({
            id: "org-proof-root-folder", name: newFolder.name, folder: {}
          }), { status: 201 });
        }
        assert.equal(newFolder.name, "Organization Reader");
        staffFolderCreated = true;
        return new Response(JSON.stringify({
          id: "org-proof-staff-folder", name: newFolder.name, folder: {}
        }), { status: 201 });
      }
      if (url.endsWith("/createUploadSession")) {
        const match = url.match(/\/items\/org-proof-staff-folder:\/([^:]+):\/createUploadSession$/);
        assert.ok(match, `Unexpected visitation upload path: ${url}`);
        uploadedVisitationFileName = decodeURIComponent(match[1]);
        return new Response(JSON.stringify({
          uploadUrl: visitationSessionUrl,
          expirationDateTime: new Date(Date.now() + 3600000).toISOString()
        }), { status: 200 });
      }
      if (url.endsWith("/items/org-proof-uploaded-file/content")) {
        return new Response(Buffer.from([0xff, 0xd8, 0xff]), {
          status: 200,
          headers: { "content-type": "image/jpeg" }
        });
      }
      if (url.includes("/items/org-proof-uploaded-file")) {
        return new Response(JSON.stringify({
          id: "org-proof-uploaded-file",
        file: {}, "@microsoft.graph.downloadUrl": "https://sample.sharepoint.com/" + "org-proof-uploaded-file",
          name: uploadedVisitationFileName,
          size: 3,
          parentReference: { driveId: "org-proof-drive", id: "org-proof-staff-folder" }
        }), { status: 200 });
      }
    }
    if (url === visitationSessionUrl && options.method === "PUT") {
      return new Response(JSON.stringify({ id: "org-proof-uploaded-file" }), { status: 201 });
    }
    if (url === visitationSessionUrl && options.method === "DELETE") return new Response(null, { status: 204 });
    throw new Error(`Unexpected request during visitation upload-session test: ${url}`);
  };
  try {
    const uploadSession = await json(await post("/api/visitations/image-upload-sessions", {
      name: "proof.jpg",
      type: "image/jpeg",
      size: 3
    }, readerCookie));
    assert.ok(graphRequests.some((url) => url.includes("/me/drive?$select=id")));
    assert.ok(graphRequests.some((url) => url.includes("/items/org-proof-root:/Client%20Proof%20of%20Visitation?")));
    assert.ok(graphRequests.some((url) => url.includes("/items/org-proof-root-folder:/Organization%20Reader?")));
    assert.ok(graphRequests.every((url) => !url.includes("/shares/")));
    assert.ok(!graphRequests.some((url) => url.includes("Head%20Office")));
    const cancelUpload = await fetch(`${baseUrl}/api/visitations/image-upload-sessions`, {
      method: "DELETE",
      headers: { "content-type": "application/json", cookie: readerCookie },
      body: JSON.stringify({ uploadToken: uploadSession.uploadToken })
    });
    assert.equal(cancelUpload.status, 200);
    const imageUploadSession = await json(await post("/api/visitations/image-upload-sessions", {
      name: "proof.jpg",
      type: "image/jpeg",
      organizationUnitId: branchSouthOneId,
      size: 3
    }, readerCookie));
    const imageBytes = Buffer.from([0xff, 0xd8, 0xff]);
    const uploadedChunk = await fetch(`${baseUrl}/api/visitations/image-upload-chunks`, {
      method: "PUT",
      headers: {
        cookie: readerCookie,
        "content-type": "application/octet-stream",
        "x-visitation-upload-token": imageUploadSession.uploadToken,
        "content-range": `bytes 0-${imageBytes.length - 1}/${imageBytes.length}`
      },
      body: imageBytes
    });
    assert.equal(uploadedChunk.status, 200, await uploadedChunk.clone().text());
    const uploadedImage = await json(uploadedChunk);
    assert.equal(uploadedImage.complete, true);
    const proofPayload = {
      organizationUnitId: branchSouthOneId,
      attachments: [{
        uploadToken: imageUploadSession.uploadToken,
        fileId: uploadedImage.fileId
      }]
    };
    await assignOrganizationUnits(readerId, [areaNorthId], areaNorthId);
    assert.equal((await post("/api/visitations/image-upload-status", {
      uploadToken: imageUploadSession.uploadToken
    }, readerCookie)).status, 403);
    assert.equal((await post("/api/visitations", proofPayload, readerCookie)).status, 403);
    await assignOrganizationUnits(readerId, [areaNorthId, branchSouthOneId], areaNorthId);
    const visitationSave = await post("/api/visitations", proofPayload, readerCookie);
    assert.equal(visitationSave.status, 201, await visitationSave.clone().text());
    assert.deepEqual(await server.database.prepare(
      "SELECT organization_unit_id, branch FROM client_visitations WHERE id = ?"
    ).get((await visitationSave.json()).id), {organization_unit_id: branchSouthOneId, branch: "South Branch 1"});
    const savedVisitations = await json(await fetch(`${baseUrl}/api/visitations`, {
      headers: { cookie: readerCookie }
    }));
    assert.ok(savedVisitations.visitations.some((visitation) =>
      visitation.attachments.some((attachment) => attachment.name === "proof.jpg")
    ));
    const savedProof = savedVisitations.visitations.find((visitation) =>
      visitation.attachments.some((attachment) => attachment.name === "proof.jpg")
    );
    assert.equal(savedProof.branch, "Area South / South Branch 1");
    const visibleImage = await fetch(`${baseUrl}${savedProof.attachments[0].path}`, {
      redirect:"manual", headers:{cookie: readerCookie}
    });
    assert.equal(visibleImage.status,302);
    assert.equal(visibleImage.headers.get("location"),"https://sample.sharepoint.com/org-proof-uploaded-file");
    assert.equal(visibleImage.headers.get("cache-control"),"private, no-store");
    denyStaffFolder = true;
    const deniedUploadSession = await post("/api/visitations/image-upload-sessions", {
      name: "proof.jpg",
      type: "image/jpeg",
      size: 3
    }, readerCookie);
    assert.equal(deniedUploadSession.status, 403, await deniedUploadSession.clone().text());
    assert.match((await deniedUploadSession.json()).error, /OneDrive folder "Organization Reader" \(HTTP 403\): Access denied/);
  } finally {
    global.fetch = originalFolderFetch;
    await server.database.prepare(`
      UPDATE client_visitation_settings
      SET storage_account_email = ?
      WHERE id = 1
    `).run(previousSettings.storage_account_email);
    await server.database.prepare(
      "DELETE FROM client_visitation_microsoft_accounts WHERE account_email = ?"
    ).run(uploadAccount);
  }

  await assignOrganizationUnits(readerId, [branchNorthOneId], branchNorthOneId);
  const branchReceiptList = await json(await fetch(`${baseUrl}/api/receipts`, {
    headers: { cookie: readerCookie }
  }));
  const branchReceiptNumbers = branchReceiptList.receipts.map((receipt) => receipt.siOrNumber);
  assert.ok(branchReceiptNumbers.includes("ORG-NORTH-1"));
  assert.ok(!branchReceiptNumbers.includes("ORG-NORTH-2"));
  assert.ok(!branchReceiptNumbers.includes("ORG-SOUTH-1"));
  const branchVisitations = await json(await fetch(`${baseUrl}/api/visitations`, {
    headers: { cookie: readerCookie }
  }));
  const branchVisitationNames = branchVisitations.visitations.map((visitation) => visitation.clientName);
  assert.ok(branchVisitationNames.includes("ORG-VISIT-NORTH-1"));
  assert.ok(!branchVisitationNames.includes("ORG-VISIT-NORTH-2"));
  assert.ok(!branchVisitationNames.includes("ORG-VISIT-SOUTH-1"));
});

test("pagination preserves full totals, tied dates, and multi-batch Excel", async () => {
  const db = server.database;
  const insert = db.prepare(`INSERT INTO receipts(receipt_date,si_or_number,particulars,amount_cents,organization_unit_id)
    VALUES('2030-03-01',?,'Paging',123,?)`);
  for (let i=0; i<107; i++) insert.run("PAGE-" + i, headOfficeId);
  const get = path => fetch(baseUrl + "/api/receipts" + path,{headers:{cookie:adminCookie}});
  const ids = new Set();
  let cursor = "";
  for (const count of [50,50,7]) {
    const data = await json(await get("?siOrNumber=PAGE-" + cursor));
    assert.equal(data.totalCount,107);
    assert.equal(data.totalAmount,131.61);
    assert.equal(data.receipts.length,count);
    assert.equal(data.hasMore,count===50);
    for (const row of data.receipts) ids.add(row.id);
    cursor = "&cursor="+data.nextCursor;
  }
  assert.equal(ids.size,107);
  assert.equal((await get("?limit=101")).status,400);
  assert.equal((await get("?cursor=2030-02-31.5")).status,400);
  const xlsx = await get("/export.xlsx?siOrNumber=PAGE-&limit=1&cursor=2030-03-01.2");
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Buffer.from(await xlsx.arrayBuffer()));
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.rowCount,110);
  assert.equal(sheet.getCell("E110").formula,"SUM(E2:E108)");
  assert.equal(sheet.getCell("E108").value,1.23);
  assert.match(sheet.getCell("E108").numFmt,/0\.00/);
});

test("visitation pages use batched attachments and whole-filter counts", async () => {
  const db = server.database;
  for (let i=0; i<30; i++) {
    const visit = db.prepare("INSERT INTO client_visitations(visit_date,client_name,organization_unit_id) VALUES('2030-03-01','Paging',?)").run(headOfficeId);
    for (let j=0; j<2; j++) db.prepare(`INSERT INTO client_visitation_attachments
      (visitation_id,file_id,drive_id,name,mime_type,account_email) VALUES(?,?,'fake','test','image/jpeg','synthetic')`)
      .run(visit.lastInsertRowid, "page-"+i+"-"+j);
  }
  const get = cursor => fetch(baseUrl + "/api/visitations?from=2030-03-01" + cursor,{headers:{cookie:adminCookie}}).then(json);
  const first = await get("");
  assert.equal(first.totalCount,30);
  assert.equal(first.totalImages,60);
  assert.equal(first.visitations.length,25);
  const second = await get("&cursor=" + first.nextCursor);
  assert.equal(second.visitations.length,5);
  assert.equal(second.hasMore,false);
  assert.equal(new Set([...first.visitations,...second.visitations].flatMap(v => v.attachments.map(a=>a.id))).size,60);
});

test("repeated submissions are atomic, reject different content and stale edits", async () => {
  const data = {date:"2031-03-21",siOrNumber:"IDEMPOTENT",amount:2,particulars:"Test",customValues:{[customFieldId]:"Finance"}};
  const save = (payload,method="POST",suffix="",key="unique-test-key") => fetch(baseUrl+"/api/receipts"+suffix,{
    method, headers:{"content-type":"application/json",cookie:adminCookie,"idempotency-key":key},
    body:JSON.stringify(payload)
  });
  const results = await Promise.all(Array.from({length:8},()=>save(data).then(json)));
  assert.equal(new Set(results.map(r=>r.id)).size,1);
  assert.equal((await save({...data,amount:3})).status,409);
  assert.equal(server.database.prepare("SELECT COUNT(*) n FROM receipts WHERE si_or_number='IDEMPOTENT'").get().n,1);
  const edit = {...data,revision:0,amount:4};
  const suffix = "/" + results[0].id;
  assert.equal((await save(edit,"PUT",suffix)).status,200);
  assert.equal((await save(edit,"PUT",suffix)).status,200);
  assert.equal((await save(edit,"PUT",suffix,"other-test-key")).status,409);
  await assert.rejects(server.database.atomic(function* (tx) {
    yield tx.prepare("UPDATE receipts SET amount_cents=2000 WHERE id=?").run(results[0].id);
    throw Error("synthetic failure");
  }));
  assert.equal(server.database.prepare("SELECT amount_cents FROM receipts WHERE id=?").get(results[0].id).amount_cents,400);
});

test("private responses, CSRF, OAuth callback authorization and safe API logs", async () => {
  const denied = await fetch(baseUrl+"/api/auth/logout",{method:"POST",headers:{cookie:adminCookie,origin:"https://other.invalid"}});
  assert.equal(denied.status,403);
  const callback = await fetch(baseUrl+"/api/onedrive/callback?state=test&code=synthetic",{headers:{cookie:"onedrive_oauth_state=test"}});
  assert.equal(callback.status,401);
  const logs = [];
  const log = console.log;
  try {
    process.env.API_METRICS="1";
    console.log = value => logs.push(value);
    const resp = await fetch(baseUrl+"/api/receipts?siOrNumber=confidential",{headers:{cookie:adminCookie}});
    assert.equal(resp.headers.get("cache-control"),"private, no-store");
    const bytes = (await resp.arrayBuffer()).byteLength;
    const event = JSON.parse(logs.at(-1));
    assert.equal(event.path,"/api/receipts");
    assert.equal(event.outgoingBytes,bytes);
    assert.ok(event.queries>0 && event.databaseMs>=0);
    assert.doesNotMatch(logs.join(""),/confidential|receipt_session|token|password/i);
  } finally {
    console.log = log;
    delete process.env.API_METRICS;
  }
});

test("aborted file cleanup cannot delete an attached file, and failed removals retry safely", async () => {
  const db = server.database;
  const insert = db.prepare(`INSERT INTO receipts(receipt_date,si_or_number,particulars,amount_cents,organization_unit_id,
    onedrive_file_id,onedrive_account_email) VALUES('2030-03-01',?,'Cleanup',123,?,'same-file','clean@example.test')`);
  const first = insert.run("cleanup-1",headOfficeId).lastInsertRowid;
  const second = insert.run("cleanup-2",headOfficeId).lastInsertRowid;
  db.prepare("INSERT INTO onedrive_accounts VALUES('clean@example.test','synthetic','synthetic',4102444800000,CURRENT_TIMESTAMP)").run();
  const original = global.fetch;
  let calls = 0;
  let fail = true;
  global.fetch = async (input,opts) => {
    if (String(input).startsWith(baseUrl)) return original(input,opts);
    assert.equal(String(input),"https://graph.microsoft.com/v1.0/me/drive/items/same-file");
    assert.equal(opts.method,"DELETE");
    calls++;
    return new Response(null,{status:fail ? 503 : 204});
  };
  try {
    const remove = id => fetch(baseUrl+"/api/receipts/"+id,{method:"DELETE",headers:{cookie:adminCookie}}).then(json);
    assert.deepEqual(await remove(first),{deleted:true});
    assert.equal(calls,0);
    assert.ok((await remove(second)).warning);
    assert.equal(calls,1);
    assert.equal((await server.reviewRemovals(false)).reviewed,1);
    assert.equal(calls,1);
    fail = false;
    assert.equal((await server.reviewRemovals(true)).completed,1);
    assert.equal(calls,2);
  } finally { global.fetch = original; }
});
