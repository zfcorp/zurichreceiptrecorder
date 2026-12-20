const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const http = require("node:http");
const { once } = require("node:events");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");

const directory = fs.mkdtempSync(path.join(os.tmpdir(), "receipt-origin-"));
const renderHost = "receipts-test.onrender.com";
Object.assign(process.env, {
  NODE_ENV: "production", VERCEL: "", APP_URL: "https://receipts.example.test/", API_METRICS: "0",
  RENDER: "true", RENDER_EXTERNAL_HOSTNAME: renderHost,
  DATA_DIR: directory, SUPABASE_DB_URL: "", DATABASE_URL: "", SUPABASE_URL: "",
  ADMIN_USERNAME: "testadmin", ACCOUNTING_PASSWORD: "test-only-password",
  SESSION_SECRET: "test-only-preview-session-secret-32", PORT: "0"
});
const app = require("../app-server");
const preview = "preview.example.test";
let server;

before(async () => {
  // Model the HTTPS edge in front of the HTTP function, using only local SQLite.
  app.set("trust proxy", 1);
  server = app.listen(0, "127.0.0.1");
  await once(server, "listening");
});

after(async () => {
  server.close();
  await once(server, "close");
  await app.database.close();
  fs.rmSync(directory, { recursive: true, force: true });
});

function submit(headers, endpoint = "image-upload-sessions", method = "POST") {
  return new Promise((resolve, reject) => {
    const request = http.request({
      hostname: "127.0.0.1", port: server.address().port, method,
      path: "/api/visitations" + (endpoint ? "/" + endpoint : ""),
      headers: { host: preview, "x-forwarded-proto": "https", ...headers }
    }, response => {
      response.resume();
      resolve(response.statusCode);
    });
    request.on("error", reject);
    request.end();
  });
}

test("same-origin visitation requests on an HTTPS preview reach authentication", async () => {
  const headers = { origin: "https://" + preview, "sec-fetch-site": "same-origin" };
  // No cookie is supplied. A legitimate request should reach the 401 check, never a CSRF 403.
  assert.equal(await submit(headers), 401);
  assert.equal(await submit(headers, "image-upload-chunks", "PUT"), 401);
  assert.equal(await submit(headers, "image-upload-status"), 401);
  assert.equal(await submit(headers, ""), 401);
  assert.equal(await submit({ ...headers, host: "PREVIEW.example.test:443" }), 401);
  assert.equal(await submit({ host: "receipts.example.test", origin: "https://receipts.example.test" }), 401);
});

test("visitation writes reject other sites, sibling origins and spoofed forwarding headers", async () => {
  for (const headers of [
    { origin: "https://other.invalid", "sec-fetch-site": "cross-site" },
    { origin: "https://" + preview, "sec-fetch-site": "cross-site" },
    { origin: "https://receipts.example.test", "sec-fetch-site": "same-site" },
    { origin: "https://receipts.example.test" },
    { origin: "https://" + preview },
    { origin: "https://" + preview, "sec-fetch-site": "same-origin", "x-forwarded-proto": "http" },
    { origin: "https://other.invalid", "sec-fetch-site": "same-origin" },
    { origin: "https://other.invalid", "x-forwarded-host": "other.invalid" },
    { origin: "http://" + preview, "sec-fetch-site": "same-origin" },
    { origin: "https://" + preview + ":444", "sec-fetch-site": "same-origin" },
    { origin: "null" }
  ]) {
    assert.equal(await submit(headers), 403, JSON.stringify(headers));
  }
});

test("Render HTTPS uploads survive internal HTTP forwarding only on the service hostname", async t => {
  app.set("trust proxy", false);
  const originalUrl = process.env.APP_URL;
  t.after(() => {
    process.env.APP_URL = originalUrl;
    app.set("trust proxy", 1);
  });
  const headers = { host: renderHost, origin: "https://" + renderHost, "sec-fetch-site": "same-origin" };
  for (const url of [originalUrl, ""]) {
    process.env.APP_URL = url;
    assert.equal(await submit(headers), 401);
    assert.equal(await submit(headers, "image-upload-chunks", "PUT"), 401);
    assert.equal(await submit(headers, ""), 401);
    assert.equal(await submit({ host: renderHost, origin: headers.origin }), 401);
    for (const other of [
      { origin: "http://" + renderHost },
      { origin: "https://" + renderHost + ":444" },
      { origin: "https://unrelated.onrender.com" },
      { host: "unrelated.onrender.com", "x-forwarded-host": renderHost },
      { "sec-fetch-site": "cross-site" },
      { origin: "null" }
    ]) assert.equal(await submit({ ...headers, ...other }), 403);
  }
});
