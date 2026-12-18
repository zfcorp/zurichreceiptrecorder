// Synthetic response-body comparison. Never inherit a configured database or Microsoft account.
const os = require("node:os");
const fs = require("node:fs");
const path = require("node:path");
const { once } = require("node:events");
const { randomUUID } = require("node:crypto");
Object.assign(process.env, {
  NODE_ENV: "test", DATA_DIR: fs.mkdtempSync(path.join(os.tmpdir(), "zfc-bench-")),
  SUPABASE_DB_URL: "", DATABASE_URL: "", SUPABASE_URL: "", VERCEL: "",
  ADMIN_USERNAME: "synthetic", ACCOUNTING_PASSWORD: randomUUID(), SESSION_SECRET: randomUUID()
});
const app = require("../app-server");
const db = app.database;
const localFetch = global.fetch;
async function run() {
  if (db.remote) throw Error("SQLite fixture only");
  const listener = app.listen(0, "127.0.0.1");
  await once(listener, "listening");
  try {
    const origin = "http://127.0.0.1:" + listener.address().port;
    const login = await localFetch(origin + "/api/auth/login", {
      method: "POST", headers: { "content-type": "application/json" },
      body: JSON.stringify({ username: "synthetic", password: process.env.ACCOUNTING_PASSWORD })
    });
    const cookie = login.headers.get("set-cookie").split(";")[0];
    db.exec(`
      INSERT INTO onedrive_auth VALUES(1,'fake','fake',4102444800000,'test@example.invalid',CURRENT_TIMESTAMP);
      INSERT INTO user_organization_units(user_id,organization_unit_id,is_primary) VALUES(1,1,1);
    `);
    const insert = db.prepare(`INSERT INTO receipts(receipt_date,si_or_number,particulars,amount_cents,created_by,organization_unit_id,onedrive_file_id,attachment_type,attachment_name)
      VALUES('2026-01-10',?,'Test',12345,1,1,?,'image/jpeg','photo.jpg')`);
    db.database.transaction(() => {
      for(let i=1;i<=1000;i++) insert.run("R"+i,"file"+i);
      for(let i=1;i<=200;i++) {
        db.prepare("INSERT INTO client_visitations(visit_date,client_name,created_by,organization_unit_id) VALUES('2026-01-10','Test',1,1)").run();
        db.prepare(`INSERT INTO client_visitation_attachments(visitation_id,file_id,drive_id,name,mime_type,file_size,account_email)
          VALUES(?,?,'drive','proof.jpg','image/jpeg',3145728,'test@example.invalid')`).run(i,"proof"+i);
      }
    })();
    global.fetch = async url => String(url).endsWith("/content")
      ? new Response(Buffer.alloc(3145728))
      : Response.json({ id:"file1", "@microsoft.graph.downloadUrl":"https://sample.sharepoint.com/file",
          value:[{c480x480:{url:"https://sample.sharepoint.com/thumb"}}] });
    const prepare = db.prepare.bind(db);
    let queries = 0;
    db.prepare = (...args) => { queries++; return prepare(...args); };
    for (const route of ["receipts","visitations","receipts/1/image","receipts/1/image?thumbnail=1"]) {
      queries = 0;
      const response = await localFetch(origin + "/api/" + route,{headers:{cookie}, redirect:"manual"});
      if (![200,302,307].includes(response.status)) throw Error("Unexpected status " + response.status);
      console.log({route, status: response.status, bytes: (await response.arrayBuffer()).byteLength, queries});
    }
  } finally {
    listener.close();
    await db.close();
    global.fetch = localFetch;
  }
}
run().catch(error => { console.error(error.message); process.exitCode=1; });
