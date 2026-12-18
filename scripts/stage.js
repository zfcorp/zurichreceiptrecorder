// Disposable loopback staging only. This file is never imported by server.js.
// Start with a new empty database owned by the local "staging" test role.
const crypto = require("node:crypto");
const express = require("express");
const url = new URL(process.env.STAGE_DB_URL);
if (url.protocol !== "postgresql:" || url.hostname !== "127.0.0.1" || url.username !== "staging" ||
    !/^\/zfc_stage_\d+$/.test(url.pathname) || url.search || !process.env.STAGE_PASSWORD) {
  throw Error("Use a new loopback zfc_stage_<number> database and a synthetic STAGE_PASSWORD.");
}
const base = "http://127.0.0.1:39482";
Object.assign(process.env, {
  NODE_ENV:"test", SUPABASE_DB_URL:url.href, DATABASE_URL:"", SUPABASE_URL:"", VERCEL:"",
  ACCOUNTING_PASSWORD:crypto.randomUUID(), ADMIN_USERNAME:"stageadmin", SESSION_SECRET:crypto.randomUUID(),
  APP_URL:base, MICROSOFT_CLIENT_ID:"synthetic", MICROSOFT_CLIENT_SECRET:"synthetic",
  ONEDRIVE_UPLOAD_MODE:"auto", DB_POOL_MAX:process.env.STAGE_POOL || "4", API_METRICS:"0"
});
const app = require("../app-server");
const db = app.database;
const stub = express();
const files = new Map();
const remote = "https://synthetic.up.1drv.com/";
const sample = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jR9kAAAAASUVORK5CYII=","base64");
const json = value => Response.json(value);

// Simulate only Graph calls used by this workload. No network fallthrough.
global.fetch = async (input, opts = {}) => {
  const address = new URL(input);
  const path = decodeURIComponent(address.pathname);
  if (address.origin === remote.slice(0,-1)) {
    const id = path.split("/").at(-1);
    const file = files.get(id);
    if (opts.method === "PUT" && file) {
      file.size = opts.body.byteLength;
      return json({id});
    }
    if (path.includes("/upload/") && file && !file.size) return json({nextExpectedRanges:["0-"]});
    if (opts.headers?.Range && file?.size) return new Response(sample,{status:206});
    return new Response(null,{status:404});
  }
  if (address.hostname !== "graph.microsoft.com") throw Error("Staging forbids external connections.");
  if (path.endsWith("/createUploadSession")) {
    const id = crypto.randomUUID();
    const name = path.split("/").at(-2).slice(0,-1);
    files.set(id,{ name, id, file:{}, parentReference:{id:"staff",driveId:"drive"},
      "@microsoft.graph.downloadUrl":remote+"content/"+id });
    return json({uploadUrl:remote+"upload/"+id,expirationDateTime:new Date(Date.now()+3600000).toISOString()});
  }
  if (path.endsWith("/me/drive")) return json({id:"drive"});
  if (path.endsWith("/root")) return json({id:"root",folder:{}});
  if (path.includes(":/")) return json({id:"staff",name:path.split("/").at(-1),folder:{}});
  if (path.endsWith("/thumbnails")) return json({value:[{c480x480:{url:remote+"thumb/"+path.split("/").at(-2)}}]});
  const file = files.get(path.split("/").at(-1));
  return file ? json(file) : new Response(null,{status:404});
};

stub.get("/fixture", (_req,res) => res.type("png").send(sample));
stub.put("/upload/:id",express.raw({type:"application/octet-stream",limit:"64kb"}),(req,res)=>{
  const file = files.get(req.params.id);
  if (!file || !sample.equals(req.body) || req.get("content-range") !== "bytes 0-"+(sample.length-1)+"/"+sample.length) return res.sendStatus(400);
  file.size = req.body.length;
  res.status(201).json({id:file.id});
});
stub.get(["/content/:id","/thumb/:id"],(req,res)=>{
  if (!files.get(req.params.id)?.size) return res.sendStatus(404);
  res.type("png").send(sample);
});
let maxConnections = 0;
let maxWaiting = 0;
let peak = 0;
stub.get("/audit",async (_req,res)=>{
  const totals = await db.prepare("SELECT count(*) AS receipts, count(DISTINCT si_or_number) AS unique_count, count(onedrive_file_id) AS linked FROM receipts").get();
  const visits = await db.prepare("SELECT count(*) AS visits FROM client_visitations").get();
  const attachments = await db.prepare("SELECT count(DISTINCT file_id) AS proofs FROM client_visitation_attachments").get();
  res.json({ ...totals,...visits,...attachments, maxConnections,maxWaiting,peakMiB:peak,
    rssMiB:Math.round(process.memoryUsage().rss/1048576),files:files.size });
});

async function start() {
  if (!db.remote || (await db.prepare("SELECT COUNT(*) AS n FROM pg_tables WHERE schemaname='public'").get()).n) {
    throw Error("Staging requires an empty database.");
  }
  await app.migrate();
  const salt = crypto.randomBytes(16).toString("hex");
  const hash = crypto.scryptSync(process.env.STAGE_PASSWORD,salt,64).toString("hex");
  const permissions = ["receipts:create","receipts:read_all","receipts:edit_own","receipts:export","visitations:create","visitations:read_all","visitations:filter"];
  await db.prepare("INSERT INTO groups(name,permissions_json) VALUES('Synthetic',?)").run(JSON.stringify(permissions));
  await db.exec("INSERT INTO organization_units(name,unit_type,parent_id) SELECT 'Test area','area',id FROM organization_units WHERE unit_type='head_office'");
  await db.exec("INSERT INTO organization_units(name,unit_type,parent_id) SELECT 'Test '||i,'branch',id FROM organization_units CROSS JOIN generate_series(1,2) i WHERE unit_type='area'");
  await db.prepare("INSERT INTO users(username,display_name,password_salt,password_hash,group_id) SELECT 'stage'||i,'Stage '||i,?,?,id FROM groups CROSS JOIN generate_series(1,300) i WHERE name='Synthetic'").run(salt, hash);
  await db.exec("INSERT INTO user_organization_units(user_id,organization_unit_id,is_primary) SELECT u.id,o.id,1 FROM users u JOIN organization_units o ON o.name='Test '||(1+u.id%2) WHERE username<>'stageadmin'");
  await db.exec("INSERT INTO onedrive_auth VALUES(1,'fake','fake',4102444800000,'receipt@example.invalid',CURRENT_TIMESTAMP)");
  await db.exec("INSERT INTO client_visitation_microsoft_accounts VALUES('proof@example.invalid','fake','fake',4102444800000,CURRENT_TIMESTAMP)");
  await db.exec("UPDATE client_visitation_settings SET storage_account_email='proof@example.invalid' WHERE id=1");
  // A fixed denied record is unnecessary. Each VU checks a neighboring branch's real submission.
  setInterval(()=>{
    maxConnections = Math.max(maxConnections,db.pool.totalCount);
    maxWaiting = Math.max(maxWaiting,db.pool.waitingCount);
    peak = Math.max(peak,Math.round(process.memoryUsage().rss/1048576));
  },100).unref();
  stub.listen(39483,"127.0.0.1",1024);
  app.listen(39482,"127.0.0.1",1024,()=>console.log("Local synthetic staging ready."));
}
start().catch(error=>{ console.error(error.code || "Staging startup failed"); process.exitCode=1; });
