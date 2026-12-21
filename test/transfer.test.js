const {test} = require("node:test");
const assert = require("node:assert/strict");
const { createTransfers } = require("../public/transfer");
const { trustedUrl, matchesType, retryDelay } = require("../drive");

test("strict Microsoft host and signature checks", () => {
  for (const bad of ["https://sharepoint.com.example.com/x","http://private.sharepoint.com/x",
      "https://user@foo.1drv.com/x","https://127.0.0.1","https://a.sharepoint.com:444/"]) {
    assert.throws(() => trustedUrl(bad));
  }
  assert.ok(!matchesType(Buffer.from("<script>"),"image/jpeg"));
  assert.ok(matchesType(Buffer.from("%PDF-1.4"), "application/pdf"));
  assert.equal(retryDelay("7",0),7000);
});

for (const scenario of ["cors","lost","throttled"]) test("resume direct upload after " + scenario, async t => {
  const file = new File(["abcdef"], "test.txt");
  const ranges = [];
  const pauses = [];
  let calls = 0;
  t.mock.method(global,"fetch",async (url,options) => {
    assert.equal(url,"https://example.up.1drv.com/temporary");
    assert.equal(options.credentials,"omit");
    assert.equal(options.mode,"cors");
    assert.equal(options.headers.Authorization,undefined);
    ranges.push(options.headers["Content-Range"]);
    if (++calls === 1) return Response.json({nextExpectedRanges:["3-"]},{status:202});
    if (scenario === "throttled") {
      if (calls === 2) return new Response(null,{status:429,headers:{"Retry-After":"2"}});
      return Response.json({id:"done"});
    }
    throw TypeError("connection lost");
  });
  const api = async (path, options) => {
    if (path.endsWith("outcome")) return {};
    if (path.endsWith("sessions")) return {uploadToken:"opaque",chunkSize:3,uploadUrl:"https://example.up.1drv.com/temporary",fallback:true};
    if (path.endsWith("status")) return scenario === "lost" ? {fileId:"done"} : {nextExpectedRanges:["3-"]};
    assert.equal(scenario,"cors");
    assert.equal(options.headers["Content-Range"],"bytes 3-5/6");
    return {fileId:"done"};
  };
  const transfers = createTransfers(api,new AbortController().signal,ms=>pauses.push(ms));
  for (let i=0;i<2;i++) assert.equal((await transfers.send(file,"receipts",null,()=>{})).fileId,"done");
  assert.equal(ranges.filter(r=>r==="bytes 0-2/6").length,1);
  assert.equal(calls,scenario==="throttled"?3:2);
  if (scenario==="throttled") assert.ok(pauses[0]>=2000);
});

test("retries reuse an upload only for the same entry assignment", async () => {
  const starts = [];
  const transfers = createTransfers(async (path, options) => {
    if (path.endsWith("sessions")) {
      const {organizationUnitId} = JSON.parse(options.body);
      starts.push(organizationUnitId);
      return {uploadToken: "unit-" + organizationUnitId, chunkSize: 10, expiresAt: Date.now() + 60000};
    }
    assert.ok(path.endsWith("chunks"));
    return {fileId: "file-" + starts.length};
  }, new AbortController().signal);
  const file = new File(["data"], "proof.jpg");
  const send = id => transfers.send(file, "visitations", null, () => {}, id);
  const first = send(7);
  await assert.rejects(send(9), /current upload/);
  assert.deepEqual(await first, {uploadToken: "unit-7", fileId: "file-1"});
  assert.deepEqual(await send(7), await first);
  assert.deepEqual(await send(9), {uploadToken: "unit-9", fileId: "file-2"});
  assert.deepEqual(starts, [7, 9]);
});

test("upload sessions bind identity, ownership, scope, destination and content before use", async t => {
  const {storage} = require("../drive");
  const SQLite = require("better-sqlite3");
  const db = new SQLite(":memory:");
  t.after(()=>db.close());
  db.exec("CREATE TABLE upload_sessions(id TEXT PRIMARY KEY,user_id INTEGER,kind TEXT,expires_at INTEGER,details TEXT,state TEXT DEFAULT 'pending')");
  const expected = {
    id:"verified", name:"original.png", size:8, file:{mimeType:"image/png"}, parentReference:{id:"staff",driveId:"drive"},
    "@microsoft.graph.downloadUrl":"https://synthetic.sharepoint.com/content"
  };
  let item = expected;
  let bytes = Buffer.from("89504e470d0a1a0a","hex");
  t.mock.method(global,"fetch",async (url,options) => {
    assert.equal(options.headers.Range,"bytes=0-511");
    return new Response(bytes,{status:206});
  });
  const drive = storage({
    db,
    secret:require("node:crypto").randomUUID(),
    graph:async(_session,path)=>{
      const responseItem = {...item};
      if (path.includes("$select")) delete responseItem["@microsoft.graph.downloadUrl"];
      return Response.json(responseItem);
    }
  });
  const session = await drive.remember("visitations",{
    userId:7,driveId:"drive",folderId:"staff",accountEmail:"test@example.invalid",fileName:expected.name,
    type:"image/png",size:8,organizationUnitId:3,expiresAt:Date.now()+60000,uploadUrl:"https://synthetic.up.1drv.com/session"
  });
  assert.doesNotMatch(db.prepare("SELECT details FROM upload_sessions").get().details,/1drv|test@example/);
  const token = session.uploadToken;
  await assert.rejects(drive.load(token,"receipts",7),{statusCode:403});
  await assert.rejects(drive.load(token,"visitations",8),{statusCode:403});
  const complete = (unit=3) => drive.complete(token,"visitations",expected.id,7,undefined,unit);
  await assert.rejects(complete(4),{statusCode:403});
  for (const change of [{id:"different"},{size:12},{name:"other.png"},{parentReference:{id:"staff",driveId:"other"}},{malware:{}},{file:{mimeType:"text/html"}}]) {
    item = {...expected,...change};
    await assert.rejects(complete(),{statusCode:400});
  }
  item = expected;
  assert.equal((await complete()).fileId,"verified");
  bytes = Buffer.from("<script>");
  await assert.rejects(complete(),{statusCode:400});
  db.prepare("UPDATE upload_sessions SET state='attached'").run();
  await assert.rejects(drive.load(token,"visitations",7),{statusCode:409});
});

test("thumbnail-only media host and long Graph Retry-After remain restricted", async t => {
  const url = "https://example-mediap.svc.ms/transform/thumbnail";
  assert.equal(trustedUrl(url,true),url);
  assert.throws(()=>trustedUrl(url));
  let calls = 0;
  t.mock.method(global,"fetch",async () => {
    calls++;
    return new Response(null,{status:429,headers:{"Retry-After":"15"}});
  });
  await assert.rejects(require("../drive").microsoftFetch("https://graph.microsoft.com/v1.0/me"),{statusCode:429,retryAfter:"15"});
  assert.equal(calls,1);
});
