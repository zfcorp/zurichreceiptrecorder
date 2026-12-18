import http from "k6/http";
import { check, fail, sleep } from "k6";
import { Trend, Counter } from "k6/metrics";

const vus = Number(__ENV.USERS);
if (![50,100,200,300].includes(vus) || !__ENV.STAGE_PASSWORD) throw Error("Choose 50, 100, 200 or 300 and supply STAGE_PASSWORD.");
const base = "http://127.0.0.1:39482";
const fixture = "http://127.0.0.1:39483";
const latency = new Trend("ordinary_api", true);
const loginTime = new Trend("login",true);
const denials = new Counter("unauthorized_success");
const lost = new Counter("attachment_mismatch");
const duplicates = new Counter("duplicate_receipts");
export const options = {
  scenarios: { simultaneous:{executor:"per-vu-iterations",vus,iterations:1,maxDuration:"4m"} },
  systemTags:["status","method","name","scenario","error_code","expected_response"],
  thresholds:{ordinary_api:["p(95)<1000"],http_req_failed:["rate<0.01"],checks:["rate==1"],
    unauthorized_success:["count==0"],attachment_mismatch:["count==0"],duplicate_receipts:["count==0"]}
};

export function setup() {
  const before = http.get(fixture+"/audit").json();
  return {before, run:"Z"+Date.now()};
}

function request(method,path,name,body,key,expected) {
  const headers = {"Content-Type":"application/json"};
  if (key) headers["Idempotency-Key"] = key;
  const send = () => http.request(method, base+path, body ? JSON.stringify(body) : null,{
    headers, redirects:0,tags:{name},responseCallback:http.expectedStatuses(expected)
  });
  let res = send();
  // Include transport failures in http_req_failed, even if the second attempt succeeds.
  if (name === "login" && res.status === 0) {
    sleep(0.25 + Math.random()*0.25);
    res = send();
  }
  if (name === "login") loginTime.add(res.timings.duration);
  else if (name !== "export") latency.add(res.timings.duration);
  if (expected === 403) denials.add(res.status === 403 ? 0 : 1);
  if (!check(res,{[name]:r=>r.status===expected})) fail(name+" failed with "+res.status);
  return res;
}

function upload(kind, bytes) {
  const session = request("POST","/api/"+kind+"/image-upload-sessions","session",{
    name:"test.png",size:bytes.byteLength,type:"image/png"
  },null,201).json();
  if (!session.uploadUrl.startsWith("https://synthetic.up.1drv.com/upload/")) fail("Not synthetic staging");
  const put = http.put(fixture + session.uploadUrl.slice("https://synthetic.up.1drv.com".length),bytes,{
    headers:{"Content-Type":"application/octet-stream","Content-Range":"bytes 0-"+(bytes.byteLength-1)+"/"+bytes.byteLength},
    tags:{name:"direct PUT"}
  });
  if (!check(put,{"file accepted":r=>r.status===201})) fail("upload rejected");
  return {uploadToken:session.uploadToken,fileId:put.json("id")};
}

function download(path, bytes) {
  const location = request("GET",path,"redirect",null,null,302).headers.Location;
  if (!location.startsWith("https://synthetic.up.1drv.com/")) fail("Not synthetic staging");
  const data = http.get(fixture+location.slice("https://synthetic.up.1drv.com".length),{responseType:"binary",tags:{name:"direct GET"}});
  const actual = new Uint8Array(data.body);
  const original = new Uint8Array(bytes);
  const ok = data.status===200 && actual.length === original.length && original.every((b,i)=>actual[i]===b);
  lost.add(ok ? 0 : 1);
  check(ok,{"file intact":value=>value});
}

function login(id) {
  request("POST","/api/auth/login","login",{username:"stage"+id,password:__ENV.STAGE_PASSWORD},null,200);
}

export default function ({run}) {
  login(__VU);
  const key = run + "-" + __VU;
  const bytes = http.get(fixture+"/fixture",{responseType:"binary",tags:{name:"fixture"}}).body;
  request("GET","/api/receipts","list",null,null,200);
  const file = upload("receipts",bytes);
  const payload = {date:"2026-01-02",siOrNumber:key,particularsCategory:"Meals",amount:12.34,
    imageUploadToken:file.uploadToken,imageFileId:file.fileId};
  const id = request("POST","/api/receipts","create",payload,key,201).json("id");
  const replay = request("POST","/api/receipts","retry",payload,key,201).json("id");
  duplicates.add(replay===id ? 0 : 1);
  const record = "/api/receipts/"+id;
  request("PUT",record,"edit",{date:payload.date,siOrNumber:key,particularsCategory:"Meals",amount:13,revision:0},key+"-edit",200);
  const query = "?siOrNumber="+key+"&amountMin=13&from=2026-01-01";
  const page = request("GET","/api/receipts"+query,"search",null,null,200).json();
  check(page,{"filtered record":v=>v.receipts.some(r=>r.id===id && r.amount===13 && r.hasAttachment)});
  download(record+"/image?thumbnail=1",bytes);
  download(record+"/image",bytes);
  const proof = {attachments:[upload("visitations",bytes)]};
  const vid = request("POST","/api/visitations","submit proof",proof,key,201).json("id");
  const visits = request("GET","/api/visitations?from=2026-01-01&recordId="+vid,"proof list",null,null,200).json();
  const proofPath = visits.visitations[0].attachments[0].path;
  download(proofPath,bytes);
  if (__VU % 10 === 0) {
    const report = request("GET","/api/receipts/export.xlsx"+query,"export",null,null,200);
    check(report,{"xlsx response":r=>r.body.startsWith("PK")});
  }
  login(__VU % vus + 1);
  request("GET",record+"/image","receipt isolation",null,null,403);
  request("GET",proofPath,"proof isolation",null,null,403);
  request("GET","/api/admin/users","admin isolation",null,null,403);
}

export function teardown({before}) {
  const after = http.get(fixture+"/audit").json();
  console.log(JSON.stringify(after));
  const diff = k => after[k]-before[k];
  duplicates.add(Math.abs(diff("receipts")-diff("unique_count")));
  lost.add(Math.abs(diff("linked")-diff("receipts")) + Math.abs(diff("proofs")-diff("visits")));
  check(after,{"exactly one receipt and proof per VU":()=>diff("receipts")===vus && diff("visits")===vus && diff("files")===2*vus});
}
