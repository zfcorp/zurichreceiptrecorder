// Read the temporary staging upload URL from stdin, not command-line arguments or a log.
const { trustedUrl } = require("../drive");
const fs = require("node:fs");
async function check() {
  const origin = new URL(process.env.STAGING_ORIGIN).origin;
  if (!origin.startsWith("https://")) throw Error();
  const url = trustedUrl(fs.readFileSync(0,"utf8").trim());
  const response = await fetch(url,{
    method:"OPTIONS", redirect:"error", signal:AbortSignal.timeout(15000),
    headers:{ Origin:origin, "Access-Control-Request-Method":"PUT",
      "Access-Control-Request-Headers":"content-range,content-type" }
  });
  const values = key => (response.headers.get("access-control-allow-"+key)||"").toLowerCase().split(/,\s*/);
  const permits = (key, value) => values(key).some(entry => entry === "*" || entry === value);
  const allowed = response.ok && permits("origin",origin) && permits("methods","put") &&
    permits("headers","content-range") && permits("headers","content-type");
  console.log(JSON.stringify({preflight:response.status,allowed}));
  if (!allowed) process.exitCode = 1;
}
check().catch(()=>{console.error("Unable to verify staging preflight.");process.exitCode=1;});
