// Optional test dependency playwright-core. Only talks to scripts/stage.js on loopback.
const { chromium } = require("playwright-core");
const assert = require("node:assert/strict");
const base = "http://127.0.0.1:39482";
const fixture = "http://127.0.0.1:39483";
async function run() {
  const browser = await chromium.launch({channel:"chrome",headless:true});
  try {
    const sample = Buffer.from(await (await fetch(fixture + "/fixture")).arrayBuffer());
    for (const direct of [true,false]) {
      const page = await browser.newPage({viewport:direct ? {width:1440,height:900} : {width:390,height:844}});
      const errors = [];
      page.on("pageerror",e => errors.push(e.name));
      let proxied = 0;
      let put = 0;
      let fullReloads = 0;
      page.on("request",r=>{
        const url = new URL(r.url());
        if (url.pathname.endsWith("image-upload-chunks")) proxied++;
        if (r.method()==="GET" && url.pathname==="/api/receipts" && !url.search) fullReloads++;
      });
      await page.route("https://synthetic.up.1drv.com/**",async route => {
        const req = route.request();
        const path = new URL(req.url()).pathname;
        if (req.method()==="PUT") {
          assert.equal(req.headers().authorization,undefined);
          assert.equal(req.headers().cookie,undefined);
          put++;
          if (!direct) return route.abort();
          const response = await fetch(fixture+path,{method:"PUT",body:req.postDataBuffer(),
            headers:{"Content-Type":"application/octet-stream","Content-Range":req.headers()["content-range"]}});
          return route.fulfill({status:response.status,headers:{"Access-Control-Allow-Origin":base},body:await response.text()});
        }
        return route.fulfill({status:200,contentType:"image/png",body:sample});
      });
      // Playwright interception only sees the first request of a redirect chain.
      // Assert the real app redirect, then resolve the simulated CDN hop locally.
      await page.route(/\/api\/.*[?]thumbnail=1/,async route=>{
        const redirect = await route.fetch({maxRedirects:0});
        assert.equal(redirect.status(),302);
        const location = new URL(redirect.headers().location);
        assert.equal(location.hostname,"synthetic.up.1drv.com");
        const response = await fetch(fixture + location.pathname);
        await route.fulfill({status:response.status,contentType:"image/png",body:Buffer.from(await response.arrayBuffer())});
      });
      await page.goto(base);
      await page.waitForResponse(r=>r.url().endsWith("/auth/me"),{timeout:1000}).catch(()=>{});
      await page.fill("#login-username","stage1");
      await page.fill("#login-password",process.env.STAGE_PASSWORD);
      await page.click("#login-button");
      await page.waitForSelector("#receipt-list article", {timeout:7000});
      if (direct) {
        const first = await page.locator("#receipt-list article").first().elementHandle();
        await page.click("#receipts-more");
        await page.waitForFunction(()=>document.querySelectorAll("#receipt-list article").length===100,null,{timeout:5000});
        assert.equal(await first.evaluate(el=>el.isConnected),true);
      }
      const id = "Browser-" + Date.now();
      await page.fill("#si-or-number",id);
      await page.selectOption("#particulars","Meals");
      await page.fill("#amount","150.25");
      await page.setInputFiles("#receipt-image",{name:"photo.png",mimeType:"image/png",buffer:sample});
      const before = fullReloads;
      await page.click("#save-button");
      await page.getByText(id,{exact:true}).first().waitFor({timeout:10000});
      assert.equal(fullReloads,before);
      assert.equal(put,1);
      assert.equal(proxied,direct?0:1);
      await page.fill("#filter-number",id);
      await page.waitForFunction(()=>document.querySelector("#receipt-count").textContent==="1",null,{timeout:5000});
      await page.locator("#receipt-list").scrollIntoViewIfNeeded();
      await page.waitForFunction(()=>document.querySelector("#receipt-list img")?.naturalWidth===1,null,{timeout:5000}).catch(async e => {
        console.log("Thumbnail diagnostics",await page.locator("#receipt-list").evaluate(el => ({
          images:el.querySelectorAll("img").length, placeholder:!!el.querySelector(".visitation-image-fallback"),
          width:el.querySelector("img")?.naturalWidth, complete:el.querySelector("img")?.complete
        })));
        throw e;
      });
      await page.locator("#receipt-list .table-action").first().click();
      await page.fill("#amount","211.57");
      await page.click("#save-button");
      await page.waitForFunction(()=>document.querySelector("#receipt-total").textContent.includes("211.57"),null,{timeout:5000});
      assert.equal(put,1);
      await page.click("[data-module=visitation]");
      await page.waitForSelector("#visitation-list article",{timeout:7000});
      await page.setInputFiles("#visitation-images",{name:"proof.png",mimeType:"image/png",buffer:sample});
      await page.click("#visitation-save-button");
      await page.waitForFunction(()=>document.querySelector("#visitation-form-message").textContent.includes("Proof uploaded"),null,{timeout:10000});
      assert.equal(put,2);
      assert.equal(proxied,direct?0:2);
      await page.click("#account-signout-button");
      await page.waitForSelector("#login-screen",{timeout:6000});
      assert.equal(await page.locator("#receipt-list article,#visitation-list article").count(),0);
      const cached = await page.evaluate(async () => (await Promise.all((await caches.keys()).map(async key =>
        (await (await caches.open(key)).keys()).map(r=>new URL(r.url).pathname)))).flat());
      assert.ok(cached.includes("/app.js"));
      assert.ok(cached.every(path=>!path.startsWith("/api/")));
      assert.deepEqual(errors,[]);
      console.log("Browser workflow passed", {direct,proxied});
      await page.close();
    }
  } finally { await browser.close(); }
}
run().catch(error=>{console.error(error.name, error.stack.split("\n").filter(line=>line.includes("browser-check.js")).at(-1));process.exitCode=1;});
