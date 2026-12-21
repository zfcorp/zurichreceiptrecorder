"use strict";

function timedSignal(signals, ms) {
  if (AbortSignal.any && AbortSignal.timeout) return AbortSignal.any([...signals,AbortSignal.timeout(ms)]);
  const controller = new AbortController();
  const abort = () => controller.abort();
  const timer = setTimeout(abort, ms);
  for (const signal of signals) {
    if (signal.aborted) abort();
    else signal.addEventListener("abort",abort,{once:true});
  }
  controller.signal.addEventListener("abort", () => {
    clearTimeout(timer);
    for (const signal of signals) signal.removeEventListener("abort",abort);
  },{once:true});
  return controller.signal;
}

function requireActive(signal) {
  if (signal.aborted) throw new DOMException("Cancelled","AbortError");
}

// Keep bearer URLs and progress only in this tab, never in storage, logs or the service worker.
function createTransfers(api, signal, pause = ms => new Promise(resolve => setTimeout(resolve, ms))) {
  const sessions = new WeakMap();

  const running = new WeakMap();
  function send(file, kind, receiptId, progress, organizationUnitId) {
    const scope = [kind, receiptId, organizationUnitId].join(":");
    const active = running.get(file);
    if (active) {
      if (active.scope !== scope) return Promise.reject(Error("Wait for the current upload to finish."));
      return active.operation;
    }
    const outcome = { retries:0, failed:false };
    const operation = upload(file, {kind, receiptId, organizationUnitId, scope}, progress, outcome)
      .catch(error => { outcome.failed = true; throw error; })
      .finally(() => {
        running.delete(file);
        if (!signal.aborted && (outcome.failed || outcome.retries)) {
          api("/api/transfers/outcome", {method:"POST",headers:{"Content-Type":"application/json"},
            body:JSON.stringify(outcome)}).catch(()=>{});
        }
      });
    running.set(file,{scope, operation});
    return operation;
  }

  async function upload(file, {kind, receiptId, organizationUnitId, scope}, progress, outcome) {
    const route = "/api/" + kind + "/image-upload-";
    const post = (suffix, body) => api(route + suffix, {
      method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(body)
    });
    let session = sessions.get(file);
    if (!session || session.scope !== scope || session.expiresAt <= Date.now()) {
      session = await post("sessions", { name:file.name, type:file.type, size:file.size, receiptId, organizationUnitId });
      Object.assign(session, { scope, direct:!!session.uploadUrl, ranges:["0-"] });
      sessions.set(file, session);
    }
    let failures = 0;
    const { uploadToken, chunkSize } = session;
    while (!session.fileId) {
      requireActive(signal);
      try {
        let result;
        if (session.uncertain) {
          // Read the same session before sending more bytes, including after a CORS error.
          result = await post("status", { uploadToken });
          session.uncertain = false;
        } else {
          const [from, to] = session.ranges[0].split("-");
          const start = Number(from);
          const end = Math.min(start + chunkSize, to ? Number(to) + 1 : file.size);
          if (!Number.isSafeInteger(start) || start < 0 || !Number.isSafeInteger(end) || end <= start || end > file.size) {
            throw Error("Invalid OneDrive progress. Select the file again.");
          }
          const range = "bytes " + start + "-" + (end - 1) + "/" + file.size;
          const body = file.slice(start, end);
          session.uncertain = true;
          if (session.direct) {
            const response = await fetch(session.uploadUrl, {
              method:"PUT", mode:"cors", credentials:"omit", cache:"no-store", referrerPolicy:"no-referrer",
              redirect:"error", signal:timedSignal([signal],60000),
              headers:{"Content-Range":range, "Content-Type":"application/octet-stream"}, body
            });
            if (!response.ok) throw Object.assign(Error("OneDrive did not accept the file."), {
              status:response.status, retryAfter:response.headers.get("Retry-After")
            });
            result = await response.json();
          } else {
            const header = kind === "receipts" ? "X-Receipt-Upload-Token" : "X-Visitation-Upload-Token";
            result = await api(route + "chunks", {
              method:"PUT", headers:{"Content-Range":range, "Content-Type":"application/octet-stream", [header]:uploadToken}, body
            });
          }
          session.uncertain = false;
          if (result.nextExpectedRanges?.[0] === session.ranges[0]) throw Object.assign(Error("Upload stalled."), {status:502});
          failures = 0;
        }
        session.fileId = result.id || result.fileId;
        if (!session.fileId) {
          if (!result.nextExpectedRanges?.length) throw Error("OneDrive did not confirm the upload.");
          session.ranges = result.nextExpectedRanges;
        }
        progress(session.fileId ? 100 : Math.round(parseInt(session.ranges[0], 10) * 100 / file.size));
      } catch (error) {
        requireActive(signal);
        if (error.status === 410) sessions.delete(file);
        const network = error instanceof TypeError || ["TimeoutError","AbortError","SyntaxError"].includes(error.name);
        if (network && session.direct && session.fallback) session.direct = false;
        if (++failures > 4 || !(network || [408,416,429,500,502,503,504].includes(error.status))) throw error;
        session.uncertain = true;
        const retry = error.retryAfter;
        const wait = retry && (/^\d+$/.test(retry) ? Number(retry)*1000 : Date.parse(retry)-Date.now());
        outcome.retries++;
        await pause(Math.max(Number.isFinite(wait) ? wait : 0, (250 + Math.random()*250)*2**(failures-1)));
      }
    }
    return {uploadToken, fileId:session.fileId};
  }

  return { send, forget:file => sessions.delete(file) };
}
if (typeof module !== "undefined") module.exports = {createTransfers};
