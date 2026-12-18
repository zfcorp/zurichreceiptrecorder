const { AsyncLocalStorage } = require("node:async_hooks");
const context = new AsyncLocalStorage();
// Kept separate from the logged metrics object. Discarded at request end.
const tokenLookups = new WeakMap();
function requestToken(key, lookup) {
  const metrics = context.getStore();
  if (!metrics) return lookup();
  if (!tokenLookups.has(metrics)) tokenLookups.set(metrics,new Map());
  const tokens = tokenLookups.get(metrics);
  if (!tokens.has(key)) tokens.set(key,lookup());
  return tokens.get(key);
}

function increment(key, value = 1) {
  const metrics = context.getStore();
  if (metrics) metrics[key] += value;
}

function measureQuery(fn) {
  const start = performance.now();
  const end = () => increment("databaseMs", performance.now() - start);
  increment("queries");
  let result;
  try { result = fn(); } catch (error) { end(); throw error; }
  if (result?.then) return result.finally(end);
  end();
  return result;
}

function monitor(request, response, next) {
  const start = performance.now();
  const metrics = {
    method: request.method, incomingBytes: 0, outgoingBytes: 0, queries: 0, databaseMs: 0,
    graphFailures: 0, retries: 0, uploadFailures: 0, downloadFailures: 0
  };
  // Do not start flowing the request stream before the body parser is attached.
  const push = request.push;
  request.push = function (chunk, ...args) {
    if (chunk) metrics.incomingBytes += Buffer.byteLength(chunk);
    return push.call(this, chunk, ...args);
  };
  for (const key of ["write", "end"]) {
    const original = response[key];
    response[key] = function (chunk, ...args) {
      if (chunk && typeof chunk !== "function") metrics.outgoingBytes += Buffer.byteLength(chunk);
      return original.call(this, chunk, ...args);
    };
  }
  response.once("close", () => {
    metrics.path = request.route?.path || "/api/unmatched";
    metrics.status = response.writableFinished ? response.statusCode : 499;
    metrics.incomingBytes = Number(request.headers["content-length"]) || metrics.incomingBytes;
    metrics.durationMs = Math.round(performance.now() - start);
    metrics.databaseMs = Math.round(metrics.databaseMs * 10) / 10;
    if (metrics.status >= 400) {
      if (/upload|^\/api\/(receipts|visitations)$/.test(metrics.path) && request.method !== "GET") metrics.uploadFailures++;
      if (/attachments|\/image$|export/.test(metrics.path)) metrics.downloadFailures++;
    }
    if (process.env.NODE_ENV !== "test" || process.env.API_METRICS === "1") console.log(JSON.stringify(metrics));
  });
  context.run(metrics, next);
}

module.exports = { requestToken, monitor, measureQuery, increment };
