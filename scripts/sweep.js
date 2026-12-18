// Default to a read-only report on abandoned sessions. Never run on app startup.
const app = require("../app-server");
const execute = process.argv.includes("--apply");
if (!app.database) throw Error("Database unavailable.");
const task = process.argv.includes("--removals") ? app.reviewRemovals : app.sweep;
task(execute).then(result => console.log(JSON.stringify({execute,...result})))
  .catch(() => { console.error("Upload review failed."); process.exitCode = 1; })
  .finally(() => app.database.close());
