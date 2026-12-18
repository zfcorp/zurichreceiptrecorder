const app = require("../app-server");
if (!app.database?.remote) throw Error("A PostgreSQL database is required.");
app.migrate().then(() => console.log("Schema and missing default entries initialized."))
  .catch(() => { console.error("Database initialization failed."); process.exitCode = 1; })
  .finally(() => app.database.close());
