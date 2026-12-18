# Receipt Recorder transfer and release report

The optimization work started on `optimization/fast-origin-transfer` from `6489b4a`. This release requires an additive database migration before the new server can run against production.

## Decision

The local staging run met the ordinary API latency and request failure targets at 200 virtual users. **Production capacity, tenant CORS and billed savings remain unverified.** A separate Microsoft and Supabase staging environment is required for the release checks below. Login is a separate bottleneck under a synchronized burst.

## Before and after

| Path | Previous behavior | This branch |
| --- | --- | --- |
| Both image-upload-chunks PUTs | Every byte crossed the function in 2.5 MiB pieces | The browser PUTs original slices to a temporary Microsoft session. The app handles authorization, recovery, verification and metadata. Proxy mode still carries every byte. |
| Receipt image and proof attachment GETs | Express buffered the complete original for each preview or open | The same authorized route returns a private 302 with an empty body. Lists ask Graph for a 480 × 480 bounding box. Opening the original makes a fresh request. |
| Receipts GET | All matching rows and historical URLs | 50 rows by default, totals over every allowed match, no sharing URLs |
| Visitations GET | Up to 200 records plus one query per record | 25 records by default, full counts and one attachment query per page |
| Save and delete | Refresh and rebuild the entire list | Recheck the affected ID with active filters, reconcile its position and update full totals |
| Excel | All rows and workbook in memory, anonymous hyperlinks | 100-row reads in a consistent snapshot, committed rows streamed into the HTTP response, authenticated application links |
| Startup | DDL, seeding and group permission repair | Explicit PostgreSQL setup, no database work for the static shell, no grants added to existing groups |

### Bandwidth evidence

The 12.21 GB usage and 10 GB allowance were supplied by the operator. No production per-route breakdown was available. The two binary GETs and two chunk PUTs are the principal suspects by bytes per operation. Frequency determines their actual ranking. List requests and Excel exports are secondary candidates. [Vercel's transfer accounting](https://vercel.com/docs/manage-cdn-usage#fast-origin-transfer) includes traffic between functions and the CDN. Application body counters alone cannot reproduce the bill.

`npm run benchmark` uses isolated SQLite and synthetic Microsoft responses. The identical fixture was run before and after changing the routes, with 1,000 receipts, 200 visits and a simulated 3 MiB original. These are **uncompressed HTTP body bytes**, excluding header bytes, redirects' Location fields, downstream Microsoft traffic and TLS.

| Request | Before | After | Reduction | SQL statements before → after |
| --- | ---: | ---: | ---: | ---: |
| First receipts list | 419,800 | 22,801 | 94.57% | 3 → 3 |
| First proof list | 63,422 | 8,109 | 87.21% | 203 → 5 |
| Receipt original | 3,145,728 | 0 | 100% of body | 4 → 4 |
| Receipt preview | 3,145,728 | 0 | 100% of body | 4 → 4 |

The list measurements compare the initial views. Reading every page incurs extra requests. The browser still downloads the selected content from Microsoft. Graph controls thumbnail compression, so the 30–80 KB target needs measurements with real pictures. Content verification requests bytes 0–511 from Microsoft and cancels the stream once the sample is read. That network hop does not carry the file through the browser-facing function response.

**Estimates only.** If files account for 80% of the measured origin traffic and 98% of that traffic is avoided, the projected result is 2.64 GB, down 78.4%. At a 95% file share and the same avoidance rate, the projection is 0.84 GB, down 93.1%. Both assume unchanged non-file traffic. High fallback usage, small files, full exports or a different traffic mix can materially change the result.

For a real comparison, capture identical weekday windows and normalize by authorized saves, views and exports. Group structured events by method and route template, sum incoming and outgoing bytes separately, and rank by their sum. Check the two chunk routes for fallback volume. Compare the result to incoming and outgoing Fast Origin Transfer in Vercel Usage and review cache hit rates. Record uncompressed body bytes separately from billed transfer. Vercel can negotiate compression. No extra function compression middleware was installed.

## Verification on 2026-12-18

- 17 original tests passed before edits. The final Node 26.15.0 local SQLite suite passed 28/28 with the installed native driver. It covers existing features, concurrent retries, conflicts, rollback, cross-branch restrictions, MIME checks, recovery after lost responses, logging, full totals, and a 107-row filtered XLSX read back through ExcelJS. Tests were updated to expect authorized redirects, a signed-in OAuth administrator and private workbook links.
- PostgreSQL 17.12 on loopback used verified TLS. The additive SQL ran twice on the test instance. All three new tables had RLS enabled. A fresh schema was also bootstrapped. Before adding lookup indexes, EXPLAIN ANALYZE on 10,000 synthetic receipts and 2,000 proofs used existing date indexes and the visitation attachment index, but scanned 10,000 and 2,000 rows for file IDs. Repeating the fixture used the new indexes. Single lookup execution times went from 1.130 to 0.017 ms and 0.136 to 0.019 ms respectively. These are illustrative single runs. Retain existing owner and organization indexes until real plans justify a change.
- Headless Chrome at 1440 × 900 and 390 × 844 passed synthetic sign-in, create, debounced search, preview, edit, proof submission, logout and shell cache checks. Desktop also verified retaining a DOM node when loading more. Direct mode recorded zero proxied PUTs. Simulated browser transport rejection caused one fallback PUT per file. The test intercepts the simulated CDN hop and checks the real application redirect. Physical Android, installed PWA upgrades and Microsoft tenant preflights remain release checks.
- Vercel routing utilities parsed the rewrite and header patterns locally. No Vercel build or deployment was performed.

### k6 results

[Final summaries and cumulative fixture counts](load/RESULTS.txt) were collected on Windows with k6 2.4.0, Node 22.24.0, PostgreSQL 17.12 and four pooled connections. One simultaneous workflow per virtual user, two sign-ins, a tiny synthetic PNG, simulated Graph and a loopback file service. Every tenth user exports. Ordinary API time excludes logins, exports and file service requests. Error rate includes transport failures before retries. Expected 403 responses are checked as successful denials.

| Users | Ordinary p95 | Login p95 | Failed HTTP requests | Completed checks | Peak process RSS through run |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 50 | 281.68 ms | 824.61 ms | 0 / 1,157 | 1,161 / 1,161 | 191 MiB |
| 100 | 315.13 ms | 1.40 s | 0 / 2,312 | 2,321 / 2,321 | 217 MiB |
| 200 | 601.56 ms | 2.80 s | 0 / 4,622 | 4,641 / 4,641 | 246 MiB |
| 300 | 989.38 ms | 3.91 s | 28 / 6,960 (0.40%) | 6,961 / 6,961 | 262 MiB |

An initial fixture bug returned missing thumbnails. After correcting the simulator, the first 200-user run still took 1.44 s p95. Skipping static filesystem checks for APIs and reusing token lookups within a request reduced contention. Early stress runs also had refused TCP connections at login. The final stress run counted 28 such refusals and recovered all via a single retry. No credentials or source URLs are included in the result file.

Final counts before browser tests were 650 distinct synthetic receipt numbers, 650 linked receipts, 650 visits, 650 proof IDs and 1,300 files. No tested cross-branch original, proof or admin request succeeded. Four pool connections were observed, with up to 194 queued requests at 200 users and 295 at 300. The server and fake file service shared one process. These short bursts do not prove steady memory, sustained throughput, real Graph limits or serverless scaling. Include a longer soak and realistic 1–15 MiB photos with a separate tenant before certifying capacity. Login p95 exceeds one second at 100 users and above.

### Reproduction

1. Use the project dependencies and a matching SQLite native build. Run `npm test` and `npm run benchmark`. Both override database settings and use fresh temporary data.
2. For k6, prepare a disposable TLS-enabled PostgreSQL database on 127.0.0.1, owned by the local role `staging`, named `zfc_stage_` followed by digits. It must be empty. Set `STAGE_DB_URL` to that local PostgreSQL URI, `DB_CA_FILE` to the local CA PEM, and `STAGE_PASSWORD` to a generated test-only password. Set `STAGE_POOL=4` to reproduce this run. Use a separate shell with the same test password for k6. Keep credentials out of commands and logs.
3. Start `npm run stage:local`. The harness rejects non-loopback databases, seeds synthetic users in two branches, and binds ports 39482 and 39483 only on loopback. It intercepts all server-side Microsoft requests. Use a new empty database for each new stage process.
4. In PowerShell, run the following from the repository with k6 on PATH.

```powershell
foreach ($users in 50,100,200,300) {
  $env:USERS = [string]$users
  k6 run --no-usage-report load/receipts.js
}
```

5. After seeding enough rows via k6, optionally run `node scripts/browser-check.js` with Chrome and a test-only installation of `playwright-core` available to Node. This is not an application dependency. Stop the stage process when finished. Use the local fixtures only for this script.

## Rollout and operations

**Automatic Vercel deployments from `main` are paused.** Keep `git.deploymentEnabled.main` set to `false` in `vercel.json` until staging checks pass, the release is approved and the production migration is verified. Remove the `main` override in the approved release commit to resume automatic deployments.

### Database

Back up the target and verify the environment before any approved release. For an existing database at the baseline schema, apply [001-transfer.sql](migrations/001-transfer.sql) via a direct or session connection with autocommit, for example `psql -X -v ON_ERROR_STOP=1 -f migrations/001-transfer.sql` with secure connection settings supplied separately. The two concurrent index statements must execute individually outside a transaction. Verify valid indexes, RLS and unchanged record counts. Never run the SQLite import on an existing installation. Run `npm run init:postgres` only to initialize a new PostgreSQL database or explicitly bootstrap an empty import. The runtime no longer seeds PostgreSQL.

The application uses a privileged server-side role able to access the RLS-enabled tables. Keep its credentials out of public clients. Verify TLS with the bundled Supabase root and public roots, or supply a trusted `DB_CA_FILE` PEM. The pool validates server certificates on Vercel too. Use the Supavisor transaction endpoint for application traffic after checking compatibility with your pooler's startup parameters and timeouts. Allow 5 s to acquire a connection, 15 s per database statement and 18 s client query timeout.

Start with one connection per Vercel instance. Set `DB_POOL_MAX` only after measuring the database client allowance, reserving headroom for other services and migrations, and estimating peak simultaneous instances. Keep the product of instances and maximum pool size within the available client budget. Also monitor backend saturation, query waits and timeouts. Four local connections are not a recommendation for every cloud instance.

### Graph and application

- Use the existing Entra Web app, delegated `User.Read`, `Files.ReadWrite`, and `offline_access`. Register the exact HTTPS callback ending in `/api/onedrive/callback`. Use the existing distinct storage accounts and keep prior accounts connected. The [Graph upload contract](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0) uses sequential ranges. [Download metadata](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0) and [thumbnail URLs](https://learn.microsoft.com/en-us/graph/api/driveitem-list-thumbnails?view=graph-rest-1.0) are temporary bearer capabilities.
- Configure the variables in [.env.example](.env.example) separately in staging and production. Set `APP_URL` to the canonical HTTPS origin without a path. Keep the existing strong `SESSION_SECRET` stable. It is also used to derive an AES-GCM key for temporary upload details. Rotation invalidates sessions and can prevent old abandoned-session review. Keep the OAuth credentials and database URI server-side. Never log query strings, cookies, request bodies, Authorization, Location, signed URLs or developer network traces.
- `ONEDRIVE_UPLOAD_MODE=auto` tries direct PUT, queries session status after uncertainty and falls back on browser transport rejection. `proxy` withholds the upload URL and uses authenticated bounded chunks. `direct` disables the proxy and requires a current client. Stay on auto or proxy until old clients are retired. Only the upload URL for a specific file is given to the authorized browser. Session state survives transient in-tab interruptions. Closing the tab loses its in-memory progress.
- Test a fresh **staging** session with `STAGING_ORIGIN` set to the staging HTTPS origin. Pipe its temporary URL privately to `node scripts/check-cors.js` on stdin. This issues OPTIONS only and prints status and a boolean. Verify a real authenticated browser upload in each module as well, including a multi-chunk file, a lost final response and blocked CORS. Ensure PUT goes to Microsoft without Authorization or app cookies and only missing ranges traverse fallback. Compare original file hashes, EXIF/GPS and capture timestamps. If a new Microsoft host appears, verify it before narrowing or extending both the server allowlist and CDN CSP. Avoid broad HTTPS wildcards.
- Check `/api/health/db`, sign in as different roles, validate branch isolation and forced password changes, check full filtered totals, download XLSX, and test its links both signed in and signed out. Verify redirects send private no-store headers and expired previews refresh once. Confirm the versioned public shell gets CDN hits, and no private responses enter Cache Storage. Close all old PWA tabs to activate the waiting worker. Change the version in HTML, service worker, cache name and Vercel rules together on future shell changes.
- Once staging passes and deployment is approved, apply the additive migration first, then release the app. Monitor 401/403/429/5xx responses, timeouts, file failures, fallback rates, p95, pool queues, process RSS, totals and billed traffic. Production receives one JSON event per handled API request. Fields include route template, method, status, elapsed time, SQL count/time, body sizes, Graph failures, retry and transfer failure counts. Direct retry/failure events are best-effort client counters. Client outcomes cannot confirm that a redirected download completed.

### Integrity and confidentiality

- New clients reuse an idempotency key across identical retries. A transaction records its fingerprint, consumes each verified upload once, writes the receipt or all proof rows, and records the resulting ID. Stale revisions conflict. There is no new uniqueness rule on real SI/OR numbers. Separate intentional submissions with different keys and files can still have identical values. Older clients without keys do not have the same protection.
- Before saving, the server checks the employee, current permissions, unit, target record, storage account, generated name, folder, drive where applicable, item ID, size, malware facet and file signature. Original bytes are not re-encoded. Signature checks do not detect every polyglot, macro or malicious archive. Retain Microsoft malware scanning. A direct capability holder can still send invalid content to storage before verification. Short-lived URLs must be protected until Microsoft expires them. Existing OAuth tokens in database tables remain sensitive.
- Expired or cancelled sessions are eligible for review 24 hours after expiry. `npm run uploads:review` reports up to 100 without deleting files. After explicit approval only, `npm run uploads:review -- --apply` can remove verified abandoned items using generated path, matching size, no live references, a state check and If-Match. Unverified items are retained. Review on a trusted maintenance host, not on cold starts. This command is not scheduled automatically.
- User-requested replacements and deletions commit a cleanup entry before attempting OneDrive removal. A Graph outage can leave the file in storage with a warning, while the authorized database change has committed. Inspect outstanding work with `npm run uploads:review -- --removals`. Use `--removals --apply` only after approval. Shared file IDs still in use are skipped. Treat persistent failures as a storage-account reconciliation task. Idempotency entries and consumed sessions currently have no automatic retention purge.
- Existing anonymous links in old reports remain live until separately revoked. No tenant inventory was performed. Run the following read-only count on the appropriate approved database, then inventory sharing permissions through Microsoft 365 without copying URLs into logs.

```sql
SELECT COUNT(*) FILTER (WHERE image_url IS NOT NULL) AS historical_links,
       COUNT(*) FILTER (WHERE image_url IS NOT NULL AND onedrive_file_id IS NULL) AS missing_file_ids,
       COUNT(*) FILTER (WHERE onedrive_file_id IS NOT NULL AND onedrive_account_email IS NULL) AS missing_accounts
FROM public.receipts;
```

Resolve missing file IDs and ownership with the document owner before changing any sharing permissions. New workbooks deliberately omit unverified URL-only links. Reissue affected reports using authenticated hyperlinks, test authorized and denied access, coordinate replacements with recipients, and obtain explicit approval before revoking old Anyone permissions. Revoking a link breaks old copies that still contain it. Existing records, stored links, default roles and the prior unassigned-record visibility policy are preserved.

### Rollback and remaining limits

For a direct transport issue, switch to proxy mode first and retest with a fresh session. For wider rollback, pause submissions and maintenance, let in-flight writes finish, preserve database and storage snapshots, and restore the prior approved code and compatible shell together. Bump the service worker cache version to displace stale clients. Keep additive tables, indexes and columns. Never truncate, restore over new financial entries or delete files as a routine rollback. Reconcile pending removals and new report links. The previous version can recreate anonymous links, restore default group grants and omit links for new rows without image_url. Keep writes restricted until these regressions are addressed.

Admin directories and configuration choices still load as collections when needed. A large filtered export occupies a snapshot and connection during generation. ExcelJS also retains hyperlink relationships. No durable background job runner or new paid service was added. Validate maximum report size and duration in staging and plan a separate worker if the function budget is exceeded. The legacy 3 MiB Base64 path remains for older clients. In-memory rate limits and refresh coalescing are per process. Supabase capacity, actual Microsoft throttling, CORS, deployment routing and sustained Android behavior still need environment-specific validation.

## File-by-file changes

| File | Change |
| --- | --- |
| `app-server.js` | Scoped authorization, uploads, private downloads, transactional mutations, cursors, totals, batched proofs, streaming Excel, security headers and asynchronous password hashing |
| `drive.js` | Encrypted upload sessions, trusted destinations, range recovery, file checks, throttling, cleanup and redirects |
| `monitor.js` | Request-local metrics and per-request token lookup reuse |
| `db.js` | Verified TLS, pool timeouts, SQLite migration, atomic writes, snapshots and statement timing |
| `supabase-schema.sql` | Fresh installation schema with revision, session, submission and removal tables, RLS and lookup indexes |
| `migrations/001-transfer.sql` | Additive migration with concurrent indexes for existing PostgreSQL installations |
| `public/app.js` | Keyed row updates, paging, search, cancellation, deduplication, private previews, logout reset and workbook links |
| `public/transfer.js` | Direct and fallback transfer state, progress, recovery and retries |
| `public/index.html` | Versioned assets, search, load-more buttons and storage help |
| `public/styles.css` | Paging controls and thumbnail placeholders |
| `public/service-worker.js` | Shell-only cache-first behavior and safe activation |
| `vercel.json` | Temporary pause on automatic deployments from `main`, root rewrite, versioned caching, privacy headers, CSP and CA bundle. The existing `server.js` export remains unchanged. |
| `package.json` | Local benchmark, staging, maintenance and database setup commands. No new application packages. |
| `.env.example` | Origin, upload mode, pool and trust configuration |
| `scripts/init-postgres.js` | Explicit PostgreSQL initialization |
| `scripts/sweep.js` | Separate abandoned upload and queued removal review modes |
| `scripts/check-cors.js` | Redacted staging preflight probe |
| `scripts/benchmark.js` | Repeatable synthetic route body and query measurement |
| `scripts/stage.js` | Guarded loopback staging with PostgreSQL, synthetic users and simulated file service |
| `scripts/browser-check.js` | Optional headless Chrome integration checks |
| `load/receipts.js` | Parameterized 50, 100, 200 and 300 user k6 suite |
| `load/RESULTS.txt` | Sanitized final k6 summaries and audit counts |
| `test/app.test.js` | Authorization, link, export, paging, transactional, cleanup and logging regressions |
| `test/transfer.test.js` | Direct transport, recovery, MIME, URL, scope and throttle tests |
| `README.md` | Updated setup and sharing behavior |
| `OPTIMIZATION.md` | Performance evidence, security review, configuration, rollout and rollback |
