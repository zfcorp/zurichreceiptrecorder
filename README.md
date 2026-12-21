# Zurich Finance Corporation Receipt Recorder

A phone-friendly receipt register with individual staff sign-in, permission-managed user groups, administrator-managed accounts, configurable receipt fields, and filtered Excel exports.

See [transfer optimization and release notes](OPTIMIZATION.md) for the existing-database upgrade, verification results, staged rollout and rollback.

## Requirements

- Node.js 22
- A Supabase project for shared, cloud-hosted storage, or a writable disk for local SQLite
- HTTPS in production so the accounting session cookie is protected

## Run locally

1. Install dependencies with `npm install`.
2. Copy `.env.example` to `.env`.
3. Set `ACCOUNTING_PASSWORD` to the initial **System Admin** password and replace `SESSION_SECRET` with a unique secret of at least 32 characters. The initial admin username defaults to `admin`; set `ADMIN_USERNAME` to change it before first launch.
4. For shared cloud storage, create a Supabase project and put its **PostgreSQL connection string** in `SUPABASE_DB_URL` or `DATABASE_URL` in `.env`. Find connection details in **Supabase Dashboard → Project Settings → Database → Connect**. Use the session pooler for servers where direct database connections are unavailable. The database credential is server-only; never put it in frontend code or commit it.
5. If this is an existing local installation, stop the app and run `npm run migrate:supabase` **before starting the app with the Supabase connection configured**. The migration preserves users, password hashes, groups, receipts, and custom fields. It only imports into an empty Supabase database and rolls back if an error occurs. Keep a backup of `data/receipts.sqlite` until the migrated app has been verified.
6. For a new PostgreSQL database, run `npm run init:postgres` once after any initial SQLite import. For an existing installation follow the [additive migration instructions](OPTIMIZATION.md).
7. Start the app with `npm start` and open `http://localhost:3000`.

When `SUPABASE_DB_URL` or `DATABASE_URL` is set to a PostgreSQL URI, the server uses the previously initialized PostgreSQL schema. Otherwise, it uses local SQLite at `data/receipts.sqlite`. A PostgreSQL URI in `SUPABASE_URL` is also supported. To make the app accessible to staff outside your computer, deploy this Node.js server to a hosting service and configure the database URI, `ACCOUNTING_PASSWORD`, `ADMIN_USERNAME`, `SESSION_SECRET`, `NODE_ENV=production`, and `PORT` as private environment variables in the host. Set a custom start command of `npm start`; hosting and the database are separate services. Share the deployed **HTTPS** address with staff. Do not deploy as a static-only site.

## Deploy to Vercel

This project deploys to Vercel as an Express application using the root `server.js` entrypoint. Vercel routes all API paths, including nested paths such as `/api/auth/login` and `/api/admin/users`, through the Express app. Vercel rewrites `/` to static `index.html` and bundles the database CA for the API. No build command is required. Vercel serves files in `public/` from its CDN.

Add these environment variables in **Project Settings → Environment Variables**:

- `SUPABASE_DB_URL`: the PostgreSQL connection string from Supabase **Project Settings → Database → Connect**. Use the Supavisor transaction pooler for serverless deployments, and keep the URI private.
- `ACCOUNTING_PASSWORD`: a strong bootstrap password. It is used only if the initial admin account does not already exist in the database.
- `ADMIN_USERNAME`: `admin`, unless using a different bootstrap username.
- `SESSION_SECRET`: a unique random string of at least 32 characters.

Set `APP_URL` to the exact HTTPS origin and configure `ONEDRIVE_UPLOAD_MODE` per environment. Apply the migration before serving traffic. For Preview deployments, use a separate Supabase project/database so preview testing cannot modify production receipts. Vercel provides HTTPS; the app automatically marks authentication cookies as secure and uses one database connection per function instance. SQLite is intentionally rejected on Vercel because its filesystem is not persistent. After deployment, check `/api/health`, sign in, and verify receipt entry and Excel export.

On Render, use the public HTTPS address for `APP_URL` and the Microsoft callback. Render forwards HTTPS requests to Node over HTTP. The app checks the original HTTPS request against Render's built-in `RENDER_EXTERNAL_HOSTNAME` and the request host. Leave the Render-provided variables unchanged.

If an upload reports “Cross-origin submission rejected,” open the site at the HTTPS address configured in `APP_URL` and sign in there. On a Vercel preview or alternate domain, the app accepts writes when the browser sends `Sec-Fetch-Site: same-origin` and the HTTPS origin matches the requested host and port. Keep `APP_URL` set to the canonical address for Microsoft sign-in, Excel links and browsers without this header.

`ACCOUNTING_PASSWORD` is only used to create the initial administrator if that username is not already in the database. Changing the Vercel variable does not change an existing account's password; update it while signed in as an administrator.

The manifest pins Vercel to Node.js 22 and explicitly approves the pinned `better-sqlite3` native install script required by the local SQLite backend.

The server connects to PostgreSQL using `pg` and validates TLS against Supabase's public root CA (`certs/supabase-root-ca-2021.crt`); certificate verification stays enabled. The Supabase database password never reaches the browser. Row Level Security is enabled on the app tables. Keep the database connection string private and only use it as a server environment variable.

Run the API and Excel-export regression tests with `npm test`.

On a phone, open the deployed HTTPS address in the browser and use its **Add to Home Screen** / **Install app** action. The app shell can load offline, but saving receipts and exporting require a connection to the server.

## Proof of Client Visitation module

The second standalone module uploads client visitation proof images to a dedicated OneDrive account, separate from the account used for receipt attachments. Staff select 1–10 images; the app records the submission date automatically. New images are saved under `Client Proof of Visitation/<staff member>`; organization assignments determine which proofs users can view in the app. Existing SharePoint proof records remain in their current location and continue using their original connected Microsoft accounts.

In **Recent proof uploads**, filter by Area, Branch, and date range, then preview matching proof uploads in the list. Open a thumbnail to request the original with a fresh access check.

1. Use the same Entra app registration as the receipt OneDrive integration, with Microsoft Graph **Delegated** permissions **User.Read** and **Files.ReadWrite**. The app requests **offline_access**. Do not request `Files.ReadWrite.All`.
2. Set `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET` on the server. The existing `/api/onedrive/callback` redirect URI is reused; no additional redirect URI is required.
3. In the admin **Client visitation** module, connect a dedicated corporate OneDrive account that is different from the receipt attachment account. The app creates the proof folder on first upload.
4. Staff with **Create client visitation proofs** permission can upload without linking their own Microsoft accounts. The app stores the uploader and submission date; organization assignments continue to scope which proofs users can view.

## Default user groups

- **System Admin:** manage users and groups, configure fields and particulars choices, and access all receipt actions.
- **Field Officer:** create receipts and view receipts entered by that user.
- **Accounting:** view all receipts and download Excel reports.

In **User accounts**, administrators can create, edit, disable, enable, or permanently delete accounts. Deleting an account preserves receipts already entered and retains the staff member's name in the record. In **User groups**, administrators can create groups and customize permissions for receipt creation, viewing, editing, deletion, Excel export, account management, group management, and custom fields. Keep at least one active user with both user- and group-management permissions. The application prevents changes that would remove the last system administrator.

## Organization structure and record visibility

Administrators with **Manage user accounts** permission can open **Organization structure** to create Areas under Head Office and Branches under an Area. Assign each user to one or more units and choose a primary unit. To let someone file entries for a specific branch, check that branch directly, even if its parent area is already checked.

For each new receipt or visitation proof, choose **Assigned area or branch** before uploading. The primary unit is selected by default and the form returns to it after saving. A single assignment is selected automatically. All images in a proof share one assignment. Use **Refresh** to load assignment changes. Users with no assignment cannot submit new entries. Changing a selection or editing a receipt leaves the admin's default and existing records' units unchanged.

Organization scope is an additional limit on the existing user-group permissions. A user assigned to Head Office can access units across the organization; an Area assignment includes its descendant branches, and a Branch assignment includes that branch. Multiple assignments combine these scopes. A group must still grant the relevant permission (for example, **View all receipts** or **View all client visitation proofs**) for the user to view other people's records within their organization scope. Users with own-record permissions continue to see their own records subject to organization scope. Records created before organization scoping are not assigned retroactively and continue to follow their prior ownership/group behavior.

Administrators can create multiple accounts from **Create users in bulk** by downloading the Excel template and uploading the completed `.xlsx` workbook. The `Users` sheet must include `Username`, `Full Name`, `User Group`, and `Temporary Password` columns; user groups must match an existing group. Uploads are limited to 2 MB and 200 user rows. Valid rows are created while invalid or duplicate rows are skipped and reported individually. Imported users and users whose password an administrator resets must set a different password (10–200 characters) at next sign-in before accessing the workspace. A password reset signs out every existing session for that account. Existing accounts are not forced to change their passwords unless an administrator resets their password.

In **Custom fields**, administrators can add text, number, date, or dropdown fields and mark them required. They appear on the receipt form and as additional Excel columns. Archiving a field keeps its existing receipt values for history and export. The **Particulars** setting lets administrators add or hide receipt categories; the initial choices are Repairs, Meals, Registration, and Others. Choosing Others prompts for a free-text description.

Receipt attachments are required when creating a receipt. Users with permission to edit a receipt can replace its attached OneDrive file while editing; leaving the file picker empty keeps an existing attachment. Receipts without an attachment require one when edited. The app removes the replaced file from OneDrive after the receipt is updated.

Excel filters include a date range, amount bounds, user group, entering user, particulars category, and any active custom fields. Select a user group to limit the **Entered by** list to active users in that group. Use **Preview matching receipts** to check the filtered set before downloading. The server applies the selected filters to the workbook and enforces the signed-in user's data permissions.

## Access

The bootstrap admin account is created only on the first startup when its username does not yet exist. Changing `ACCOUNTING_PASSWORD` later does not reset an existing account; sign in as an administrator and edit the account to change its password. Sign-in sessions expire after eight hours. Set `NODE_ENV=production` when deployed over HTTPS so session cookies are marked secure. Protect the deployment with HTTPS and keep all passwords and the session secret private.


## OneDrive receipt attachments

The app saves required receipt attachments to a central Zurich Finance Corporation work/school OneDrive account. Supported formats are JPG, PNG, WebP, GIF, PDF, DOC, DOCX, XLS, XLSX, PPT, PPTX, TXT, and CSV; files are limited to 15 MB. Files are uploaded to `Receipt Uploads/<user full name>`; Supabase stores receipt text, attachment name/type, the OneDrive file ID, and the account that owns it. Excel exports include a clickable **Receipt Attachment** link. Previously connected accounts are retained so existing attachments continue to be accessed and deleted from their original OneDrive after switching accounts.

1. In Microsoft Entra, register an app that supports **organizational directory accounts**. Your ZFC Microsoft 365 administrator may need to approve the app and its permissions.
2. Add a **Web** redirect URI: `http://localhost:3000/api/onedrive/callback`. For production, register `https://YOUR_APP_HOST/api/onedrive/callback` and set `APP_URL=https://YOUR_APP_HOST`.
3. Add Microsoft Graph **Delegated** permissions `User.Read` and `Files.ReadWrite`. The app requests `offline_access`.
4. Set `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET` as server environment variables only.
5. Sign in as System Admin, open **Manage your workspace → OneDrive**, and click **Connect OneDrive** using the corporate account that should own the receipt attachments. To change the active account later, click **Switch OneDrive account** and choose the replacement account in Microsoft's account picker. New attachments are stored in the selected account; existing attachments remain associated with and are managed through the account that originally stored them.
6. The browser sends the original in 2.5 MiB chunks directly to a temporary OneDrive upload session. The server checks the uploaded item before saving its ID. Existing files and staff folders stay in place.
7. Newly generated workbooks link to the signed-in app, which checks the current role and organization before issuing a temporary download. No new anonymous links are created. Previously shared links need a separate Microsoft 365 review.

Use the [operations guide](OPTIMIZATION.md) to test CORS, review expired uploads, and verify the deployment.
