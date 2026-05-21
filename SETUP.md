# Wood Trading POS — Setup Guide

A complete step-by-step walkthrough to get the Wood Trading POS running on your own Google account. Total time: **~10 minutes**.

---

## Prerequisites

- A Google account (Gmail / Workspace)
- Both files from this repo:
  - `Code.gs`
  - `index.html`
- A web browser

That's it. No CLI, no Node, no hosting fees — Google runs everything for free.

---

## Step 1 — Create a new Google Sheet

1. Open [sheets.google.com](https://sheets.google.com).
2. Click the blank **+** card to create a new spreadsheet.
3. Rename it to something memorable, e.g. **`Wood Trading POS — DB`**. This sheet will become the database; the script auto-creates all 14 tabs inside it.

> Keep this tab open — you'll come back to it.

---

## Step 2 — Open the bound Apps Script project

1. In the new sheet, go to **Extensions → Apps Script**.
2. A new Apps Script editor opens in a separate tab. It starts with a single empty file called `Code.gs`.
3. Rename the project (top-left, where it says "Untitled project") to **`Wood Trading POS`**.

> The script is **bound** to this specific sheet — that's how `SpreadsheetApp.getActiveSpreadsheet()` knows which spreadsheet to write to.

---

## Step 3 — Paste `Code.gs`

1. In the Apps Script editor, click the existing `Code.gs` file in the left sidebar.
2. Select all the placeholder code (Ctrl/Cmd + A) and delete it.
3. Open `Code.gs` from this repo, copy **the entire file**, and paste it into the editor.
4. Press **Ctrl/Cmd + S** to save.

---

## Step 4 — Add the `index.html` file

1. In the Apps Script editor sidebar, click the **+** next to "Files" and choose **HTML**.
2. Name the new file exactly **`index`** (no `.html` extension — Apps Script adds it automatically).
3. Delete the placeholder content.
4. Open `index.html` from this repo, copy **the entire file**, and paste it into the editor.
5. Press **Ctrl/Cmd + S** to save.

You should now see two files in the sidebar:

```
Files
 ├─ Code.gs
 └─ index.html
```

---

## Step 5 — Run `setupDemoData()` to seed the database

1. At the top of the Apps Script editor, find the function dropdown (it usually says "Select function").
2. Pick **`setupDemoData`**.
3. Click **Run** (▶).

### First-run authorization

Google will prompt you to authorize the script the first time:

1. Click **Review permissions**.
2. Choose your Google account.
3. You'll see a yellow **"Google hasn't verified this app"** warning — this is normal for personal scripts you wrote yourself.
4. Click **Advanced → Go to Wood Trading POS (unsafe)**.
5. Review the scopes (Spreadsheet, Drive, Mail) → click **Allow**.

After authorization, `setupDemoData` runs and creates:

- 14 sheet tabs with headers (Users, Categories, Sub_Categories, Suppliers, Customers, Wood_Stocks, Purchases, Sales, Sale_Items, Payments, Expenses, Import_Logs, Settings, Activity_Logs)
- 4 demo users (one per role)
- 4 categories, 8 cars/shipments, 5 suppliers, 6 customers
- ~40 wood stocks, ~12 purchases
- **30+ sales spread across every day of April 2026** (so the dashboard chart shows a full month)
- 15 expenses, ~30 payments

Switch back to your Google Sheet tab — you should see all 14 new tabs at the bottom.

### Expected output

The execution log (`View → Logs`) should print:

```
Demo data ready. Users (pwd):
  admin@demo.com / admin123
  manager@demo.com / manager123
  cashier@demo.com / cashier123
  warehouse@demo.com / warehouse123
```

---

## Step 6 — Deploy as a Web App

1. In the Apps Script editor, click **Deploy → New deployment** (top right).
2. Click the gear icon next to "Select type" → choose **Web app**.
3. Fill in:
   - **Description:** `Wood POS v1`
   - **Execute as:** `Me (your-email@gmail.com)`
   - **Who has access:** `Anyone with the link` (use `Anyone` only if you want fully public; for a private business use `Anyone with the link` and share the URL only with staff)
4. Click **Deploy**.
5. Google may show another authorization prompt — accept it.
6. Copy the **Web app URL** that appears at the end. It looks like:
   ```
   https://script.google.com/macros/s/AKfycb.../exec
   ```
7. Click **Done**.

> **Important:** Bookmark this URL — it's the address your staff will use to open the POS.

---

## Step 7 — Open the app and log in

1. Open the Web app URL in a new tab.
2. You should see the **Wood Trading POS** login screen.
3. Sign in with any seeded account, e.g.:
   - **Email:** `admin@demo.com`
   - **Password:** `admin123`
4. You should land on the Dashboard with seeded April 2026 data — daily-sales line chart, KPI cards, top customers, expense breakdown, etc.

---

## Step 8 — Customize your business identity

1. In the app, go to **Settings** (admin only).
2. Edit:
   - `business_name` — e.g. `Acme Wood Co.`
   - `business_address`
   - `business_phone`
   - `business_email`
   - `currency_code` — `USD`, `SAR`, `AED`, `PKR`, etc.
   - `currency_symbol` — `$`, `﷼`, `د.إ`, `Rs`, etc.
   - `invoice_prefix` — default `INV-`
   - `thermal_footer` — message printed at the bottom of receipts
   - `low_stock_threshold` — alerts trigger below this qty
3. Click **Save**.

The browser title, login screen title, and printed invoices all update immediately.

---

## Step 9 — Add real users

1. Go to **Users** (admin only).
2. Click **New User**.
3. Fill in name, email, phone, role, password. Roles available:
   - `admin` — full access
   - `manager` — everything except user management
   - `cashier` — POS, customers, sales, payments
   - `warehouse_staff` — wood inventory + cars only
4. Click **Save**.

Each user signs in at the same Web app URL with their own email + password.

### Forgot password flow

If a user forgets their password:

1. On the login screen, click **Forgot password?**
2. Enter their email → click **Send code**.
3. A 6-digit OTP arrives via Gmail (sent from your account).
4. Enter OTP + new password → done.

> OTPs expire after 10 minutes. The email comes from the Google account you deployed the script with.

---

## Step 10 — Replace demo data with your own (optional)

The demo data is seeded only when sheets are empty. To start clean:

### Option A — Wipe just the transactional data
Open the bound Google Sheet, select the rows below the header in **Sales**, **Sale_Items**, **Purchases**, **Payments**, **Expenses**, **Wood_Stocks**, **Activity_Logs**, and delete them. Keep the header row.

### Option B — Start from scratch
1. Delete the entire spreadsheet.
2. Repeat Steps 1–6 with a new sheet.

### Option C — Keep demo data, add real data on top
Just start using the app — new records sit alongside the demo ones. You can delete demo rows later from the sheets directly.

---

## Updating the app

When you make changes to `Code.gs` or `index.html`:

1. Edit the files in the Apps Script editor.
2. Save (Ctrl/Cmd + S).
3. **Deploy → Manage deployments → ✏️ pencil icon → Version: New version → Deploy**.

The same Web app URL keeps working — users don't need to update anything.

> If you skip the "New version" step, the deployed URL keeps serving the old code. Always pick "New version" after edits.

---

## Troubleshooting

### Login says "No account with that email"
Run `setupDemoData()` again. It's idempotent — won't duplicate.

### "Authorization required" errors after deploy
Open the Apps Script editor → Run any function once → re-authorize when prompted.

### Forgot-password email doesn't arrive
- Check spam folder.
- Mail quota: Gmail free accounts have a 100 emails/day limit; Workspace has 1500/day. Apps Script forgot-password emails count against this.
- Make sure you authorized the **MailApp** scope (re-run any function to re-prompt).

### Images don't show in inventory
- Each uploaded image is shared as "Anyone with link" inside a Drive folder named **`Wood POS Images`**.
- If your Workspace admin blocks anonymous Drive sharing, images won't render. Workaround: upload to a public folder manually and paste the file ID into the Wood_Stocks sheet's `image_drive_id` column.

### "Server busy. Please retry."
The script uses `LockService` to prevent race conditions on writes. If two writes collide within 15 seconds, the second one returns this. Just retry.

### Dashboard chart is empty
Confirm `setupDemoData` ran successfully — check the **Sales** sheet has rows for April 2026. If not, re-run it.

### Web app shows a Google login screen instead of the POS
Your "Who has access" is set to a restricted option. Redeploy with **Anyone with the link**.

### POS button "Complete Sale" does nothing
Open browser DevTools (F12) → Console tab. Look for errors. Most commonly: an item in the cart references a wood_stock that has been deleted — clear the cart and re-add.

---

## Architecture quick reference

| Layer            | Tech                                                     |
|------------------|----------------------------------------------------------|
| Database         | Google Sheets (14 tabs, header-row schema)               |
| Server           | Google Apps Script (`Code.gs`)                           |
| Frontend         | Single-file SPA (`index.html`) — Bootstrap 5, Chart.js, DataTables, jQuery |
| Auth             | Email + SHA-256 password + CacheService token (4h TTL)   |
| Forgot password  | 6-digit OTP via `MailApp.sendEmail` (10-min TTL)         |
| Image storage    | Google Drive folder `Wood POS Images` (public-link)      |
| Caching          | Frontend SWR (stale-while-revalidate) via localStorage   |
| Concurrency      | `LockService.tryLock(15s)` on every write                |
| Roles            | `admin`, `manager`, `cashier`, `warehouse_staff` — gated server-side on every function |

---

## File checklist

After setup you should have:

- ✅ A Google Sheet with 14 tabs of data
- ✅ An Apps Script project with 2 files: `Code.gs` + `index.html`
- ✅ A deployed Web App URL
- ✅ Drive folder `Wood POS Images` (created on first image upload)
- ✅ Four working logins (one per role)

You're done. Bookmark the Web App URL and share it with your staff.

---

## Security notes

- Passwords are stored as **SHA-256 hashes with a salt** in the Users sheet — never in plain text.
- All server functions verify the session token via `CacheService` before doing anything.
- Role-based access is enforced on **every write** (`requireRole_`), not just in the UI.
- Sheets are private by default to your Google account; only the deployed Web App URL is accessible to users with the link.
- For extra security, set "Who has access" to **Anyone within [your Workspace domain]** if you're on a Google Workspace plan.

---

© [Safi](https://abdulkadersafi.com)
