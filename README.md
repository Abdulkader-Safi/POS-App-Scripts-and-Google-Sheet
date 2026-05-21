# Wood Trading POS

A complete point-of-sale and inventory system for wood / timber trading businesses — built as a single Google Apps Script project. Google Sheets is the database, Apps Script is the server, and a single-file HTML SPA is the frontend. No hosting, no servers, no monthly bill.

> **One spreadsheet. Two source files. A full ERP for a wood yard.**

---

## What it does

Track timber shipments car-by-car, manage wood stock by serial number with full board-foot / CFT math, run a fast POS for walk-in customers, record purchases, payments and expenses, and report on profit, customer balances, stock aging, and per-car P&L — all from one browser tab.

### Built for

- Timber importers and wood yards
- Lumber retailers
- Sawmills selling planks / boards
- Any business with serialized, dimensioned inventory and per-shipment cost tracking

---

## Features

- **Dashboard** with daily sales chart, KPI cards, low-stock alerts, top customers, expense breakdown
- **POS** with cart, partial payments, multi-method tender (cash / card / bank / UPI), discount, walk-in or registered customer, thermal-style receipt
- **Wood Stocks** — serialized inventory with width × length × thickness → CFT, buy / sell price, and live qty
- **Cars (Shipments)** — group purchases by inbound shipment for landed-cost tracking
- **Categories & Sub-Categories** — Teak, Pine, Oak, Mahogany, etc.
- **Customers & Suppliers** with running balances and last-purchase tracking
- **Sales, Purchases, Payments, Expenses** ledgers with CSV / PDF / Print export
- **Reports** — Profit & Loss, Sales Summary, Stock Aging, Customer Report, per-Car P&L
- **Users & Roles** — `admin`, `manager`, `cashier`, `warehouse_staff` (gated server-side on every write)
- **Auth** — SHA-256 + salt, session tokens via `CacheService` (4h TTL), forgot-password OTP via Gmail (10-min TTL)
- **Activity Log** for every write operation
- **Settings** — business name, address, phone, currency, invoice prefix, thermal footer, low-stock threshold
- **Image uploads** for stock items, stored in a private Google Drive folder
- **Concurrency-safe** writes via `LockService.tryLock(15s)`
- **SWR caching** in the frontend (`localStorage`) for snappy navigation

---

## Tech stack

| Layer            | Tech                                                                       |
|------------------|----------------------------------------------------------------------------|
| Database         | Google Sheets (14 tabs, header-row schema)                                 |
| Server           | Google Apps Script (`Code.gs`)                                             |
| Frontend         | Single-file SPA (`index.html`) — Bootstrap 5, Chart.js, DataTables, jQuery |
| Auth             | Email + SHA-256 + salt + `CacheService` token (4h TTL)                     |
| Forgot password  | 6-digit OTP via `MailApp.sendEmail` (10-min TTL)                           |
| Image storage    | Google Drive folder `Wood POS Images` (anyone-with-link)                   |
| Concurrency      | `LockService.tryLock(15s)` on every write                                  |
| Hosting          | Apps Script Web App (free)                                                 |

---

## Screenshots

### Dashboard
Daily sales trend, KPI cards, low-stock alerts, stock status by car, top customers, expense breakdown.

![Dashboard](imgs/01-dashboard.png)

### POS
Fast item grid, cart with running totals, partial payments, multi-method tender, walk-in or registered customer.

![POS](imgs/02-pos.png)

### Wood Stocks
Serialized inventory with width × length × thickness, CFT, buy / sell prices, live qty, and status.

![Wood Stocks](imgs/03-wood-stocks.png)

### Cars (Shipments)
Inbound shipments grouped for landed-cost and per-car P&L tracking.

![Cars / Shipments](imgs/04-cars-shipments.png)

### Categories
Top-level wood categories — Teak, Pine, Oak, Mahogany.

![Categories](imgs/05-categories.png)

### Customers
Registered customers with running balance, total spent, and last-buy date.

![Customers](imgs/06-customers.png)

### Suppliers
Suppliers with running balance and active flag.

![Suppliers](imgs/07-suppliers.png)

### Sales ledger
Every invoice with totals, paid, balance, method, and status (paid / partial / unpaid).

![Sales](imgs/08-sales.png)

### Purchases ledger
Per-car purchase invoices with totals, paid, and balance owed to supplier.

![Purchases](imgs/09-purchases.png)

### Payments ledger
Customer payments in and supplier payments out, with method and linked reference.

![Payments](imgs/10-payments.png)

### Expenses ledger
Operating expenses by category — marketing, maintenance, rent, utilities, transport, general.

![Expenses](imgs/11-expenses.png)

### Profit / Loss report
Revenue, COGS, gross profit, expenses, and net profit between any two dates.

![Profit / Loss](imgs/12-profit-loss.png)

### Stock Aging report
How long each serial has been sitting in stock — bucketed 0–30 / 31–60 / 61–90 / 90+ days.

![Stock Aging](imgs/13-stock-aging.png)

### Users
Per-user accounts with role-based access enforced server-side.

![Users](imgs/14-users.png)

---

## Getting started

The full setup is a 10-minute, click-by-click walkthrough.

> **See [SETUP.md](./SETUP.md) for the step-by-step guide.**

Short version:

1. Create a new Google Sheet.
2. **Extensions → Apps Script**, paste `Code.gs` and `index.html`.
3. Run `setupDemoData()` once to seed the 14 tabs.
4. **Deploy → New deployment → Web app** — copy the URL.
5. Sign in with one of the seeded demo accounts.

### Demo accounts

After `setupDemoData()` runs:

| Email                  | Password       | Role            |
|------------------------|----------------|-----------------|
| `admin@demo.com`       | `admin123`     | admin           |
| `manager@demo.com`     | `manager123`   | manager         |
| `cashier@demo.com`     | `cashier123`   | cashier         |
| `warehouse@demo.com`   | `warehouse123` | warehouse_staff |

The dashboard is pre-populated with 30+ sales across April 2026 so charts and reports light up immediately.

---

## Roles

Role-based access is enforced on **every server function**, not just in the UI.

| Role              | Access                                                               |
|-------------------|----------------------------------------------------------------------|
| `admin`           | Everything, including Users and Settings                             |
| `manager`         | Everything except user management                                    |
| `cashier`         | POS, customers, sales, payments                                      |
| `warehouse_staff` | Wood stocks and cars (shipments) only                                |

---

## Data model

The script auto-creates 14 sheet tabs with fixed headers:

`Users` · `Categories` · `Sub_Categories` · `Suppliers` · `Customers` · `Wood_Stocks` · `Purchases` · `Sales` · `Sale_Items` · `Payments` · `Expenses` · `Import_Logs` · `Settings` · `Activity_Logs`

Each row has a stable id, ISO timestamps, and is written with a lock to prevent race conditions.

---

## Cost

**$0/month.** Everything runs on Google's free tier:

- Google Sheets — free
- Apps Script — free (with daily quotas: 100 emails/day on personal, 1500/day on Workspace)
- Google Drive — free 15 GB shared across your account

There is no third-party hosting, no database fee, no SaaS subscription.

---

## Files in this repo

```
.
├── Code.gs       # Server — all business logic, auth, reports
├── index.html    # Frontend — single-file SPA
├── SETUP.md      # 10-minute step-by-step setup guide
├── README.md     # You are here
└── imgs/         # Screenshots used in this README
```

---

## License & author

© [Abdulkader Safi](https://abdulkadersafi.com)
