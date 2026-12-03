# Tally ERP Static Dashboard (GitHub Pages Ready)

A lightweight, 100% client-side 4-page web portal built with vanilla HTML, CSS, JavaScript, and SheetJS (`xlsx`) for viewing daily Tally ERP Excel/CSV exports.

## Pages Included
1. `index.html` — Main hub & quick export guide
2. `payable.html` — **Outstanding Payable** (Sundry Creditors summary)
3. `receivable.html` — **Outstanding Receivable** (Sundry Debtors summary)
4. `stock.html` — **Stock in Hand** (Closing inventory quantities, rates, and valuation)
5. `receivable-bills.html` — **Outstanding Receivable by Bill** (Invoice-wise aging & overdue days)

## Deploy to GitHub Pages
1. Create a new repository on GitHub (e.g., `tally-dashboard`).
2. Upload all files in this folder (`index.html`, `payable.html`, `receivable.html`, `stock.html`, `receivable-bills.html`, `README.md`, and the `assets/` folder) preserving the folder structure.
3. Go to **Repository Settings → Pages**.
4. Under **Build and deployment**, set **Source** to `Deploy from a branch`, choose `main` and `/ (root)`, then click **Save**.
5. Your dashboard will be live at `https://<your-username>.github.io/<repo-name>/`.
