# Rate Box Calculator

A dynamic, mobile-friendly corrugated box rate calculator — converted from the
`ratecalculationHVP.xlsx` workbook (3 / 5 / 7 / 9-ply sheets) into a live web
app.

## What it does

- Enter box **Length / Width / Height** once and see the **Total Cost** for
  all four board types (3-ply, 5-ply, 7-ply, 9-ply) side by side on one
  screen, updating instantly.
- Every material parameter from the original spreadsheet (BF, GSM, Take-up,
  Rate/Kg per layer, Conversion Cost/Kg, Wastage %, Freight, Paper Printing)
  is editable per board type.
- A **Quantity** field gives a batch total in addition to the per-box price.
- **Download Report (CSV)** exports the full per-layer breakdown and the
  summary comparison — opens directly in Excel.
- **Print / Save PDF** for a quick hard copy.
- Inputs autosave to the device (localStorage); **Reset to Defaults**
  restores the original Excel values.
- Installable as a mobile app (PWA): open the site on your phone and use
  "Add to Home Screen" (iOS) or the **Install App** button (Android/Chrome).
  Works offline once loaded.

## Formulas

Ported directly from the workbook:

- `Deckal (Sheet Size)` = `(Width + Height + offset) / 25.4`
- `Cutting Size` = `(Length + Width + 50) / 25.4` (fixed manual value on the
  3-ply sheet, matching the original)
- `BS` = `BF × GSM / 1000` (halved for flute layers)
- `Weight (kg)` = `Take-up × GSM × Cutting × Deckal / 1550 / 1000 × 2`
- `Paper Cost` = `Weight × Rate/Kg`
- `Conversion Cost` = `Weight × Conversion Rate/Kg`
- `Wastage` = `Paper Cost × Wastage %`
- `Grand Total` = `Paper Cost + Conversion Cost + Wastage + Profit + Freight + Paper Printing`

### Corrections made vs. the original file

- A copy-fill bug had a couple of middle flute rows read the **next** row's
  Rate/Kg instead of their own. It produced identical numbers in the source
  file only because the adjoining rows happened to share the same rate —
  fixed so each row is now independent.
- The 3-ply sheet's "Profit" column referenced the wrong range and had no
  rate input, so it always evaluated to ₹0. Replaced with a working
  **Profit %** field (applied to the material subtotal), defaulted to 0 so
  existing totals don't change unless you set it.
- The 3-ply sheet had no Conversion Cost/Kg cell (blank = ₹0 in Excel). It's
  now an editable field, defaulted to 0 to match the original output.
- Freight and Paper Printing were per-row in Excel but always zero; here
  they're single per-box add-on costs per sheet.

All four sheets were numerically verified against the cached values in the
original workbook (see `git log` for the verification note) — grand totals
match to within floating-point rounding.

## Running locally

No build step — it's plain HTML/CSS/JS.

```bash
python3 -m http.server 8080
# open http://localhost:8080
```

## Deploying

A GitHub Actions workflow (`.github/workflows/pages.yml`) deploys the site to
GitHub Pages on every push to `main`. To enable it:

1. Merge this branch into `main`.
2. In the repo settings, go to **Settings → Pages** and set **Source** to
   **GitHub Actions**.
3. The workflow will publish the site; the URL appears in the Pages settings
   and in the workflow run summary.

Any static host works too (Netlify, Vercel, S3, etc.) — just upload the
files as-is.
