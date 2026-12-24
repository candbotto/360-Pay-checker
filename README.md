# 360PayChecker (C&B theme)

Salary register verification for Otto Clothing Pvt Ltd – MR and PR (piece rate), all sites in one zip.
Everything runs in the browser; no payroll file leaves the computer.

## Files
| File | What it holds |
|---|---|
| `index.html` | Page layout (masthead, upload, settings, results) |
| `css/style.css` | C&B theme – orange rules / table headers, ink text, light-green info bar, Cambria |
| `js/engine.js` | Verification engine – reads the files, recomputes paid days, OT, bonus, PCS incentive, PF, ESI, PT, deductions, net pay |
| `js/report.js` | Excel / PDF / PowerPoint report builders (C&B colours and logos) |
| `js/app.js` | Screen logic – file list, settings, flags table, drill-down |
| `js/logos.js` | OTTO and C&B logos as data URIs for the PDF / PowerPoint reports |
| `img/` | Logos used on the page |

## Run
Open `index.html` in Chrome / Edge (internet needed once for the Excel / zip / PDF libraries from the CDN),
or host the folder on GitHub Pages: Settings → Pages → Deploy from a branch → `main` / `(root)`.
