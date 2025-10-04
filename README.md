# Swarnim Shrusti — Festival Finance Dashboard

Static client-side dashboard to analyze society festival finances from an Excel workbook.

## Files
- `index.html` — main single-page app
- `style.css` — styling (forest green + beige theme)
- `script.js` — logic, parsing and charts

## How to use
1. Download the three files and put them in a new GitHub repository named e.g. `swarnim-shrusti-expense-tracker`.
2. Commit & push to `main` branch.
3. In the GitHub repo go to **Settings → Pages** and enable Pages from branch `main` and folder `/ (root)`.
4. After a minute your site will be available at `https://<username>.github.io/<repo>/`.

## Local testing
Open `index.html` in a modern browser. (Chrome/Edge/Firefox). For full functionality, allow file access via the file picker.

## Notes
- The app runs entirely in the browser (no server). Your file never leaves your computer.
- Make sure your Excel file has `IN` and `OUT` sheets or select the correct sheet names after upload.
- If column names differ, use the selectors to map `Amount` and `Description` columns.

## Customization
- Change the logo in `index.html` (SVG) or replace with your PNG.
- Colors are defined in `style.css` root variables.

## Troubleshooting
If charts look empty, check that the selected sheet contains numeric values in the chosen `Amount` column. Dates are parsed heuristically; prefer ISO dates (YYYY-MM-DD) for monthly trends.
