# 10-K to Excel (BMIS 235 Final)

Type a ticker and get a company's last 3 or 5 years of 10-K numbers (income statement, balance sheet, cash flow, ratios) as an Excel file. Data comes from SEC EDGAR.

## Files
- `index.html`: the home page (problem statement, tool, how it works, Did it work?, footer)
- `app.js`: pulls the data, builds the preview and the Excel file
- `functions/api/sec.js`: Cloudflare Pages Function that fetches from SEC for the page

## Deploy
1. Put these files at the root of the GitHub repo, keeping the `functions/api/` folder as-is.
2. In `functions/api/sec.js`, replace `your.email@school.edu` with your real email (SEC requires a contact).
3. Cloudflare must deploy this as a **Pages** project (connected to the repo, no build command, output folder `/`). The `functions` folder only runs on Pages.
4. Open the live link, try AAPL, and download the file.

## Before submitting
- Write the three problem lines and the "Did it work?" section yourself (the yellow boxes).
- Add `slides.html` for the final and uncomment the Presentation link in the nav.
