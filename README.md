# 10-K to Excel (BMIS 235 Final)

Type a ticker and get a company's last 3 or 5 years of 10-K numbers (income statement, balance sheet, cash flow, ratios) as an Excel file. Data comes from SEC EDGAR.

## Files
- `public/index.html`: the home page
- `public/app.js`: pulls the data, builds the preview and the Excel file
- `functions/api/sec.js`: fetches from SEC for the page (SEC needs a contact email in it)
- `worker.js` + `wrangler.jsonc`: let Cloudflare deploy this as a Worker

## Deploy on Cloudflare
- As a Worker (default): build command blank, deploy command `npx wrangler deploy`.
- As a Pages project: build command blank, output directory `public`.
