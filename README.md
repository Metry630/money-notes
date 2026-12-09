# Money Notes

A phone app for what a month in Singapore really costs: rent and other monthly items counted in
full, prepaid things (a dance term, a gym plan) spread over the days they cover, and cash and bank
counts that show what went unlogged.

Your data lives in a Google Sheet you own, one row per entry. The app is a plain web page on
GitHub Pages, and the sheet's Apps Script is the only thing that can read or write it. Nothing here
needs a Claude subscription.

## Setup

1. Open the Money Notes sheet in a browser on your laptop.
2. Extensions > Apps Script. Replace everything with `apps-script/Code.gs`, save, pick `setup` in
   the toolbar and Run. Allow access when Google asks.
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy, and copy the
   Web app URL into the Setup tab, cell B3.
4. B4 now holds your phone link. Open it in Safari on your phone, then Share > Add to Home Screen.
5. Open the home-screen app. If it asks, paste the B4 link once more (the home-screen app keeps its
   own storage).

Anyone with the B4 link can read your money data, so keep it to yourself. If it leaks, run
`rotateToken` in Apps Script and open the new B4 link.

## Updating the script

Paste the new `Code.gs`, save, run `setup`, then Deploy > Manage deployments > edit > Version:
New version > Deploy. The URL stays the same.

## Development

- `npm test` runs `Code.gs` against a fake Google Sheets, including how Sheets turns text like
  `2026-11` into dates.
- `node tools/dev/e2e.mjs` runs the page in headless Chrome against that fake sheet.
- `node tools/check-public.mjs` before every push: no data files, tokens or web app URLs.
