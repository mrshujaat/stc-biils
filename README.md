# STC Bills Processor

Drag & drop STC PDF bills → auto-sorted Excel file with one sheet per site.

## Setup (one time only)

1. Open this folder in terminal
2. Run: npm install
3. Run: npm run dev
4. Open http://localhost:5173 in your browser

## Every time after that

Just run: npm run dev

## API Key

The app needs an Anthropic API key to read the PDFs with AI.
Get one free at: https://console.anthropic.com

Paste it into the key field in the app — it saves automatically in your browser.

## Sites recognized

- ARA → Abetong / Al Rashid lines
- DEYAR → Diyar lines
- AIIC → AIIC Camp lines
- CALO → Calo lines
- ARAN → Aran Camp
- NSH → NSH Camp
- QABANI → Qabbani Camp
- STAFF SIM → Mobile / SIM cards
- OTHER → anything unrecognized
