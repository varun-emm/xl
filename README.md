# Voop Sheets

A spreadsheet app for iPhone, with an AI assistant that uses your ChatGPT plan or your own OpenRouter key.

**Open it:** https://varun-emm.github.io/xl/ in Safari, then Share > Add to Home Screen.

Files stay on the phone. When you ask the AI something, the parts of the sheet it reads go to the AI service you picked.

## ChatGPT relay
`source/relay/worker.js` is a small Cloudflare Worker (`voop-sheets-ai`). It holds one ChatGPT sign-in, encrypted, and forwards AI requests for that account only. To run your own copy, deploy it with a SQLite Durable Object called `VAULT` (class `Vault`), an `APP_ORIGIN` variable and a random 32-byte base64url `TOKEN_KEY` secret, then change `RELAY` in `source/src/ai.js`.

## Changing it
The app is the five files in the root. The code they are built from is in `source/`: run `npm install`, edit `src/`, then `node build.mjs`. Copy `dist/index.html`, `dist/sw.js` and `dist/manifest.webmanifest` to the root.

## Licence
GPL-3.0, because the calculation engine (HyperFormula 3.5.0) is GPL-3.0. Also uses SheetJS (Apache-2.0) and fflate (MIT).
