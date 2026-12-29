# Voop Sheets

A spreadsheet app for iPhone, with an AI assistant powered by your own OpenRouter key.

**Open it:** https://varun-emm.github.io/xl/ in Safari, then Share > Add to Home Screen.

Files and the key stay on the phone. When you ask the AI something, the parts of the sheet it reads go to OpenRouter.

## Changing it
The app is the five files in the root. The code they are built from is in `source/`: run `npm install`, edit `src/`, then `node build.mjs`. Copy `dist/index.html`, `dist/sw.js` and `dist/manifest.webmanifest` to the root.

## Licence
GPL-3.0, because the calculation engine (HyperFormula 3.5.0) is GPL-3.0. Also uses SheetJS (Apache-2.0) and fflate (MIT).
