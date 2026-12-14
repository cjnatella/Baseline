# Baseline

A home-screen web app that brings sobriety, training, money and a two-minute evening journal onto one screen. It reads The Season's sheet and the Final Budget sheet through a small Apps Script feed, and writes only the journal, to the Baseline sheet.

- `index.html`: the whole app (Today, Training, Shopping list, Money, Journal, Settings).
- `sw.js`, `manifest.webmanifest`, icons: Home Screen install and offline use. Bump `CACHE` in `sw.js` with each change.
- `apps-script/Code.gs`: the feed. It lives in the Baseline sheet under Extensions > Apps Script. The token is made by `setup()` and kept in Script Properties, never in this repository.
