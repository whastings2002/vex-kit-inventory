# VEX Kit Inventory

Inventory tracker for the VEX IQ classroom kits (Kits 1–10). The page reads and writes a Google Sheet through a small Google Apps Script API (`Code.gs`).

- `index.html` – the site GitHub Pages serves. `API` near the bottom is the Apps Script `/exec` address.
- `Code.gs` – paste into the sheet's Apps Script project (Extensions → Apps Script), then Deploy → Manage deployments → Edit → New version. Access: Anyone.
- Saving needs a PIN, stored in the Apps Script project under Project Settings → Script Properties as `SAVE_PIN`. Viewing is open to anyone.
