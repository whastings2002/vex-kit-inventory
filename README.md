# VEX Kit Inventory

Inventory tracker for the VEX IQ kits (Kits 5–10). The page reads and writes a Google Sheet through a small Google Apps Script web app (`Code.gs`).

- `index.html` – the site GitHub Pages serves. Set `API` near the bottom to the Apps Script `/exec` address.
- `Code.gs` – paste into the sheet's Apps Script project (Extensions → Apps Script), along with an HTML file named `Index` containing `Index.html.appsscript`, then Deploy → Web app (Execute as: Me, Who has access: Anyone).
