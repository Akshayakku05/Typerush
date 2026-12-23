# TypeRush 2.0 (GitHub Pages + Google Sheets)

## 1. Backend
1. Create a new Google Sheet. Open Extensions > Apps Script.
2. Replace the code with `apps-script/Code.gs` and save.
3. Deploy > New deployment > Web app. Execute as: **Me**. Who has access: **Anyone**.
4. Authorise it, then copy the URL ending in `/exec` into `config.js`.

After editing Code.gs: Deploy > Manage deployments > Edit > New version.

## 2. Website
1. Create a GitHub repository and upload everything in this folder.
2. Add your logos as `img/ieee.png` and `img/ieee-cs.png`.
3. Settings > Pages > Deploy from a branch > main, / (root).

## Organising
- The Sheet is your admin panel: `Results` has every test, `Players` has every name.
- Keep the Sheet private.
- To free a name, delete its row in `Players`. To remove scores, delete rows in `Results`.
- For a competition set `MODE = "time 60"` and `ATTEMPTS = 3` in Code.gs, then redeploy.
