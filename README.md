# Kim Family Christmas Brunch

Potluck sign-up page. Each family picks its name, claims a dish from the menu, or adds its own.

- `index.html`: the page (hosted on Netlify). `API_URL` points at the Google Apps Script web app.
- `Code.gs`: the Apps Script backend, bound to the "Kim Christmas Brunch" Google Sheet (Menu tab; the diet column holds GF, EF, DF).

Edit the dish list in the sheet. To change families, edit `FAMILIES` in both files and redeploy the script (Deploy > Manage deployments > Edit > New version).
