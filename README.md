# MaMaChiCa Kitchen — catering dashboard (Vercel site)

The page (`index.html`) has no storage of its own. It reads and writes the Google Sheet through the Apps Script web app's JSON API, exactly like the padel dashboard. The admin PIN is still checked on the server for every call.

| File | What it is |
|---|---|
| `index.html` + `config.js` | The site Vercel serves. `config.js` holds the Apps Script `/exec` URL. |
| `vercel.json` | Keeps the site out of search engines and stops `config.js` being cached. |
| `apps-script/` | The code that lives in the Google Sheet: `Api.gs` (new), `WebApp.gs`, `WebData.gs`, `WebEdit.gs`, `OrderForm_Submit.gs`, and `Index.html` (the page source). |
| `tools/build_web.py` | Builds `index.html` from `apps-script/Index.html`. |

## One-time setup

### 1. Google Sheet (Apps Script)
1. Open the sheet → Extensions → Apps Script.
2. Add a new script file called `Api` and paste `apps-script/Api.gs`.
3. Replace `WebApp` with the new `apps-script/WebApp.gs` (it only gains a small `?api=ping` check).
4. Deploy → Manage deployments → pencil → Version: **New version** → Deploy. Keep *Execute as: Me* and *Who has access: Anyone*.
5. Copy the web app URL (ends in `/exec`). Test it: open `<URL>?api=ping`. You should see `{"result":"ok"}`.

### 2. GitHub
1. Create a new repository (choose **Private**), e.g. `mamachica-kitchen-dashboard`.
2. Upload everything in this folder (Add file → Upload files).
3. Open `config.js` in GitHub (pencil icon), replace `PASTE_YOUR_EXEC_URL_HERE` with the `/exec` URL, and commit.

### 3. Vercel
1. vercel.com → Add New… → Project → Import the repository.
2. Framework Preset: **Other**. Leave Build Command and Output Directory empty. Click Deploy.
3. Open the address Vercel shows, enter the admin PIN. Settings → "General → Published dashboard link" can hold this address.

## Updating later
- Changed `apps-script/Index.html`: run `python3 tools/build_web.py apps-script/Index.html index.html`, commit both files. Vercel redeploys by itself.
- Changed any `.gs` file: paste it into Apps Script, then Deploy → New version (the `/exec` URL stays the same).
- The Apps Script link keeps working in parallel; both show the same sheet.

## Notes
- Use a private repository: `config.js` contains the backend address. The PIN protects the data either way (5 wrong tries lock everyone out for 15 minutes), but there is no reason to publish the address.
- Theme (light/dark and accent colour) is saved in the browser of each device.
