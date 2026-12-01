# Admin setup: free, about 5 minutes, no Google Cloud, no card

Everything is kept in a normal Google Sheet that you own. A tiny script attached to the sheet lets the website
add rows and read settings. You can also open the sheet any time to see the log.

## Step 1. Create the sheet
1. Go to https://sheets.google.com and create a blank sheet named **Helio Report Admin**.

## Step 2. Add the script
1. In the sheet: **Extensions → Apps Script**.
2. Delete everything in the editor and paste the whole script below.
3. Change `CHANGE-ME-...` on the first line to your own long random text (30+ letters and numbers).
   Keep a copy of it; this is the **token**.
4. Click the disk icon to save.

```javascript
const TOKEN = 'CHANGE-ME-to-a-long-random-text';
const USAGE_COLS = ['Time (UTC)', 'Report ID', 'Type', 'Device', 'Tester', 'Source file', 'Source SHA-256', 'Readings', 'Time zone'];
const SETTINGS_COLS = ['Key', 'Value'];

function tab_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); }
  return sh;
}
function put_(sh, row) {                       // stores text exactly as given, never as a formula
  const r = sh.getLastRow() + 1;
  const range = sh.getRange(r, 1, 1, row.length);
  range.setNumberFormat('@');
  range.setValues([row.map(String)]);
}
function rows_(sh) {
  const v = sh.getDataRange().getDisplayValues();
  const head = v.shift();
  return v.map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.token !== TOKEN) return json_({ ok: false, error: 'denied' });
    if (d.action === 'append_usage') { put_(tab_('Usage', USAGE_COLS), d.row); return json_({ ok: true }); }
    if (d.action === 'get_usage') return json_({ ok: true, rows: rows_(tab_('Usage', USAGE_COLS)) });
    if (d.action === 'get_settings') return json_({ ok: true, rows: rows_(tab_('Settings', SETTINGS_COLS)) });
    if (d.action === 'set_setting') {
      const sh = tab_('Settings', SETTINGS_COLS);
      const data = sh.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === d.key) { sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(d.value)); return json_({ ok: true }); }
      }
      put_(sh, [d.key, d.value]);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
```

## Step 3. Publish the script
1. Click **Deploy → New deployment**, then the gear icon → **Web app**.
2. **Execute as:** Me. **Who has access:** Anyone.
3. Click **Deploy**, approve the permission request (Advanced → Go to project), and copy the **Web app URL**
   (it ends with `/exec`).

"Anyone" only means the address works without a Google login. Without your token the script refuses every request.

## Step 4. Give the secrets to Streamlit
On share.streamlit.io: your app → **⋮ → Settings → Secrets**, paste and fill in:

```toml
[admin]
password = "choose-a-long-password-at-least-16-characters"
webhook_url = "https://script.google.com/macros/s/XXXXXXXX/exec"
token = "the same text you put in the script"
```

Save and **Reboot app**. Open the **Admin** page and sign in.

## Using it
* **Usage log** – every report: time (UTC), Report ID, device, tester, source file and its SHA-256, readings.
  The same rows are in your Google Sheet (`Usage` tab).
* **Verify a report** – paste a Report ID (or upload the Excel file); genuine reports are found in the log.
* **Site controls** – pause the site for everyone, or show a notice on every page.
* **Pick-lists** – edit adapter, battery, connector, etc. without changing code.

## If you change the script later
Edit it, then **Deploy → Manage deployments → pencil → Version: New version → Deploy**. The URL stays the same.

## Limits to know about
* The app is invite-only through Streamlit's Share settings, so it cannot see who a visitor is.
  Tester names are typed by users (self-reported). To stop one person, remove their email in Share settings.
* The Admin page is listed in the sidebar for everyone invited, but needs the admin password.
  The page locks for 2 minutes after 5 wrong tries in one browser session, so use a long password.
* Log entries hold names and file names, not the uploaded data.
* Keep the Google Sheet private (share it only with admins). Whoever has the token can write to the log.
