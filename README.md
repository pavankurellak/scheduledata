# Rotary works job tracker

Job card, staff, attendance and overtime tracker for a pump overhaul and rotary maintenance contractor at HPCL Visakh Refinery.

- Job cards with crew, job engineer, timestamped status history and work log
- Staff in four skill categories, with Excel/CSV import
- Daily attendance and monthly sheet; overtime = time outside 8:00 AM – 4:30 PM
- Filters on every page, Excel and PDF downloads

## Running it

Open `index.html` in a browser, or turn on GitHub Pages (Settings → Pages → Deploy from a branch → `main` → `/ (root)`).

## Storing data in Google Sheets

All records can be kept in a Google Sheet so every phone and computer shares the same data.

1. Open the data sheet, then **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and save.
3. **Deploy → New deployment → Web app**. Execute as: **Me**. Who has access: **Anyone**. Deploy and authorize.
4. Copy the web app URL (ends in `/exec`).
5. In the app, open **Settings**, paste it into **Google Sheet link**, and save.
6. If a device already holds records, press **Upload this device's data to the sheet** once.

To connect every device automatically, put the URL in `SHEET_URL_DEFAULT` near the top of the script in `index.html`.

Anyone with the web app URL can read and change the data, so share it only with your team.

## Releases

The version shows next to the title. For every release, raise `APP_VERSION` near the top of the script in `index.html` and set the same number in `version.json`. Open copies of the app check `version.json` every two minutes and show a "New version available" notice with a Reload button.
