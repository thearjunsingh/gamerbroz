# Gameyboiz 2027 ranker — setup (about 5 minutes)

## 1. Add the API to the sheet
1. Open the sheet, then go to **Extensions > Apps Script**.
2. Delete what's in `Code.gs` and paste in the contents of **Code.gs**. Save.
3. Click **Deploy > New deployment**. Under the gear, choose **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
4. Click **Deploy** and authorize. (Google shows an "unverified app" warning. Choose Advanced, then Go to project.)
5. Copy the **Web app URL**. It ends in `/exec`.

> Your friend owns the sheet, so they may need to do this step. Any editor can add the script, but it runs as whoever deploys it.

## 2. Connect the page
Open `index.html` and paste the URL at the top:
```js
const API_URL = 'https://script.google.com/macros/s/XXXX/exec';
```
You can also leave the file unchanged and pass the URL in the link: `index.html?api=https://script.google.com/macros/s/XXXX/exec`

## 3. Host it
Push `index.html` to a GitHub Pages repo, then share the link.

## Notes
- **Updating the script:** after you change Code.gs, use **Deploy > Manage deployments > Edit > New version**. That keeps the URL the same.
- **Adding people:** add a column to the left of `Sum` with a short name, and update the `Sum` formula to include it. Then add the short name to `NAMES` in index.html so their full name shows (e.g. `Lou:'Louise'`).
- **Adding games:** add a row to the sheet. The app picks it up automatically. To give it art, a pitch, and "For fans of", add an entry to `GAME_INFO` in index.html. The key must be the exact Title.
- **Security:** anyone with the /exec URL can write scores. The script only accepts 0–10 in a person's column and cells on Devices Owned. It can't change titles, formulas, or other tabs.
