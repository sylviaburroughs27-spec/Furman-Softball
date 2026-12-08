# Furman Softball Analytics Site

A static website for the coaching staff. **Coaches only edit one spreadsheet** (Google Sheets or Excel on OneDrive/SharePoint). Every 15 minutes a GitHub Action downloads the sheet, runs `scripts/convert_to_data_js.py`, and republishes the site if anything changed.

```
Google Sheet (coaches edit)  →  GitHub Action (every 15 min)  →  data.js  →  GitHub Pages site
```

## One-time setup (about 20 minutes)

### 1. Put the spreadsheet in Google Sheets
1. Upload `scripts/game_goals.xlsx` (the multi-season version in this folder) to Google Drive, open it, and choose **File → Save as Google Sheets**. Use the new Google Sheets copy, not the .xlsx.
2. Click **Share → General access → "Anyone with the link" → Viewer**.
   - If your Furman Google account doesn't allow link sharing outside furman.edu, make the sheet with a personal Gmail account and add the coaches as **Editors**.
3. Add the coaches as **Editors**.
4. Copy the sheet ID from the URL. It's the long part between `/d/` and `/edit`:
   `https://docs.google.com/spreadsheets/d/`**`1AbC...xyz`**`/edit`

### 1b. …or use Excel (OneDrive / SharePoint) instead
Skip step 1 if you'd rather keep the workbook in Excel:
1. Upload `scripts/game_goals.xlsx` (the multi-season version in this folder) to OneDrive or a SharePoint/Teams folder and add the coaches as editors. They can edit it in Excel desktop or in the browser.
2. Click **Share → Settings → "Anyone with the link" → Can view**, then **Copy link**.
   - If "Anyone with the link" is greyed out, Furman's Microsoft 365 settings block it. Either ask IT to allow it for this file, or store the workbook in a free personal Microsoft (outlook.com) OneDrive and share edit access with the coaches.
3. In step 3 below, create a variable named **`EXCEL_URL`** with that link as the value, instead of `SHEET_ID`.

Excel desktop users: turn on **AutoSave** (top-left) so edits reach OneDrive right away.

### 2. Put the code on GitHub
1. Create a free GitHub account and a new **public** repository, e.g. `furman-softball`.
2. Upload everything in this folder, including the hidden `.github` folder. Dragging the folder onto the repo's "Add file → Upload files" page works. If `.github` gets skipped, use GitHub Desktop.

### 3. Connect the two
1. In the repo, go to **Settings → Secrets and variables → Actions → Variables tab → New repository variable**.
   Name: `SHEET_ID`. Value: the ID you copied.
2. Go to **Settings → Pages → Source: "GitHub Actions"**.
3. Go to **Actions → "Update stats and publish site" → Run workflow**.

When the run finishes (about 1 minute), the site is live at
`https://<your-username>.github.io/furman-softball/`. Send that link to the staff.

## One workbook, every season
Use `scripts/game_goals.xlsx` from this folder as the workbook you upload to OneDrive or Google Drive. It's set up to be used forever, so the link and the setup never change:
- **Instructions tab:** the coaches' how-to. It's the first tab in the workbook.
- **Season tabs:** named `2026 Week 1`, `2026 Week 2`, …. Each season keeps its own tabs, and the site lists every season in a menu in the header. The newest season is the default.
- **Template tab:** a blank week. To start a new season, coaches duplicate it and rename the copy `2027 Week 1`, and so on, adding weeks as the schedule comes out. They don't need you for this.
- **Logos (automatic):** when a coach types a new opponent, the next update looks the school up in ESPN's Division I team list and uses its logo. It only uses a match it's sure of, so `Western` alone, which could be several schools, gets no automatic logo. Logos found once are kept, even if ESPN is down later.
- **Logos tab:** a manual override for a missing or wrong logo. Type the school exactly like the opponent cell and add its ESPN team ID, which is the number in the school's ESPN web address. Schools with no logo show their first letter. The Actions log lists any opponent it couldn't match.

Rules (also on the Instructions tab):
- Don't insert, delete or reorder rows on week tabs. The script reads each stat by its row.
- Opponent cell: `School (FurmanScore-OppScore)`, e.g. `Troy (4-12)`. With no score yet, the game shows as "Upcoming". A season with no games yet shows "schedule coming soon."
- Percent cells: `42.3% (11/26)`, `42.3%` or `0.423`. Pitching %: `0.41`, `41%` or `41`.
- Old seasons' tabs can be left alone or hidden. Deleting them removes that season from the site.

## Updating right away
Coaches don't need to do anything. Changes show up within about 15 minutes. GitHub sometimes runs scheduled jobs a few minutes late. For an instant update: **Actions → Update stats and publish site → Run workflow**.

## Good to know
- **Off-season:** GitHub pauses scheduled workflows after 60 days with no repo activity. The workflow makes a small empty commit every 50 days to keep itself running. If it ever does get paused, the Actions tab shows a banner with an **Enable workflow** button.
- **Privacy:** GitHub Pages sites on free accounts are public to anyone who has the link. They aren't listed anywhere, but they aren't password-protected either. If the staff need a login, host the same files on Cloudflare Pages and turn on Cloudflare Access (free for small teams).
- **Testing on your own computer:** `pip install -r requirements.txt` then `python scripts/convert_to_data_js.py`. With no `SHEET_ID` set, it reads `scripts/game_goals.xlsx`. Open `index.html` in a browser.
- If a run fails, the error message in the Actions log says why, e.g. the sheet isn't shared or a tab was renamed. The site keeps showing the last good data.
