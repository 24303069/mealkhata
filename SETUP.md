# MealKhata — 5-Minute Zero-Hosting Setup Guide

MealKhata runs **100% inside your Google Sheet** via Google Apps Script — no Vercel, no external servers, no API keys, and no hosting fees.

## Step 1: Create Your Google Sheet
1. Go to [sheets.new](https://sheets.new) to create a new Google Sheet.
2. Rename it to something like **Household MealKhata**.

## Step 2: Add the App Code
1. In your Google Sheet menu, click **Extensions → Apps Script**.
2. In the default `Code.gs` file, select all and replace it with the full contents of [`Code.gs`](./Code.gs).
3. In the left sidebar, click **+ (Add a file) → HTML**, name it **`Index`** (it becomes `Index.html`), and paste the full contents of [`Index.html`](./Index.html).
4. *(Optional)* To set the timezone in the manifest: click the **Gear icon (Project Settings)** → check **"Show appsscript.json manifest file in editor"** → replace `appsscript.json` with [`appsscript.json`](./appsscript.json) (sets `Asia/Dhaka`).
5. Press **Ctrl+S** (or **Cmd+S**) to save all files.

## Step 3: Initialize the Spreadsheet Tabs
1. Open `Code.gs` in the Apps Script editor.
2. In the top toolbar dropdown (next to Debug), select **`setupSpreadsheet`** and click **Run**.
3. Google will ask you to authorize the script on your own Google account (click **Review permissions → Choose your account → Advanced → Go to Untitled project (unsafe) → Allow**).
4. Switch back to your Google Sheet — you'll now see:
   - A **`Settings`** tab (with 6 starter members `Member A`–`Member F` and default PINs `1111`–`6666` — you can rename them right here or inside the app's **Stints** tab!).
   - Your current month's tab (e.g., **`2026-12`**) with the daily Meal Matrix, live Google Sheets summary formulas, and Expense Log.

## Step 4: Deploy as a Shareable Web App
1. In the Apps Script editor, click **Deploy → New deployment**.
2. Click the gear icon next to *Select type* and choose **Web app**.
3. Configure:
   - **Description**: `MealKhata v1`
   - **Execute as**: **Me** *(your Google account)*
   - **Who has access**: **Anyone** *(housemates still need their Name + 4-digit PIN to log in)*
4. Click **Deploy** and copy the **Web app URL** (`https://script.google.com/macros/s/.../exec`).

## Step 5: Share with Housemates
- Send the Web app URL to your housemates' group chat.
- On **Android (Chrome)** or **iPhone (Safari)**, each housemate can open the link → tap **Share / Menu → Add to Home Screen** so it launches like a native app!
- Each housemate signs in once with their Name + 4-digit PIN — their phone remembers them automatically.

## Tips
- **Renaming default members**: Before logging meals, edit the names and 4-digit PINs in the `Settings` tab (or via the Manager's **Stints** tab) and either delete the starter month tab and re-run `setupSpreadsheet`, or create the next month directly from the app.
- **Updating code later**: If you ever edit `Code.gs` or `Index.html`, click **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy** so everyone gets the update at the exact same URL.
