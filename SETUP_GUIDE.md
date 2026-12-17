# Jaya Parameswar Traders — Final Production Deployment Guide (100% Free)

## Step 1: Activate Your Online Sheet (2 Minutes)
1. Upload **`Jaya_Parameswar_Traders_Master.xlsx`** to Google Drive.
2. Open it and click **File → Save as Google Sheets**.
3. Click **Extensions → Apps Script**, delete placeholder code, paste **`Code.gs`**, and click **Save**.
   - *(Optional)* Set `const APP_PIN = "1234";` in `Code.gs` for PIN-protected sync.
4. Click **Deploy → New deployment → Select type: Web app**:
   - **Execute as:** Me
   - **Who has access:** Anyone
5. Authorize and copy the **Web App URL** (ends in `/exec`).

## Step 2: Host & Install the Android App (Free Forever)
1. Unzip **`Jaya_Parameswar_Traders_Android_App.zip`**.
2. Upload these 7 web files to **GitHub Pages** or **Netlify Drop** (free HTTPS):
   - `index.html`, `manifest.json`, `sw.js`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png`, `apple-touch-icon.png`
3. Open your hosted HTTPS link in **Chrome on Android**.
4. Tap **Install App** (either Chrome's install prompt, the 3-dot menu → **Install app**, or the green **📲 Install Jaya Parameswar Traders App** button inside **⚙️ Sync**).

## Step 3: Connect & Go Live
1. Open **Jaya Parameswar Traders** from your Android home screen.
2. Go to **⚙️ Sync**, paste your `/exec` URL (+ PIN if set), and tap **Test & Sync Now**.
3. Enter your real **Opening Balances** and tap **Save Opening Balances**.
4. Add your Customers & Suppliers under **➕ Entry → Add Party**, and start recording daily trades!

## Step 4: Zero-Reinstall Upgrades (OTA)
For any future feature update, upload the updated `index.html` and bump `CACHE_NAME` in `sw.js` (e.g., `jpt-v5-1-1`). Every Android phone shows a green **"Update Available — Tap to Reload"** banner—no APK reinstall and zero data loss.
