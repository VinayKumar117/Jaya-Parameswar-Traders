# Jaya Parameswar Traders V6.2 — Production Deployment Guide

## What's New in V6.2
- **Hard Error Block on Negative RCN Stock:** Prevents selling or sending more RCN (kg) than available in godown stock.
- **Credit-Only Due Date:** Automatically disabled & cleared for Cash/Bank entries; enabled only when **Credit** is selected (blank Credit Due Date triggers a confirmable Warning popup).
- **Bilingual Error & Warning Popups (EN + తెలుగు):** Clear modal alerts for invalid fields, due date < entry date, invalid 10-digit phone numbers, future dates, overpayments, wrong settlement direction, negative opening balances, and wrong Apps Script URLs.
- **Dashboard 1-Tap Install Banner + Fault-Tolerant Service Worker (`jpt-v6-2-0`):** Fixes Android Chrome installability and enables zero-reinstall OTA updates.

## Deployment Steps (Free Forever)
1. **Google Sheet:** Use `Jaya_Parameswar_Traders_V6_1_Master.xlsx` (unchanged schema) in Google Sheets. If you already deployed `Code.gs` from V6.1, no backend redeploy is needed (or paste V6.2 `Code.gs` for version 6.2.0 tag).
2. **GitHub Pages:** Unzip `Jaya_Parameswar_Traders_V6_2_App.zip` and upload the **7 web files** (`index.html`, `manifest.json`, `sw.js`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png`, `apple-touch-icon.png`) to your GitHub Pages repository root (do NOT upload `Code.gs`).
3. **Android Install:** Open your `github.io` HTTPS link in Chrome on Android and tap **Install** on the green Dashboard banner.
