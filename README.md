# Expense tracker

This is a personal expense tracker website, hosted on GitHub Pages. Your data is **not** stored in this repo. It lives in your own Google Sheet, and the website reads and writes it through a small Google Apps Script that only answers when it gets your secret key.

- `index.html` is the website (phone and desktop).
- `Code.gs` is the Google Apps Script backend. It also imports HDFC and DCB NIYO alert emails from your Gmail every hour.

## One-time setup (about 5 minutes)

1. Create a new Google Sheet at https://sheets.new and name it something like "Expenses".
2. In the sheet, open **Extensions → Apps Script**. Delete the sample code, paste in all of `Code.gs`, and save.
3. Pick **setup** from the function menu at the top and click **Run**. Google asks you to allow access to the sheet and to Gmail, because the script reads your bank alert emails. Click **Allow**.
   - Google may show an "unverified app" warning, because you wrote this script yourself. Click **Advanced → Go to (project name)**.
4. Open **View → Logs** (or the execution log) and copy the **secret key**.
5. Click **Deploy → New deployment**. Choose the type **Web app**, set *Execute as* to **Me** and *Who has access* to **Anyone**, then click **Deploy**. Copy the **Web app URL** that ends in `/exec`.
6. Open the website, then paste in the URL and the key. Do this once on each device (phone, MacBook).

Setting the web app to "Anyone" only lets someone reach the script. Without the secret key, it refuses every request.

## Updating the backend

If `Code.gs` changes, paste in the new version, then go to **Deploy → Manage deployments → Edit → Version: New version → Deploy**. The URL stays the same.

## Notes

- HDFC top-ups to NIYO and FD deposits count as transfers. NIYO ATM withdrawals also count as transfers, because the cash is spent later.
- NIYO card payments are shown in yen. The yen amount is estimated from the rupee amount using the rate in Settings. Type the exact yen into an entry to replace the estimate.
- Monthly bills, such as rent and phone paid from JP Post, go under **Recurring bills**.
