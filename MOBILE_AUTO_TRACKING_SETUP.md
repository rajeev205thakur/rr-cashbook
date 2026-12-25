# Bulletproof Real-Time Auto-Tracking (Both Phones + 3 Emails)

## Layer 1: Instant Mobile SMS & Any-App Capture (MacroDroid — Android)
A browser PWA cannot directly read Android SMS or GPay/PhonePe/CRED notifications, so **MacroDroid** (free on Play Store) bridges them to your Google Sheet in 1 second:
1. Install **MacroDroid** on both Rajeev's & Ruchi's phones.
2. Create 1 Macro:
   - **Triggers**:
     - `SMS Received` (Any) — filter text contains `Rs` OR `INR` OR `credited` OR `debited`
     - `Notification Received` (Select Apps: Google Pay, PhonePe, Paytm, CRED, Amazon Pay, SBI YONO, HDFC MobileBanking)
   - **Action**: `HTTP Request (POST)` -> URL: `<Your Deployed Apps Script Web App URL>`
     - Content-Type: `application/json`
     - Body:
       `{"action":"ingestWebhook","person":"Rajeev","source":"[not_app_name]","text":"[sms_message][not_title] [notification]"}`
       *(On Ruchi's phone, set `"person":"Ruchi"`).*
3. **Instant Push Notifications on Both Phones**:
   - Install **ntfy** app (free, no login) on both phones and subscribe to a private topic (e.g. `ruchi-rajeev-cashbook-99`).
   - Put that topic name in `NTFY_TOPIC` in `Code.gs` -> Every captured SMS/UPI/App transaction pings both phones immediately to confirm in the **Confirm** tab!

## Layer 2: Nightly 3-Email Auto-Sync (Already Active)
- Every night at 11:00 PM IST (`0 23 * * *`), `kumar.rajeev.rajeev205@gmail.com`, `r05somkuwar@gmail.com`, and `ruchis0205@gmail.com` are scanned automatically for any Wise, PayPal, Bank, FD, PPF, Groww, or LIC emails/PDFs.
