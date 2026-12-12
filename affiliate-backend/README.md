# NCCB Affiliate Referral Portal - backend

Version 1.0, 12:00:00 PM CST, December 12, 2026 LH

AffiliatePortal.gs is a separate Apps Script web app. It reads and writes the NCCB Lead CRM Google Sheet
(NCCB_Lead_CRM_July2026) and does not touch the existing CRM Code.gs or its web app URL.

## One-time setup (signed in as lhill@nccbcredit.com, the Sheet owner)
1. Go to script.google.com and click New project. Name it "NCCB Affiliate Portal".
2. Delete the sample code, paste all of AffiliatePortal.gs, and save.
3. Pick `setup` in the function menu and click Run. Approve the permissions prompt.
4. Click Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Click Deploy.
5. Copy the Web app URL (ends in /exec) into affiliate-config.js (AFFILIATE_API_URL) and push.

## Pages (Netlify, same site as the CRM)
- refer.html?a=CODE : affiliate referral form (each affiliate has their own code)
- affiliate-portal.html : affiliate login and status view
- consent.html?t=TOKEN : client permission page linked from NCCB's email
- index.html > Lead CRM > Affiliates & Referrals : staff pipeline, stage updates, affiliate accounts

## Sheet tabs created by setup()
Affiliates, Affiliate Referrals, Affiliate Audit Log.

## Optional script properties
NOTIFY_EMAILS, REPLY_TO, SENDER_NAME, ORG_PHONE, ORG_ADDRESS, ADMIN_NAMES, REMINDER_DAYS (default 3,7),
EXPIRE_DAYS (default 14), DAILY_REFERRAL_LIMIT (default 40), LEADS_TAB (default Leads), REPS_TAB (default Sales Reps).
