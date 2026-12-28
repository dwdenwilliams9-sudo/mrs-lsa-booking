# MRS LSA Seat Booking

Seat booking for the Long Service Awards functions of **Mines Rescue Services South Africa**.

- Team captains log in with a 6-character access code (R = Proto, S = Surface Fire Responder), confirm their team, choose tables on the venue plan and confirm. A confirmed booking is locked.
- Administrators (M codes) see the dashboard, seating plan, bookings, lists in Excel and PDF, data input, access codes, audit trail and settings.

App address: `https://dwdenwilliams9-sudo.github.io/mrs-lsa-booking/`

**No names, phone numbers or access codes belong in this public repository.** They are kept only in the private Google Sheet.

| Part | Where |
|---|---|
| Screens | This repository, on GitHub Pages |
| Server (codes, rules, seat locking, emails) | Google Apps Script: `apps-script/Code.gs` |
| Database | A private Google Sheet |

## One-time set-up (about 10 minutes)

1. Create a blank Google Sheet called **MRS LSA Seat Booking – Database**. Do not share it with "anyone with the link".
2. In the Sheet choose *Extensions → Apps Script*. Replace everything in `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and save.
3. Choose `setup` next to *Run* and click *Run*. Allow the permissions. Then choose `testMail` and *Run* it once: a test email arrives and confirmation emails are allowed.
4. *Deploy → New deployment → Web app*. *Execute as: Me*. *Who has access: Anyone*. Click *Deploy* and copy the **Web app URL** (ends in `/exec`).
5. In this repository open [`config.js`](config.js), click the pencil, paste the URL between the quotes of `apiUrl`, and *Commit changes*. Wait a minute.
6. Open the tab **Administrators** in the Sheet for the access codes of Den, Bertus and Benita.
7. Open the app, log in, choose *Data input*, load the RSVP workbook and click *Add the new people*. The captains' codes are made at that moment and are on the *Access codes* tab.

## Good to know

- The script can also be a stand-alone project on script.google.com: add `const MY_SHEET_ID = '…';` (the ID from the Sheet's address) as its first line. Keep that line when you paste a newer `Code.gs`. Never commit the ID here.
- Uploads can never overwrite a booking made in the app; the server refuses it. Other differences are listed first; an administrator must tick them and confirm twice.
- An administrator with *Viewing only* in the Rights column sees everything except access codes and can change nothing.
- Confirmation emails are sent from the Google account that owns the Sheet, with replies to admin@minesrescue.co.za. Google limits how many emails an account may send per day.
- WhatsApp messages open ready to send; a person presses send. Fully automatic WhatsApp needs a paid WhatsApp Business account.
- Do not sort, move or delete columns in the Sheet. Use the app to change bookings.

## Changing the app

- After any change to a `.js` or `.css` file, raise the number after `?v=` in `index.html` and `VERSION` in `sw.js`, so that every device gets the new parts together.
- `help.js` holds the guides behind the yellow "i". `videos/` holds the two how-to videos (made-up names only).
- `core.js` holds the booking rules and `apps-script/_head.gs` the sheet storage. After a change run `sh build.sh`, paste the new `Code.gs` into Apps Script, then *Deploy → Manage deployments → Edit → New version → Deploy*. The URL stays the same.
- `vendor/`: ExcelJS 4.4.0, jsPDF 4.2.1, jsPDF-AutoTable, fflate (all MIT).
