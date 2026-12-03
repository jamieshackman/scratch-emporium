# Scratch Emporium booking system — setup

The site (`booking.html`) is static and lives on GitHub Pages. The booking "brain" runs free in Google Apps Script under your Google account, using your Google Calendar, a private Google Sheet and your Gmail.

```
booking.html  ──fetch──►  Apps Script web app  ──►  Google Calendar (live availability + bookings)
                                              ├──►  Google Sheet (private booking log + enquiries)
                                              ├──►  Gmail (confirmations, reminders, alerts to you)
                                              └──►  Stripe (optional: checks payments every 10 min)
```

## 1. Create the script (10 minutes)

1. Go to <https://script.google.com> → **New project**. Name it `Scratch Emporium Bookings`.
2. Delete what's in `Code.gs` and paste in [`Code.gs`](Code.gs) from this folder.
3. Project Settings (cog) → tick **Show "appsscript.json" manifest file** → open it and paste in [`appsscript.json`](appsscript.json).
4. Edit the `CONFIG` block at the top of `Code.gs`: your email, site URL, address, opening hours, treatments, prices.
5. In the toolbar choose the function **`setup`** → **Run**. Approve the permissions (it's your own script; Google will warn because it's unverified — click *Advanced → Go to Scratch Emporium Bookings*).
   This creates the **Scratch Emporium Bookings** calendar, the private **Bookings** sheet, and the reminder/payment timers. The log shows the sheet link.

## 2. Publish it as a web app

1. **Deploy → New deployment** → type **Web app**.
2. Execute as: **Me**. Who has access: **Anyone**.
3. **Deploy** and copy the URL that ends in `/exec`.
4. In this repo, open `booking.html`, find `const API_URL = '';` and paste the URL between the quotes. Commit.

> After any later change to `Code.gs`, use **Deploy → Manage deployments → Edit → New version** so the same URL picks up the change.

## 3. Go live

- Leave `BOOKINGS_OPEN: false` until your special treatment licence is granted — the site shows a "register interest" form, and enquiries land in the sheet and your inbox.
- When licensed, set `BOOKINGS_OPEN: true`, save, and deploy a new version.

## Day to day

- **Diary:** bookings appear in the *Scratch Emporium Bookings* calendar. Anything in the calendars listed in `CHECK_CALENDAR_IDS` blocks time too.
- **Close a day:** add an all-day event titled `CLOSED` (e.g. "CLOSED – Christmas").
- **Block an hour:** add any normal event to the bookings calendar.
- **Client details and notes:** only in the private sheet (never in the calendar), per the data rules in the legal doc.
- **Reminders:** sent automatically ~24 hours before.
- **Cancellations:** clients cancel from their email link up to 24 hours before; you get an email.

## Optional: take payment with Stripe

1. In Stripe, create a **Payment Link** for each treatment. Under *After payment*, set the confirmation page to `https://YOUR-SITE/booking.html?paid=1`.
2. Paste each link into that treatment's `paymentLink` in `CONFIG`, and set `REQUIRE_PAYMENT: true`.
3. In Apps Script: Project Settings → **Script properties** → add `STRIPE_SECRET_KEY` = a **restricted** Stripe key with read access to Checkout Sessions only.
4. Deploy a new version.

Bookings are then held for 30 minutes as `[HOLD]`; once Stripe shows them paid they're confirmed and emailed automatically, otherwise the slot is released.

## Limits worth knowing

- Gmail sending quota on a free Google account is about 100 emails/day (much higher on Google Workspace) — plenty for one room.
- Refunds are done by hand in Stripe.
