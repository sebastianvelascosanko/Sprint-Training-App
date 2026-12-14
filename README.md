# Training overview

A small web app that turns a coach's training plan in Google Sheets into a day-by-day overview for each athlete. It runs in the browser, works offline once opened, and can be added to the phone's home screen like an app.

## For the coach

1. In Google Sheets, press **Share** and set General access to **Anyone with the link · Viewer**.
2. Open the app, choose **Set up a plan** (or **Menu → Coach: set up / share a plan**), paste the sheet's link and press **Load sheet**.
3. Check what the app found, set the usual session times, and press **Make athlete link**.
4. Post that link on Facebook or send it in Messenger.

The link only points to the sheet. When you change the sheet, athletes' apps pick up the changes the next time they open with internet. You can re-post the link at any time.

If the sheet can't be shared publicly, upload it as an .xlsx file instead. The whole plan then goes inside the link, and you make and post a new link whenever the plan changes.

## For athletes

- Open the link from your coach and tap your group. The app remembers it.
- Tap any day to see the session, time, weights (A/B/C version for that week) and mobility. On a phone you can also swipe left and right between days.
- **Season** shows the whole season: phases, A/B/C weeks, tests, taper and meets. Tap a week to open it.
- **Menu** changes your group and the language (English or Dansk).
- **Edit for me** changes a session just for you. **Add my own training** adds your own sessions, once or every week. Tick **Done** when a day is finished.
- Your own changes stay on your phone and are kept when the coach updates the plan. **Menu → Copy backup** saves them before you switch phone.
- **Add to home screen:** on iPhone, open the link in Safari, tap Share, then *Add to Home Screen*. On Android, open the browser menu and tap *Install app* or *Add to Home screen*.

## Sheet layout the app reads

- One tab per group (for example Langsprint, Kortsprint, Hæk) with columns Week, Date, Program, Individual focus. A row like `Uge 41 | | A` starts a week (the letter is the A/B/C weights version), followed by rows `Mandag | 21/09 | session`.
- Weights tabs named after the weekday (Mandag, Onsdag, Fredag, …) with blocks headed `Monday A`, `Monday B`, `Monday C` and columns Exercise, Sets/Reps, Load, Focus, Description. An optional Mobility column on the right is shown on that weekday.
- An optional season tab with the rows `Uge nr` and `Trænings Phase` gives each week its phase.
- A note in the Individual focus column on a day with no session (or a taper day) is shown as a meet.

## Running it

It's a static site: no build step, no server code. GitHub Pages serves it straight from this repository. To try it locally:

```bash
python3 -m http.server 8000
```

Then open http://localhost:8000.

Files:

- `index.html`, `style.css`, `app.js`: the app
- `parser.js`: reads the spreadsheet into the plan format
- `i18n.js`: all app text in English and Danish

When you change `style.css` or a `.js` file, raise the `?v=` number on its line in `index.html` (and the cache name in `sw.js`) so phones pick up the change straight away instead of after GitHub's 10-minute cache.
- `sw.js`, `manifest.webmanifest`, `icons/`: offline support and home-screen install
- `vendor/xlsx.full.min.js`: [SheetJS Community Edition](https://sheetjs.com) 0.18.5 (Apache 2.0), used to read .xlsx files

