# Near Here calendars

Regular local sessions in Newquay, ready to add to your phone's calendar.

**Website:** https://voledx2.github.io/near-here-calendars/

Near Here keeps every regular session (toddler groups, u3a clubs, foodbanks, youth theatre and more) in one Google Sheet, the *Timetable Sheet*, kept up to date by volunteers. Every night a GitHub Actions job runs `builder.py`, which checks every row and rebuilds this website:

- **Calendar feeds** (`feeds/`): one per area and audience. Added once on iPhone, Google Calendar or Outlook, they update themselves.
- **Area pages** (`areas/`) listing every session by day, with its type of activity (one of FABRIC's 14 categories), where the details came from and when they were last checked. Sessions added in the last four weeks are marked 'New'.
- **Postcode finder** (`index.html`): points residents to their nearest area with sessions, by road.
- **Single-session files** (`sessions/`) for 'Add only this session'.
- **QR posters** (`posters/`), one A4 poster per area plus a general one.
- **Problems list** (`problems.html`, `problems.csv`) and **build report** (`build_report.txt`) for the team.
- **Coverage and gaps** (`gaps.html`) for the team: live sessions by area and audience, area and category, and area and day, with empty cells highlighted.
- **Source watch** (`source_watch.json`): each night the builder re-reads every source page; if a page has changed since a row was last checked, the row is listed on the Problems list under 'Sessions to re-check'.

Rows with a problem (a missing time, an unknown week of the month, a row not re-checked for 60 days) are held back and listed on the Problems list instead of being published.

## How it runs

| | |
|---|---|
| Schedule | `.github/workflows/nightly-build.yml`, 02:17 UTC every night, or on demand from **Actions > Nightly calendar build > Run workflow** |
| Input | The Timetable Sheet's "Publish to web" `.xlsx` link (`SHEET_URL` in the workflow) |
| Python | 3.12 with `openpyxl==3.1.5` and `segno==1.6.1` |
| Run locally | `python builder.py SHEET output_folder [YYYY-MM-DD]` (SHEET is a path or an https link) |
| Hosting | GitHub Pages from this repository; postcodes looked up with postcodes.io |

## Android

Google does not let a phone subscribe to a calendar from a link. The area pages show the same buttons to everyone; on Android phones only, a short note under them explains how to turn on 'Sync' for the calendar in the Google Calendar app, with a link to add the sessions as a calendar file as a last resort (a copy that does not update itself).

## Keeping it up to date

Volunteers follow the Near Here volunteer guide: about 10 minutes a week to fix the Problems list, re-check older sessions, add new ones and enter closures (such as Christmas Day) once in the Closures tab. Never rename a tab or a column heading in the sheet; the builder finds them by name.

## Version

Builder v0.8 (December 2026). Part of the FABRIC / Community Fabric project, Teesside University London.
