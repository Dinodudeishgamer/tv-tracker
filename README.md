# Dino's TV Tracker

A Letterboxd-style TV tracker that lives in a Google Sheet. Type a show's name and its poster, network, seasons and episode count fill themselves in. Tick a box after each episode and the sheet keeps your place, tells you what's next, and moves the show on when you reach the end. A Calendar tab plans what to watch each day to hit your goals, alongside new episodes of the shows you follow. Every night it checks which shows have new episodes coming, and it pulls in IMDb ratings so you can sort by what the world thinks.

It's one file of [Google Apps Script](https://developers.google.com/apps-script) ([`Code.gs`](Code.gs)) running inside the sheet, with show data from the free [TVmaze API](https://www.tvmaze.com/api) and IMDb ratings from [OMDb](https://www.omdbapi.com) (free key). There's no server, no app to install, and nothing to pay for. It works anywhere Google Sheets does, phone included.

## What it does

- **Add a show in one step.** Type a title in the Dashboard's *Add a show* box and pick a status under *Add as*, or type it in an empty row of the Shows tab. The script finds it on TVmaze and fills in the poster, network, year, genres, seasons, episodes aired, runtime, total length in hours, and the last and next air dates. If it's already on your list, it says so instead of adding it twice.
- **Log episodes with a checkbox.** Tick *Log* on a show you're watching. *Watched* goes up by one, and *Next up* moves on to the next episode by name ("S2 E5 · The Hunt"). Log the last aired episode and the show moves on by itself: to *Finished* if it has ended (with today's date and a nudge to rate it), or to *Following* if it's still airing.
- **Follow shows as they air.** A *Following* show is one you're keeping up with week to week. When a new episode comes out, *Next up* shows it ("🆕 S1 E7 · Title") and a *Log* box appears; tick it and the show stays Following. Shows on your Watchlist that happen to be airing (ones you haven't started) stay out of the way.
- **Statuses that do the busywork.**

  | Status | Meaning | What changes |
  |---|---|---|
  | Watching | Working through it | Log checkbox appears; episode list loads |
  | Following | Keeping up as it airs | Watched set to all aired episodes; Log box appears when a new episode is out |
  | Finished | Seen everything; show has ended | Same, plus the *Finished on* date |
  | On hold / Dropped | Stopped partway | *Next up* shows the *Seasons seen* you note down |
  | Watchlist | Haven't started | — |

  Pick *Finished* for a show that's still airing (or *Following* for one that has ended) and it's switched to the right one for you.
- **Watch Calendar.** On the Calendar tab, list shows with a goal and a month grid maps out what to watch each day:

  | Goal | BY column | What it does |
  |---|---|---|
  | Finish by | a date | Spreads the episodes evenly up to that date |
  | Pace | episodes a day | That many a day until done |
  | Time per day | minutes a day | Fills each day with about that much |
  | Casual | — | One a day, only on days your other goals leave free |
  | Then | — | Watch this show right after the one above, as part of the same goal |

  New episodes of shows you're *Watching* or *Following* go on the calendar too (🆕). It re-plans every night from what you've actually logged, so falling behind or binging ahead just reshapes the days left. A show typed into a goal that isn't on your list is added as *Watchlist*, and on its first planned day it switches to *Watching*. Pick a month from the dropdown to look ahead.
- **IMDb ratings.** The *IMDb* and *Votes* columns on Shows fill in from OMDb, a batch each night. *Sort Shows → By IMDb rating* weighs vote counts (like IMDb's own Top 250), so a 9.1 from 200 votes doesn't outrank a 9.0 from 500,000.
- **Nightly refresh.** At about 4 AM it updates episode counts and air dates for shows that are still running, and for anything you're watching, then re-plans the calendar. A *Following* show that has ended, with nothing left to see, becomes *Finished*. New episodes of *Following* shows show up on the Dashboard and the Calendar.
- **Ratings and tags.** Rate shows from S+ to F, or tag them *Limited*, *Nostalgia* or *Shorts*. The Tiers tab lays out the posters for each tier with plain sheet formulas, ordered by the *Order* column.
- **Dashboard.** Totals for each status, episodes and hours watched, what you're watching now, new episodes, what's coming up, and how many shows are in each rating.
- **Sorting.** The *TV Tracker* menu sorts the Shows tab by status, your rating, IMDb rating, title (ignoring "The" and "A", like a library shelf), most recent air date, or length.
- **Episode fixes.** When TVmaze's episode list is wrong or out of order for a show, `EPISODE_FIXES` in `Code.gs` can reorder it or fill in missing dates. Freaks and Geeks is set to its story order.

## The sheet

| Tab | What's on it |
|---|---|
| **Dashboard** | Stats, the *Add a show* box (B9, status in H9), currently watching, new and upcoming episodes, rating counts. All formulas apart from the add box. |
| **Calendar** | Goals (rows 5–14: Show, Goal, By, Start, and the plan's progress), a month picker (C16) and the month grid (B19:H24, formulas). Hidden helpers in J:K. |
| **Shows** | One row per show, columns A–AA. Your columns: Show, Status, Rating, Tags, Log, Watched, Seasons seen, Finished on, Order. TVmaze columns: Episodes, Length, Network, Year, Genres, Seasons, Airing, Next airs, Last aired, Mins, TVmaze ID, Poster URL. IMDb columns: IMDb, Votes, IMDb ID (hidden). Poster, Next up and Progress are formulas. |
| **Tiers** | Posters grouped by rating and tag, built by one formula in A4. |
| **Episodes** | One row per aired episode of each show you're *Watching* or *Following* (key, show, code, label, air date). *Next up* looks episodes up here. The script manages it. |
| **Plan** (hidden) | What the Calendar shows: one row per day and item (date, kind: `plan` or `air`, text, TVmaze ID), plus the month list for the picker. The script manages it. |

## How it's built

| Piece | What it does |
|---|---|
| `onOpen` | Adds the *TV Tracker* menu. |
| `setUp` | Installs the on-edit trigger and the nightly refresh. Safe to run again (menu: *Repair automation*). |
| `handleEdit` / `editAction` | Reacts to single-cell edits: a new title, a ticked *Log* box, a status change, or the Dashboard's add box. Pastes and fills are left alone. |
| `refreshAiring` | The nightly job. Asks TVmaze about each show first, then re-reads the sheet and writes everything at once, then re-plans the calendar. |
| `planCalendar` / `planGoals` | Matches each goal to a show (adding it if needed), then lays out the remaining episodes day by day. `planGoals` is pure, so it's tested on its own. |
| `updateRatings` | IMDb ratings via OMDb: a rotating batch nightly at 5 AM, or every show from the menu. |
| `fetchShow` / `summarize` | Calls TVmaze with episodes embedded, retries on rate limits, server errors and network blips, and boils the response down to what the sheet needs. |
| `writeEpisodes` | Keeps the Episodes tab in step with the shows you're watching. |
| `repairDates` | Fixes dates saved a day early by versions before 2.1, if the sheet and script time zones differ. Safe to run any time. |

A few details worth noting:

- **Calendar math uses day numbers.** Planning counts whole days (days since 1970), not clock times, so daylight saving and time zones can't push an episode onto the wrong day.
- **Dates are made in the sheet's time zone.** The Apps Script project and the spreadsheet each have their own time zone. A date made at midnight in the script's zone shows up a day early in a sheet set to a zone further west. All dates are now built at midnight in the spreadsheet's own time zone.
- **Edits never collide.** Each edit takes a document lock, so ticking *Log* twice quickly counts two episodes, not one. The nightly refresh holds the lock only while writing, and matches rows by TVmaze ID, so sorting or editing while it runs is safe.
- **Sorting with temporary keys.** Sheets can't sort by a custom rule, so the script writes two temporary key columns, sorts by them, then deletes them. That's how "Watching first" and "S+ first" work. Empty rows always go to the bottom.
- **The list grows without losing its look.** When every row is used, a new row is added inside the list, so it picks up the dropdowns and status and rating colors.
- **Problems show up in the sheet.** A show TVmaze can't find gets a note on its title, and an error appears as a pop-up instead of failing silently.

## Installing or updating

1. In the sheet, open **Extensions → Apps Script**, select everything in the editor, paste in `Code.gs`, and save.
2. Pick **setUp** in the function menu, click **Run**, and approve the permissions. (It installs the edit trigger and the 4 AM and 5 AM nightly jobs.)
3. Reload the sheet. The **TV Tracker** menu appears, and everything else runs on its own.
4. For IMDb ratings: get a free key at [omdbapi.com/apikey.aspx](https://www.omdbapi.com/apikey.aspx) (choose FREE, then click the link in the email), and paste it in **TV Tracker → IMDb ratings → Set OMDb key**.

The sheet's time zone (File → Settings) should be your own, so "today" and the calendar roll over at your midnight.
