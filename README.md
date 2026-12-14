# Dino's TV Tracker

A Letterboxd-style TV tracker that lives in a Google Sheet. Type a show's name and its poster, network, seasons and episode count fill themselves in. Tick a box after each episode and the sheet keeps your place, tells you what's next, and moves the show on when you reach the end. Every night it checks which shows have new episodes coming.

It's one file of [Google Apps Script](https://developers.google.com/apps-script) ([`Code.gs`](Code.gs)) running inside the sheet, with show data from the free [TVmaze API](https://www.tvmaze.com/api). There's no server, no app to install, and nothing to pay for. It works anywhere Google Sheets does, phone included.

## What it does

- **Add a show in one step.** Type a title in the Dashboard's *Add a show* box and pick a status under *Add as*, or type it in an empty row of the Shows tab. The script finds it on TVmaze and fills in the poster, network, year, genres, seasons, episodes aired, runtime, total length in hours, and the last and next air dates. If it's already on your list, it says so instead of adding it twice.
- **Log episodes with a checkbox.** Tick *Log* on a show you're watching. *Watched* goes up by one, and *Next up* moves on to the next episode by name ("S2 E5 · The Hunt"). Log the last aired episode and the show moves on by itself: to *Finished* if it has ended (with today's date and a nudge to rate it), or to *Caught up* if it's still airing.
- **Statuses that do the busywork.**

  | Status | Meaning | What changes |
  |---|---|---|
  | Watching | Working through it | Log checkbox appears; episode list loads |
  | Caught up | Seen everything aired; show still running | Watched set to all aired episodes |
  | Finished | Seen everything; show has ended | Same, plus the *Finished on* date |
  | On hold / Dropped | Stopped partway | *Next up* shows the *Seasons seen* you note down |
  | Watchlist | Haven't started | — |

  Pick *Finished* for a show that's still airing (or *Caught up* for one that has ended) and it's switched to the right one for you.
- **Nightly refresh.** At about 4 AM it updates episode counts and air dates for shows that are still running, and for anything you're watching. A *Caught up* show that has ended, with nothing left to see, becomes *Finished*. New episodes of *Caught up* shows show up on the Dashboard.
- **Ratings and tags.** Rate shows from S+ to F, or tag them *Limited*, *Nostalgia* or *Shorts*. The Tiers tab lays out the posters for each tier with plain sheet formulas, ordered by the *Order* column.
- **Dashboard.** Totals for each status, episodes and hours watched, what you're watching now, new episodes, what's coming up, and how many shows are in each rating.
- **Sorting.** The *TV Tracker* menu sorts the Shows tab by status, rating, title (ignoring "The" and "A", like a library shelf), most recent air date, or length.
- **Episode fixes.** When TVmaze's episode list is wrong or out of order for a show, `EPISODE_FIXES` in `Code.gs` can reorder it or fill in missing dates. Freaks and Geeks is set to its story order.

## The sheet

| Tab | What's on it |
|---|---|
| **Dashboard** | Stats, the *Add a show* box (B9, status in H9), currently watching, new and upcoming episodes, rating counts. All formulas apart from the add box. |
| **Shows** | One row per show, columns A–X. Your columns: Show, Status, Rating, Tags, Log, Watched, Seasons seen, Finished on, Order. TVmaze columns: Episodes, Length, Network, Year, Genres, Seasons, Airing, Next airs, Last aired, Mins, TVmaze ID, Poster URL. Poster, Next up and Progress are formulas. |
| **Tiers** | Posters grouped by rating and tag, built by one formula in A4. |
| **Episodes** | One row per aired episode of each show you're *Watching* (key, show, code, label, air date). *Next up* looks episodes up here. The script manages it. |

## How it's built

| Piece | What it does |
|---|---|
| `onOpen` | Adds the *TV Tracker* menu. |
| `setUp` | Installs the on-edit trigger and the nightly refresh. Safe to run again (menu: *Repair automation*). |
| `handleEdit` / `editAction` | Reacts to single-cell edits: a new title, a ticked *Log* box, a status change, or the Dashboard's add box. Pastes and fills are left alone. |
| `refreshAiring` | The nightly job. Asks TVmaze about each show first, then re-reads the sheet and writes everything at once. |
| `fetchShow` / `summarize` | Calls TVmaze with episodes embedded, retries on rate limits, server errors and network blips, and boils the response down to what the sheet needs. |
| `writeEpisodes` | Keeps the Episodes tab in step with the shows you're watching. |
| `repairDates` | One-time fix for dates that versions before 2.1 saved a day early. |

A few details worth noting:

- **Dates are made in the sheet's time zone.** The Apps Script project and the spreadsheet each have their own time zone. A date made at midnight in the script's zone shows up a day early in a sheet set to a zone further west. All dates are now built at midnight in the spreadsheet's own time zone.
- **Edits never collide.** Each edit takes a document lock, so ticking *Log* twice quickly counts two episodes, not one. The nightly refresh holds the lock only while writing, and matches rows by TVmaze ID, so sorting or editing while it runs is safe.
- **Sorting with temporary keys.** Sheets can't sort by a custom rule, so the script writes two temporary key columns, sorts by them, then deletes them. That's how "Watching first" and "S+ first" work. Empty rows always go to the bottom.
- **The list grows without losing its look.** When every row is used, a new row is added inside the list, so it picks up the dropdowns and status and rating colors.
- **Problems show up in the sheet.** A show TVmaze can't find gets a note on its title, and an error appears as a pop-up instead of failing silently.

## Installing or updating

1. In the sheet, open **Extensions → Apps Script**, select everything in the editor, paste in `Code.gs`, and save.
2. **New install:** pick **setUp** in the function menu, click **Run**, and approve the permissions. **Updating from v2:** pick **repairDates** and click **Run** once, to move old dates to the right day. Your triggers keep working.
3. Reload the sheet. The **TV Tracker** menu appears, and everything else runs on its own.
