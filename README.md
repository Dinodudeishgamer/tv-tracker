# Dino's TV Tracker

A Letterboxd-style TV tracker that lives in a Google Sheet. Type a show's name and its poster, network, seasons and episode count fill themselves in. Tick a box after each episode and the sheet keeps your place, tells you what's next, and marks the show finished when you reach the end. Every night it checks which shows have new episodes coming.

It's one file of [Google Apps Script](https://developers.google.com/apps-script) ([`Code.gs`](Code.gs)) running inside the sheet, with show data from the free [TVmaze API](https://www.tvmaze.com/api). There's no server, no app to install, and nothing to pay for. It works anywhere Google Sheets does, phone included.

## What it does

- **Add a show in one step.** Type a title in the Dashboard's *Add a show* box, or in an empty row of the Shows tab. The script finds it on TVmaze and fills in the poster, network, year, genres, seasons, episodes aired, runtime and total length in hours. If it's already on your list, it tells you instead of adding it twice.
- **Log episodes with a checkbox.** Tick *Log* on a show you're watching. Episodes watched goes up by one, and *Next up* moves on to the next episode by name ("S2 E5 · The Hunt"). Finish the last episode of a show that has ended and it's marked *Watched*, the finish date is filled in, and you're nudged to rate it.
- **Statuses that do the busywork.** Switching a show to *Watching* adds its checkbox and loads its episode list. Switching to *Watched* fills in the finish date and the episode count.
- **Nightly refresh.** At 4 AM it updates episode counts and next air dates for shows that are still running, keeping within Apps Script's six-minute limit and TVmaze's rate limit.
- **Tiers.** Rank shows from S+ to F (plus *Limited*, *Nostalgia* and *Shorts*). A Tiers tab groups them with plain sheet formulas.
- **Sorting.** A *TV Tracker* menu sorts the list by status, tier, title (ignoring "The" and "A", like a library shelf), next air date, or length.

## How it's built

| Piece | What it does |
|---|---|
| `onOpen` | Adds the *TV Tracker* menu. |
| `setUp` | Installs an on-edit trigger and the nightly refresh. Safe to run again. |
| `handleEdit` | Watches single-cell edits: a new title, a ticked *Log* box, a status change, or the Dashboard's add box. Pastes and fills are left alone. |
| `refreshAiring` | The nightly job, behind a document lock so two runs never overlap. |
| `fetchShow` / `summarize` | Calls TVmaze with episodes embedded, retries when rate-limited, and boils the response down to what the sheet needs. |
| `saveEpisodes` | Keeps one row per aired episode on the Episodes tab, which *Next up* looks up with a formula. |

A few details worth noting:

- **Sorting with temporary keys.** Sheets can't sort by a custom rule, so the script writes temporary key columns, sorts by them, then deletes them. That's how "Watching first" and "S+ first" work.
- **Dates never shift.** TVmaze air dates are built as local midnight, so a date never slips by a day across time zones.
- **Errors show up in the sheet.** A problem appears as a note in the sheet instead of failing silently.

## Using it

1. Make a Google Sheet with tabs named **Shows**, **Episodes**, **Dashboard** and **Tiers**. Shows has one row per show, with the columns listed at the top of `Code.gs`. Episodes has columns for key, show, code, label and air date.
2. **Extensions → Apps Script**: delete the starter code, paste in `Code.gs`, and save.
3. Pick **setUp** in the function menu, click **Run**, and approve the permissions.
4. Reload the sheet. The **TV Tracker** menu appears, and everything else runs on its own.
