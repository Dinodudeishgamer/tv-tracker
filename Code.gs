/**
 * Dino's TV Tracker — automation for the Google Sheet (v3.1, Dec 2026).
 *
 * Install: in the sheet, Extensions → Apps Script. Select everything in the editor, paste this whole file over it,
 * and click Save. Then pick "setUp" in the function dropdown and click Run (it adds the nightly IMDb update).
 * (If anything ever stops running on its own: TV Tracker menu → Repair automation.)
 * If dates ever show a day early (the sheet's and script's time zones differ), run "repairDates" once.
 * IMDb ratings: TV Tracker menu → IMDb ratings → Set OMDb key, and paste your free key from omdbapi.com.
 *
 * What it does:
 *   - Dashboard → Add a show: type a name, press Enter. The poster and details fill in on Shows.
 *     Typing a title into an empty row of Shows works too.
 *   - Statuses:
 *       Watching   working through it. Tick Log after each episode: Watched goes up and Next up moves on.
 *                  Log the last aired episode and the show moves on by itself:
 *                  ended show → Finished (with today's date); still airing → Following.
 *       Following  seen everything aired, watching new episodes as they come out. When a new episode airs,
 *                  a Log checkbox appears; tick it and the show stays Following.
 *       Finished   seen everything and the show has ended.
 *       On hold, Watchlist, Dropped — no automation.
 *     Pick Finished for a show still airing (or Following for one that has ended) and it's switched for you.
 *   - Calendar tab: list shows to watch with a goal (finish by a date, a pace, minutes a day, or casual) and the
 *     month grid lays out what to watch each day, plus new episodes of shows you're Watching or Following.
 *     It re-plans every night from what you've logged, and starts a show (sets it to Watching) on its first day.
 *   - Every night at ~4am: refreshes episode counts and air dates for shows still airing, then re-plans the
 *     calendar. At ~5am it updates a batch of IMDb ratings (every show is covered every few days).
 *   - ⭐ needs no script: tick it on a favorite and the Dashboard's Favorites box lists it.
 *
 * Show data comes from TVmaze (https://www.tvmaze.com/api), which is free and needs no key.
 * IMDb ratings come from OMDb (https://www.omdbapi.com), which needs a free key.
 */

const SHOWS = 'Shows';
const EPISODES = 'Episodes';
const DASHBOARD = 'Dashboard';
const CALENDAR = 'Calendar';
const PLAN = 'Plan';
const API = 'https://api.tvmaze.com';
const OMDB = 'https://www.omdbapi.com';

// Columns on the Shows tab (1 = A). Yours on the left, TVmaze data on the right, then the IMDb columns.
// E and X are hidden and unused (they held Tags and the tier Order before v3.1).
const COL = {
  title: 1, poster: 2, status: 3, fav: 4, next: 6, log: 7, progress: 8, watched: 9, episodes: 10,
  length: 11, seen: 12, finished: 13, network: 14, year: 15, genres: 16, seasons: 17, airing: 18, nextAirs: 19,
  lastAired: 20, mins: 21, id: 22, posterUrl: 23, imdb: 25, votes: 26, imdbId: 27,
};
const LAST_COL = COL.imdbId; // the last column the script reads
const NOT_AIRED = '—'; // Last aired, for a show with nothing aired yet
const NO_IMDB = 'none'; // IMDb ID, for a show IMDb doesn't list (so it isn't looked up every time)
const ROW_HEIGHT = 80;

const S = {
  watching: 'Watching', following: 'Following', finished: 'Finished',
  onHold: 'On hold', watchlist: 'Watchlist', dropped: 'Dropped',
};

/**
 * Fixes for shows whose TVmaze episode list is wrong or out of order, keyed by TVmaze show ID.
 *   order:    TVmaze episode IDs in the order to watch them. Episodes are renumbered to match.
 *   airdates: air dates for episodes TVmaze has no date for, as 'YYYY-MM-DD'.
 * To find episode IDs: https://api.tvmaze.com/shows/<show ID>/episodes
 */
const EPISODE_FIXES = {
  // Freaks and Geeks: story (DVD and streaming) order, including the three episodes that first aired on Fox Family.
  755: {
    order: [66710, 66711, 66712, 66713, 66714, 66715, 66716, 66717, 66718,
            66719, 66720, 66721, 66722, 66723, 66724, 66725, 66726, 66727],
    airdates: { 66713: '2000-09-05', 66723: '2000-10-10', 66724: '2000-10-17' },
  },
};

// The "Add a show" box on the Dashboard: B9 (merged B9:F9), status in H9, message in J9.
const ADD = { row: 9, col: 2, status: 'H9', message: 'J9' };

// The Calendar tab: goal rows, their columns, the month picker, and hidden helper cells.
const CAL = {
  firstRow: 5, lastRow: 14,
  show: 2, goal: 3, target: 4, start: 5, status: 6, id: 11,
  month: 'C16', months: 'G2:G13', // the month picker, and the list it picks from (on the Plan tab)
};
const GOAL = { by: 'Finish by', pace: 'Pace', time: 'Time per day', casual: 'Casual', then: 'Then' };
const CASUAL_PER_DAY = 1;
const PLAN_DAYS_MAX = 730; // never plan more than two years out
const AIR_DAYS = 120; // how far ahead to show new episodes of shows you're Watching or Following

// IMDb: how many shows to update each night, and how much votes count when sorting (see imdbScore).
const RATINGS_PER_NIGHT = 60;

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('TV Tracker')
    .addItem('Fill in details for new shows', 'fillMissing')
    .addItem('Refresh air dates now', 'refreshAiring')
    .addItem('Re-plan calendar now', 'replanCalendar')
    .addSubMenu(
      ui.createMenu('Sort Shows')
        .addItem('By status (Watching first)', 'sortByStatus')
        .addItem('Favorites first', 'sortByFavorite')
        .addItem('By IMDb rating (best first)', 'sortByImdb')
        .addItem('By title (A–Z)', 'sortByTitle')
        .addItem('By most recent air date', 'sortByLastAired')
        .addItem('By length (longest first)', 'sortByLengthLongest')
        .addItem('By length (shortest first)', 'sortByLengthShortest'),
    )
    .addSubMenu(
      ui.createMenu('IMDb ratings')
        .addItem('Set OMDb key…', 'setOmdbKey')
        .addItem('Update all ratings now', 'updateAllRatings'),
    )
    .addSeparator()
    .addItem('Repair automation', 'setUp')
    .addToUi();
}

/** Installs the edit trigger and the nightly jobs. Safe to run any time. */
function setUp() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('refreshAiring').timeBased().everyDays(1).atHour(4).create();
  ScriptApp.newTrigger('updateRatings').timeBased().everyDays(1).atHour(5).create();
  ss.toast('Automation is on.', 'TV Tracker', 5);
}

// ---------- edits ----------

function handleEdit(e) {
  try {
    const action = editAction(e);
    if (!action) return;
    // One change at a time: a quick second tick of Log, or a nightly job writing at the same moment,
    // waits its turn instead of both reading the same Watched count.
    withLock(action, 20000);
  } catch (err) {
    console.error(err);
    SpreadsheetApp.getActive().toast(String(err.message || err), 'TV Tracker hit a problem', 8);
  }
}

/** Works out what an edit should do, without doing it. Returns a function, or null for edits to ignore. */
function editAction(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const name = sheet.getName();
  const row = range.getRow();
  const col = range.getColumn();
  const lastRow = row + range.getNumRows() - 1;
  const lastCol = col + range.getNumColumns() - 1;

  if (name === CALENDAR) {
    // Any change to the goals (typing, pasting or clearing several cells) re-plans the calendar.
    const touches = lastRow >= CAL.firstRow && row <= CAL.lastRow && lastCol >= CAL.show && col <= CAL.start;
    return touches ? () => planCalendar() : null;
  }
  if (name === DASHBOARD) {
    return row === ADD.row && col === ADD.col && e.value ? () => addFromDashboard(sheet, e.value) : null;
  }
  if (name !== SHOWS || row < 2) return null;
  if (lastRow > row || lastCol > col) return null; // pastes and fills are left alone

  if (col === COL.title && e.value) return () => onTitleEdit(sheet, row, e.value);
  if (col === COL.log && e.value === 'TRUE') return () => logEpisode(sheet, row);
  if (col === COL.status) return () => onStatusEdit(sheet, row, e.value);
  return null;
}

function onTitleEdit(sheet, row, title) {
  if (!title || sheet.getRange(row, COL.id).getValue()) return;
  const info = findShow(title);
  const titleCell = sheet.getRange(row, COL.title);
  if (!info) {
    titleCell.setNote("Couldn't find this show on TVmaze. Check the spelling, then retype the title.");
    return;
  }
  const existing = findRowById(sheet, info.id);
  if (existing && existing !== row) {
    titleCell.setNote(`${info.name} is already on your list, in row ${existing}.`);
    return;
  }
  titleCell.clearNote();
  writeShow(sheet, row, info, sheet.getRange(row, COL.status).getValue() || S.watchlist);
}

function logEpisode(sheet, row) {
  const logCell = sheet.getRange(row, COL.log);
  logCell.setValue(false);
  const status = sheet.getRange(row, COL.status).getValue();
  if (status !== S.watching && status !== S.following) return;
  const title = sheet.getRange(row, COL.title).getValue();
  const watchedCell = sheet.getRange(row, COL.watched);
  const total = Number(sheet.getRange(row, COL.episodes).getValue()) || 0;
  if (!total) {
    toast(`No episodes of ${title} have aired yet.`);
    return;
  }
  const watched = Math.min((Number(watchedCell.getValue()) || 0) + 1, total);
  watchedCell.setValue(watched);
  if (watched < total) return;

  // That was the last aired episode.
  if (sheet.getRange(row, COL.airing).getValue() === 'Ended') {
    sheet.getRange(row, COL.status).setValue(S.finished);
    stopTracking(sheet, row);
    sheet.getRange(row, COL.finished).setValue(today());
    toast(`You finished ${title}! Tick ⭐ if it's a favorite.`);
    return;
  }
  logCell.removeCheckboxes(); // nothing new to log until the next episode airs
  if (status === S.watching) {
    sheet.getRange(row, COL.status).setValue(S.following);
    toast(`You're caught up on ${title}, so it's now Following. New episodes get a Log box and go on the Calendar.`);
  } else {
    toast(`You're caught up on ${title}.`);
  }
}

function onStatusEdit(sheet, row, status) {
  if (status === S.finished || status === S.following) status = fixSeenItAll(sheet, row, status);
  const id = sheet.getRange(row, COL.id).getValue();

  if (status === S.watching) {
    sheet.getRange(row, COL.log).insertCheckboxes();
    const watchedCell = sheet.getRange(row, COL.watched);
    if (watchedCell.getValue() === '') watchedCell.setValue(0);
    const info = id && showDetails(id);
    if (info) startTracking(info);
    return;
  }
  if (status === S.following) {
    const total = sheet.getRange(row, COL.episodes).getValue();
    if (total) sheet.getRange(row, COL.watched).setValue(total);
    sheet.getRange(row, COL.log).removeCheckboxes().clearContent();
    const info = id && showDetails(id);
    if (info) startTracking(info);
    return;
  }
  stopTracking(sheet, row);
  if (status === S.finished) {
    const total = sheet.getRange(row, COL.episodes).getValue();
    if (total) sheet.getRange(row, COL.watched).setValue(total);
    const finished = sheet.getRange(row, COL.finished);
    if (!finished.getValue()) finished.setValue(today());
  }
}

/**
 * Finished is for shows that have ended and Following is for shows still airing, the same rule the
 * Dashboard and the nightly refresh follow. Swaps a mismatched pick and says so. Returns the status used.
 */
function fixSeenItAll(sheet, row, status) {
  const airing = sheet.getRange(row, COL.airing).getValue();
  if (!airing) return status; // no TVmaze details yet
  const fitting = airing === 'Ended' ? S.finished : S.following;
  if (status === fitting) return status;
  sheet.getRange(row, COL.status).setValue(fitting);
  const title = sheet.getRange(row, COL.title).getValue();
  toast(fitting === S.following
    ? `${title} is still airing, so it's Following. It becomes Finished by itself when the show ends.`
    : `${title} has ended, so it's Finished.`);
  return fitting;
}

/** Loads the episode list (for Next up) and upcoming air dates (for the Calendar) of a Watching/Following show. */
function startTracking(info) {
  saveEpisodes(info.id, info.name, info.episodes);
  saveAirDates(info);
}

/** Removes the Log checkbox, episode list and upcoming air dates (only Watching and Following shows need them). */
function stopTracking(sheet, row) {
  sheet.getRange(row, COL.log).removeCheckboxes().clearContent();
  const id = sheet.getRange(row, COL.id).getValue();
  if (!id) return;
  saveEpisodes(id, '', []);
  replacePlanRows((r) => !(r[1] === 'air' && String(r[3]) === String(id)), []);
}

function addFromDashboard(dash, value) {
  if (!value) return;
  const message = dash.getRange(ADD.message);
  const status = dash.getRange(ADD.status).getValue() || S.watchlist;
  dash.getRange(ADD.row, ADD.col).clearContent();
  message.setValue(`Looking up "${value}"…`);
  SpreadsheetApp.flush();

  const info = findShow(value);
  if (!info) {
    message.setValue(`Couldn't find "${value}" on TVmaze. Check the spelling and try again.`);
    return;
  }
  const shows = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const existing = findRowById(shows, info.id);
  if (existing) {
    message.setValue(`${info.name} is already on your list (${shows.getRange(existing, COL.status).getValue()}).`);
    return;
  }
  const used = addShow(shows, info, status);
  const detail = [info.year, info.network].filter(String).join(', ');
  message.setValue(`Added ${info.name}${detail ? ` (${detail})` : ''} as ${used}.`);
}

/** Adds a show in the first free row of Shows. Returns the status actually used. */
function addShow(shows, info, status) {
  const row = firstEmptyRow(shows);
  setTitle(shows.getRange(row, COL.title), info.name);
  return writeShow(shows, row, info, status);
}

// ---------- menu actions ----------

/** Fills in details for any rows that have a title but no TVmaze ID yet. */
function fillMissing() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, LAST_COL).getValues();
  let filled = 0;
  rows.forEach((r, i) => {
    const title = r[COL.title - 1];
    if (!title || r[COL.id - 1]) return;
    const row = i + 2;
    const info = findShow(title);
    if (info) {
      writeShow(sheet, row, info, r[COL.status - 1] || S.watchlist);
      filled++;
    } else {
      sheet.getRange(row, COL.title).setNote("Couldn't find this show on TVmaze. Check the spelling.");
    }
    Utilities.sleep(400);
  });
  toast(`Filled in ${filled} show${filled === 1 ? '' : 's'}.`);
}

function replanCalendar() {
  withLock(() => {
    planCalendar();
    toast('Calendar re-planned.');
  }, 20000);
}

// ---------- nightly refresh ----------

/**
 * Updates episode counts and air dates for shows still airing (and any you're Watching), then re-plans the
 * calendar.
 *
 * The slow part, asking TVmaze about each show, runs without holding the lock, so your edits still go through
 * while it runs. Then it re-reads the sheet and matches rows by TVmaze ID before writing anything, so a sort
 * or a status change made in the meantime is never overwritten or put on the wrong row.
 */
function refreshAiring() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, LAST_COL).getValues();
  const started = Date.now();
  const fresh = {}; // TVmaze ID → summarize() result

  for (const r of rows) {
    if (Date.now() - started > 4 * 60 * 1000) break; // leave time to write and plan, under the 6-minute limit
    const id = r[COL.id - 1];
    if (!id || !needsRefresh(r) || fresh[id]) continue;
    const info = showDetails(id);
    Utilities.sleep(400);
    if (info) fresh[id] = info;
  }

  withLock(() => {
    const n = sheet.getLastRow() - 1;
    if (n < 1) return;
    const now = sheet.getRange(2, 1, n, LAST_COL).getValues();
    const todayDate = today();
    const lists = {};
    const tracked = new Set();
    const air = [];
    now.forEach((r) => {
      const id = r[COL.id - 1];
      const info = id && fresh[id];
      if (info) applyRefresh(r, info, todayDate);
      if (!id || !isTracked(r[COL.status - 1])) return;
      tracked.add(String(id));
      if (info) {
        lists[id] = { title: info.name, episodes: info.episodes };
        air.push(info);
      }
    });

    const block = (from, to) => now.map((r) => r.slice(from - 1, to));
    sheet.getRange(2, COL.status, n, 1).setValues(block(COL.status, COL.status));
    sheet.getRange(2, COL.episodes, n, 2).setValues(block(COL.episodes, COL.length));
    sheet.getRange(2, COL.finished, n, 1).setValues(block(COL.finished, COL.finished));
    sheet.getRange(2, COL.seasons, n, 4).setValues(block(COL.seasons, COL.lastAired));
    syncLogBoxes(sheet, now);
    // Also clears out episode lists left behind by shows you've since deleted or stopped watching.
    writeEpisodes(lists, tracked);
    // Upcoming episodes: replace those of the shows just fetched, keep those of tracked shows not reached
    // this time, and drop everything else (shows no longer tracked, days long gone).
    const fetched = new Set(air.map((i) => String(i.id)));
    const oldest = dayNumber(todayDate) - 62;
    replacePlanRows(
      (r) => r[1] !== 'air' || (tracked.has(String(r[3])) && !fetched.has(String(r[3])) && dayNumber(r[0]) >= oldest),
      [].concat(...air.map(airRows)),
    );
    planCalendar();
  }, 60000);
}

/** Shows that can still change: anything not ended, plus anything you're Watching. */
function needsRefresh(r) {
  return r[COL.airing - 1] !== 'Ended' || r[COL.status - 1] === S.watching;
}

/** Watching and Following shows keep an episode list and their upcoming air dates. */
function isTracked(status) {
  return status === S.watching || status === S.following;
}

/** Writes fresh TVmaze info into one row (an array from getValues). Pure, so it can be tested. */
function applyRefresh(r, info, todayDate) {
  const wasFollowing = r[COL.status - 1] === S.following;
  const watchedAll = Number(r[COL.watched - 1]) >= info.aired;
  r[COL.episodes - 1] = info.aired;
  r[COL.length - 1] = info.length;
  r[COL.seasons - 1] = info.seasons;
  r[COL.airing - 1] = info.status;
  r[COL.nextAirs - 1] = info.nextAirs ? toDate(info.nextAirs) : '';
  r[COL.lastAired - 1] = info.lastAired ? toDate(info.lastAired) : NOT_AIRED;
  // Following a show that has now ended, with nothing left to watch → Finished.
  if (wasFollowing && info.status === 'Ended' && watchedAll) {
    r[COL.status - 1] = S.finished;
    if (!r[COL.finished - 1]) r[COL.finished - 1] = todayDate;
  }
  return r;
}

/** Whether a row should have a Log checkbox: always when Watching, when Following only if a new episode is out. */
function wantsLogBox(r) {
  const status = r[COL.status - 1];
  if (status === S.watching) return true;
  return status === S.following && Number(r[COL.watched - 1]) < Number(r[COL.episodes - 1]);
}

/** Adds and removes Log checkboxes to match wantsLogBox, touching only the cells that need it. */
function syncLogBoxes(sheet, rows) {
  const cells = sheet.getRange(2, COL.log, rows.length, 1);
  const rules = cells.getDataValidations();
  rows.forEach((r, i) => {
    const rule = rules[i][0];
    const has = !!rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
    const wants = wantsLogBox(r);
    if (has === wants) return;
    const cell = sheet.getRange(i + 2, COL.log);
    if (wants) cell.insertCheckboxes();
    else cell.removeCheckboxes().clearContent();
  });
}

// ---------- sorting ----------

const STATUS_ORDER = [S.watching, S.following, S.onHold, S.watchlist, S.finished, S.dropped];
function sortByStatus() { sortShows((r) => rank(STATUS_ORDER, r[COL.status - 1]), 'status'); }
/** Starred shows first, each half in status order. */
function sortByFavorite() {
  sortShows((r) => (r[COL.fav - 1] === true ? 0 : 100) + rank(STATUS_ORDER, r[COL.status - 1]), 'favorites first');
}
function sortByImdb() {
  sortShows((r) => {
    const score = imdbScore(r[COL.imdb - 1], r[COL.votes - 1]);
    return score === null ? Number.MAX_SAFE_INTEGER : -score;
  }, 'IMDb rating');
}
function sortByTitle() { sortShows(() => 0, 'title'); }
function sortByLastAired() {
  sortShows((r) => {
    const d = r[COL.lastAired - 1];
    return d instanceof Date ? -d.getTime() : Number.MAX_SAFE_INTEGER;
  }, 'most recent air date');
}
function sortByLengthLongest() {
  sortShows((r) => (typeof r[COL.length - 1] === 'number' ? -r[COL.length - 1] : Number.MAX_SAFE_INTEGER), 'length (longest first)');
}
function sortByLengthShortest() {
  sortShows((r) => (typeof r[COL.length - 1] === 'number' ? r[COL.length - 1] : Number.MAX_SAFE_INTEGER), 'length (shortest first)');
}

function rank(order, value) {
  const i = order.indexOf(value);
  return i === -1 ? order.length : i;
}

/** "The Office" sorts under O, like a library shelf. */
function titleKey(title) {
  return String(title).trim().toLowerCase().replace(/^(the|a|an) /, '');
}

/** Sort keys for each row: the sort's own key, then title. Empty rows always go to the bottom. */
function sortKeys(rows, keyFn) {
  return rows.map((r) => (r[COL.title - 1] === ''
    ? [Number.MAX_SAFE_INTEGER, '￿']
    : [keyFn(r), titleKey(r[COL.title - 1])]));
}

/** Sorts every show row by key, then title, using two temporary columns removed afterwards. */
function sortShows(keyFn, label) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  withLock(() => {
    const last = sheet.getLastRow();
    if (last < 3) return;
    const n = last - 1;
    const keys = sortKeys(sheet.getRange(2, 1, n, LAST_COL).getValues(), keyFn);
    const keyCol = sheet.getMaxColumns() + 1;
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 2);
    try {
      sheet.getRange(2, keyCol, n, 2).setValues(keys);
      sheet.getRange(2, 1, n, keyCol + 1).sort([{ column: keyCol, ascending: true }, { column: keyCol + 1, ascending: true }]);
    } finally {
      sheet.deleteColumns(keyCol, 2);
    }
    toast(`Sorted by ${label}.`);
  }, 20000);
}

// ---------- writing to the sheet ----------

/** Writes a title as plain text, so "12 12 12" or "1883" isn't turned into a date or number. */
function setTitle(cell, title) {
  cell.setNumberFormat('@').setValue(String(title));
}

/** Fills in a show's row. Returns the status actually used. */
function writeShow(sheet, row, info, status) {
  const titleCell = sheet.getRange(row, COL.title);
  if (typeof titleCell.getValue() !== 'string') setTitle(titleCell, info.name);
  // Finished is for ended shows; a show still airing that you've seen all of is Following.
  const ended = info.status === 'Ended';
  if (status === S.finished && !ended) status = S.following;
  if (status === S.following && ended) status = S.finished;
  // Status dropdown and ⭐ checkbox; copied from row 2 in case this row is new and doesn't have them.
  sheet.getRange(2, COL.status, 1, 2)
    .copyTo(sheet.getRange(row, COL.status, 1, 2), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  sheet.getRange(row, COL.status).setValue(status);
  sheet.getRange(row, COL.episodes, 1, 2).setValues([[info.aired, info.length]]);
  sheet.getRange(row, COL.network, 1, 10).setValues([[
    info.network, info.year, info.genres.join(', '), info.seasons, info.status,
    info.nextAirs ? toDate(info.nextAirs) : '', info.lastAired ? toDate(info.lastAired) : NOT_AIRED,
    info.runtime, info.id, info.poster,
  ]]);
  // Poster, Next up and Progress are formulas; copy them from row 2 in case this row lost them.
  [COL.poster, COL.next, COL.progress].forEach((c) =>
    sheet.getRange(2, c).copyTo(sheet.getRange(row, c), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false),
  );
  sheet.setRowHeight(row, ROW_HEIGHT);
  writeImdb(sheet, row, info.imdbId);

  const logCell = sheet.getRange(row, COL.log);
  if (status === S.watching) {
    logCell.insertCheckboxes();
    if (sheet.getRange(row, COL.watched).getValue() === '') sheet.getRange(row, COL.watched).setValue(0);
    startTracking(info);
    return status;
  }
  // A new row can pick up a Log checkbox from the row next to it; only Watching shows get one up front.
  logCell.removeCheckboxes();
  if (status === S.finished || status === S.following) {
    sheet.getRange(row, COL.watched).setValue(info.aired);
    if (status === S.finished && !sheet.getRange(row, COL.finished).getValue()) {
      sheet.getRange(row, COL.finished).setValue(today());
    }
    if (status === S.following) startTracking(info);
  }
  return status;
}

/** Replaces this show's rows on the Episodes tab (Next up looks them up there). Pass [] to remove them. */
function saveEpisodes(id, title, episodes) {
  writeEpisodes({ [id]: { title, episodes } }, null);
}

/**
 * Rewrites the Episodes tab in one go.
 *   lists:   { TVmaze ID: { title, episodes } } — each show's rows are replaced by these ([] removes them).
 *   keepIds: if given, a Set of TVmaze IDs (as text); rows for any other show are dropped.
 */
function writeEpisodes(lists, keepIds) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(EPISODES);
  const last = sheet.getLastRow();
  const existing = last > 1 ? sheet.getRange(2, 1, last - 1, 5).getValues() : [];
  const kept = keepEpisodeRows(existing, lists, keepIds);
  const added = [];
  Object.keys(lists).forEach((id) => {
    const { title, episodes } = lists[id];
    episodes.forEach((e) => added.push([`${id}|${e.n}`, title, e.code, `${e.code} · ${e.name}`, e.airdate ? toDate(e.airdate) : '']));
  });
  if (!added.length && kept.length === existing.length) return; // nothing to change
  const all = kept.concat(added);

  if (last > 1) sheet.getRange(2, 1, last - 1, 5).clearContent();
  if (!all.length) return;
  if (sheet.getMaxRows() < all.length + 1) sheet.insertRowsAfter(sheet.getMaxRows(), all.length + 1 - sheet.getMaxRows());
  sheet.getRange(2, 1, all.length, 2).setNumberFormat('@'); // keys and titles stay text
  sheet.getRange(2, 1, all.length, 5).setValues(all);
}

/** The Episodes rows to keep: not being replaced, and (if keepIds is given) for a show in keepIds. Pure. */
function keepEpisodeRows(existing, lists, keepIds) {
  return existing.filter((r) => {
    if (!r[0]) return false;
    const id = String(r[0]).split('|')[0];
    return !(id in lists) && (!keepIds || keepIds.has(id));
  });
}

function findRowById(sheet, id) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const ids = sheet.getRange(2, COL.id, last - 1, 1).getValues();
  const i = ids.findIndex(([v]) => Number(v) === Number(id));
  return i === -1 ? 0 : i + 2;
}

function firstEmptyRow(sheet) {
  const last = Math.max(sheet.getLastRow(), 2);
  const titles = sheet.getRange(2, COL.title, last - 1, 1).getValues();
  const i = titles.findIndex(([t]) => t === '');
  if (i !== -1) return i + 2;
  if (last < sheet.getMaxRows()) return last + 1;
  // Every row is used. Add one inside the list rather than below it: the status and ⭐ colors only reach
  // the bottom row of the list, and a row inserted inside it is included in them.
  sheet.insertRowBefore(last);
  return last;
}

// ---------- calendar ----------

/**
 * Re-plans the Calendar from the goals at the top of the tab and what you've logged so far, and writes each
 * goal's progress next to it. Call while holding the lock.
 */
function planCalendar() {
  const ss = SpreadsheetApp.getActive();
  const cal = ss.getSheetByName(CALENDAR);
  if (!cal) return;
  const shows = ss.getSheetByName(SHOWS);
  const n = CAL.lastRow - CAL.firstRow + 1;
  const goalCells = cal.getRange(CAL.firstRow, CAL.show, n, CAL.start - CAL.show + 1);
  const goalRows = goalCells.getValues();
  const idCells = cal.getRange(CAL.firstRow, CAL.id, n, 1);
  const ids = idCells.getValues();
  const todayNum = dayNumber(today());

  // Match each goal's show to a row on Shows, adding it to the list if it isn't there yet.
  const showRows = shows.getLastRow() > 1 ? shows.getRange(2, 1, shows.getLastRow() - 1, LAST_COL).getValues() : [];
  const goals = goalRows.map((g, i) => {
    const text = String(g[0]).trim();
    const goal = { row: CAL.firstRow + i, text, type: String(g[1]).trim(), target: g[2], start: g[3] };
    if (!text) { ids[i][0] = ''; return goal; }
    const found = resolveGoalShow(shows, showRows, text, ids[i][0]);
    if (!found) { ids[i][0] = ''; goal.error = `Couldn't find "${text}" on TVmaze. Check the spelling.`; return goal; }
    ids[i][0] = found.id;
    if (found.name !== text) goalRows[i][0] = found.name;
    const info = episodeList(found.id);
    if (!info) { goal.error = "Couldn't reach TVmaze for this show. It will try again tonight."; return goal; }
    const r = showRows[found.index];
    const watched = r[COL.status - 1] === S.finished ? info.episodes.length : Number(r[COL.watched - 1]) || 0;
    goal.show = { id: found.id, title: found.name, status: r[COL.status - 1], index: found.index,
      eps: info.episodes.slice(watched), runtime: info.runtime };
    return goal;
  });

  const plan = planGoals(goals.map((g) => Object.assign({}, g, {
    target: g.type === GOAL.by ? toDayNumber(g.target) : Number(g.target),
    start: toDayNumber(g.start),
  })), todayNum, (d) => Utilities.formatDate(fromDayNumber(d), sheetZone(), 'MMM d'));

  // Start a show (set it to Watching) on its first planned day.
  goals.forEach((g) => {
    if (!g.show) return;
    const first = plan.firstDay[g.show.id];
    if (first === undefined || first > todayNum) return;
    const row = findRowById(shows, g.show.id); // by ID: adding a show can shift rows
    if (!row || ![S.watchlist, S.onHold, S.dropped, ''].includes(shows.getRange(row, COL.status).getValue())) return;
    shows.getRange(row, COL.status).setValue(S.watching);
    onStatusEdit(shows, row, S.watching);
    toast(`${g.show.title} starts today on your Calendar, so it's now Watching.`);
  });

  goalCells.offset(0, 0, n, 1).setValues(goalRows.map((g) => [g[0]]));
  idCells.setValues(ids);
  cal.getRange(CAL.firstRow, CAL.status, n, 1).setValues(goals.map((g) => [plan.status[g.row] || '']));
  replacePlanRows((r) => r[1] !== 'plan', plan.items.map((it) => [fromDayNumber(it.day), 'plan', it.text, it.id]));
  keepMonthPicker(ss, cal);
}

/**
 * Finds a goal's show on the Shows tab: by its remembered TVmaze ID if the title still matches, else by title,
 * else by searching TVmaze, adding it as Watchlist if it isn't on the list. Returns { id, name, index } or null.
 */
function resolveGoalShow(shows, showRows, text, rememberedId) {
  const key = titleKey(text);
  const byId = (id) => showRows.findIndex((r) => String(r[COL.id - 1]) === String(id));
  if (rememberedId) {
    const i = byId(rememberedId);
    if (i !== -1 && titleKey(showRows[i][COL.title - 1]) === key) return { id: rememberedId, name: String(showRows[i][COL.title - 1]), index: i };
  }
  let i = showRows.findIndex((r) => r[COL.id - 1] && titleKey(r[COL.title - 1]) === key);
  if (i !== -1) return { id: showRows[i][COL.id - 1], name: String(showRows[i][COL.title - 1]), index: i };

  const info = findShow(text);
  if (!info) return null;
  i = byId(info.id);
  if (i === -1) {
    addShow(shows, info, S.watchlist);
    toast(`Added ${info.name} to your Shows as Watchlist.`);
    const row = findRowById(shows, info.id);
    showRows.length = 0;
    shows.getRange(2, 1, shows.getLastRow() - 1, LAST_COL).getValues().forEach((r) => showRows.push(r));
    i = row - 2;
  }
  return { id: info.id, name: String(showRows[i][COL.title - 1]), index: i };
}

/** A show's aired episodes with runtimes, cached for six hours so re-planning on every edit stays quick. */
function episodeList(id) {
  const cache = CacheService.getScriptCache();
  const key = `eps:${id}`;
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const info = showDetails(id);
  if (!info) return null;
  const out = { runtime: Number(info.runtime) || 30,
    episodes: info.episodes.map((e) => ({ s: e.season, e: e.number, m: e.runtime })) };
  const json = JSON.stringify(out);
  if (json.length < 90000) cache.put(key, json, 6 * 60 * 60);
  return out;
}

/**
 * Lays out every goal's remaining episodes day by day. Pure, so it can be tested.
 *   goals: in sheet order, each { row, text, type, target, start, error?, show?: { id, title, eps, runtime } }
 *          where target is a day number (Finish by), episodes a day (Pace) or minutes a day (Time per day),
 *          start is a day number or NaN, and eps are the episodes left to watch: { s, e, m (minutes) }.
 *   today: a day number. fmt: day number → short date text.
 * Returns { items: [{ day, text, id }], status: { row: text }, firstDay: { id: day } }.
 */
function planGoals(goals, today, fmt) {
  const status = {};
  const firstDay = {};
  const items = [];
  const busy = {}; // day → episodes planned by dated goals (Casual fills only free days)
  const chains = [];
  let cur = null;

  // Group rows into chains: a goal row, then any "Then" rows right under it.
  const BROKEN = {}; // stands in for a goal row with a problem, so the "Then" rows under it wait
  goals.forEach((g) => {
    if (!g.text) { cur = null; return; }
    if (g.type === GOAL.then) {
      if (!cur) { status[g.row] = 'A "Then" row goes right under the goal it follows.'; return; }
      if (cur === BROKEN) { status[g.row] = 'Waiting on the goal above.'; return; }
      if (g.error) { status[g.row] = g.error; return; }
      cur.parts.push(g);
      return;
    }
    cur = BROKEN;
    if (g.error) { status[g.row] = g.error; return; }
    if (!Object.values(GOAL).includes(g.type)) { status[g.row] = 'Pick a goal type.'; return; }
    cur = { type: g.type, target: g.target, start: Math.max(today, isFinite(g.start) ? g.start : today), parts: [g] };
    chains.push(cur);
  });

  const stream = (c) => [].concat(...c.parts.map((p) => p.show.eps.map((ep) => ({ p, ep }))));
  const place = (list, days) => list.forEach((x, j) => { x.day = days[j]; });
  const fail = (c, msg) => c.parts.forEach((p, i) => { status[p.row] = i ? 'Waiting on the goal above.' : msg; });

  const dated = chains.filter((c) => c.type !== GOAL.casual);
  const casual = chains.filter((c) => c.type === GOAL.casual);

  dated.forEach((c) => {
    const lead = c.parts[0].row;
    const list = stream(c);
    const left = list.length;
    if (!left) { status[lead] = 'All watched ✓'; return; }
    let days;
    if (c.type === GOAL.by) {
      if (!isFinite(c.target)) { fail(c, 'Type the date to finish by in the By column.'); return; }
      const span = c.target - c.start + 1;
      if (span < 1) { fail(c, `That date has passed, with ${left} episode${left === 1 ? '' : 's'} to go. Pick a new one.`); return; }
      days = list.map((_, j) => c.start + Math.floor((j * span) / left));
    } else if (c.type === GOAL.pace) {
      if (!(c.target > 0)) { fail(c, 'Type how many episodes a day in the By column.'); return; }
      days = list.map((_, j) => c.start + Math.floor(j / c.target));
    } else {
      if (!(c.target > 0)) { fail(c, 'Type how many minutes a day in the By column.'); return; }
      let mins = 0;
      days = list.map((x) => {
        const d = c.start + Math.floor(mins / c.target);
        mins += x.ep.m || x.p.show.runtime || 30;
        return d;
      });
    }
    if (days[days.length - 1] - today > PLAN_DAYS_MAX) { fail(c, 'That would take over two years. Try a faster pace.'); return; }
    place(list, days);
    days.forEach((d) => { busy[d] = (busy[d] || 0) + 1; });
    finishChain(c, list, today, fmt, status, items, firstDay);
  });

  let cursor = today;
  casual.forEach((c) => {
    const lead = c.parts[0].row;
    const list = stream(c);
    if (!list.length) { status[lead] = 'All watched ✓'; return; }
    let d = Math.max(cursor, c.start);
    let perDay = 0;
    const days = list.map(() => {
      while (busy[d] || perDay >= CASUAL_PER_DAY) { d++; perDay = 0; }
      perDay++;
      return d;
    });
    if (days[days.length - 1] - today > PLAN_DAYS_MAX) { status[lead] = 'That would take over two years at one a day.'; return; }
    place(list, days);
    days.forEach((x) => { busy[x] = (busy[x] || 0) + 1; });
    cursor = days[days.length - 1] + 1;
    finishChain(c, list, today, fmt, status, items, firstDay);
  });

  items.sort((a, b) => a.day - b.day);
  return { items, status, firstDay };
}

/** Writes a planned chain's calendar entries and the progress text beside each of its rows. */
function finishChain(c, list, today, fmt, status, items, firstDay) {
  // Calendar entries: one per show per day, e.g. "Avatar: The Last Airbender · S1 E3–E4".
  let run = null;
  const flush = () => { if (run) items.push({ day: run.day, id: run.p.show.id, text: `${run.p.show.title} · ${episodeRange(run.from, run.to)}` }); };
  list.forEach((x) => {
    if (run && run.day === x.day && run.p === x.p) { run.to = x.ep; return; }
    flush();
    run = { day: x.day, p: x.p, from: x.ep, to: x.ep };
  });
  flush();

  c.parts.forEach((p) => {
    const mine = list.filter((x) => x.p === p);
    if (!mine.length) { status[p.row] = 'Already watched ✓'; return; }
    if (firstDay[p.show.id] === undefined) firstDay[p.show.id] = mine[0].day;
    if (p !== c.parts[0]) {
      status[p.row] = `${mine.length} ep${mine.length === 1 ? '' : 's'} · ${fmt(mine[0].day)} – ${fmt(mine[mine.length - 1].day)}`;
    }
  });
  const lead = c.parts[0];
  const left = list.length;
  const end = list[left - 1].day;
  const span = end - Math.max(today, c.start) + 1;
  const rate = left / span;
  const pace = c.type === GOAL.casual ? 'one on free days'
    : rate >= 0.95 ? `about ${round1(rate)} a day` : `about ${round1(rate * 7)} a week`;
  const startText = list[0].day > today ? ` · starts ${fmt(list[0].day)}` : '';
  const mine = list.filter((x) => x.p === lead).length;
  const leadOnly = c.parts.length > 1 ? ` (${mine} of this show)` : '';
  status[lead.row] = `${left} ep${left === 1 ? '' : 's'} left${leadOnly} · ${pace}${startText} · done ${fmt(end)}`;
}

function round1(x) {
  return String(Math.round(x * 10) / 10);
}

/** "S1 E3", "S1 E3–E4" or "S1 E9 – S2 E1". */
function episodeRange(from, to) {
  if (from === to) return `S${from.s} E${from.e}`;
  if (from.s === to.s) return `S${from.s} E${from.e}–E${to.e}`;
  return `S${from.s} E${from.e} – S${to.s} E${to.e}`;
}

/** Upcoming episodes of a show as Plan rows, e.g. "12 12 12 · S1 E7 🆕" on the day it airs. */
function airRows(info) {
  const until = dayNumber(today()) + AIR_DAYS;
  return info.upcoming
    .filter((e) => toDayNumber(e.airdate) <= until)
    .map((e) => [toDate(e.airdate), 'air', `${info.name} · ${e.code} 🆕`, info.id]);
}

/** Replaces one show's upcoming episodes on the Plan tab. */
function saveAirDates(info) {
  replacePlanRows((r) => !(r[1] === 'air' && String(r[3]) === String(info.id)), airRows(info));
}

/**
 * Rewrites the hidden Plan tab (Date, Kind, Text, TVmaze ID), which the Calendar's month grid reads.
 * Keeps the rows keep(row) says to, adds the new ones, and sorts by day (air dates before the plan).
 */
function replacePlanRows(keep, added) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(PLAN);
  if (!sheet) return;
  const last = sheet.getLastRow();
  const existing = last > 1 ? sheet.getRange(2, 1, last - 1, 4).getValues().filter((r) => r[0] !== '') : [];
  const all = existing.filter(keep).concat(added)
    .map((r) => [dayNumber(r[0]) * 2 + (r[1] === 'air' ? 0 : 1), r]) // work out each day once, not per comparison
    .sort((a, b) => a[0] - b[0])
    .map((x) => x[1]);
  if (last > 1) sheet.getRange(2, 1, last - 1, 4).clearContent();
  if (!all.length) return;
  if (sheet.getMaxRows() < all.length + 1) sheet.insertRowsAfter(sheet.getMaxRows(), all.length + 1 - sheet.getMaxRows());
  sheet.getRange(2, 1, all.length, 4).setValues(all);
}

/** Once a month has passed, the month picker moves on to the current month. */
function keepMonthPicker(ss, cal) {
  const months = ss.getSheetByName(PLAN).getRange(CAL.months).getDisplayValues().map((r) => r[0]);
  const picker = cal.getRange(CAL.month).setNumberFormat('@'); // plain text, or "January 2027" turns into a date and fails the dropdown
  if (!months.includes(picker.getDisplayValue())) picker.setValue(months[0]);
}

// ---------- IMDb ratings (via OMDb) ----------

function omdbKey() {
  return PropertiesService.getScriptProperties().getProperty('OMDB_KEY') || '';
}

/** Menu: asks for the OMDb key, checks it works, saves it, and fetches every rating. */
function setOmdbKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('IMDb ratings',
    'Paste your free OMDb API key. Get one at omdbapi.com/apikey.aspx (choose FREE), then click the link in the email they send.',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  const test = fetchOmdb('tt0903747', key); // Breaking Bad
  if (test.error) {
    ui.alert('IMDb ratings', `That key didn't work: ${test.error}. If you just signed up, click the activation link in OMDb's email first.`, ui.ButtonSet.OK);
    return;
  }
  PropertiesService.getScriptProperties().setProperty('OMDB_KEY', key);
  toast('Key saved. Fetching IMDb ratings for every show, which takes a few minutes…');
  updateAllRatings();
}

function updateAllRatings() {
  updateRatings(true);
}

/**
 * Updates IMDb ratings and vote counts. Nightly it does the next RATINGS_PER_NIGHT shows, carrying on where it
 * left off last time; from the menu it does every show (or as many as fit in five minutes).
 */
function updateRatings(all) {
  all = all === true;
  const key = omdbKey();
  if (!key) {
    if (all) toast('Set your OMDb key first: TV Tracker → IMDb ratings → Set OMDb key.');
    return;
  }
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const n = sheet.getLastRow() - 1;
  if (n < 1) return;
  const rows = sheet.getRange(2, 1, n, LAST_COL).getValues();
  const props = PropertiesService.getScriptProperties();
  const pos = all ? 0 : (Number(props.getProperty('RATINGS_POS')) || 0) % n;
  const limit = all ? n : Math.min(RATINGS_PER_NIGHT, n);
  const started = Date.now();
  const results = {}; // TVmaze ID → [rating, votes, IMDb ID]
  let done = 0;
  let problem = '';

  for (; done < limit; done++) {
    if (Date.now() - started > 4.5 * 60 * 1000) break;
    const r = rows[(pos + done) % n];
    const id = r[COL.id - 1];
    if (!id) continue;
    let imdbId = r[COL.imdbId - 1];
    if (!imdbId) imdbId = fetchImdbId(id) || NO_IMDB;
    if (imdbId === NO_IMDB) { results[id] = ['', '', NO_IMDB]; continue; }
    const o = fetchOmdb(imdbId, key);
    if (o.error) { problem = o.error; break; }
    results[id] = [o.rating, o.votes, imdbId];
    Utilities.sleep(150);
  }
  if (!all) props.setProperty('RATINGS_POS', String((pos + done) % n));

  const count = Object.keys(results).length;
  if (count) {
    withLock(() => {
      const m = sheet.getLastRow() - 1;
      const ids = sheet.getRange(2, COL.id, m, 1).getValues();
      const block = sheet.getRange(2, COL.imdb, m, 3);
      const values = block.getValues();
      ids.forEach(([id], i) => { if (results[id]) values[i] = results[id]; });
      block.setValues(values);
    }, 60000);
  }
  if (problem) console.warn(`OMDb: ${problem}`);
  if (all) toast(problem ? `Updated ${count} ratings, then OMDb said: ${problem}` : `Updated IMDb ratings for ${count} shows.`);
}

/** Fills in the IMDb columns for one row, if there's a key. */
function writeImdb(sheet, row, imdbId) {
  const key = omdbKey();
  if (!imdbId) imdbId = NO_IMDB;
  let rating = '';
  let votes = '';
  if (key && imdbId !== NO_IMDB) {
    const o = fetchOmdb(imdbId, key);
    if (!o.error) { rating = o.rating; votes = o.votes; }
  }
  sheet.getRange(row, COL.imdb, 1, 3).setValues([[rating, votes, imdbId]]);
}

/** A show's IMDb ID from TVmaze, or '' if it has none. */
function fetchImdbId(tvmazeId) {
  const res = fetchJson(`${API}/shows/${tvmazeId}`);
  return res && res.externals && res.externals.imdb ? res.externals.imdb : '';
}

/** { rating, votes } from OMDb ('' when IMDb has no rating yet), or { error } when the key or quota is the problem. */
function fetchOmdb(imdbId, key) {
  const res = fetchJson(`${OMDB}/?i=${encodeURIComponent(imdbId)}&apikey=${encodeURIComponent(key)}`, true);
  if (!res) return { error: "couldn't reach OMDb" };
  return parseOmdb(res);
}

/** Pure, so it can be tested. */
function parseOmdb(res) {
  if (res.Response === 'False') {
    const msg = String(res.Error || 'unknown error');
    return /key|limit/i.test(msg) ? { error: msg } : { rating: '', votes: '' };
  }
  const rating = Number(res.imdbRating);
  const votes = Number(String(res.imdbVotes || '').replace(/,/g, ''));
  return { rating: isFinite(rating) && rating > 0 ? rating : '', votes: isFinite(votes) && votes > 0 ? votes : '' };
}

/**
 * The score shows are sorted by: the IMDb rating, pulled toward an average 7.0 when it has few votes, so a 9.1
 * from 200 votes doesn't beat a 9.0 from 500,000. (The same idea as IMDb's own Top 250.) null if unrated.
 */
function imdbScore(rating, votes) {
  if (typeof rating !== 'number' || !rating) return null;
  const v = Number(votes) || 0;
  const m = 10000;
  return (v * rating + m * 7.0) / (v + m);
}

// ---------- TVmaze ----------

function findShow(query) {
  return fetchShow(`/singlesearch/shows?q=${encodeURIComponent(query)}&embed[]=episodes&embed[]=nextepisode`);
}

function showDetails(id) {
  return fetchShow(`/shows/${id}?embed[]=episodes&embed[]=nextepisode`);
}

/** Fetches and summarizes one show. Returns null for no match. */
function fetchShow(path) {
  const show = fetchJson(API + path);
  return show ? summarize(show) : null;
}

/**
 * Fetches JSON, retrying when rate-limited, on server errors and on network blips. Returns null for a 404 or
 * other failure; with okOnError, also returns the body of a 401 (OMDb uses it to explain key problems).
 */
function fetchJson(url, okOnError) {
  for (let attempt = 0; attempt < 3; attempt++) {
    let res;
    try {
      res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    } catch (err) {
      console.warn(`Fetch failed: ${err}`); // network error or timeout (the URL isn't logged: it can hold a key)
      Utilities.sleep(2000 * (attempt + 1));
      continue;
    }
    const code = res.getResponseCode();
    if (code === 200 || (okOnError && code === 401)) {
      try { return JSON.parse(res.getContentText()); } catch (err) { return null; }
    }
    if (code !== 429 && code < 500) return null; // 404 = no match
    Utilities.sleep(2000 * (attempt + 1)); // rate limit or server error; wait and retry
  }
  return null;
}

function summarize(show, now) {
  now = now || Date.now();
  const embedded = show._embedded || {};
  let eps = (embedded.episodes || []).filter((e) => e.number != null);
  const fix = EPISODE_FIXES[show.id];
  if (fix) eps = applyEpisodeFix(eps, fix);
  // Once a show has ended, every episode on its list counts as aired, even ones TVmaze has no date for.
  const ended = show.status === 'Ended';
  const isAired = (e) => ended || (e.airstamp && Date.parse(e.airstamp) <= now);
  const aired = eps.filter(isAired);
  const runtime = show.runtime || show.averageRuntime || '';
  return {
    id: show.id,
    name: show.name,
    year: show.premiered ? show.premiered.slice(0, 4) : '',
    network: (show.network && show.network.name) || (show.webChannel && show.webChannel.name) || '',
    genres: show.genres || [],
    runtime,
    status: show.status,
    poster: show.image && show.image.medium ? show.image.medium.replace(/^http:/, 'https:') : '',
    imdbId: (show.externals && show.externals.imdb) || '',
    seasons: new Set(eps.map((e) => e.season)).size,
    aired: aired.length,
    // Total runtime of every aired episode in hours (show average where an episode has no runtime).
    length: aired.length
      ? Math.round((aired.reduce((sum, e) => sum + (e.runtime || runtime || 0), 0) / 60) * 10) / 10
      : '',
    nextAirs: embedded.nextepisode ? embedded.nextepisode.airdate : '',
    lastAired: aired.reduce((max, e) => (e.airdate && e.airdate > max ? e.airdate : max), ''),
    episodes: aired.map((e, i) => ({
      n: i + 1, code: `S${e.season} E${e.number}`, season: e.season, number: e.number, name: e.name,
      airdate: e.airdate, runtime: e.runtime || runtime || 30,
    })),
    upcoming: eps.filter((e) => !isAired(e) && e.airdate)
      .map((e) => ({ code: `S${e.season} E${e.number}`, airdate: e.airdate })),
  };
}

/** Fills in missing air dates, then puts the episodes in the fix's order and renumbers them within each season. */
function applyEpisodeFix(eps, fix) {
  const dates = fix.airdates || {};
  let list = eps.map((e) => (dates[e.id] && !e.airdate
    ? Object.assign({}, e, { airdate: dates[e.id], airstamp: `${dates[e.id]}T00:00:00Z` })
    : e));
  if (fix.order) {
    const pos = (e) => { const i = fix.order.indexOf(e.id); return i === -1 ? fix.order.length : i; };
    list = list.slice().sort((a, b) => pos(a) - pos(b));
    const counts = {};
    list = list.map((e) => {
      counts[e.season] = (counts[e.season] || 0) + 1;
      return Object.assign({}, e, { number: counts[e.season] });
    });
  }
  return list;
}

// ---------- dates ----------
//
// The script and the sheet each have their own time zone, and they can differ. A date made at midnight in the
// script's zone shows up in the sheet as the evening before, so every date has to be made at midnight in the
// SHEET's zone.

let sheetZone_ = null;
function sheetZone() {
  if (!sheetZone_) sheetZone_ = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return sheetZone_;
}

/** "2026-10-20" → that day at midnight in the sheet's time zone. */
function toDate(ymd) {
  return Utilities.parseDate(ymd, sheetZone(), 'yyyy-MM-dd');
}

/** Today's date in the sheet's time zone, at midnight. */
function today() {
  return toDate(Utilities.formatDate(new Date(), sheetZone(), 'yyyy-MM-dd'));
}

/** A date nudged to the nearest midnight in the sheet's time zone (10pm the night before → that day). */
function nearestDay(d) {
  return toDate(Utilities.formatDate(new Date(d.getTime() + 12 * 60 * 60 * 1000), sheetZone(), 'yyyy-MM-dd'));
}

// Day numbers (days since 1970-01-01) make date arithmetic safe from time zones and daylight saving.

/** A sheet date (or 'YYYY-MM-DD') → its day number, as the sheet sees it. */
function dayNumber(d) {
  const ymd = typeof d === 'string' ? d : Utilities.formatDate(nearestDay(d), sheetZone(), 'yyyy-MM-dd');
  const [y, m, day] = ymd.split('-').map(Number);
  return Date.UTC(y, m - 1, day) / 86400000;
}

/** Like dayNumber, but NaN for anything that isn't a date (a blank cell, or text). */
function toDayNumber(v) {
  if (v instanceof Date) return dayNumber(v);
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return dayNumber(v);
  return NaN;
}

/** A day number → that day at midnight in the sheet's time zone. */
function fromDayNumber(n) {
  return toDate(new Date(n * 86400000).toISOString().slice(0, 10));
}

/**
 * One-time repair, safe to run again: earlier versions saved dates at midnight in the script's time zone, which
 * the sheet shows as the day before. This moves every date on Shows (Finished on, Next airs, Last aired) and
 * Episodes (Aired) to the right day.
 */
function repairDates() {
  const ss = SpreadsheetApp.getActive();
  let fixed = 0;
  const repair = (range) => {
    const values = range.getValues();
    let changed = false;
    values.forEach((r) => r.forEach((v, i) => {
      if (!(v instanceof Date)) return;
      const d = nearestDay(v);
      if (d.getTime() !== v.getTime()) { r[i] = d; changed = true; fixed++; }
    }));
    if (changed) range.setValues(values);
  };
  withLock(() => {
    const shows = ss.getSheetByName(SHOWS);
    const n = shows.getLastRow() - 1;
    if (n > 0) [COL.finished, COL.nextAirs, COL.lastAired].forEach((c) => repair(shows.getRange(2, c, n, 1)));
    const eps = ss.getSheetByName(EPISODES);
    if (eps.getLastRow() > 1) repair(eps.getRange(2, 5, eps.getLastRow() - 1, 1));
  }, 30000);
  toast(`Fixed ${fixed} date${fixed === 1 ? '' : 's'}.`);
}

// ---------- small helpers ----------

/** Runs fn while holding the document lock, so the script's own changes never overlap. */
function withLock(fn, waitMs) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(waitMs)) {
    toast('TV Tracker is busy with another change. Try again in a moment.');
    return;
  }
  try {
    fn();
  } finally {
    lock.releaseLock();
  }
}

function toast(msg) {
  SpreadsheetApp.getActive().toast(msg, 'TV Tracker', 6);
}
