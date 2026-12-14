/**
 * Dino's TV Tracker — automation for the Google Sheet (v2, Dec 2026).
 *
 * Install: in the sheet, Extensions → Apps Script. Select everything in the editor, paste this whole file over it,
 * and click Save. That's it — the edit and nightly triggers you already have keep working.
 * (If anything ever stops running on its own: TV Tracker menu → Repair automation.)
 *
 * What it does:
 *   - Dashboard → Add a show: type a name, press Enter. The poster and details fill in on Shows.
 *     Typing a title into an empty row of Shows works too.
 *   - Tick Log on a show you're Watching: Watched goes up by one and Next up moves on.
 *     Log the last aired episode and the show moves on by itself:
 *       ended show   → Finished (and Finished on gets today's date)
 *       still airing → Caught up
 *   - Changing Status:
 *       Watching           → adds the Log checkbox and loads its episode list
 *       Caught up/Finished → marks every aired episode watched
 *       anything else      → removes the Log checkbox and its episode list
 *   - Every night at ~4am: refreshes episode counts and air dates for shows still airing.
 *     A Caught up show whose run has ended (and you've seen it all) becomes Finished.
 *   - Ratings (S+ to F) and Tags need no script: pick from the dropdowns and the Tiers tab updates itself.
 *
 * Show data comes from TVmaze (https://www.tvmaze.com/api), which is free and needs no key.
 */

const SHOWS = 'Shows';
const EPISODES = 'Episodes';
const DASHBOARD = 'Dashboard';
const API = 'https://api.tvmaze.com';

// Columns on the Shows tab (1 = A). Yours on the left, TVmaze data on the right.
const COL = {
  title: 1, poster: 2, status: 3, rating: 4, tags: 5, next: 6, log: 7, progress: 8, watched: 9, episodes: 10,
  length: 11, seen: 12, finished: 13, network: 14, year: 15, genres: 16, seasons: 17, airing: 18, nextAirs: 19,
  lastAired: 20, mins: 21, id: 22, posterUrl: 23,
};
const LAST_COL = COL.posterUrl;
const NOT_AIRED = '—'; // Last aired, for a show with nothing aired yet
const ROW_HEIGHT = 80;

const S = {
  watching: 'Watching', caughtUp: 'Caught up', finished: 'Finished',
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

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('TV Tracker')
    .addItem('Fill in details for new shows', 'fillMissing')
    .addItem('Refresh air dates now', 'refreshAiring')
    .addSubMenu(
      ui.createMenu('Sort Shows')
        .addItem('By status (Watching first)', 'sortByStatus')
        .addItem('By rating (S+ first)', 'sortByRating')
        .addItem('By title (A–Z)', 'sortByTitle')
        .addItem('By most recent air date', 'sortByLastAired')
        .addItem('By length (longest first)', 'sortByLengthLongest')
        .addItem('By length (shortest first)', 'sortByLengthShortest'),
    )
    .addSeparator()
    .addItem('Repair automation', 'setUp')
    .addToUi();
}

/** Installs the edit trigger and the nightly refresh. Safe to run any time. */
function setUp() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('refreshAiring').timeBased().everyDays(1).atHour(4).create();
  ss.toast('Automation is on.', 'TV Tracker', 5);
}

// ---------- edits ----------

function handleEdit(e) {
  try {
    const range = e.range;
    const sheet = range.getSheet();
    const row = range.getRow();
    const col = range.getColumn();

    if (sheet.getName() === DASHBOARD) {
      if (row === ADD.row && col === ADD.col) addFromDashboard(sheet, e.value);
      return;
    }
    if (sheet.getName() !== SHOWS || row < 2) return;
    if (range.getNumRows() > 1 || range.getNumColumns() > 1) return; // pastes and fills are left alone

    if (col === COL.title) onTitleEdit(sheet, row, e.value);
    else if (col === COL.log && e.value === 'TRUE') logEpisode(sheet, row);
    else if (col === COL.status) onStatusEdit(sheet, row, e.value);
  } catch (err) {
    console.error(err);
    SpreadsheetApp.getActive().toast(String(err.message || err), 'TV Tracker hit a problem', 8);
  }
}

function onTitleEdit(sheet, row, title) {
  if (!title || sheet.getRange(row, COL.id).getValue()) return;
  const info = findShow(title);
  const titleCell = sheet.getRange(row, COL.title);
  if (!info) {
    titleCell.setNote("Couldn't find this show on TVmaze. Check the spelling, then retype the title.");
    return;
  }
  titleCell.clearNote();
  writeShow(sheet, row, info, sheet.getRange(row, COL.status).getValue() || S.watchlist);
}

function logEpisode(sheet, row) {
  const watchedCell = sheet.getRange(row, COL.watched);
  const total = Number(sheet.getRange(row, COL.episodes).getValue()) || 0;
  let watched = (Number(watchedCell.getValue()) || 0) + 1;
  if (total) watched = Math.min(watched, total);
  watchedCell.setValue(watched);
  sheet.getRange(row, COL.log).setValue(false);
  if (!total || watched < total) return;

  // That was the last aired episode.
  const title = sheet.getRange(row, COL.title).getValue();
  const ended = sheet.getRange(row, COL.airing).getValue() === 'Ended';
  const status = ended ? S.finished : S.caughtUp;
  sheet.getRange(row, COL.status).setValue(status);
  leaveWatching(sheet, row);
  if (ended) {
    sheet.getRange(row, COL.finished).setValue(today());
    toast(`You finished ${title}! Pick a Rating for it.`);
  } else {
    toast(`You're caught up on ${title}. New episodes will show on the Dashboard.`);
  }
}

function onStatusEdit(sheet, row, status) {
  if (status === S.watching) {
    sheet.getRange(row, COL.log).insertCheckboxes();
    const watchedCell = sheet.getRange(row, COL.watched);
    if (watchedCell.getValue() === '') watchedCell.setValue(0);
    const id = sheet.getRange(row, COL.id).getValue();
    if (id) {
      const info = showDetails(id);
      if (info) saveEpisodes(id, info.name, info.episodes);
    }
    return;
  }
  leaveWatching(sheet, row);
  if (status === S.finished || status === S.caughtUp) {
    const total = sheet.getRange(row, COL.episodes).getValue();
    if (total) sheet.getRange(row, COL.watched).setValue(total);
  }
  if (status === S.finished) {
    const finished = sheet.getRange(row, COL.finished);
    if (!finished.getValue()) finished.setValue(today());
  }
}

/** Removes the Log checkbox and the show's episode list (only shows you're Watching need them). */
function leaveWatching(sheet, row) {
  sheet.getRange(row, COL.log).removeCheckboxes().clearContent();
  const id = sheet.getRange(row, COL.id).getValue();
  if (id) saveEpisodes(id, '', []);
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
  const row = firstEmptyRow(shows);
  setTitle(shows.getRange(row, COL.title), info.name);
  const used = writeShow(shows, row, info, status);
  const detail = [info.year, info.network].filter(String).join(', ');
  message.setValue(`Added ${info.name}${detail ? ` (${detail})` : ''} as ${used}.`);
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

// ---------- nightly refresh ----------

/**
 * Updates episode counts and air dates for shows still airing (and any you're Watching), reading and
 * writing each column block once instead of cell by cell.
 */
function refreshAiring() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
    const last = sheet.getLastRow();
    if (last < 2) return;
    const n = last - 1;
    const rows = sheet.getRange(2, 1, n, LAST_COL).getValues();
    const started = Date.now();
    let changed = false;

    rows.forEach((r) => {
      if (Date.now() - started > 5 * 60 * 1000) return; // stay under the 6-minute script limit
      const id = r[COL.id - 1];
      if (!id || !needsRefresh(r)) return;
      const info = showDetails(id);
      Utilities.sleep(400);
      if (!info) return;
      applyRefresh(r, info, today());
      changed = true;
      if (r[COL.status - 1] === S.watching) saveEpisodes(id, info.name, info.episodes);
    });
    if (!changed) return;

    const block = (from, to) => rows.map((r) => r.slice(from - 1, to));
    sheet.getRange(2, COL.status, n, 1).setValues(block(COL.status, COL.status));
    sheet.getRange(2, COL.episodes, n, 2).setValues(block(COL.episodes, COL.length));
    sheet.getRange(2, COL.finished, n, 1).setValues(block(COL.finished, COL.finished));
    sheet.getRange(2, COL.seasons, n, 4).setValues(block(COL.seasons, COL.lastAired));
  } finally {
    lock.releaseLock();
  }
}

/** Shows that can still change: anything not ended, plus anything you're Watching. */
function needsRefresh(r) {
  return r[COL.airing - 1] !== 'Ended' || r[COL.status - 1] === S.watching;
}

/** Writes fresh TVmaze info into one row (an array from getValues). Pure, so it can be tested. */
function applyRefresh(r, info, todayDate) {
  const wasCaughtUp = r[COL.status - 1] === S.caughtUp;
  const watchedAll = Number(r[COL.watched - 1]) >= info.aired;
  r[COL.episodes - 1] = info.aired;
  r[COL.length - 1] = info.length;
  r[COL.seasons - 1] = info.seasons;
  r[COL.airing - 1] = info.status;
  r[COL.nextAirs - 1] = info.nextAirs ? toDate(info.nextAirs) : '';
  r[COL.lastAired - 1] = info.lastAired ? toDate(info.lastAired) : NOT_AIRED;
  // Caught up on a show that has now ended, with nothing left to watch → Finished.
  if (wasCaughtUp && info.status === 'Ended' && watchedAll) {
    r[COL.status - 1] = S.finished;
    if (!r[COL.finished - 1]) r[COL.finished - 1] = todayDate;
  }
  return r;
}

// ---------- sorting ----------

const STATUS_ORDER = [S.watching, S.caughtUp, S.onHold, S.watchlist, S.finished, S.dropped];
const RATING_ORDER = ['S+', 'S', 'A', 'B', 'C', 'D', 'F'];

function sortByStatus() { sortShows((r) => rank(STATUS_ORDER, r[COL.status - 1]), 'status'); }
function sortByRating() { sortShows((r) => rank(RATING_ORDER, r[COL.rating - 1]), 'rating'); }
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
  return String(title).toLowerCase().replace(/^(the|a|an) /, '');
}

/** Sorts every show row by key, then title, using two temporary columns removed afterwards. */
function sortShows(keyFn, label) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const last = sheet.getLastRow();
  if (last < 3) return;
  const n = last - 1;
  const rows = sheet.getRange(2, 1, n, LAST_COL).getValues();
  const keys = rows.map((r) => [keyFn(r), titleKey(r[COL.title - 1])]);
  const keyCol = sheet.getMaxColumns() + 1;
  sheet.insertColumnsAfter(sheet.getMaxColumns(), 2);
  try {
    sheet.getRange(2, keyCol, n, 2).setValues(keys);
    sheet.getRange(2, 1, n, keyCol + 1).sort([{ column: keyCol, ascending: true }, { column: keyCol + 1, ascending: true }]);
  } finally {
    sheet.deleteColumns(keyCol, 2);
  }
  toast(`Sorted by ${label}.`);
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
  // "Finished" only makes sense for an ended show; a show still airing is "Caught up".
  if (status === S.finished && info.status !== 'Ended') status = S.caughtUp;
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

  if (status === S.watching) {
    sheet.getRange(row, COL.log).insertCheckboxes();
    if (sheet.getRange(row, COL.watched).getValue() === '') sheet.getRange(row, COL.watched).setValue(0);
    saveEpisodes(info.id, info.name, info.episodes);
  } else if (status === S.finished || status === S.caughtUp) {
    sheet.getRange(row, COL.watched).setValue(info.aired);
    if (status === S.finished && !sheet.getRange(row, COL.finished).getValue()) {
      sheet.getRange(row, COL.finished).setValue(today());
    }
  }
  return status;
}

/** Replaces this show's rows on the Episodes tab (Next up looks them up there). Pass [] to remove them. */
function saveEpisodes(id, title, episodes) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(EPISODES);
  const last = sheet.getLastRow();
  const existing = last > 1 ? sheet.getRange(2, 1, last - 1, 5).getValues() : [];
  const prefix = `${id}|`;
  const kept = existing.filter((r) => r[0] && !String(r[0]).startsWith(prefix));
  if (!episodes.length && kept.length === existing.length) return; // nothing to remove
  const added = episodes.map((e) => [`${id}|${e.n}`, title, e.code, `${e.code} · ${e.name}`, e.airdate ? toDate(e.airdate) : '']);
  const all = kept.concat(added);

  if (last > 1) sheet.getRange(2, 1, last - 1, 5).clearContent();
  if (!all.length) return;
  if (sheet.getMaxRows() < all.length + 1) sheet.insertRowsAfter(sheet.getMaxRows(), all.length + 1 - sheet.getMaxRows());
  sheet.getRange(2, 1, all.length, 2).setNumberFormat('@'); // keys and titles stay text
  sheet.getRange(2, 1, all.length, 5).setValues(all);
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
  if (last >= sheet.getMaxRows()) sheet.insertRowAfter(last);
  return last + 1;
}

// ---------- TVmaze ----------

function findShow(query) {
  return fetchShow(`/singlesearch/shows?q=${encodeURIComponent(query)}&embed[]=episodes&embed[]=nextepisode`);
}

function showDetails(id) {
  return fetchShow(`/shows/${id}?embed[]=episodes&embed[]=nextepisode`);
}

function fetchShow(path) {
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = UrlFetchApp.fetch(API + path, { muteHttpExceptions: true });
    const code = res.getResponseCode();
    if (code === 200) return summarize(JSON.parse(res.getContentText()));
    if (code !== 429) return null; // 404 = no match
    Utilities.sleep(2000 * (attempt + 1)); // TVmaze rate limit; wait and retry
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
  const aired = eps.filter((e) => ended || (e.airstamp && Date.parse(e.airstamp) <= now));
  const latest = aired.reduce((max, e) => (e.airdate && e.airdate > max ? e.airdate : max), '');
  const previous = embedded.previousepisode ? embedded.previousepisode.airdate || '' : '';
  return {
    id: show.id,
    name: show.name,
    year: show.premiered ? show.premiered.slice(0, 4) : '',
    network: (show.network && show.network.name) || (show.webChannel && show.webChannel.name) || '',
    genres: show.genres || [],
    runtime: show.runtime || show.averageRuntime || '',
    status: show.status,
    poster: show.image && show.image.medium ? show.image.medium.replace(/^http:/, 'https:') : '',
    seasons: new Set(eps.map((e) => e.season)).size,
    aired: aired.length,
    // Total runtime of every aired episode in hours (show average where an episode has no runtime).
    length: aired.length
      ? Math.round((aired.reduce((sum, e) => sum + (e.runtime || show.runtime || show.averageRuntime || 0), 0) / 60) * 10) / 10
      : '',
    nextAirs: embedded.nextepisode ? embedded.nextepisode.airdate : '',
    lastAired: latest || previous,
    episodes: aired.map((e, i) => ({ n: i + 1, code: `S${e.season} E${e.number}`, name: e.name, airdate: e.airdate })),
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

// ---------- small helpers ----------

function toast(msg) {
  SpreadsheetApp.getActive().toast(msg, 'TV Tracker', 6);
}

function today() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/** "2026-10-20" → a date at local midnight (so it never shifts a day). */
function toDate(ymd) {
  const [y, m, d] = ymd.split('-').map(Number);
  return new Date(y, m - 1, d);
}
