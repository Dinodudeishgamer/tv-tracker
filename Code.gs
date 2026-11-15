/**
 * Dino's TV Tracker — automation for the Google Sheet.
 *
 * Setup (once, on a computer):
 *   1. In the sheet: Extensions → Apps Script. Delete the starter code and paste this whole file. Save.
 *   2. Pick "setUp" in the function dropdown at the top and click Run. Approve the permissions.
 *   3. Reload the sheet. A "TV Tracker" menu appears, and everything below runs on its own.
 *
 * What it does:
 *   - Type a show's name in Dashboard → Add a show (or in an empty row of Shows) and its poster and details fill in.
 *   - Tick Log on a show you're watching: Watched goes up by one and Next up moves on.
 *     Finishing the last episode of an ended show marks it Watched and fills in the date.
 *   - Changing a status to Watching adds the Log checkbox and loads its episodes; Watched fills in the finish date.
 *   - Every night it refreshes episode counts and air dates for shows that are still running.
 *   - Tiers (S+ to F) need no script: pick one from the Tier dropdown and the Tiers tab updates itself.
 *
 * Show data comes from TVmaze (https://www.tvmaze.com/api), which is free and needs no key.
 */

const SHOWS = 'Shows';
const EPISODES = 'Episodes';
const DASHBOARD = 'Dashboard';
const API = 'https://api.tvmaze.com';

// Columns on the Shows tab (1 = A).
const COL = {
  title: 1, poster: 2, status: 3, tier: 4, next: 5, log: 6, progress: 7, watched: 8, episodes: 9,
  length: 10, seen: 11, review: 12, finished: 13, network: 14, year: 15, genres: 16, seasons: 17,
  airing: 18, nextAirs: 19, mins: 20, id: 21, posterUrl: 22,
};
const ROW_HEIGHT = 86;

// The "Add a show" box on the Dashboard.
const ADD = { row: 9, col: 2, status: 'H9', message: 'J9' };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('TV Tracker')
    .addItem('Turn on automation', 'setUp')
    .addItem('Fill in details for new shows', 'fillMissing')
    .addItem('Refresh air dates now', 'refreshAiring')
    .addSeparator()
    .addSubMenu(
      SpreadsheetApp.getUi()
        .createMenu('Sort Shows')
        .addItem('By status (Watching first)', 'sortByStatus')
        .addItem('By tier (S+ first)', 'sortByTier')
        .addItem('By title (A–Z)', 'sortByTitle')
        .addItem('By next air date', 'sortByNextAirs')
        .addItem('By length (longest first)', 'sortByLengthLongest')
        .addItem('By length (shortest first)', 'sortByLengthShortest'),
    )
    .addToUi();
}

// ---------- sorting ----------

const STATUS_ORDER = ['Watching', 'Watchlist', 'Watched', 'Partial', 'Dropped'];
const TIER_ORDER = ['S+', 'S', 'A', 'B', 'C', 'D', 'F', 'Limited', 'Nostalgia', 'Shorts'];

function sortByStatus() {
  sortShows((r) => rank(STATUS_ORDER, r[COL.status - 1]), 'status');
}
function sortByTier() {
  sortShows((r) => rank(TIER_ORDER, r[COL.tier - 1]), 'tier');
}
function sortByTitle() {
  sortShows(() => 0, 'title');
}
function sortByNextAirs() {
  sortShows((r) => {
    const d = r[COL.nextAirs - 1];
    return d instanceof Date ? d.getTime() : Number.MAX_SAFE_INTEGER; // shows with no date go last
  }, 'next air date');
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

/** Sorts every show row by key, then by title. Uses two temporary columns that are removed afterwards. */
function sortShows(keyFn, label) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const titles = sheet.getRange(2, COL.title, sheet.getMaxRows() - 1, 1).getValues();
  let last = 0;
  titles.forEach(([t], i) => { if (t !== '') last = i + 1; });
  if (last < 2) return;

  const rows = sheet.getRange(2, 1, last, COL.posterUrl).getValues();
  const keys = rows.map((r) => [keyFn(r), titleKey(r[COL.title - 1])]);
  const keyCol = COL.posterUrl + 1;
  sheet.insertColumnsAfter(COL.posterUrl, 2);
  try {
    sheet.getRange(2, keyCol, last, 2).setValues(keys);
    sheet.getRange(2, 1, last, keyCol + 1).sort([{ column: keyCol, ascending: true }, { column: keyCol + 1, ascending: true }]);
  } finally {
    sheet.deleteColumns(keyCol, 2);
  }
  SpreadsheetApp.getActive().toast(`Sorted by ${label}.`, 'TV Tracker', 3);
}

/** Run once. Installs the edit trigger and the nightly refresh (safe to run again). */
function setUp() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('refreshAiring').timeBased().everyDays(1).atHour(4).create();
  ss.toast('Automation is on. New shows fill in by themselves and air dates refresh every night.', 'TV Tracker', 8);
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
  writeShow(sheet, row, info, sheet.getRange(row, COL.status).getValue() || 'Watchlist');
}

function logEpisode(sheet, row) {
  const watchedCell = sheet.getRange(row, COL.watched);
  const total = Number(sheet.getRange(row, COL.episodes).getValue()) || 0;
  let watched = (Number(watchedCell.getValue()) || 0) + 1;
  if (total) watched = Math.min(watched, total);
  watchedCell.setValue(watched);
  sheet.getRange(row, COL.log).setValue(false);

  if (total && watched >= total && sheet.getRange(row, COL.airing).getValue() === 'Ended') {
    sheet.getRange(row, COL.status).setValue('Watched');
    sheet.getRange(row, COL.finished).setValue(today());
    sheet.getRange(row, COL.log).removeCheckboxes();
    SpreadsheetApp.getActive().toast(`You finished ${sheet.getRange(row, COL.title).getValue()}! Give it a rating.`, 'TV Tracker', 6);
  }
}

function onStatusEdit(sheet, row, status) {
  const logCell = sheet.getRange(row, COL.log);
  if (status === 'Watching') {
    logCell.insertCheckboxes();
    const watchedCell = sheet.getRange(row, COL.watched);
    if (watchedCell.getValue() === '') watchedCell.setValue(0);
    const id = sheet.getRange(row, COL.id).getValue();
    if (id) {
      const info = showDetails(id);
      if (info) saveEpisodes(id, sheet.getRange(row, COL.title).getValue(), info.episodes);
    }
  } else {
    logCell.removeCheckboxes();
  }
  if (status === 'Watched') {
    const finished = sheet.getRange(row, COL.finished);
    if (!finished.getValue()) finished.setValue(today());
    const total = sheet.getRange(row, COL.episodes).getValue();
    if (total) sheet.getRange(row, COL.watched).setValue(total);
  }
}

function addFromDashboard(dash, value) {
  if (!value) return;
  const message = dash.getRange(ADD.message);
  const status = dash.getRange(ADD.status).getValue() || 'Watchlist';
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
  shows.getRange(row, COL.title).setValue(info.name);
  writeShow(shows, row, info, status);
  const detail = [info.year, info.network].filter(String).join(', ');
  message.setValue(`Added ${info.name}${detail ? ` (${detail})` : ''} as ${status}.`);
}

// ---------- menu actions and nightly refresh ----------

/** Fills in details for any rows that have a title but no TVmaze ID yet. */
function fillMissing() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
  const last = sheet.getLastRow();
  if (last < 2) return;
  const titles = sheet.getRange(2, COL.title, last - 1, 1).getValues();
  const ids = sheet.getRange(2, COL.id, last - 1, 1).getValues();
  let filled = 0;
  titles.forEach(([title], i) => {
    if (!title || ids[i][0]) return;
    const row = i + 2;
    const info = findShow(title);
    if (info) {
      writeShow(sheet, row, info, sheet.getRange(row, COL.status).getValue() || 'Watchlist');
      filled++;
    } else {
      sheet.getRange(row, COL.title).setNote("Couldn't find this show on TVmaze. Check the spelling.");
    }
    Utilities.sleep(400);
  });
  SpreadsheetApp.getActive().toast(`Filled in ${filled} show${filled === 1 ? '' : 's'}.`, 'TV Tracker', 5);
}

/** Updates episode counts and air dates for shows that are still running, and episodes for shows you're watching. */
function refreshAiring() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sheet = SpreadsheetApp.getActive().getSheetByName(SHOWS);
    const last = sheet.getLastRow();
    if (last < 2) return;
    const rows = sheet.getRange(2, 1, last - 1, COL.posterUrl).getValues();
    const started = Date.now();

    rows.forEach((r, i) => {
      if (Date.now() - started > 5 * 60 * 1000) return; // stay under the 6-minute script limit
      const id = r[COL.id - 1];
      const airing = r[COL.airing - 1];
      const status = r[COL.status - 1];
      if (!id || (airing === 'Ended' && status !== 'Watching')) return;

      const info = showDetails(id);
      Utilities.sleep(400);
      if (!info) return;
      const row = i + 2;
      sheet.getRange(row, COL.episodes, 1, 2).setValues([[info.aired, info.length]]);
      sheet.getRange(row, COL.seasons, 1, 3).setValues([[info.seasons, info.status, info.nextAirs ? toDate(info.nextAirs) : '']]);
      if (status === 'Watching') saveEpisodes(id, r[COL.title - 1], info.episodes);
    });
  } finally {
    lock.releaseLock();
  }
}

// ---------- writing to the sheet ----------

function writeShow(sheet, row, info, status) {
  sheet.getRange(row, COL.status).setValue(status);
  sheet.getRange(row, COL.episodes, 1, 2).setValues([[info.aired, info.length]]);
  sheet.getRange(row, COL.network, 1, 9).setValues([[
    info.network, info.year, info.genres.join(', '), info.seasons, info.status,
    info.nextAirs ? toDate(info.nextAirs) : '', info.runtime, info.id, info.poster,
  ]]);
  // Poster, Next up and Progress are formulas; copy them from row 2 in case this row lost them.
  [COL.poster, COL.next, COL.progress].forEach((c) =>
    sheet.getRange(2, c).copyTo(sheet.getRange(row, c), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false),
  );
  sheet.setRowHeight(row, ROW_HEIGHT);

  if (status === 'Watching') {
    sheet.getRange(row, COL.log).insertCheckboxes();
    if (sheet.getRange(row, COL.watched).getValue() === '') sheet.getRange(row, COL.watched).setValue(0);
    saveEpisodes(info.id, info.name, info.episodes);
  } else if (status === 'Watched') {
    sheet.getRange(row, COL.watched).setValue(info.aired);
    if (!sheet.getRange(row, COL.finished).getValue()) sheet.getRange(row, COL.finished).setValue(today());
  }
}

/** Replaces this show's rows on the Episodes tab (Next up on Shows looks them up there). */
function saveEpisodes(id, title, episodes) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(EPISODES);
  const last = sheet.getLastRow();
  const existing = last > 1 ? sheet.getRange(2, 1, last - 1, 5).getValues() : [];
  const prefix = `${id}|`;
  const kept = existing.filter((r) => r[0] && !String(r[0]).startsWith(prefix));
  const added = episodes.map((e) => [`${id}|${e.n}`, title, e.code, `${e.code} · ${e.name}`, e.airdate ? toDate(e.airdate) : '']);
  const all = kept.concat(added);

  if (last > 1) sheet.getRange(2, 1, last - 1, 5).clearContent();
  if (!all.length) return;
  if (sheet.getMaxRows() < all.length + 1) sheet.insertRowsAfter(sheet.getMaxRows(), all.length + 1 - sheet.getMaxRows());
  sheet.getRange(2, 1, all.length, 1).setNumberFormat('@'); // keys stay text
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

function summarize(show) {
  const now = Date.now();
  const embedded = show._embedded || {};
  const eps = (embedded.episodes || []).filter((e) => e.number != null);
  const aired = eps.filter((e) => e.airstamp && Date.parse(e.airstamp) <= now);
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
    episodes: aired.map((e, i) => ({ n: i + 1, code: `S${e.season} E${e.number}`, name: e.name, airdate: e.airdate })),
  };
}

// ---------- dates ----------

function today() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/** "2026-10-20" → a date at local midnight (so it never shifts a day). */
function toDate(ymd) {
  const [y, m, d] = ymd.split('-').map(Number);
  return new Date(y, m - 1, d);
}
