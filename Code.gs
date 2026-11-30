/*
 * Wirtschaft zum Grünen Baum / Grüner Böögg — Apps Script Backend
 * CLv1.003 — Phase 1 + Rezepte + deleteEventRow
 *
 * ACHTUNG: Komplett neue API. Alte Frontend-Calls (getAll, upsert, update)
 * funktionieren NICHT mehr. Frontend-Umstellung in Phase 2.
 *
 * Datenmodell:
 *   Tab "Kontakte"           — Stammdaten pro Person, event-unabhängig
 *   Tab "Events"             — Registry aller Events (key, name, datum, aktiv)
 *   Tab "Anmeldungen_<key>"  — pro Event+Jahr ein Tab mit Event-Daten
 *   Tab "Settings"           — globale Settings
 *   Tab "Settings_<key>"     — event-spezifische Settings
 *   Tab "Wishes"             — Wunschliste (global)
 *
 * Sheet-Switch: USE_TEST_SHEET unten im Code, oder per
 *   PropertiesService.getScriptProperties().setProperty('USE_TEST_SHEET','true')
 * im Apps-Script-Editor überschreibbar (Project Settings > Script Properties).
 */

// ─── Konfiguration ────────────────────────────────────────────────────────

const SHEET_ID_PROD = '1u31CdcQt4BFJkpZDC5_ShIzkHcHh23bJBt2L8mTDOgc';
const SHEET_ID_TEST = '1NP5llgg-jNO3E8qim9TCmtQKgnYi4fCL0FUJVWjSXaQ';
const USE_TEST_SHEET_DEFAULT = true;  // ← Phase 1 baut gegen Test-Sheet

const SECRET_TOKEN = 'oEmhvp6yDaS7XVAp3q2MyhsELMClhtq-';

function getSheetId_() {
  const override = PropertiesService.getScriptProperties().getProperty('USE_TEST_SHEET');
  const useTest = (override !== null && override !== undefined && override !== '')
    ? (override === 'true')
    : USE_TEST_SHEET_DEFAULT;
  return useTest ? SHEET_ID_TEST : SHEET_ID_PROD;
}

function openSheet_() {
  return SpreadsheetApp.openById(getSheetId_());
}

// ─── Tab-Namen ────────────────────────────────────────────────────────────

const TAB_KONTAKTE = 'Kontakte';
const TAB_EVENTS   = 'Events';
const TAB_SETTINGS = 'Settings';
const TAB_WISHES   = 'Wishes';

const SETTINGS_PREFIX   = 'Settings_';      // Settings_gb_2026
const ANMELDUNGEN_PREFIX = 'Anmeldungen_';  // Anmeldungen_gb_2026

// ─── Spalten ──────────────────────────────────────────────────────────────

const K_COL = {
  id:         1,  // A
  vorname:    2,  // B
  nachname:   3,  // C
  mobile:     4,  // D
  email:      5,  // E
  admin_notiz:6,  // F
  created:    7,  // G
};
const K_HEADERS = ['ID', 'Vorname', 'Nachname', 'Mobile', 'Email', 'Admin-Notiz', 'Erstellt'];

const E_COL = {
  contact_id:  1,  // A
  status:      2,  // B
  b_vorname:   3,  // C
  b_nachname:  4,  // D
  kinder:      5,  // E
  einladend:   6,  // F
  kommentar:   7,  // G
  noshow:      8,  // H
  updated:     9,  // I
};
const E_HEADERS = ['ContactID', 'Status', 'Begleitung Vorname', 'Begleitung Nachname',
                   'Kinder', 'Einladend', 'Kommentar', 'Noshow', 'Letzte Änderung'];

const EV_COL = {
  key:      1,  // A — z.B. "gb_2026"
  name:     2,  // B — z.B. "Grüner Baum 2026"
  brand:    3,  // C — "gb" | "boog"
  jahr:     4,  // D — 2026
  datum:    5,  // E — Datum des Events
  aktiv:    6,  // F — boolean (ist aktuell wählbar in Public?)
};
const EV_HEADERS = ['Key', 'Name', 'Brand', 'Jahr', 'Datum', 'Aktiv'];

// ─── Entry Points ─────────────────────────────────────────────────────────

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.token !== SECRET_TOKEN) return jsonResponse({ ok: false, error: 'Unauthorized' });

  const action = params.action || '';
  try {
    if (action === 'ping')              return jsonResponse({ ok: true, sheet: getSheetId_(), version: 'CLv1.003' });
    if (action === 'listEvents')        return jsonResponse({ ok: true, events: listEvents_() });
    if (action === 'getContactById')    return jsonResponse({ ok: true, contact: getContactById_(params.id) });
    if (action === 'getContactByName')  return jsonResponse({ ok: true, contact: getContactByName_(params.vorname, params.nachname) });
    if (action === 'getAllContacts')    return jsonResponse({ ok: true, contacts: getAllContacts_() });
    if (action === 'getEventRows')      return jsonResponse({ ok: true, rows: getEventRows_(params.eventKey) });
    if (action === 'getEventRow')       return jsonResponse({ ok: true, row: getEventRow_(params.eventKey, params.contactId) });
    if (action === 'getSettings')       return jsonResponse({ ok: true, settings: getSettings_(params.eventKey) });
    if (action === 'getWishes')         return jsonResponse({ ok: true, wishes: getAllWishes_() });
    if (action === 'getRecipes')        return jsonResponse({ ok: true, recipes: getAllRecipes_() });
    return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err), stack: err && err.stack });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.token !== SECRET_TOKEN) return jsonResponse({ ok: false, error: 'Unauthorized' });

    const action = body.action || '';
    if (action === 'saveContactStammdaten') return handleSaveContact_(body);
    if (action === 'deleteContact')         return handleDeleteContact_(body);
    if (action === 'mergeContacts')         return handleMergeContacts_(body);
    if (action === 'saveEventStatus')       return handleSaveEventStatus_(body);
    if (action === 'deleteEventRow')        return handleDeleteEventRow_(body);
    if (action === 'setNoshow')             return handleSetNoshow_(body);
    if (action === 'saveRecipe')            return handleSaveRecipe_(body);
    if (action === 'deleteRecipe')          return handleDeleteRecipe_(body);
    if (action === 'publicSubmit')          return handlePublicSubmit_(body);
    if (action === 'setSetting')            return handleSetSetting_(body);
    if (action === 'addWish')               return handleAddWish_(body);
    if (action === 'createEvent')           return handleCreateEvent_(body);
    if (action === 'replaceAllContacts')    return handleReplaceAllContacts_(body);
    if (action === 'replaceAllEventRows')   return handleReplaceAllEventRows_(body);
    return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err), stack: err && err.stack });
  }
}

// ─── Schema-Setup (idempotent, auch manuell aus Editor aufrufbar) ────────

function setupSchema() {
  const ss = openSheet_();
  ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  ensureTab_(ss, TAB_EVENTS,   EV_HEADERS);
  ensureTab_(ss, TAB_SETTINGS, ['Key', 'Value']);
  ensureTab_(ss, TAB_WISHES,   ['Timestamp', 'Wish']);
  return 'Schema OK on ' + ss.getName() + ' (' + getSheetId_() + ')';
}

function ensureTab_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  const isNew = !sheet;
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else if (sheet.getLastColumn() < headers.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  // Text-Format gezielt auf die Spalten, die Werte wie '+41...', '044...'
  // oder '=foo' enthalten können (verhindert Formel-/Date-Interpretation).
  // Booleans und echte Dates bleiben ohne @-Format.
  const textCols = TEXT_COLS_BY_TAB[name] || TEXT_COLS_BY_PREFIX_(name);
  if (textCols && textCols.length) {
    for (const col of textCols) {
      sheet.getRange(2, col, sheet.getMaxRows() - 1, 1).setNumberFormat('@');
    }
  }
  return sheet;
}

// Welche Spalten pro Tab müssen Text-Format haben?
const TEXT_COLS_BY_TAB = {
  // Kontakte: ID, Vorname, Nachname, Mobile, Email, Admin-Notiz
  //           (created darf echtes Datum sein)
  [TAB_KONTAKTE]: [K_COL.id, K_COL.vorname, K_COL.nachname, K_COL.mobile, K_COL.email, K_COL.admin_notiz],
  // Events-Registry: key, name, brand (jahr/datum/aktiv native)
  [TAB_EVENTS]:   [EV_COL.key, EV_COL.name, EV_COL.brand],
  // Settings/Wishes: beide Spalten als Text
  [TAB_SETTINGS]: [1, 2],
  [TAB_WISHES]:   [1, 2],
  // Rezepte: ID + Titel + Subtitel + Info + Zutaten + Zubereitung als Text
  ['Rezepte']:    [1, 2, 3, 4, 5, 6],
};

/*
 * appendRow-Ersatz, der VOR dem Schreiben die Text-Format-Spalten
 * dieser Zeile auf '@' setzt. appendRow() setzt den Wert und erst
 * danach wird unser Format wirksam — zu spät, '+41...' ist dann
 * schon als '#ERROR!' gespeichert und '0791...' als Zahl.
 */
function writeNewRow_(sheet, tabName, values) {
  const row = sheet.getLastRow() + 1;
  const textCols = TEXT_COLS_BY_TAB[tabName] || TEXT_COLS_BY_PREFIX_(tabName) || [];
  for (const col of textCols) {
    sheet.getRange(row, col).setNumberFormat('@');
  }
  sheet.getRange(row, 1, 1, values.length).setValues([values]);
  return row;
}

function TEXT_COLS_BY_PREFIX_(name) {
  // Anmeldungen_<key>: alle String-Spalten text (noshow bleibt bool)
  if (name.indexOf(ANMELDUNGEN_PREFIX) === 0) {
    return [E_COL.contact_id, E_COL.status, E_COL.b_vorname, E_COL.b_nachname,
            E_COL.kinder, E_COL.einladend, E_COL.kommentar];
  }
  // Settings_<key>: beide Spalten text
  if (name.indexOf(SETTINGS_PREFIX) === 0) return [1, 2];
  return null;
}

function ensureEventTab_(eventKey) {
  if (!eventKey) throw new Error('eventKey fehlt');
  const ss = openSheet_();
  // Event in Registry? sonst anlegen mit Minimaldaten
  const evSheet = ensureTab_(ss, TAB_EVENTS, EV_HEADERS);
  const hasEvent = listEvents_().some(e => e.key === eventKey);
  if (!hasEvent) {
    // Auto-parse "gb_2026" → brand=gb, jahr=2026
    const m = eventKey.match(/^([a-z]+)_(\d{4})$/i);
    const brand = m ? m[1].toLowerCase() : '';
    const jahr  = m ? parseInt(m[2], 10) : '';
    const name  = brand === 'gb' ? 'Grüner Baum ' + jahr
                : brand === 'boog' ? 'Grüner Böögg ' + jahr
                : eventKey;
    writeNewRow_(evSheet, TAB_EVENTS, [eventKey, name, brand, jahr, '', false]);
  }
  return ensureTab_(ss, ANMELDUNGEN_PREFIX + eventKey, E_HEADERS);
}

// ─── ID-Generator (8-char base62) ─────────────────────────────────────────

const B62 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';

function generateId_() {
  let id = '';
  const bytes = new Array(8);
  for (let i = 0; i < 8; i++) {
    bytes[i] = Math.floor(Math.random() * 62);
    id += B62.charAt(bytes[i]);
  }
  return id;
}

function generateUniqueId_(kontakteSheet) {
  const last = kontakteSheet.getLastRow();
  const existing = new Set();
  if (last > 1) {
    const ids = kontakteSheet.getRange(2, K_COL.id, last - 1, 1).getValues();
    for (const r of ids) existing.add((r[0] || '').toString());
  }
  for (let tries = 0; tries < 100; tries++) {
    const id = generateId_();
    if (!existing.has(id)) return id;
  }
  throw new Error('ID-Generierung fehlgeschlagen nach 100 Versuchen');
}

// ─── Events (Registry) ────────────────────────────────────────────────────

function listEvents_() {
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_EVENTS, EV_HEADERS);
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  const data = sheet.getRange(2, 1, last - 1, EV_HEADERS.length).getValues();
  return data.filter(r => (r[0] || '').toString().trim()).map(r => ({
    key:   (r[EV_COL.key - 1] || '').toString().trim(),
    name:  (r[EV_COL.name - 1] || '').toString().trim(),
    brand: (r[EV_COL.brand - 1] || '').toString().trim(),
    jahr:  r[EV_COL.jahr - 1] || '',
    datum: formatValue_(r[EV_COL.datum - 1]),
    aktiv: r[EV_COL.aktiv - 1] === true || r[EV_COL.aktiv - 1] === 'TRUE' || r[EV_COL.aktiv - 1] === 'true',
  }));
}

function handleCreateEvent_(body) {
  const key   = (body.key   || '').toString().trim();
  const name  = (body.name  || '').toString().trim();
  const brand = (body.brand || '').toString().trim();
  const jahr  = body.jahr;
  const datum = body.datum || '';
  const aktiv = body.aktiv === true;
  if (!key)  return jsonResponse({ ok: false, error: 'Key fehlt' });
  if (!name) return jsonResponse({ ok: false, error: 'Name fehlt' });

  const ss = openSheet_();
  const evSheet = ensureTab_(ss, TAB_EVENTS, EV_HEADERS);
  // Existiert schon?
  const existing = listEvents_().find(e => e.key === key);
  if (existing) return jsonResponse({ ok: false, error: 'Event "' + key + '" existiert bereits' });
  writeNewRow_(evSheet, TAB_EVENTS, [key, name, brand, jahr, datum, aktiv]);
  // Event-Tab anlegen
  ensureTab_(ss, ANMELDUNGEN_PREFIX + key, E_HEADERS);
  return jsonResponse({ ok: true, key: key });
}

// ─── Kontakte ─────────────────────────────────────────────────────────────

function getAllContacts_() {
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  const data = sheet.getRange(2, 1, last - 1, K_HEADERS.length).getValues();
  return data
    .map((r, i) => contactRowToObj_(r, i + 2))
    .filter(c => c && c.id);
}

function contactRowToObj_(r, rowIndex) {
  const id = (r[K_COL.id - 1] || '').toString().trim();
  if (!id) return null;
  return {
    _rowIndex: rowIndex,
    id:          id,
    vorname:     (r[K_COL.vorname - 1] || '').toString().trim(),
    nachname:    (r[K_COL.nachname - 1] || '').toString().trim(),
    mobile:      (r[K_COL.mobile - 1] || '').toString().trim(),
    email:       (r[K_COL.email - 1] || '').toString().trim(),
    admin_notiz: (r[K_COL.admin_notiz - 1] || '').toString(),
    created:     formatValue_(r[K_COL.created - 1]),
  };
}

function getContactById_(id) {
  if (!id) return null;
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const last = sheet.getLastRow();
  if (last <= 1) return null;
  const data = sheet.getRange(2, 1, last - 1, K_HEADERS.length).getValues();
  for (let i = 0; i < data.length; i++) {
    if ((data[i][K_COL.id - 1] || '').toString().trim() === id) {
      return contactRowToObj_(data[i], i + 2);
    }
  }
  return null;
}

function normalizeName_(s) {
  return (s || '').toString().trim().toLowerCase()
    .replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue').replace(/ß/g, 'ss');
}

function getContactByName_(vorname, nachname) {
  const vn = normalizeName_(vorname);
  const nn = normalizeName_(nachname);
  if (!vn || !nn) return null;
  const all = getAllContacts_();
  for (const c of all) {
    if (normalizeName_(c.vorname) === vn && normalizeName_(c.nachname) === nn) return c;
  }
  return null;
}

function handleSaveContact_(body) {
  const d = body.data || {};
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const now = new Date().toLocaleString('de-CH');

  // Update bestehender Kontakt?
  if (d.id) {
    const existing = getContactById_(d.id);
    if (!existing) return jsonResponse({ ok: false, error: 'Kontakt ' + d.id + ' nicht gefunden' });
    const row = existing._rowIndex;
    if (d.vorname    !== undefined) sheet.getRange(row, K_COL.vorname).setValue(d.vorname);
    if (d.nachname   !== undefined) sheet.getRange(row, K_COL.nachname).setValue(d.nachname);
    if (d.mobile     !== undefined) sheet.getRange(row, K_COL.mobile).setValue(d.mobile);
    if (d.email      !== undefined) sheet.getRange(row, K_COL.email).setValue(d.email);
    if (d.admin_notiz !== undefined) sheet.getRange(row, K_COL.admin_notiz).setValue(d.admin_notiz);
    return jsonResponse({ ok: true, action: 'updated', id: d.id });
  }

  // Neuen Kontakt anlegen
  const id = generateUniqueId_(sheet);
  writeNewRow_(sheet, TAB_KONTAKTE, [
    id,
    d.vorname     || '',
    d.nachname    || '',
    d.mobile      || '',
    d.email       || '',
    d.admin_notiz || '',
    now,
  ]);
  return jsonResponse({ ok: true, action: 'created', id: id });
}

function handleDeleteContact_(body) {
  const id = (body.id || '').toString().trim();
  if (!id) return jsonResponse({ ok: false, error: 'id fehlt' });
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const c = getContactById_(id);
  if (!c) return jsonResponse({ ok: false, error: 'Kontakt ' + id + ' nicht gefunden' });

  // Alle Event-Zeilen dieses Kontakts mitlöschen
  const events = listEvents_();
  let eventRowsDeleted = 0;
  for (const ev of events) {
    const evSheet = ss.getSheetByName(ANMELDUNGEN_PREFIX + ev.key);
    if (!evSheet) continue;
    const last = evSheet.getLastRow();
    if (last <= 1) continue;
    const ids = evSheet.getRange(2, E_COL.contact_id, last - 1, 1).getValues();
    // Von unten nach oben löschen, damit Indizes stabil bleiben
    for (let i = ids.length - 1; i >= 0; i--) {
      if ((ids[i][0] || '').toString().trim() === id) {
        evSheet.deleteRow(i + 2);
        eventRowsDeleted++;
      }
    }
  }
  sheet.deleteRow(c._rowIndex);
  return jsonResponse({ ok: true, action: 'deleted', id: id, eventRowsDeleted: eventRowsDeleted });
}

function handleMergeContacts_(body) {
  const keepId  = (body.keepId  || '').toString().trim();
  const mergeId = (body.mergeId || '').toString().trim();
  if (!keepId || !mergeId) return jsonResponse({ ok: false, error: 'keepId und mergeId nötig' });
  if (keepId === mergeId) return jsonResponse({ ok: false, error: 'IDs identisch' });

  const keep  = getContactById_(keepId);
  const merge = getContactById_(mergeId);
  if (!keep)  return jsonResponse({ ok: false, error: 'keep-Kontakt nicht gefunden' });
  if (!merge) return jsonResponse({ ok: false, error: 'merge-Kontakt nicht gefunden' });

  const ss = openSheet_();
  // Alle Event-Zeilen von mergeId → keepId umschreiben
  const events = listEvents_();
  let rewritten = 0;
  for (const ev of events) {
    const evSheet = ss.getSheetByName(ANMELDUNGEN_PREFIX + ev.key);
    if (!evSheet) continue;
    const last = evSheet.getLastRow();
    if (last <= 1) continue;
    const ids = evSheet.getRange(2, E_COL.contact_id, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if ((ids[i][0] || '').toString().trim() === mergeId) {
        evSheet.getRange(i + 2, E_COL.contact_id).setValue(keepId);
        rewritten++;
      }
    }
  }
  // merge-Kontakt löschen (direkt in Sheet, nicht über deleteContact, weil Event-Rows schon umgehängt)
  const kSheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  kSheet.deleteRow(merge._rowIndex);
  return jsonResponse({ ok: true, action: 'merged', kept: keepId, eventRowsRewritten: rewritten });
}

// ─── Event-Rows ───────────────────────────────────────────────────────────

function getEventRows_(eventKey) {
  if (!eventKey) throw new Error('eventKey fehlt');
  const ss = openSheet_();
  const evSheet = ensureTab_(ss, ANMELDUNGEN_PREFIX + eventKey, E_HEADERS);
  const last = evSheet.getLastRow();
  if (last <= 1) return [];
  const data = evSheet.getRange(2, 1, last - 1, E_HEADERS.length).getValues();

  // Kontakte laden für Join
  const contacts = {};
  for (const c of getAllContacts_()) contacts[c.id] = c;

  const out = [];
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    const cid = (r[E_COL.contact_id - 1] || '').toString().trim();
    if (!cid) continue;
    const c = contacts[cid];
    out.push({
      _rowIndex:   i + 2,
      contact_id:  cid,
      vorname:     c ? c.vorname : '',
      nachname:    c ? c.nachname : '',
      mobile:      c ? c.mobile : '',
      email:       c ? c.email : '',
      admin_notiz: c ? c.admin_notiz : '',
      status:      (r[E_COL.status - 1] || '').toString().trim(),
      b_vorname:   (r[E_COL.b_vorname - 1] || '').toString().trim(),
      b_nachname:  (r[E_COL.b_nachname - 1] || '').toString().trim(),
      kinder:      (r[E_COL.kinder - 1] || '').toString(),
      einladend:   (r[E_COL.einladend - 1] || '').toString().trim(),
      kommentar:   (r[E_COL.kommentar - 1] || '').toString(),
      noshow:      r[E_COL.noshow - 1] === true || r[E_COL.noshow - 1] === 'TRUE' || r[E_COL.noshow - 1] === 'true',
      updated:     formatValue_(r[E_COL.updated - 1]),
      _orphan:     !c,  // Event-Row ohne passenden Kontakt
    });
  }
  return out;
}

function getEventRow_(eventKey, contactId) {
  if (!eventKey || !contactId) return null;
  const rows = getEventRows_(eventKey);
  return rows.find(r => r.contact_id === contactId) || null;
}

function findEventRowIndex_(evSheet, contactId) {
  const last = evSheet.getLastRow();
  if (last <= 1) return -1;
  const ids = evSheet.getRange(2, E_COL.contact_id, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if ((ids[i][0] || '').toString().trim() === contactId) return i + 2;
  }
  return -1;
}

function handleSaveEventStatus_(body) {
  const eventKey  = (body.eventKey  || '').toString().trim();
  const contactId = (body.contactId || '').toString().trim();
  const d = body.data || {};
  if (!eventKey)  return jsonResponse({ ok: false, error: 'eventKey fehlt' });
  if (!contactId) return jsonResponse({ ok: false, error: 'contactId fehlt' });

  const ss = openSheet_();
  const evSheet = ensureEventTab_(eventKey);
  const now = new Date().toLocaleString('de-CH');

  let row = findEventRowIndex_(evSheet, contactId);
  if (row < 0) {
    // Neue Event-Zeile für diesen Kontakt
    const r = writeNewRow_(evSheet, ANMELDUNGEN_PREFIX + eventKey, [
      contactId,
      d.status     || '',
      d.b_vorname  || '',
      d.b_nachname || '',
      d.kinder     || '',
      d.einladend  || '',
      d.kommentar  || '',
      d.noshow === true,
      now,
    ]);
    return jsonResponse({ ok: true, action: 'inserted', row: r });
  }

  // Bestehende Zeile updaten — nur gelieferte Felder
  if (d.status     !== undefined) evSheet.getRange(row, E_COL.status).setValue(d.status);
  if (d.b_vorname  !== undefined) evSheet.getRange(row, E_COL.b_vorname).setValue(d.b_vorname);
  if (d.b_nachname !== undefined) evSheet.getRange(row, E_COL.b_nachname).setValue(d.b_nachname);
  if (d.kinder     !== undefined) evSheet.getRange(row, E_COL.kinder).setValue(d.kinder);
  if (d.einladend  !== undefined) evSheet.getRange(row, E_COL.einladend).setValue(d.einladend);
  if (d.kommentar  !== undefined) evSheet.getRange(row, E_COL.kommentar).setValue(d.kommentar);
  if (d.noshow     !== undefined) evSheet.getRange(row, E_COL.noshow).setValue(d.noshow === true);
  evSheet.getRange(row, E_COL.updated).setValue(now);
  return jsonResponse({ ok: true, action: 'updated', row: row });
}

function handleSetNoshow_(body) {
  const eventKey  = (body.eventKey  || '').toString().trim();
  const contactId = (body.contactId || '').toString().trim();
  const noshow    = body.noshow === true;
  if (!eventKey)  return jsonResponse({ ok: false, error: 'eventKey fehlt' });
  if (!contactId) return jsonResponse({ ok: false, error: 'contactId fehlt' });

  const ss = openSheet_();
  const evSheet = ensureEventTab_(eventKey);
  const row = findEventRowIndex_(evSheet, contactId);
  if (row < 0) return jsonResponse({ ok: false, error: 'Event-Zeile nicht gefunden' });
  evSheet.getRange(row, E_COL.noshow).setValue(noshow);
  evSheet.getRange(row, E_COL.updated).setValue(new Date().toLocaleString('de-CH'));
  return jsonResponse({ ok: true, noshow: noshow });
}

// ─── Public Submit (vom Anmelde-Formular) ────────────────────────────────

function handlePublicSubmit_(body) {
  const eventKey = (body.eventKey || '').toString().trim();
  const d = body.data || {};
  if (!eventKey) return jsonResponse({ ok: false, error: 'eventKey fehlt' });

  const ss = openSheet_();
  const kSheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const now = new Date().toLocaleString('de-CH');

  // 1. Kontakt bestimmen
  let contact = null;
  if (d.contactId) {
    contact = getContactById_(d.contactId);
    if (contact) {
      // Mobile/Email aktualisieren wenn mitgegeben und nicht leer
      if (d.mobile && d.mobile !== contact.mobile) {
        kSheet.getRange(contact._rowIndex, K_COL.mobile).setValue(d.mobile);
      }
      if (d.email && d.email !== contact.email) {
        kSheet.getRange(contact._rowIndex, K_COL.email).setValue(d.email);
      }
    }
  }
  if (!contact) {
    contact = getContactByName_(d.vorname, d.nachname);
  }
  if (!contact) {
    // Neuen Kontakt anlegen
    const id = generateUniqueId_(kSheet);
    const r = writeNewRow_(kSheet, TAB_KONTAKTE, [
      id,
      d.vorname  || '',
      d.nachname || '',
      d.mobile   || '',
      d.email    || '',
      '',
      now,
    ]);
    contact = { id: id, _rowIndex: r };
  }

  // 2. Status ableiten
  let status;
  if (d.typ === 'Absage')                     status = 'Abgemeldet';
  else if (d.typ === 'Solo')                  status = 'Angemeldet';
  else if (d.typ === 'MitBegleitung')         status = 'Angemeldet';
  else if (d.status)                          status = d.status;
  else                                        status = 'Angemeldet';

  // 3. Event-Zeile upserten
  const evSheet = ensureEventTab_(eventKey);
  let row = findEventRowIndex_(evSheet, contact.id);
  if (row < 0) {
    writeNewRow_(evSheet, ANMELDUNGEN_PREFIX + eventKey, [
      contact.id,
      status,
      d.typ === 'Solo' ? '' : (d.b_vorname  || ''),
      d.typ === 'Solo' ? '' : (d.b_nachname || ''),
      d.kinder    || '',
      d.einladend || '',
      d.kommentar || '',
      false,
      now,
    ]);
    return jsonResponse({ ok: true, action: 'inserted', contactId: contact.id });
  }
  // Update
  evSheet.getRange(row, E_COL.status).setValue(status);
  if (d.typ === 'Solo') {
    evSheet.getRange(row, E_COL.b_vorname).setValue('');
    evSheet.getRange(row, E_COL.b_nachname).setValue('');
  } else {
    if (d.b_vorname  !== undefined) evSheet.getRange(row, E_COL.b_vorname).setValue(d.b_vorname);
    if (d.b_nachname !== undefined) evSheet.getRange(row, E_COL.b_nachname).setValue(d.b_nachname);
  }
  evSheet.getRange(row, E_COL.kinder).setValue(d.kinder || '');
  if (d.einladend !== undefined) evSheet.getRange(row, E_COL.einladend).setValue(d.einladend);
  evSheet.getRange(row, E_COL.kommentar).setValue(d.kommentar || '');
  evSheet.getRange(row, E_COL.updated).setValue(now);
  return jsonResponse({ ok: true, action: 'updated', contactId: contact.id });
}

// ─── Settings (global + per Event) ───────────────────────────────────────

function getSettings_(eventKey) {
  const ss = openSheet_();
  const global = readKV_(ensureTab_(ss, TAB_SETTINGS, ['Key', 'Value']));
  if (!eventKey) return global;
  const evTab = SETTINGS_PREFIX + eventKey;
  const evSheet = ss.getSheetByName(evTab);
  const evSettings = evSheet ? readKV_(evSheet) : {};
  // Event-Settings überschreiben globale mit gleichem Key
  return Object.assign({}, global, evSettings);
}

function readKV_(sheet) {
  const last = sheet.getLastRow();
  if (last <= 1) return {};
  const data = sheet.getRange(2, 1, last - 1, 2).getValues();
  const out = {};
  for (const r of data) {
    const k = (r[0] || '').toString().trim();
    if (k) out[k] = formatValue_(r[1]);
  }
  return out;
}

function handleSetSetting_(body) {
  const key   = (body.key   || '').toString().trim();
  const value = (body.value || '').toString();
  const scope = (body.eventKey || '').toString().trim();  // leer = global
  if (!key) return jsonResponse({ ok: false, error: 'Key fehlt' });

  const ss = openSheet_();
  const tabName = scope ? (SETTINGS_PREFIX + scope) : TAB_SETTINGS;
  const sheet = ensureTab_(ss, tabName, ['Key', 'Value']);
  const last = sheet.getLastRow();
  let targetRow = -1;
  if (last > 1) {
    const keys = sheet.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if ((keys[i][0] || '').toString().trim() === key) { targetRow = i + 2; break; }
    }
  }
  if (targetRow > 0) {
    sheet.getRange(targetRow, 2).setNumberFormat('@').setValue(value);
  } else {
    const r = sheet.getLastRow() + 1;
    sheet.getRange(r, 1, 1, 2).setNumberFormat('@');
    sheet.getRange(r, 1).setValue(key);
    sheet.getRange(r, 2).setValue(value);
  }
  return jsonResponse({ ok: true, key: key, scope: scope || 'global' });
}

// ─── Wishes (global, unverändert) ────────────────────────────────────────

function getAllWishes_() {
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_WISHES, ['Timestamp', 'Wish']);
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  const data = sheet.getRange(2, 1, last - 1, 2).getValues();
  return data.map(r => ({
    timestamp: formatValue_(r[0]),
    text:      (r[1] || '').toString(),
  })).filter(w => w.text.trim());
}

function handleAddWish_(body) {
  const text = (body.text || '').toString().trim();
  if (!text) return jsonResponse({ ok: false, error: 'Text fehlt' });
  if (text.length > 500) return jsonResponse({ ok: false, error: 'Zu lang (max 500 Zeichen)' });
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_WISHES, ['Timestamp', 'Wish']);
  writeNewRow_(sheet, TAB_WISHES, [new Date().toLocaleString('de-CH'), text]);
  return jsonResponse({ ok: true });
}

// ─── Bulk-Replace (CSV-Import; später von Migration genutzt) ─────────────

function handleReplaceAllContacts_(body) {
  const rows = body.rows;
  if (!Array.isArray(rows)) return jsonResponse({ ok: false, error: 'rows fehlt oder kein Array' });
  const ss = openSheet_();
  const sheet = ensureTab_(ss, TAB_KONTAKTE, K_HEADERS);
  const last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, K_HEADERS.length).clearContent();
  if (rows.length === 0) return jsonResponse({ ok: true, rows: 0 });
  const data = rows.map(r => [
    (r.id || '').toString().trim() || generateId_(),
    r.vorname     || '',
    r.nachname    || '',
    r.mobile      || '',
    r.email       || '',
    r.admin_notiz || '',
    r.created     || new Date().toLocaleString('de-CH'),
  ]);
  sheet.getRange(2, 1, data.length, K_HEADERS.length).setValues(data);
  return jsonResponse({ ok: true, rows: rows.length });
}

function handleReplaceAllEventRows_(body) {
  const eventKey = (body.eventKey || '').toString().trim();
  const rows = body.rows;
  if (!eventKey) return jsonResponse({ ok: false, error: 'eventKey fehlt' });
  if (!Array.isArray(rows)) return jsonResponse({ ok: false, error: 'rows fehlt oder kein Array' });
  const ss = openSheet_();
  const evSheet = ensureEventTab_(eventKey);
  const last = evSheet.getLastRow();
  if (last > 1) evSheet.getRange(2, 1, last - 1, E_HEADERS.length).clearContent();
  if (rows.length === 0) return jsonResponse({ ok: true, rows: 0 });
  const data = rows.map(r => [
    r.contact_id  || '',
    r.status      || '',
    r.b_vorname   || '',
    r.b_nachname  || '',
    r.kinder      || '',
    r.einladend   || '',
    r.kommentar   || '',
    r.noshow === true,
    r.updated     || new Date().toLocaleString('de-CH'),
  ]);
  evSheet.getRange(2, 1, data.length, E_HEADERS.length).setValues(data);
  return jsonResponse({ ok: true, rows: rows.length });
}

// ─── Helpers ──────────────────────────────────────────────────────────────

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatValue_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (v.getFullYear() === 1899) {
      const hh = String(v.getHours()).padStart(2, '0');
      const mm = String(v.getMinutes()).padStart(2, '0');
      return hh + ':' + mm;
    }
    const y  = v.getFullYear();
    const mo = String(v.getMonth() + 1).padStart(2, '0');
    const d  = String(v.getDate()).padStart(2, '0');
    return y + '-' + mo + '-' + d;
  }
  return v.toString();
}

// ─── deleteEventRow ──────────────────────────────────────────────────────

function handleDeleteEventRow_(body) {
  const eventKey  = (body.eventKey  || '').toString().trim();
  const contactId = (body.contactId || '').toString().trim();
  if (!eventKey)  return jsonResponse({ ok: false, error: 'eventKey fehlt' });
  if (!contactId) return jsonResponse({ ok: false, error: 'contactId fehlt' });
  const ss = openSheet_();
  const evSheet = ss.getSheetByName(ANMELDUNGEN_PREFIX + eventKey);
  if (!evSheet) return jsonResponse({ ok: false, error: 'Event-Tab nicht gefunden' });
  const row = findEventRowIndex_(evSheet, contactId);
  if (row < 0) return jsonResponse({ ok: false, error: 'Event-Zeile nicht gefunden' });
  evSheet.deleteRow(row);
  return jsonResponse({ ok: true, action: 'deleted', row: row });
}

// ─── Rezepte (global, event-unabhängig) ───────────────────────────────────

const TAB_RECIPES = 'Rezepte';
const R_HEADERS = ['ID', 'Titel', 'Untertitel', 'Info', 'Zutaten', 'Zubereitung', 'Erstellt', 'Updated'];
const R_COL = { id: 1, title: 2, subtitle: 3, info: 4, ingredients: 5, preparation: 6, created: 7, updated: 8 };

function getRecipesSheet_() {
  const ss = openSheet_();
  return ensureTab_(ss, TAB_RECIPES, R_HEADERS);
}

function getAllRecipes_() {
  const sheet = getRecipesSheet_();
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  const data = sheet.getRange(2, 1, last - 1, R_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    const id = (r[R_COL.id - 1] || '').toString().trim();
    if (!id) continue;
    out.push({
      _rowIndex:   i + 2,
      id:          id,
      title:       (r[R_COL.title - 1] || '').toString(),
      subtitle:    (r[R_COL.subtitle - 1] || '').toString(),
      info:        (r[R_COL.info - 1] || '').toString(),
      ingredients: (r[R_COL.ingredients - 1] || '').toString(),
      preparation: (r[R_COL.preparation - 1] || '').toString(),
      created:     formatValue_(r[R_COL.created - 1]),
      updated:     formatValue_(r[R_COL.updated - 1]),
    });
  }
  return out;
}

function handleSaveRecipe_(body) {
  const r = body.recipe || {};
  const title = (r.title || '').toString().trim();
  if (!title) return jsonResponse({ ok: false, error: 'Titel fehlt' });
  const sheet = getRecipesSheet_();
  const now = new Date().toLocaleString('de-CH');
  let id = (r.id || '').toString().trim();

  if (id) {
    // Update bestehendes Rezept
    const existing = getAllRecipes_().find(x => x.id === id);
    if (!existing) return jsonResponse({ ok: false, error: 'Rezept ' + id + ' nicht gefunden' });
    const row = existing._rowIndex;
    sheet.getRange(row, R_COL.title).setValue(title);
    sheet.getRange(row, R_COL.subtitle).setValue(r.subtitle || '');
    sheet.getRange(row, R_COL.info).setValue(r.info || '');
    sheet.getRange(row, R_COL.ingredients).setValue(r.ingredients || '');
    sheet.getRange(row, R_COL.preparation).setValue(r.preparation || '');
    sheet.getRange(row, R_COL.updated).setValue(now);
    return jsonResponse({ ok: true, action: 'updated', id: id });
  }
  // Neu
  id = 'r' + Date.now().toString(36) + Math.floor(Math.random() * 1000).toString(36);
  writeNewRow_(sheet, TAB_RECIPES, [
    id, title, r.subtitle || '', r.info || '', r.ingredients || '', r.preparation || '', now, now,
  ]);
  return jsonResponse({ ok: true, action: 'created', id: id });
}

function handleDeleteRecipe_(body) {
  const id = (body.id || '').toString().trim();
  if (!id) return jsonResponse({ ok: false, error: 'id fehlt' });
  const sheet = getRecipesSheet_();
  const existing = getAllRecipes_().find(x => x.id === id);
  if (!existing) return jsonResponse({ ok: false, error: 'Rezept nicht gefunden' });
  sheet.deleteRow(existing._rowIndex);
  return jsonResponse({ ok: true, action: 'deleted', id: id });
}
