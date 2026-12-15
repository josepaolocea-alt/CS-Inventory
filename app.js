// ── FIREBASE CONFIG ───────────────────────────────────
const firebaseConfig = {
  apiKey:            "AIzaSyABDc89YeU0QRYRtayDQHJmCocMg5MQARw",
  authDomain:        "cs-inventory-6906b.firebaseapp.com",
  projectId:         "cs-inventory-6906b",
  storageBucket:     "cs-inventory-6906b.firebasestorage.app",
  messagingSenderId: "709498580037",
  appId:             "1:709498580037:web:584307178d4f253268072c"
};
firebase.initializeApp(firebaseConfig);
const fdb   = firebase.firestore();
const fauth = firebase.auth();

// ── CONSTANTS ─────────────────────────────────────────
const STATUSES    = ['Active','Available','Reserved','Inactive'];
const ACT_LABELS  = {Added:'b-active',Updated:'b-reserved',Deleted:'b-inactive','CSV Upload':'b-available',Exported:'b-available',Login:'b-available',Refresh:'b-neutral',Backup:'b-active'};
const INVENTORY_SHEET_HEADERS = ['Client','Product','Number','Status','Remarks','Posted Status','Posted Date','Posted Time','Client OSF','Client MRC','Client OTRF','Client Channel Fee','Client CPM','Effective Date','Activated Date','Provider','Arrival Date','Provider Activation Date','Provider OSF','Provider MRC','Provider OTRF','Provider CPM','Type / Session','Route Request by','Deactivation Date','Previous Client'];
const CSV_HEADERS = [...INVENTORY_SHEET_HEADERS, 'Entry Type'];
const CSV_FIELD_MAP = {'Client':'client','Product':'product','Number':'number','Entry Type':'entryType','Status':'status','Remarks':'remarks','Posted Status':'postedStatus','Posted Date':'postedDate','Client OSF':'clientOSF','Client MRC':'clientMRC','Client OTRF':'clientOTRF','Client Channel Fee':'clientCF','Client CPM':'clientCPM','Effective Date':'effDate','Activated Date':'actDate','Provider':'provider','Arrival Date':'arrDate','Provider Activation Date':'provActDate','Provider OSF':'provOSF','Provider MRC':'provMRC','Provider OTRF':'provOTRF','Provider CPM':'provCPM','Type / Session':'typeSession','Route Request by':'route','Deactivation Date':'deactDate','Previous Client':'prevClient'};
const FIELD_LABELS = {client:'Client',product:'Product',number:'Number',status:'Status',remarks:'Remarks',postedStatus:'Posted Status',postedDate:'Posted Date',postedHour:'Posted Hour',postedMin:'Posted Minute',clientOSF:'Client OSF',clientMRC:'Client MRC',clientOTRF:'Client OTRF',clientCF:'Client Channel Fee',clientCPM:'Client CPM',effDate:'Effective Date',actDate:'Activated Date',provider:'Provider',arrDate:'Arrival Date',provActDate:'Provider Activation Date',provOSF:'Provider OSF',provMRC:'Provider MRC',provOTRF:'Provider OTRF',provCPM:'Provider CPM',typeSession:'Type / Session',route:'Route Request by',deactDate:'Deactivation Date',prevClient:'Previous Client'};
const DATE_FIELDS = new Set(['mPostedDate','mEffDate','mActDate','mArrDate','mProvActDate','mDeactDate']);
const VALID_STATUSES = new Set(['Active','Available','Reserved','Inactive','']);
const DATE_CSV_FIELDS = ['postedDate','effDate','actDate','arrDate','provActDate','deactDate'];

// ── AUTO BACKUP (weekly email) ────────────────────────
// A full CSV of the inventory is emailed once a week (Friday) to the logged-in
// address. Because this is a pure client-side app, "every Friday" means: the
// first time an editor opens the app on Friday/Sat/Sun of a week it hasn't sent
// yet, it sends once (a Firestore transaction ensures only ONE client sends).
// Mail is delivered by a tiny Google Apps Script web app (see setup notes) that
// sends the file as a real attachment from your own Gmail — no third-party, no
// Firebase billing. Paste your deployment URL + shared secret below.
const BACKUP_MAILER_URL = 'https://script.google.com/macros/s/AKfycbyGdK5FJIR5-XZoKifgqeUvXBX28SJ5pb_akszkjh7Qtlc1xZ7kAEqm2gG-EIYq-MrJ/exec';
const BACKUP_MAILER_KEY = 'cs-inv-9f3k2p7q-backup-2026';   // ⚠ PASTE your Apps Script SECRET here (the var SECRET='...' value) — must match it EXACTLY
let   AB = null;                 // cached meta/autoBackup config { enabled, recipient, lastSentWeek, lastSentAt }
let   _abTimer = null, _abDeferT = null, _abSending = false;
// ── UTILITIES ─────────────────────────────────────────
function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}
const fmt = iso => iso ? iso.replace(/(\d{4})-(\d{2})-(\d{2})/,'$2/$3/$1') : '—';

// ── DEVICE IDENTITY ───────────────────────────────────
// Several people share one login (e.g. customersupport@…), each on their own
// laptop/browser. A browser can't read the real machine, so we mint a stable
// per-browser id (localStorage, like pins) plus a friendly name the person can
// set, and stamp both on every log so you can tell who did what. All local —
// no Firestore reads/writes, survives reloads, resets only if they clear the
// browser or use a different one/Incognito.
const DEVICE_ID_KEY = 'cs-inv-device-id', DEVICE_NAME_KEY = 'cs-inv-device-name', DEVICE_PROMPTED_KEY = 'cs-inv-device-prompted';
function _mkDeviceId() {
  try { const a = new Uint8Array(2); crypto.getRandomValues(a);
    return Array.from(a, b => b.toString(16).padStart(2,'0')).join(''); }   // 4 hex chars e.g. "a3f9"
  catch(e) { return Math.random().toString(16).slice(2,6).padEnd(4,'0'); }
}
function deviceId() {
  let id = ''; try { id = localStorage.getItem(DEVICE_ID_KEY) || ''; } catch(e) {}
  if (!id) { id = _mkDeviceId(); try { localStorage.setItem(DEVICE_ID_KEY, id); } catch(e) {} }
  return id;
}
function deviceName() { try { return (localStorage.getItem(DEVICE_NAME_KEY) || '').trim(); } catch(e) { return ''; } }
function setDeviceName(name) {
  const v = String(name || '').trim().slice(0, 40);
  try { if (v) localStorage.setItem(DEVICE_NAME_KEY, v); else localStorage.removeItem(DEVICE_NAME_KEY); } catch(e) {}
  return v;
}
function devicePlatform() {
  const ua = navigator.userAgent || '';
  let os = 'Unknown OS';
  if (/Windows/i.test(ua)) os = 'Windows';
  else if (/Mac OS X|Macintosh/i.test(ua)) os = 'macOS';
  else if (/Android/i.test(ua)) os = 'Android';
  else if (/iPhone|iPad|iPod/i.test(ua)) os = 'iOS';
  else if (/Linux/i.test(ua)) os = 'Linux';
  let br = 'Unknown browser';
  if (/Edg\//i.test(ua)) br = 'Edge';
  else if (/OPR\/|Opera/i.test(ua)) br = 'Opera';
  else if (/Chrome\//i.test(ua)) br = 'Chrome';
  else if (/Firefox\//i.test(ua)) br = 'Firefox';
  else if (/Safari\//i.test(ua)) br = 'Safari';
  return { os, browser: br };
}
// Human-readable tag stamped on each log, e.g. "Paolo — Dell · Chrome · Windows · #a3f9"
function deviceLabel() {
  const p = devicePlatform(), parts = [];
  const name = deviceName();
  if (name) parts.push(name);
  parts.push(p.browser, p.os, '#' + deviceId());
  return parts.join(' · ');
}

function sanitizeDate(v) {
  if (!v) return '';
  const s = String(v).trim();
  // YYYY-MM-DD
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  // MM/DD/YYYY
  const m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m2) return `${m2[3]}-${m2[1].padStart(2,'0')}-${m2[2].padStart(2,'0')}`;
  // D-Mon-YY or D-Mon-YYYY (e.g. 8-Dec-14, 27-May-2020)
  const MONTHS = {jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12'};
  const m3 = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{2,4})$/);
  if (m3) {
    const mon = MONTHS[m3[2].toLowerCase()];
    if (mon) {
      const yr = m3[3].length === 2 ? (parseInt(m3[3]) >= 50 ? '19' : '20') + m3[3] : m3[3];
      return `${yr}-${mon}-${m3[1].padStart(2,'0')}`;
    }
  }
  return '';
}
function parseCSVLine(line) {
  const res=[]; let cur='', q=false;
  for (let i=0; i<line.length; i++) {
    const c=line[i];
    if (c==='"') { if(q&&line[i+1]==='"'){cur+='"';i++;} else q=!q; }
    else if (c===','&&!q) { res.push(cur); cur=''; }
    else cur+=c;
  }
  res.push(cur); return res;
}
function decodeText(bytes, encoding, options) {
  return new TextDecoder(encoding, options).decode(bytes).replace(/^\uFEFF/, '');
}
async function readCSVText(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (bytes[0]===0xFF && bytes[1]===0xFE) return decodeText(bytes, 'utf-16le');
  if (bytes[0]===0xFE && bytes[1]===0xFF) return decodeText(bytes, 'utf-16be');
  try {
    return decodeText(bytes, 'utf-8', {fatal:true});
  } catch(e) {
    // Excel CSV files saved with an ANSI code page commonly contain Windows-1252 bytes.
    return decodeText(bytes, 'windows-1252');
  }
}
// Strip formatting and leading country/area codes to get a bare local number for comparison.
// Treats +63/63/0/02/2 prefixes as equivalent so different regional formats match the same entry.
function normalizePhone(n) {
  let digits = String(n == null ? '' : n).replace(/\D/g, '');
  // Step 1: strip country code or trunk prefix
  if (digits.startsWith('63'))       digits = digits.slice(2);
  else if (digits.startsWith('02'))  digits = digits.slice(2);
  else if (digits.startsWith('0'))   digits = digits.slice(1);
  // Step 2: strip Metro Manila area code '2' from 9-digit numbers (e.g. 279182881 → 79182881)
  if (digits.startsWith('2') && digits.length === 9) digits = digits.slice(1);
  return digits;
}
function entryTypeOf(record) {
  return String(record?.entryType ?? '').trim().toLowerCase() === 'other' ? 'Other' : 'Number';
}
function isNAEntry(record) {
  return entryTypeOf(record) === 'Other' || String(record?.number ?? '').trim().toUpperCase() === 'NA';
}
function bclass(s) { return {Active:'b-active',Available:'b-available',Reserved:'b-reserved',Inactive:'b-inactive'}[s]||''; }
// Canonicalize Posted Status to the current labels, migrating legacy values on the fly:
//   "Yes" → "Posted", "Not Yet" → "For Posting". Blank/unknown values pass through unchanged.
function canonPostedStatus(v) {
  const raw = String(v == null ? '' : v).trim();
  const s = raw.toLowerCase();
  if (s === 'posted' || s === 'yes')          return 'Posted';
  if (s === 'for posting' || s === 'not yet') return 'For Posting';
  if (s === 'no')                             return 'No';
  return raw;
}
function postedClass(s) {
  switch (canonPostedStatus(s)) {
    case 'Posted':      return 'b-posted-yes';
    case 'For Posting': return 'b-posted-notyet';
    default:            return 'b-posted-no';
  }
}
function pad2(n) { return String(n).padStart(2, '0'); }
// Advance a {h,m} time by one minute, wrapping 23:59 → 00:00.
function stepMinute(h, m) {
  m += 1;
  if (m > 59) { m = 0; h += 1; }
  if (h > 23) { h = 0; }
  return { h, m };
}
function recordPostingTime(rec) {
  if (rec.postedHour === '' || rec.postedHour == null) return null;
  const h = Number(rec.postedHour);
  const m = Number(rec.postedMin || 0);
  if (!Number.isInteger(h) || h < 0 || h > 23 || !Number.isInteger(m) || m < 0 || m > 59) return null;
  return {h, m, time:`${pad2(h)}:${pad2(m)}`, rec};
}
// Assignment order keeps the automatic sequence moving after midnight. Records
// from before assignment timestamps were introduced use HH:MM order.
function latestPostingTime({exclude} = {}) {
  let latest = null, latestStamp = -Infinity, latestMinute = -1;
  for (const r of DB) {
    if (exclude?.has(r.id)) continue;
    const info = recordPostingTime(r);
    if (!info) continue;
    const minute = info.h * 60 + info.m;
    const parsedStamp = Date.parse(r.postedTimeAt || '');
    const stamp = Number.isFinite(parsedStamp) ? parsedStamp : -Infinity;
    if (stamp > latestStamp || (stamp === latestStamp && minute > latestMinute)) {
      latest = info;
      latestStamp = stamp;
      latestMinute = minute;
    }
  }
  return latest;
}

function localDateKey(value) {
  if (!value) return '';
  const stamp = new Date(value);
  if (!Number.isFinite(stamp.getTime())) return '';
  return `${stamp.getFullYear()}-${pad2(stamp.getMonth() + 1)}-${pad2(stamp.getDate())}`;
}

// Prefer the recorded posting date. When it is blank, use the local day the
// time was assigned, or the record's creation day for older data.
function confirmedPostingDay(record) {
  return sanitizeDate(record.postedDate) || localDateKey(record.postedTimeAt) || localDateKey(record.createdAt);
}

function latestConfirmedPosting() {
  let latest = null, latestKey = '';
  let undated = null;
  const assigned = [];
  for (const r of DB) {
    if (canonPostedStatus(r.postedStatus) !== 'Posted') continue;
    const info = recordPostingTime(r);
    if (!info) continue;
    if (r.postedTimeAt) assigned.push(info);
    const date = confirmedPostingDay(r);
    if (!date) {
      if (!undated || info.time > undated.time) undated = info;
      continue;
    }
    const key = `${date}T${info.time}`;
    if (key > latestKey) {
      latest = info;
      latestKey = key;
    }
  }
  if (!latest) return undated;

  // The stored posting date can be backdated independently of the clock
  // sequence. A newly assigned higher minute can advance the sequence if it
  // was recorded on or after its latest posting day.
  const day = latestKey.slice(0, 10);
  const lastAssignment = Math.max(
    Date.parse(`${day}T00:00:00`) || 0,
    Date.parse(latest.rec.postedTimeAt || '') || Date.parse(latest.rec.createdAt || '') || 0
  );
  for (const info of assigned) {
    if (info.time > latest.time && Date.parse(info.rec.postedTimeAt) > lastAssignment) {
      latest = info;
    }
  }
  // Legacy rows without date metadata can still advance the counter.
  return undated && undated.time > latest.time ? undated : latest;
}

// Keep assignments ordered even when a new save follows a batch within milliseconds.
function nextPostingStampMs() {
  let newest = Date.now() - 1;
  for (const r of DB) {
    const stamp = Date.parse(r.postedTimeAt || '');
    if (stamp > newest) newest = stamp;
  }
  return newest + 1;
}

// Manual time edits also move the sequence. Other field edits keep its position.
function stampEditedPostingTime(previous, changes, stamp) {
  if (!('postedHour' in changes || 'postedMin' in changes)) return;
  const oldHour = previous?.postedHour ?? '';
  const oldMinute = previous?.postedMin || '00';
  const hour = changes.postedHour ?? oldHour;
  const minute = (changes.postedMin ?? oldMinute) || '00';
  if (String(hour) === String(oldHour) && String(minute) === String(oldMinute)) return;
  changes.postedTimeAt = hour === '' ? '' : (stamp ?? new Date(nextPostingStampMs()).toISOString());
}
// Prefer actual postings in the header. Fall back to the assignment sequence
// until the first confirmed posting.
function updateLastPosted() {
  const el = document.getElementById('lastPostedTime');
  if (!el) return;
  const wrap = document.getElementById('lastPostedInd');
  const posted = latestConfirmedPosting();
  const info = posted || latestPostingTime();
  if (info) {
    el.textContent = info.time;
    if (wrap) {
      wrap.classList.remove('empty');
      const ctx = [info.rec.number, info.rec.client].filter(Boolean).join(' · ');
      const label = posted ? 'Latest posted time' : 'Latest assigned time';
      wrap.dataset.tooltip = `${label} — ${info.time}${ctx ? `  (${ctx})` : ''}`;
    }
  } else {
    el.textContent = '—';
    if (wrap) { wrap.classList.add('empty'); wrap.dataset.tooltip = 'No posted times set yet'; }
  }
}
// Stamp a posting time on each "For Posting" entry that doesn't have one yet. A time already
// on a record is never rewritten — not by a later save, an import or a bulk edit — so the run
// only ever grows forward and nothing already on the board shifts under the user. Each new
// entry starts from the confirmed Last posted time, +1 minute, skipping minutes
// already held by other queued entries (23:59 wraps to 00:00).
// When no entry carries a time at all the run seeds at the current clock time. Where several
// are stamped at once (a CSV upload, a bulk edit) the bottom row of the table is the earliest
// and each row above it is +1 minute.
//
// `seed` ({h,m}, optional) pins where the run starts instead of deriving it from the board.
// Reset Time passes it so a wrong series can be renumbered to the right times — otherwise the
// remaining wrong entries would just anchor the new run back onto the same bad times.
//
// A row carrying `postedTimeHold` is left blank and skipped entirely. That flag is what makes
// "Clear time" stick: without it the next save from anyone — a colleague adding a number, an
// import — would stamp the row straight back in. Reset (and setting a time by hand) lifts it.
//
// The arithmetic lives in planPostingTimes() so the Reset dialog can show the exact HH:MM each
// row is about to get without writing anything — preview and result run the same code.
//
// `rows` is the pending set in display order (top→bottom); returns a Map of id → 'HH:MM'.
function planPostingTimes(rows, seed) {
  const ordered = [...rows].reverse();                          // bottom row is the earliest
  // Exclude the pending rows so a Reset preview uses the same anchor as the save.
  const pendingIds = new Set(ordered.map(r => r.id));

  let cur;
  const posted = seed ? null : latestConfirmedPosting();
  const anchor = seed ? null : posted || latestPostingTime({exclude: pendingIds});
  const occupied = new Set();
  if (posted) {
    for (const row of DB) {
      if (pendingIds.has(row.id) || canonPostedStatus(row.postedStatus) !== 'For Posting') continue;
      const info = recordPostingTime(row);
      if (info) occupied.add(info.time);
    }
  }
  if (seed) {
    cur = { h: seed.h, m: seed.m };                             // caller pinned the start time
  } else if (anchor) {
    cur = stepMinute(anchor.h, anchor.m);                       // continue from the latest time
  } else {
    const n = new Date();
    cur = { h: n.getHours(), m: n.getMinutes() };               // seed at the current clock time
  }

  // A full day of queued minutes must not block the next cycle.
  const minutesPerDay = 24 * 60;
  if (occupied.size === minutesPerDay) {
    const last = latestPostingTime({exclude: pendingIds});
    cur = stepMinute(last.h, last.m);
  }
  const plan = new Map();
  for (const row of ordered) {
    let time = `${pad2(cur.h)}:${pad2(cur.m)}`;
    while (occupied.size < minutesPerDay && occupied.has(time)) {
      cur = stepMinute(cur.h, cur.m);
      time = `${pad2(cur.h)}:${pad2(cur.m)}`;
    }
    plan.set(row.id, time);
    occupied.add(time);
    cur = stepMinute(cur.h, cur.m);
  }
  return plan;
}
async function assignPostingTimes(seed) {
  // DB is in display order (top→bottom) after any inventory refresh; bottom = last row.
  const pendingTop = DB.filter(r => canonPostedStatus(r.postedStatus) === 'For Posting'
    && (r.postedHour === '' || r.postedHour == null)
    && !r.postedTimeHold);
  if (!pendingTop.length) return [];

  const plan    = planPostingTimes(pendingTop, seed);
  const pending = [...pendingTop].reverse();                    // stamp bottom-first, as planned
  const base = nextPostingStampMs();
  pending.forEach((r, i) => {
    const [hh, mm] = plan.get(r.id).split(':');
    r.postedHour = hh;
    r.postedMin = mm;
    r.postedTimeAt = new Date(base + i).toISOString();
  });

  try {
    const CHUNK = 400;
    for (let i = 0; i < pending.length; i += CHUNK) {
      const b = fdb.batch();
      pending.slice(i, i + CHUNK).forEach(r =>
        b.update(fdb.collection('inventory').doc(r.id), {
          postedHour: r.postedHour, postedMin: r.postedMin, postedTimeAt: r.postedTimeAt
        }));
      await b.commit();
    }
  } catch (e) {
    console.error('assignPostingTimes:', e);
    showToast('Could not set all posting times: ' + e.message, 'error');
  }
  return pending.map(r => r.id);
}
function roleBadge(role) {
  const m = {admin:['rb-admin','Admin'],'semi-admin':['rb-semi','Semi-Admin'],viewer:['rb-viewer','Viewer']};
  const [cls,lbl] = m[role] || ['rb-viewer', role];
  return `<span class="role-badge ${cls}">${esc(lbl)}</span>`;
}
function dr(label, val, className='') {
  return `<div class="dr${className ? ` ${className}` : ''}"><span class="dl">${esc(label)}</span><span class="dv">${esc(val == null ? '—' : String(val))}</span></div>`;
}
function drHTML(label, valHTML, className='') {
  return `<div class="dr${className ? ` ${className}` : ''}"><span class="dl">${esc(label)}</span><span class="dv">${valHTML}</span></div>`;
}
function entrySectionHeading(index, title, description) {
  return `<div class="entry-section-heading"><span class="entry-section-index">${esc(index)}</span><span><strong>${esc(title)}</strong><small>${esc(description)}</small></span></div>`;
}
function entryFee(value) {
  const normalized = String(value ?? '').trim();
  if (!normalized) return '—';
  return ['Waived','POC','NA'].includes(normalized) ? normalized : `$${normalized}`;
}

// A single, line-based icon family keeps data-table actions legible and visually
// consistent across Windows/browser font stacks. Labels remain explicit for AT.
const ACTION_ICONS = {
  pin: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 4h12v17l-6-4-6 4z"/></svg>',
  copy: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/></svg>',
  edit: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4z"/></svg>',
  remove: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="m9 9 6 6M15 9l-6 6"/></svg>'
};

// ── DOM CACHE ─────────────────────────────────────────
const EL = {};
function initEL() {
  ['invBody','tInfo','pgInfo','pgFirst','pgPrev','pgNext','pgLast','pgSize','selAll','selBar','selCount',
   'logBody','lInfo','lPgInfo','lPgFirst','lPgPrev','lPgNext','lPgLast','lPgSize'].forEach(id => EL[id] = document.getElementById(id));
  EL.sTotal    = document.getElementById('s-total');
  EL.sActive   = document.getElementById('s-active');
  EL.sAvail    = document.getElementById('s-avail');
  EL.sReserved = document.getElementById('s-reserved');
  EL.dRecent   = document.getElementById('d-recent');
  EL.dStatus   = document.getElementById('d-status');
  EL.dClients  = document.getElementById('d-clients');
  EL.dProducts = document.getElementById('d-products');
}

// ── STATE ─────────────────────────────────────────────
let DB=[], LOGS=[], recentViewed=[];
let fd=[], fl=[];
let pg=1, sortCol='number', sortDir=1;   // inventory list defaults to Number ascending
let lpg=1, lSortCol=null, lSortDir=1;
let curRec=null, editId=null, moreOpen=false, showDupes=false;
let _editUpdatedAt=null;
let currentUser=null, currentRole='viewer';
const HISTORY_DELETE_ADMIN_EMAIL = 'jpgc06.2023@gmail.com';
let USERS=[];
let _umSig='';
let SELECTIONS={clients:[],products:[],providers:[],routes:[]};
let persistentSelIds = new Set();
let pinnedIds = new Set();
let umEditUid=null, _secondApp=null;
let effDateTouched=false, actDateTouched=false, bulkEffDateTouched=false, bulkActDateTouched=false;
let _syncUnsub=null, _syncPrimed=false, _lastSyncAt='', _logCursor='', _syncRetry=0;
let _invLoading=false;   // guards against a live-sync ping racing an in-flight inventory load
let _logsReady=false;    // true once loadLogs() has populated LOGS; until then addLog must not overwrite the cached history

function updateThemeButton() {
  const btn = document.getElementById('themeBtn');
  if (!btn) return;
  const dark = document.documentElement.hasAttribute('data-dark');
  const label = dark ? 'Switch to light mode' : 'Switch to dark mode';
  btn.dataset.tooltip = label;
  btn.setAttribute('aria-label', label);
}

// ── PREMIUM TOOLTIPS ──────────────────────────────────
// One fixed overlay serves every [data-tooltip] target, including controls that
// are rendered later. Keeping it on <body> avoids clipping inside tables, cards,
// modals and overflow containers.
let _premiumTooltipEl = null;
let _premiumTooltipAnchor = null;
let _premiumTooltipTimer = null;

function premiumTooltipEl() {
  if (_premiumTooltipEl) return _premiumTooltipEl;
  _premiumTooltipEl = document.createElement('div');
  _premiumTooltipEl.id = 'premiumUiTooltip';
  _premiumTooltipEl.className = 'premium-tooltip';
  _premiumTooltipEl.setAttribute('role', 'tooltip');
  _premiumTooltipEl.setAttribute('aria-hidden', 'true');
  document.body.appendChild(_premiumTooltipEl);
  return _premiumTooltipEl;
}

function positionPremiumTooltip(anchor, tip) {
  const gap = 10;
  const edge = 8;
  const a = anchor.getBoundingClientRect();
  const t = tip.getBoundingClientRect();
  const below = a.top - t.height - gap < edge;
  const top = below ? a.bottom + gap : a.top - t.height - gap;
  const idealLeft = a.left + a.width / 2 - t.width / 2;
  const left = Math.max(edge, Math.min(idealLeft, window.innerWidth - t.width - edge));
  const arrowX = Math.max(10, Math.min(a.left + a.width / 2 - left, t.width - 10));
  tip.classList.toggle('below', below);
  tip.style.left = `${Math.round(left)}px`;
  tip.style.top = `${Math.round(top)}px`;
  tip.style.setProperty('--tip-arrow-x', `${Math.round(arrowX)}px`);
}

function showPremiumTooltip(anchor, delay = 220) {
  const message = anchor?.dataset?.tooltip?.trim();
  if (!message) return;
  // data-tip-clip marks cells whose tooltip only earns its place when the text
  // is actually cut off — no hint when the whole value already fits.
  if ('tipClip' in anchor.dataset && anchor.scrollWidth <= anchor.clientWidth + 1) return;
  clearTimeout(_premiumTooltipTimer);
  _premiumTooltipTimer = setTimeout(() => {
    if (!anchor.isConnected) return;
    const tip = premiumTooltipEl();
    _premiumTooltipAnchor = anchor;
    tip.className = 'premium-tooltip';
    if (anchor.dataset.tipVariant) tip.classList.add('tip-' + anchor.dataset.tipVariant);
    const caption = anchor.dataset.tipLabel;
    if (caption) {
      tip.textContent = '';
      const cap = document.createElement('span');
      cap.className = 'tip-cap';
      cap.textContent = caption;
      const body = document.createElement('span');
      body.className = 'tip-body';
      body.textContent = message;
      tip.append(cap, body);
    } else {
      tip.textContent = message;
    }
    tip.setAttribute('aria-hidden', 'false');
    positionPremiumTooltip(anchor, tip);
    requestAnimationFrame(() => tip.classList.add('on'));
  }, delay);
}

function hidePremiumTooltip(anchor = null) {
  if (anchor && _premiumTooltipAnchor && anchor !== _premiumTooltipAnchor) return;
  clearTimeout(_premiumTooltipTimer);
  _premiumTooltipTimer = null;
  _premiumTooltipAnchor = null;
  if (_premiumTooltipEl) {
    _premiumTooltipEl.classList.remove('on');
    _premiumTooltipEl.setAttribute('aria-hidden', 'true');
  }
}

function hydratePremiumTooltips(root = document) {
  const nodes = [];
  if (root instanceof Element && root.matches('[data-tooltip]')) nodes.push(root);
  root.querySelectorAll?.('[data-tooltip]').forEach(el => nodes.push(el));
  nodes.forEach(el => {
    const isControl = el.matches('button,input,select,textarea,[role="button"],[role="switch"]');
    if (isControl && !el.hasAttribute('aria-label') && !el.hasAttribute('aria-labelledby')) {
      el.setAttribute('aria-label', el.dataset.tooltip.replace(/\s+/g, ' ').trim());
    }
  });
}

function initPremiumTooltips() {
  hydratePremiumTooltips();
  document.addEventListener('pointerover', e => {
    const anchor = e.target.closest?.('[data-tooltip]');
    if (!anchor || anchor.contains(e.relatedTarget)) return;
    showPremiumTooltip(anchor);
  });
  document.addEventListener('pointerout', e => {
    const anchor = e.target.closest?.('[data-tooltip]');
    if (!anchor || anchor.contains(e.relatedTarget)) return;
    hidePremiumTooltip(anchor);
  });
  document.addEventListener('focusin', e => {
    const anchor = e.target.closest?.('[data-tooltip]');
    if (anchor) showPremiumTooltip(anchor, 80);
  });
  document.addEventListener('focusout', e => {
    const anchor = e.target.closest?.('[data-tooltip]');
    if (anchor && !anchor.contains(e.relatedTarget)) hidePremiumTooltip(anchor);
  });
  document.addEventListener('pointerdown', () => hidePremiumTooltip());
  document.addEventListener('keydown', e => { if (e.key === 'Escape') hidePremiumTooltip(); });
  window.addEventListener('scroll', () => hidePremiumTooltip(), true);
  window.addEventListener('resize', () => hidePremiumTooltip());
  new MutationObserver(changes => changes.forEach(change => {
    if (change.type === 'attributes') hydratePremiumTooltips(change.target);
    else change.addedNodes.forEach(node => { if (node.nodeType === 1) hydratePremiumTooltips(node); });
  })).observe(document.body, {subtree:true, childList:true, attributes:true, attributeFilter:['data-tooltip']});
}

// ── THEME INIT (runs immediately on script load) ──────
(function() {
  const t = localStorage.getItem('cs-inv-theme');
  if (t === 'light') {
    document.documentElement.removeAttribute('data-dark');
  }
  updateThemeButton();
})();

// ── TOAST ─────────────────────────────────────────────
const TOAST_ICONS  = {success:'✔',error:'✖',info:'ℹ',warning:'⚠'};
const TOAST_TITLES = {success:'Success',error:'Error',info:'Info',warning:'Warning'};

function showToast(msg, type='success', duration=4000) {
  const c = document.getElementById('toast-container');
  const t = document.createElement('div');
  t.className = `toast t-${type}`;
  t.innerHTML = `<span class="toast-icon">${TOAST_ICONS[type]||'•'}</span><div class="toast-body"><div class="toast-title">${TOAST_TITLES[type]||type}</div><div class="toast-msg">${esc(msg)}</div></div><button class="toast-close" onclick="dismissToast(this.closest('.toast'))">✕</button>`;
  c.appendChild(t);
  const timer = setTimeout(() => dismissToast(t), duration);
  t._timer = timer;
}

function showUndoToast(msg, onUndo, duration=6000, title='Deleted') {
  const c = document.getElementById('toast-container');
  const t = document.createElement('div');
  t.className = 'toast t-info';
  t.innerHTML = `<span class="toast-icon">ℹ</span><div class="toast-body"><div class="toast-title">${esc(title)}</div><div class="toast-msg">${esc(msg)}</div></div><button class="toast-undo">↩ Undo</button><button class="toast-close" onclick="dismissToast(this.closest('.toast'))">✕</button>`;
  t.querySelector('.toast-undo').onclick = () => { clearTimeout(t._timer); dismissToast(t); onUndo(); };
  c.appendChild(t);
  const timer = setTimeout(() => dismissToast(t), duration);
  t._timer = timer;
}

function dismissToast(t) {
  if (!t || t._dismissed) return;
  t._dismissed = true;
  clearTimeout(t._timer);
  t.classList.add('hiding');
  setTimeout(() => t.remove(), 210);
}

// ── PREMIUM SELECTS ──────────────────────────────────
// Native <select> elements remain the single source of truth so all existing
// value reads and onchange handlers keep working. This layer replaces only the
// visible control/menu and mirrors every selection back to the native field.
const premiumSelectState = new WeakMap();
let premiumSelectOpen = null;
let premiumSelectSeq = 0;

function premiumSelectLabel(select) {
  const explicit = select.getAttribute('aria-label');
  const fieldLabel = select.closest('.fg')?.querySelector('label')?.textContent?.trim();
  if (explicit || fieldLabel) return explicit || fieldLabel;
  // Last resort: derive words from the id, dropping the short lowercase
  // namespace prefix our ids carry so fClient reads "Client", not "f Client".
  const words = select.id.replace(/^[a-z]{1,2}(?=[A-Z])/, '').replace(/([a-z0-9])([A-Z])/g, '$1 $2').trim();
  return words ? words.charAt(0).toUpperCase() + words.slice(1) : 'Dropdown';
}

function syncPremiumSelect(select) {
  const state = premiumSelectState.get(select);
  if (!state) return;
  const option = select.options[select.selectedIndex] || select.options[0];
  state.value.textContent = option?.textContent?.trim() || 'Select an option';
  state.wrap.classList.toggle('is-filled', !!select.value);
  state.trigger.classList.toggle('is-placeholder', !select.value);
  state.trigger.disabled = select.disabled;
  state.trigger.setAttribute('aria-disabled', select.disabled ? 'true' : 'false');
  state.trigger.dataset.tooltip = option?.textContent?.trim() || '';
  if (premiumSelectOpen?.select === select) renderPremiumSelectOptions(premiumSelectOpen);
}

function enhancePremiumSelect(select) {
  if (!(select instanceof HTMLSelectElement) || premiumSelectState.has(select)) return;
  const wrap = document.createElement('div');
  const sizeClass = select.classList.contains('fc') ? 'pselect--field'
    : select.classList.contains('fsel') ? 'pselect--filter' : 'pselect--compact';
  wrap.className = `pselect ${sizeClass}`;
  if (select.style.flex) wrap.style.flex = select.style.flex;
  if (select.style.minWidth) wrap.style.minWidth = select.style.minWidth;
  if (select.style.width) wrap.style.width = select.style.width;

  select.parentNode.insertBefore(wrap, select);
  wrap.appendChild(select);
  select.classList.add('pselect-native');
  select.tabIndex = -1;
  select.setAttribute('aria-hidden', 'true');

  const trigger = document.createElement('button');
  trigger.type = 'button';
  trigger.className = 'pselect-trigger';
  trigger.setAttribute('role', 'combobox');
  trigger.setAttribute('aria-haspopup', 'listbox');
  trigger.setAttribute('aria-expanded', 'false');
  trigger.setAttribute('aria-label', premiumSelectLabel(select));
  if (select.style.height) trigger.style.height = select.style.height;
  if (select.style.fontSize) trigger.style.fontSize = select.style.fontSize;
  if (select.style.textTransform) trigger.style.textTransform = select.style.textTransform;
  if (select.style.letterSpacing) trigger.style.letterSpacing = select.style.letterSpacing;
  const value = document.createElement('span');
  value.className = 'pselect-value';
  const chevron = document.createElement('span');
  chevron.className = 'pselect-chevron';
  chevron.setAttribute('aria-hidden', 'true');
  chevron.innerHTML = '<svg viewBox="0 0 20 20"><path d="m5.5 7.5 4.5 4.5 4.5-4.5"/></svg>';
  trigger.append(value, chevron);
  wrap.appendChild(trigger);

  const state = {select, wrap, trigger, value, observer:null};
  premiumSelectState.set(select, state);
  select.dataset.premiumSelect = 'true';
  const valueDescriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
  if (valueDescriptor?.get && valueDescriptor?.set) {
    Object.defineProperty(select, 'value', {
      configurable:true,
      get() { return valueDescriptor.get.call(this); },
      set(next) {
        valueDescriptor.set.call(this, next);
        queueMicrotask(() => syncPremiumSelect(this));
      }
    });
  }

  state.observer = new MutationObserver(() => syncPremiumSelect(select));
  state.observer.observe(select, {childList:true, subtree:true, attributes:true, attributeFilter:['disabled','selected','label']});
  select.addEventListener('change', () => syncPremiumSelect(select));
  select.addEventListener('input', () => syncPremiumSelect(select));
  trigger.addEventListener('click', e => {
    e.stopPropagation();
    premiumSelectOpen?.select === select ? closePremiumSelect() : openPremiumSelect(select);
  });
  trigger.addEventListener('keydown', e => {
    if (!['Enter',' ','ArrowDown','ArrowUp'].includes(e.key)) return;
    e.preventDefault();
    openPremiumSelect(select, true, e.key === 'ArrowUp');
  });
  syncPremiumSelect(select);
}

function initPremiumSelects(root=document) {
  if (root instanceof HTMLSelectElement) enhancePremiumSelect(root);
  root.querySelectorAll?.('select').forEach(enhancePremiumSelect);
}

function premiumSelectOptionButton(select, option, index, state) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'pselect-option';
  button.setAttribute('role', 'option');
  button.dataset.index = index;
  button.dataset.search = (option.textContent || '').toLowerCase();
  const selected = index === select.selectedIndex;
  button.setAttribute('aria-selected', selected ? 'true' : 'false');
  if (selected) button.classList.add('is-selected');
  if (option.disabled) { button.disabled = true; button.classList.add('is-disabled'); }
  const text = document.createElement('span');
  text.className = 'pselect-option-text';
  text.textContent = option.textContent;
  const check = document.createElement('span');
  check.className = 'pselect-check';
  check.setAttribute('aria-hidden', 'true');
  check.innerHTML = '<svg viewBox="0 0 16 16"><path d="m4 8.2 2.4 2.4L12 5"/></svg>';
  button.append(text, check);
  button.addEventListener('keydown', e => {
    if (!['Enter',' '].includes(e.key)) return;
    e.preventDefault();
    e.stopPropagation();
    button.click();
  });
  button.addEventListener('click', e => {
    e.stopPropagation();
    if (option.disabled) return;
    const changed = select.selectedIndex !== index;
    select.selectedIndex = index;
    syncPremiumSelect(select);
    closePremiumSelect(true);
    if (changed) {
      select.dispatchEvent(new Event('input', {bubbles:true}));
      select.dispatchEvent(new Event('change', {bubbles:true}));
    }
  });
  state.list.appendChild(button);
  return button;
}

function renderPremiumSelectOptions(state, query='') {
  const {select, list} = state;
  if (!list) return;
  list.innerHTML = '';
  const normalized = query.trim().toLowerCase();
  let matches = 0;
  [...select.options].forEach((option, index) => {
    if (normalized && !option.textContent.toLowerCase().includes(normalized)) return;
    premiumSelectOptionButton(select, option, index, state);
    matches++;
  });
  if (!matches) {
    const empty = document.createElement('div');
    empty.className = 'pselect-empty';
    empty.textContent = 'No matching options';
    list.appendChild(empty);
  }
}

function positionPremiumSelect() {
  const state = premiumSelectOpen;
  if (!state?.menu?.isConnected) return;
  const rect = state.trigger.getBoundingClientRect();
  const viewportGap = 8;
  const width = Math.min(Math.max(rect.width, 190), window.innerWidth - viewportGap * 2);
  state.menu.style.width = `${width}px`;
  const height = Math.min(state.menu.scrollHeight, 340);
  const below = window.innerHeight - rect.bottom - viewportGap;
  const above = rect.top - viewportGap;
  const openAbove = below < Math.min(height, 230) && above > below;
  const left = Math.min(Math.max(viewportGap, rect.left), window.innerWidth - width - viewportGap);
  const top = openAbove ? Math.max(viewportGap, rect.top - height - 6) : Math.min(window.innerHeight - height - viewportGap, rect.bottom + 6);
  state.menu.style.left = `${left}px`;
  state.menu.style.top = `${Math.max(viewportGap, top)}px`;
  state.menu.classList.toggle('opens-up', openAbove);
}

function focusPremiumOption(state, last=false) {
  requestAnimationFrame(() => {
    const enabled = [...state.list.querySelectorAll('.pselect-option:not(:disabled)')];
    const selected = state.list.querySelector('.pselect-option.is-selected:not(:disabled)');
    (last ? enabled.at(-1) : selected || enabled[0])?.focus();
  });
}

function openPremiumSelect(select, focusOption=false, last=false) {
  if (select.disabled) return;
  closePremiumSelect();
  const base = premiumSelectState.get(select);
  if (!base) return;
  syncPremiumSelect(select);
  const state = {...base};
  const menu = document.createElement('div');
  menu.className = 'pselect-menu';
  menu.id = `pselect-menu-${++premiumSelectSeq}`;
  menu.setAttribute('role', 'presentation');
  const label = document.createElement('div');
  label.className = 'pselect-menu-label';
  label.textContent = premiumSelectLabel(select);
  menu.appendChild(label);
  if (select.options.length > 8) {
    const searchWrap = document.createElement('div');
    searchWrap.className = 'pselect-search-wrap';
    searchWrap.innerHTML = '<svg aria-hidden="true" viewBox="0 0 20 20"><circle cx="8.5" cy="8.5" r="5.5"/><path d="m12.5 12.5 4 4"/></svg>';
    const search = document.createElement('input');
    search.type = 'search';
    search.className = 'pselect-search';
    search.placeholder = 'Search options…';
    search.setAttribute('aria-label', `Search ${premiumSelectLabel(select)}`);
    searchWrap.appendChild(search);
    menu.appendChild(searchWrap);
    state.search = search;
    search.addEventListener('input', () => { renderPremiumSelectOptions(state, search.value); positionPremiumSelect(); });
    search.addEventListener('keydown', e => {
      if (e.key === 'ArrowDown') { e.preventDefault(); state.list.querySelector('.pselect-option:not(:disabled)')?.focus(); }
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closePremiumSelect(true); }
    });
  }
  const list = document.createElement('div');
  list.className = 'pselect-list';
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', premiumSelectLabel(select));
  state.list = list;
  state.menu = menu;
  menu.appendChild(list);
  renderPremiumSelectOptions(state);
  document.body.appendChild(menu);
  premiumSelectOpen = state;
  state.wrap.classList.add('is-open');
  state.trigger.setAttribute('aria-expanded', 'true');
  state.trigger.setAttribute('aria-controls', menu.id);
  positionPremiumSelect();
  requestAnimationFrame(() => menu.classList.add('is-visible'));
  // Searchable dropdowns should be ready for typing the instant they open.
  // This also keeps keyboard-opened menus consistent with pointer-opened ones.
  if (state.search) {
    requestAnimationFrame(() => state.search.focus({preventScroll:true}));
  } else if (focusOption) {
    focusPremiumOption(state, last);
  }
}

function closePremiumSelect(restoreFocus=false) {
  const state = premiumSelectOpen;
  if (!state) return;
  state.wrap.classList.remove('is-open');
  state.trigger.setAttribute('aria-expanded', 'false');
  state.trigger.removeAttribute('aria-controls');
  state.menu?.remove();
  premiumSelectOpen = null;
  if (restoreFocus) state.trigger.focus();
}

document.addEventListener('click', e => {
  if (premiumSelectOpen && !premiumSelectOpen.menu.contains(e.target) && !premiumSelectOpen.wrap.contains(e.target)) closePremiumSelect();
});
document.addEventListener('keydown', e => {
  const state = premiumSelectOpen;
  if (!state) return;
  if (e.key === 'Tab') { closePremiumSelect(); return; }
  if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closePremiumSelect(true); return; }
  if (['Enter',' '].includes(e.key) && e.target.matches('.pselect-option')) {
    e.preventDefault();
    e.stopPropagation();
    e.target.click();
    return;
  }
  if (!['ArrowDown','ArrowUp','Home','End'].includes(e.key) || !e.target.closest('.pselect-list')) return;
  e.preventDefault();
  const enabled = [...state.list.querySelectorAll('.pselect-option:not(:disabled)')];
  const current = enabled.indexOf(document.activeElement);
  const next = e.key === 'Home' ? 0 : e.key === 'End' ? enabled.length - 1
    : e.key === 'ArrowDown' ? Math.min(enabled.length - 1, current + 1)
    : Math.max(0, current - 1);
  enabled[next]?.focus();
}, true);
window.addEventListener('resize', positionPremiumSelect);
document.addEventListener('scroll', positionPremiumSelect, true);

const premiumSelectObserver = new MutationObserver(records => {
  records.forEach(record => record.addedNodes.forEach(node => {
    if (node.nodeType === 1) initPremiumSelects(node);
  }));
});
premiumSelectObserver.observe(document.documentElement, {childList:true, subtree:true});

// ── PREMIUM DATE PICKERS ─────────────────────────────
// Keep the native date input as the source of truth so all existing `.value`,
// input/change listeners, validation, filters, imports, and save logic continue
// to work. Only the visible field and browser-owned calendar are replaced.
const premiumDateState = new WeakMap();
let premiumDateOpen = null;
let premiumDateSeq = 0;
const PDATE_MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const PDATE_WEEKDAYS = ['Su','Mo','Tu','We','Th','Fr','Sa'];

function premiumDateParts(value) {
  const m = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const y = +m[1], mon = +m[2] - 1, d = +m[3];
  const date = new Date(y, mon, d);
  return date.getFullYear() === y && date.getMonth() === mon && date.getDate() === d ? {y, m:mon, d} : null;
}
function premiumDateValue(y, m, d) {
  return `${y}-${String(m + 1).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
}
function premiumDateDisplay(value) {
  const p = premiumDateParts(value);
  return p ? `${String(p.m + 1).padStart(2,'0')}/${String(p.d).padStart(2,'0')}/${p.y}` : 'mm/dd/yyyy';
}
function premiumDateLabel(input) {
  const explicit = input.getAttribute('aria-label');
  const fieldLabel = input.closest('.fg')?.querySelector('label')?.textContent?.replace(/\s*\*.*/, '')?.trim();
  const known = {fDateFrom:'Activation date from',fDateTo:'Activation date to',lFrom:'Log date from',lTo:'Log date to'};
  return explicit || fieldLabel || known[input.id] || input.id.replace(/([a-z])([A-Z])/g, '$1 $2') || 'Date';
}
function premiumDateToday() {
  const n = new Date(); return {y:n.getFullYear(), m:n.getMonth(), d:n.getDate()};
}
function premiumDateAllowed(input, value) {
  return (!input.min || value >= input.min) && (!input.max || value <= input.max);
}
function syncPremiumDate(input) {
  const state = premiumDateState.get(input);
  if (!state) return;
  state.value.textContent = premiumDateDisplay(input.value);
  state.wrap.classList.toggle('is-filled', !!input.value);
  state.trigger.classList.toggle('is-placeholder', !input.value);
  state.trigger.disabled = input.disabled;
  state.trigger.setAttribute('aria-disabled', input.disabled ? 'true' : 'false');
  if (premiumDateOpen?.input === input) {
    const selected = premiumDateParts(input.value);
    if (selected) premiumDateOpen.cursor = {...selected};
    renderPremiumDate(premiumDateOpen);
  }
}
function enhancePremiumDate(input) {
  if (!(input instanceof HTMLInputElement) || input.type !== 'date' || premiumDateState.has(input)) return;
  const wrap = document.createElement('div');
  wrap.className = `pdate ${input.classList.contains('fc') ? 'pdate--field' : 'pdate--filter'}`;
  if (input.style.flex) wrap.style.flex = input.style.flex;
  if (input.style.minWidth) wrap.style.minWidth = input.style.minWidth;
  if (input.style.width) wrap.style.width = input.style.width;
  input.parentNode.insertBefore(wrap, input);
  wrap.appendChild(input);
  input.classList.add('pdate-native');
  input.tabIndex = -1;
  input.setAttribute('aria-hidden', 'true');

  const trigger = document.createElement('button');
  trigger.type = 'button';
  trigger.className = 'pdate-trigger';
  trigger.setAttribute('aria-haspopup', 'dialog');
  trigger.setAttribute('aria-expanded', 'false');
  trigger.setAttribute('aria-label', premiumDateLabel(input));
  const value = document.createElement('span');
  value.className = 'pdate-value';
  const icon = document.createElement('span');
  icon.className = 'pdate-icon';
  icon.setAttribute('aria-hidden', 'true');
  icon.innerHTML = '<svg viewBox="0 0 20 20"><rect x="3" y="4.5" width="14" height="12" rx="2"/><path d="M6.5 2.8v3.4M13.5 2.8v3.4M3 8h14"/></svg>';
  trigger.append(value, icon);
  wrap.appendChild(trigger);

  const state = {input, wrap, trigger, value, observer:null};
  premiumDateState.set(input, state);
  const valueDescriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
  if (valueDescriptor?.get && valueDescriptor?.set) {
    Object.defineProperty(input, 'value', {
      configurable:true,
      get() { return valueDescriptor.get.call(this); },
      set(next) { valueDescriptor.set.call(this, next); queueMicrotask(() => syncPremiumDate(this)); }
    });
  }
  state.observer = new MutationObserver(() => syncPremiumDate(input));
  state.observer.observe(input, {attributes:true, attributeFilter:['disabled','min','max','value']});
  input.addEventListener('input', () => syncPremiumDate(input));
  input.addEventListener('change', () => syncPremiumDate(input));
  trigger.addEventListener('click', e => {
    e.stopPropagation();
    premiumDateOpen?.input === input ? closePremiumDate() : openPremiumDate(input);
  });
  trigger.addEventListener('keydown', e => {
    if (!['Enter',' ','ArrowDown'].includes(e.key)) return;
    e.preventDefault(); openPremiumDate(input);
  });
  syncPremiumDate(input);
}
function initPremiumDates(root=document) {
  if (root instanceof HTMLInputElement && root.type === 'date') enhancePremiumDate(root);
  root.querySelectorAll?.('input[type="date"]').forEach(enhancePremiumDate);
}
function premiumDateLongLabel(y, m, d) {
  return new Date(y,m,d).toLocaleDateString(undefined,{weekday:'long',year:'numeric',month:'long',day:'numeric'});
}
function renderPremiumDate(state) {
  if (!state?.grid) return;
  const {y, m} = state.view;
  state.title.textContent = `${PDATE_MONTHS[m]} ${y}`;
  state.grid.innerHTML = '';
  const firstOffset = new Date(y,m,1).getDay();
  const selected = premiumDateParts(state.input.value);
  const today = premiumDateToday();
  for (let i=0; i<42; i++) {
    const date = new Date(y,m,1 - firstOffset + i);
    const py=date.getFullYear(), pm=date.getMonth(), pd=date.getDate();
    const dateValue = premiumDateValue(py,pm,pd);
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'pdate-day';
    btn.textContent = pd;
    btn.dataset.date = dateValue;
    btn.setAttribute('role','gridcell');
    btn.setAttribute('aria-label',premiumDateLongLabel(py,pm,pd));
    if (pm !== m) btn.classList.add('is-outside');
    if (today.y===py && today.m===pm && today.d===pd) { btn.classList.add('is-today'); btn.setAttribute('aria-current','date'); }
    if (selected && selected.y===py && selected.m===pm && selected.d===pd) { btn.classList.add('is-selected'); btn.setAttribute('aria-selected','true'); }
    if (state.cursor && state.cursor.y===py && state.cursor.m===pm && state.cursor.d===pd) btn.classList.add('is-cursor');
    if (!premiumDateAllowed(state.input,dateValue)) btn.disabled = true;
    btn.addEventListener('click', e => { e.stopPropagation(); choosePremiumDate(state,py,pm,pd); });
    btn.addEventListener('keydown', e => handlePremiumDateKey(e,state,py,pm,pd));
    state.grid.appendChild(btn);
  }
}
function positionPremiumDate() {
  const state = premiumDateOpen;
  if (!state?.menu?.isConnected) return;
  const rect = state.trigger.getBoundingClientRect();
  const gap = 8;
  const width = Math.min(304, window.innerWidth - gap * 2);
  state.menu.style.width = `${width}px`;
  const height = Math.min(state.menu.scrollHeight, window.innerHeight - gap * 2);
  const below = window.innerHeight - rect.bottom - gap;
  const above = rect.top - gap;
  const opensUp = below < height && above > below;
  const left = Math.min(Math.max(gap, rect.left), window.innerWidth - width - gap);
  const top = opensUp ? rect.top - height - 7 : rect.bottom + 7;
  state.menu.style.left = `${left}px`;
  state.menu.style.top = `${Math.max(gap, Math.min(top, window.innerHeight-height-gap))}px`;
  state.menu.classList.toggle('opens-up',opensUp);
}
function focusPremiumDateCursor(state) {
  requestAnimationFrame(() => state.grid.querySelector(`[data-date="${premiumDateValue(state.cursor.y,state.cursor.m,state.cursor.d)}"]:not(:disabled)`)?.focus({preventScroll:true}));
}
function shiftPremiumDateMonth(state, delta, focusDay=false) {
  const next = new Date(state.view.y,state.view.m + delta,1);
  state.view = {y:next.getFullYear(),m:next.getMonth()};
  const maxDay = new Date(state.view.y,state.view.m+1,0).getDate();
  state.cursor = {y:state.view.y,m:state.view.m,d:Math.min(state.cursor?.d || 1,maxDay)};
  renderPremiumDate(state); positionPremiumDate();
  if (focusDay) focusPremiumDateCursor(state);
}
function movePremiumDateCursor(state, y, m, d, amount) {
  const next = new Date(y,m,d + amount);
  state.cursor = {y:next.getFullYear(),m:next.getMonth(),d:next.getDate()};
  state.view = {y:state.cursor.y,m:state.cursor.m};
  renderPremiumDate(state); positionPremiumDate(); focusPremiumDateCursor(state);
}
function handlePremiumDateKey(e,state,y,m,d) {
  const moves = {ArrowLeft:-1,ArrowRight:1,ArrowUp:-7,ArrowDown:7};
  if (moves[e.key]) { e.preventDefault(); movePremiumDateCursor(state,y,m,d,moves[e.key]); return; }
  if (e.key==='Home') { e.preventDefault(); movePremiumDateCursor(state,y,m,d,-new Date(y,m,d).getDay()); return; }
  if (e.key==='End') { e.preventDefault(); movePremiumDateCursor(state,y,m,d,6-new Date(y,m,d).getDay()); return; }
  if (e.key==='PageUp' || e.key==='PageDown') { e.preventDefault(); shiftPremiumDateMonth(state,e.key==='PageUp'?-1:1,true); return; }
  if (e.key==='Enter' || e.key===' ') { e.preventDefault(); choosePremiumDate(state,y,m,d); }
}
function choosePremiumDate(state,y,m,d) {
  const next = premiumDateValue(y,m,d);
  if (!premiumDateAllowed(state.input,next)) return;
  const changed = state.input.value !== next;
  state.input.value = next;
  syncPremiumDate(state.input);
  closePremiumDate(true);
  if (changed) {
    state.input.dispatchEvent(new Event('input',{bubbles:true}));
    state.input.dispatchEvent(new Event('change',{bubbles:true}));
  }
}
function clearPremiumDate(state) {
  const changed = !!state.input.value;
  state.input.value = '';
  syncPremiumDate(state.input);
  closePremiumDate(true);
  if (changed) {
    state.input.dispatchEvent(new Event('input',{bubbles:true}));
    state.input.dispatchEvent(new Event('change',{bubbles:true}));
  }
}
function openPremiumDate(input) {
  if (input.disabled) return;
  closePremiumSelect(); closePremiumDate();
  const base = premiumDateState.get(input);
  if (!base) return;
  const selected = premiumDateParts(input.value);
  const today = premiumDateToday();
  const cursor = selected || today;
  const state = {...base,cursor:{...cursor},view:{y:cursor.y,m:cursor.m}};
  const menu = document.createElement('div');
  menu.className = 'pdate-menu';
  menu.id = `pdate-menu-${++premiumDateSeq}`;
  menu.setAttribute('role','dialog');
  menu.setAttribute('aria-label',`Choose ${premiumDateLabel(input)}`);
  const head = document.createElement('div'); head.className='pdate-head';
  const title = document.createElement('div'); title.className='pdate-title'; title.setAttribute('aria-live','polite');
  const nav = document.createElement('div'); nav.className='pdate-nav';
  const prev = document.createElement('button'); prev.type='button'; prev.className='pdate-nav-btn'; prev.setAttribute('aria-label','Previous month'); prev.innerHTML='<svg viewBox="0 0 20 20"><path d="m12.5 5-5 5 5 5"/></svg>';
  const next = document.createElement('button'); next.type='button'; next.className='pdate-nav-btn'; next.setAttribute('aria-label','Next month'); next.innerHTML='<svg viewBox="0 0 20 20"><path d="m7.5 5 5 5-5 5"/></svg>';
  prev.addEventListener('click',e=>{e.stopPropagation();shiftPremiumDateMonth(state,-1);});
  next.addEventListener('click',e=>{e.stopPropagation();shiftPremiumDateMonth(state,1);});
  nav.append(prev,next); head.append(title,nav); menu.appendChild(head);
  const weekdays=document.createElement('div'); weekdays.className='pdate-weekdays';
  PDATE_WEEKDAYS.forEach(day=>{const el=document.createElement('span');el.textContent=day;weekdays.appendChild(el);});
  menu.appendChild(weekdays);
  const grid=document.createElement('div'); grid.className='pdate-grid'; grid.setAttribute('role','grid'); menu.appendChild(grid);
  const foot=document.createElement('div'); foot.className='pdate-foot';
  const clear=document.createElement('button'); clear.type='button'; clear.className='pdate-foot-btn'; clear.textContent='Clear'; clear.addEventListener('click',e=>{e.stopPropagation();clearPremiumDate(state);});
  const todayBtn=document.createElement('button'); todayBtn.type='button'; todayBtn.className='pdate-foot-btn is-primary'; todayBtn.textContent='Today';
  const todayValue=premiumDateValue(today.y,today.m,today.d); todayBtn.disabled=!premiumDateAllowed(input,todayValue);
  todayBtn.addEventListener('click',e=>{e.stopPropagation();choosePremiumDate(state,today.y,today.m,today.d);});
  foot.append(clear,todayBtn); menu.appendChild(foot);
  state.menu=menu;state.title=title;state.grid=grid;
  document.body.appendChild(menu); premiumDateOpen=state;
  state.wrap.classList.add('is-open'); state.trigger.setAttribute('aria-expanded','true'); state.trigger.setAttribute('aria-controls',menu.id);
  renderPremiumDate(state); positionPremiumDate();
  requestAnimationFrame(()=>{menu.classList.add('is-visible');focusPremiumDateCursor(state);});
}
function closePremiumDate(restoreFocus=false) {
  const state=premiumDateOpen;if(!state)return;
  state.wrap.classList.remove('is-open');state.trigger.setAttribute('aria-expanded','false');state.trigger.removeAttribute('aria-controls');state.menu?.remove();premiumDateOpen=null;
  if(restoreFocus)state.trigger.focus();
}
document.addEventListener('click',e=>{if(premiumDateOpen&&!premiumDateOpen.menu.contains(e.target)&&!premiumDateOpen.wrap.contains(e.target))closePremiumDate();});
document.addEventListener('keydown',e=>{
  if(!premiumDateOpen)return;
  if(e.key==='Escape'){e.preventDefault();e.stopImmediatePropagation();closePremiumDate(true);}
  else if(e.key==='Tab')closePremiumDate();
},true);
window.addEventListener('resize',positionPremiumDate);
document.addEventListener('scroll',positionPremiumDate,true);
const premiumDateObserver=new MutationObserver(records=>records.forEach(record=>record.addedNodes.forEach(node=>{if(node.nodeType===1)initPremiumDates(node);})));
premiumDateObserver.observe(document.documentElement,{childList:true,subtree:true});

// ── THEME ─────────────────────────────────────────────
function toggleTheme() {
  const h = document.documentElement;
  const dark = h.hasAttribute('data-dark');
  dark ? h.removeAttribute('data-dark') : h.setAttribute('data-dark','');
  updateThemeButton();
  localStorage.setItem('cs-inv-theme', dark ? 'light' : 'dark');
  setTimeout(drawChart, 40);
}

// ── AUTH ──────────────────────────────────────────────
// onAuthStateChanged fires both on an explicit sign-in and when Firebase restores a
// persisted session on page load. doSignIn() sets _explicitLogin so we can tell a real
// Login apart from a page Refresh (F5 / reload) and log each as its own action.
let _explicitLogin = false;
function isPageReload() {
  try { const nav = performance.getEntriesByType('navigation')[0]; if (nav) return nav.type === 'reload'; } catch (e) {}
  try { return !!(performance.navigation && performance.navigation.type === 1); } catch (e) {}
  return false;
}
fauth.onAuthStateChanged(async user => {
  if (user) {
    currentUser = user;
    await loadUserRole(user);
    document.getElementById('authOv').style.display = 'none';
    document.getElementById('appNav').style.display = '';
    document.getElementById('appMain').style.display = '';
    updateNavUser();
    applyRoleRestrictions();
    loadInventory();
    // Load the full log history BEFORE recording this session's Login/Refresh.
    // addLog() persists the in-memory LOGS array as the cache; if it runs while
    // LOGS is still empty (pre-load) it clobbers the cached history down to that
    // one new entry AND advances the saved cursor past everything — so the next
    // loadLogs() sees a "fresh" 1-entry cache and only the newest log survives.
    await loadLogs();
    if (_explicitLogin) {
      _explicitLogin = false;
      await addLog('Login', `Signed in as ${user.email}`);
    } else if (isPageReload()) {
      await addLog('Refresh', `Refreshed the app`);
    } else {
      await addLog('Login', `Signed in as ${user.email}`);
    }
    await loadSelections();
    if (currentUser === user) startClientListListener();
    if (currentRole === 'admin') loadUsers();
    startSyncListener();
    initAutoBackup();
    pruneOldLogs();                           // daily, editors only, best-effort — never blocks the UI
    setTimeout(maybePromptDeviceName, 500);   // one-time nudge to name this device
  } else {
    stopSyncListener();
    stopClientListListener();
    const clientDialog = document.getElementById('clientNameDialog');
    if (clientDialog.open) clientDialog.close();
    clientNameEditor = null;
    if (_abTimer) clearInterval(_abTimer);
    _abTimer = null; clearTimeout(_abDeferT); AB = null;
    currentUser = null; currentRole = 'viewer';
    DB=[]; LOGS=[]; fd=[]; fl=[]; recentViewed=[]; _logsReady=false;
    USERS=[]; _usersAt=0; _umSig=''; SELECTIONS={clients:[],products:[],providers:[],routes:[]};
    persistentSelIds = new Set();
    document.getElementById('authOv').style.display = 'flex';
    document.getElementById('appNav').style.display = 'none';
    document.getElementById('appMain').style.display = 'none';
    setNavUserChip('—');
    renderDash(); renderTbl(); renderLogs();
  }
});

async function doSignIn() {
  const email = document.getElementById('authEmail').value.trim();
  const pass  = document.getElementById('authPass').value;
  const err   = document.getElementById('authErr');
  if (!email || !pass) { err.textContent = 'Enter email and password.'; return; }
  err.textContent = 'Signing in…';
  try { _explicitLogin = true; await fauth.signInWithEmailAndPassword(email, pass); }
  catch(e) { _explicitLogin = false; err.textContent = e.message; }
}
function doSignOut() { document.getElementById('soOv').classList.add('on'); }
function confirmSignOut() { document.getElementById('soOv').classList.remove('on'); fauth.signOut(); }

// The nav chip shows the device name once set (the useful identity when everyone
// shares one login), else the email. Full email + hint live in the tooltip.
function updateNavUser() {
  const el = document.getElementById('navUser'); if (!el) return;
  const email = currentUser?.email || '—';
  const name  = deviceName();
  const label = name || email;
  setNavUserChip(label);
  el.dataset.tooltip = name ? `Signed in as ${email}\nThis device: ${name} — click to rename`
                            : `Signed in as ${email}\nClick to name this device`;
}
// The chip carries an initial tile + the label, so the two spans are written
// separately — never the button's own textContent, which would drop the tile.
function setNavUserChip(label) {
  const nameEl  = document.getElementById('navUserName');
  const badgeEl = document.getElementById('navUserBadge');
  const text = String(label || '—').trim() || '—';
  if (nameEl)  nameEl.textContent  = text;
  if (badgeEl) badgeEl.textContent = /[a-z0-9]/i.test(text[0]) ? text[0].toUpperCase() : '—';
}
function openDeviceModal(firstRun=false) {
  const p = devicePlatform();
  document.getElementById('devNameInp').value   = deviceName();
  document.getElementById('devDetected').textContent = `${p.browser} · ${p.os}`;
  document.getElementById('devIdShow').textContent   = '#' + deviceId();
  const hint = document.getElementById('devFirstRunHint');
  if (hint) hint.style.display = firstRun ? '' : 'none';
  const cancel = document.getElementById('devCancelBtn');
  if (cancel) cancel.textContent = firstRun ? 'Skip for now' : 'Cancel';
  document.getElementById('devOv').classList.add('on');
  setTimeout(() => document.getElementById('devNameInp').focus(), 50);
}
function closeDeviceModal() { document.getElementById('devOv').classList.remove('on'); }
// One-time nudge: the first time the app runs on a browser with no device name,
// auto-open the dialog so people name their computer without being told. The flag
// is set as soon as we ask, so it never nags again — dismiss (Skip/✕) or Save, it
// won't reappear, and they can still name it later from the nav chip.
function maybePromptDeviceName() {
  if (deviceName()) return;
  let asked = ''; try { asked = localStorage.getItem(DEVICE_PROMPTED_KEY) || ''; } catch(e) {}
  if (asked) return;
  try { localStorage.setItem(DEVICE_PROMPTED_KEY, '1'); } catch(e) {}
  openDeviceModal(true);
}
function saveDeviceName() {
  const v = setDeviceName(document.getElementById('devNameInp').value);
  updateNavUser();
  closeDeviceModal();
  showToast(v ? `This device is now named “${v}”.` : 'Device name cleared.', 'success');
}

// ── LOCAL CACHE + DELTA SYNC ──────────────────────────────
// The inventory is large (thousands of docs), so re-reading the whole collection
// on every login / reload / Sync is the dominant Firebase read cost. Instead we keep
// a local IndexedDB copy and, after one cold load, fetch only the records that changed
// since last time (updatedAt > cursor). Deletions ride in on tombstones, and a one-doc
// record count (meta/invStats) verifies on every warm load that the cache is still whole.
// A forced full reload is the last resort, not the routine. Everything degrades gracefully
// to a full read if IndexedDB or the delta path ever fails, so the app can't get stuck.
const IDB_NAME = 'cs-inv-cache', IDB_VER = 1;
const DELTA_REWIND_MS = 2 * 60 * 1000;        // re-fetch a 2-min overlap to tolerate clock skew
// Backstop only. The invStats counter below catches anything that changes the RECORD COUNT
// within seconds, so this no longer has to run daily — it now just bounds how long an edit
// that never bumped updatedAt could sit unnoticed in a local cache. Two ways that happens:
// someone editing straight in the Firebase console, or a writer whose laptop clock is behind
// by more than DELTA_REWIND_MS, so its updatedAt lands before other clients' cursors. Live
// sync still catches the second case for anyone with the app OPEN (the signal carries record
// ids, not timestamps) — this backstop only covers a client that was closed at the time.
// At ~8,000 reads a pop, daily was costing ~26k reads/day across the team; 14 days costs ~1.8k.
const FULL_REFRESH_MS = 14 * 24 * 60 * 60 * 1000;
// Bump to push every client through ONE full reconcile on its next load, for changes that need
// a known-good starting point. v1: seed meta/invStats and give every browser a verified cache
// for it to count. Costs one cold load per browser, once.
const INV_CACHE_VERSION = 1;
// Bump when a shipped bug could have written a corrupt logs cache. A client whose stored
// logsCacheVer differs (older clients have none) does ONE forced full log reload on next
// load, discarding the bad cache, then resumes normal incremental sync. v2: recover the
// clients poisoned by the pre-fix addLog-before-loadLogs 1-entry cache bug.
const LOGS_CACHE_VERSION = 2;
let _idb = null;

function idbOpen() {
  if (_idb) return Promise.resolve(_idb);
  if (!('indexedDB' in window)) return Promise.reject(new Error('no indexedDB'));
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, IDB_VER);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('inventory')) db.createObjectStore('inventory', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
    };
    req.onsuccess = () => { _idb = req.result; resolve(_idb); };
    req.onerror = () => reject(req.error);
  });
}
function _idbDone(tx) { return new Promise((res, rej) => { tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error); }); }
function _idbReq(r)   { return new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); }

async function cacheGetAllInv() {
  try { const db = await idbOpen(); return (await _idbReq(db.transaction('inventory','readonly').objectStore('inventory').getAll())) || []; }
  catch(e) { return []; }
}
async function cacheReplaceInv(recs) {
  try { const db = await idbOpen(); const tx = db.transaction('inventory','readwrite'); const os = tx.objectStore('inventory');
        os.clear(); recs.forEach(r => os.put(r)); await _idbDone(tx); }
  catch(e) { console.error('cacheReplaceInv:', e); }
}
async function cachePutInv(recs) {
  if (!recs || !recs.length) return;
  try { const db = await idbOpen(); const tx = db.transaction('inventory','readwrite'); const os = tx.objectStore('inventory');
        recs.forEach(r => os.put(r)); await _idbDone(tx); }
  catch(e) { console.error('cachePutInv:', e); }
}
async function cacheDelInv(ids) {
  if (!ids || !ids.length) return;
  try { const db = await idbOpen(); const tx = db.transaction('inventory','readwrite'); const os = tx.objectStore('inventory');
        ids.forEach(id => os.delete(id)); await _idbDone(tx); }
  catch(e) { console.error('cacheDelInv:', e); }
}
async function kvGet(key) {
  try { const db = await idbOpen(); return await _idbReq(db.transaction('kv','readonly').objectStore('kv').get(key)); }
  catch(e) { return undefined; }
}
async function kvSet(key, val) {
  try { const db = await idbOpen(); const tx = db.transaction('kv','readwrite'); tx.objectStore('kv').put(val, key); await _idbDone(tx); }
  catch(e) { console.error('kvSet:', e); }
}
function maxUpdatedAt(arr) {
  let m = '';
  for (const r of arr) { const u = r.updatedAt || r.createdAt || ''; if (u > m) m = u; }
  return m;
}
function rewindIso(iso, ms) {
  const t = Date.parse(iso); if (isNaN(t)) return '';
  return new Date(t - ms).toISOString();
}
// ── SHARED RECORD COUNT (cache integrity) ─────────────────
// Firestore's count() aggregate isn't in the compat build we load, so we keep the total
// ourselves: one tiny doc moved by FieldValue.increment on every path that creates or
// deletes a record. A warm load reads that ONE doc and compares it to the local cache —
// a mismatch means this client missed something no delta query can show it (a tombstone
// trimmed before it reconnected, a record deleted straight from the Firebase console),
// and only then does it pay for a full reconcile.
const INV_STATS_DOC = 'invStats';
// If the counter itself goes wrong — a failed increment, or a viewer who can't write meta/
// and so can't correct it — an unguarded check would force a full reload on EVERY load.
// After a reconcile that couldn't heal the counter we stop consulting it for this long,
// capping the worst case at one full reload per day: the old behaviour, never worse.
const INV_STATS_DISTRUST_MS = 24 * 60 * 60 * 1000;
// The guard above only arms when we COULDN'T write the healed count (viewers). An editor's
// write succeeds, so it never arms for them — yet a write race can still leave the counter
// wrong: client A publishes count=N from its full load just as client B creates a record and
// increments to N+1, and A's write lands last. Every warm load then sees a mismatch and pays
// another 8,000-read reconcile. This cooldown arms whenever a mismatch actually TRIGGERS a
// reload, regardless of whether the heal wrote, so the repeat case costs one reconcile per
// window instead of one per load. The first reload still happens immediately.
const INV_STATS_RELOAD_COOLDOWN_MS = 6 * 60 * 60 * 1000;

async function serverInvCount() {
  try {
    const snap = await fdb.collection('meta').doc(INV_STATS_DOC).get();
    const n = snap.exists ? snap.data().count : null;
    return typeof n === 'number' ? n : null;   // absent / not yet seeded → caller skips the check
  } catch(e) { console.error('serverInvCount:', e); return null; }
}
async function invStatsDistrusted() {
  const until = await kvGet('invStatsDistrustUntil');
  return !!until && Date.now() < until;
}
async function invStatsReloadCoolingDown() {
  const at = await kvGet('invStatsReloadAt');
  return !!at && Date.now() - at < INV_STATS_RELOAD_COOLDOWN_MS;
}
// Move the shared count by a local create/delete. increment() is atomic, so concurrent
// editors can't clobber each other. Best effort: a failure here costs a later reconcile,
// never data.
async function bumpInvCount(delta) {
  if (!delta) return;
  try {
    await fdb.collection('meta').doc(INV_STATS_DOC).set({
      count: firebase.firestore.FieldValue.increment(delta),
      at: new Date().toISOString()
    }, { merge: true });
  } catch(e) { console.error('bumpInvCount:', e); }
}
// Publish the true total after a full load, healing whatever drift the increments picked up.
// Returns false when we couldn't write it (viewers have read-only access to meta/).
async function resetInvCount(n) {
  try {
    await fdb.collection('meta').doc(INV_STATS_DOC).set({
      count: n, at: new Date().toISOString(), by: currentUser?.email || ''
    }, { merge: true });
    return true;
  } catch(e) { return false; }
}
// Mirror a local change into the cache AND notify other open clients (one call per write path).
// `added` is how many of `ids` are brand-new records; the rest are updates, which don't move
// the total. Deletes arrive in `del`, so the two together give the net change to the count.
function propagateChange(ids = [], del = [], full = false, added = 0) {
  cachePutInv(ids.map(id => DB.find(r => r.id === id)).filter(Boolean));
  cacheDelInv(del);
  if (del.length) recordDeletions(del);   // persistent tombstone so closed clients catch the delete
  bumpInvCount(added - del.length);       // keep the shared record count honest
  broadcastSync(ids, del, full);
}
// Deletions don't show up in an `updatedAt >` delta query, so we also append a small
// tombstone. A client that was closed when a record was deleted reads this on its next
// load and drops the record locally — no full re-read needed. (count() isn't available
// in this Firestore build, so this is how remote deletes reach reopened clients.)
async function recordDeletions(ids) {
  const clean = (ids || []).filter(Boolean);
  if (!clean.length) return;
  try {
    await fdb.collection('meta').doc('deletions').set({
      items: firebase.firestore.FieldValue.arrayUnion({ ids: clean, at: new Date().toISOString() })
    }, { merge: true });
  } catch(e) { console.error('recordDeletions:', e); }
}
async function applyRemoteDeletions(sinceIso) {
  try {
    const snap = await fdb.collection('meta').doc('deletions').get();
    if (!snap.exists) return;
    const items = snap.data().items || [];
    const goneIds = [];
    for (const it of items) if (it && it.at && it.at > sinceIso && Array.isArray(it.ids)) goneIds.push(...it.ids);
    if (goneIds.length) {
      const gone = new Set(goneIds);
      DB = DB.filter(r => !gone.has(r.id));
      goneIds.forEach(id => persistentSelIds.delete(id));
      await cacheDelInv(goneIds);
    }
    // Keep the tombstone doc bounded — trim oldest once it grows large (best effort).
    if (items.length > 1500) {
      const trimmed = items.slice().sort((a,b) => (a.at||'').localeCompare(b.at||'')).slice(-1000);
      await fdb.collection('meta').doc('deletions').set({ items: trimmed });
    }
  } catch(e) { console.error('applyRemoteDeletions:', e); }
}

// ── FIRESTORE LOAD ────────────────────────────────────
async function loadInventory() {
  _invLoading = true;
  try {
    const cached  = await cacheGetAllInv();
    const cursor  = await kvGet('invCursor');
    const lastFull= await kvGet('invFullAt');
    const cacheVer= await kvGet('invCacheVer');
    const stale   = !lastFull || (Date.now() - Date.parse(lastFull) > FULL_REFRESH_MS);
    const upgraded= cacheVer !== INV_CACHE_VERSION;   // first load after a bump → one forced reconcile
    if (upgraded || !cached.length || !cursor || stale) { await fullLoadInventory(); return; }

    // Warm path: pull only records changed since last sync.
    DB = cached;
    const since = rewindIso(cursor, DELTA_REWIND_MS) || cursor;
    // Apply remote deletions FIRST, so an undo-restore in this same window (which arrives
    // as an add/update below) wins over its own tombstone.
    await applyRemoteDeletions(since);
    const snap  = await fdb.collection('inventory').where('updatedAt', '>', since).get();
    const changed = snap.docs.map(d => ({...d.data(), id:d.id}));
    if (changed.length) {
      changed.forEach(rec => { const i = DB.findIndex(r => r.id===rec.id); if (i>-1) DB[i]=rec; else DB.push(rec); });
      await cachePutInv(changed);
    }
    // Integrity net: one doc read says whether this cache still holds every record the server
    // has. Disagreement means we missed something a delta query can't reveal → reconcile in
    // full. Skipped while the counter is under suspicion, so a bad counter can't turn every
    // single load into an 8,000-read reload.
    if (!(await invStatsDistrusted()) && !(await invStatsReloadCoolingDown())) {
      const cnt = await serverInvCount();
      if (cnt != null && cnt !== DB.length) {
        // Stamp BEFORE reloading: if the reconcile can't heal the counter (a write race
        // that re-breaks it, a heal that loses the race again), the next load skips the
        // check instead of paying for the same reconcile over and over.
        await kvSet('invStatsReloadAt', Date.now());
        await fullLoadInventory();
        return;
      }
    }
    await kvSet('invCursor', maxUpdatedAt(DB) || cursor);
    refreshInventoryRecent();
  } catch(e) {
    console.error('loadInventory (delta):', e);
    try { await fullLoadInventory(); }                 // any delta failure → safe full reload
    catch(e2) { console.error('loadInventory (full fallback):', e2); if (DB.length) refreshInventoryRecent(); }
  } finally { _invLoading = false; }
}
async function fullLoadInventory() {
  const snap = await fdb.collection('inventory').orderBy('client').get();
  DB = snap.docs.map(d => ({...d.data(), id:d.id}));
  await cacheReplaceInv(DB);
  await kvSet('invCursor', maxUpdatedAt(DB));
  await kvSet('invFullAt', new Date().toISOString());
  await kvSet('invCacheVer', INV_CACHE_VERSION);
  refreshInventoryRecent();          // paint first — the counter bookkeeping below isn't user-visible
  // DB is authoritative now, so publish the true total and clear any drift the increments
  // accumulated. If we can't write it, stop consulting the counter for a day rather than
  // letting it force this reconcile on every load.
  const healed = await resetInvCount(DB.length);
  await kvSet('invStatsDistrustUntil', healed ? 0 : Date.now() + INV_STATS_DISTRUST_MS);
}
function activityStamp(r) {
  return r?.updatedAt || r?.createdAt || '';
}
function loadPinned() {
  try { pinnedIds = new Set(JSON.parse(localStorage.getItem('cs-inv-pinned') || '[]')); } catch(e) { pinnedIds = new Set(); }
}
function savePinned() {
  localStorage.setItem('cs-inv-pinned', JSON.stringify([...pinnedIds]));
}
// Numeric-aware comparator so the Number column sorts as real numbers (9 before
// 100, never "100" before "9"), and text columns still get sensible natural order.
function invCompare(a, b, col, dir) {
  return String(a?.[col] ?? '').localeCompare(String(b?.[col] ?? ''), undefined, { numeric: true }) * dir;
}
// Most-recent batches share one updatedAt value. Keep that batch together and use
// Number ascending as the deterministic tie-breaker instead of random Firestore ids.
function inventoryRecentCompare(a, b) {
  return activityStamp(b).localeCompare(activityStamp(a))
    || invCompare(a, b, 'number', 1)
    || String(a.id||'').localeCompare(String(b.id||''));
}
// Reflect the active sort column/direction as the ▲/▼ arrow on its header
// (clears all arrows when sortCol is null — the default most-recent order).
function updateSortHeader() {
  document.querySelectorAll('#invTbl th.sort').forEach(th => {
    th.classList.remove('asc','desc');
    th.setAttribute('aria-sort', 'none');
  });
  if (sortCol && colIdx[sortCol] != null) {
    const activeHeader = [...document.querySelectorAll('#invTbl th')][colIdx[sortCol]];
    activeHeader?.classList.add(sortDir===1 ? 'asc' : 'desc');
    activeHeader?.setAttribute('aria-sort', sortDir===1 ? 'ascending' : 'descending');
  }
}
// DEFAULT order — pinned first, then most-recently-touched on top. Used on load,
// on refresh, and after a SINGLE add/edit/delete, so the row you just changed
// jumps to the top where you can see it.
function sortInventoryByActivity() {
  const pinned   = DB.filter(r => pinnedIds.has(r.id));
  const unpinned = DB.filter(r => !pinnedIds.has(r.id));
  pinned.sort(inventoryRecentCompare); unpinned.sort(inventoryRecentCompare);
  DB.length = 0;
  for (const r of [...pinned, ...unpinned]) DB.push(r);
}
// BULK order — pinned rows first, then the rows just edited/uploaded lifted to the
// top and sorted Number ascending, then everyone else in the default recent order.
// Used only after a CSV upload or a bulk edit, so you land right on the batch you
// changed, in clean numeric order (like the source spreadsheet), rest still below.
// Split out non-mutating so the Reset dialog can work out the order rows will land in — and
// therefore the times they will get — before anything is written.
function orderEditedFirst(editedIds) {
  const edited = new Set(editedIds || []);
  const byNum = (a,b) => invCompare(a,b,'number',1);
  const pinned     = DB.filter(r => pinnedIds.has(r.id));
  const editedRows = DB.filter(r => !pinnedIds.has(r.id) && edited.has(r.id));
  const rest       = DB.filter(r => !pinnedIds.has(r.id) && !edited.has(r.id));
  pinned.sort(inventoryRecentCompare); // pins keep their usual spot at the very top
  editedRows.sort(byNum);  // the batch you just changed, low→high by Number
  rest.sort(inventoryRecentCompare);   // everything else stays in default most-recent order
  return [...pinned, ...editedRows, ...rest];
}
function sortInventoryEditedFirst(editedIds) {
  const ordered = orderEditedFirst(editedIds);
  DB.length = 0;
  for (const r of ordered) DB.push(r);
}
// Both refreshes keep DB order equal to on-screen order, which
// assignPostingTimes() and pagination both rely on.
function refreshInventoryRecent(resetPage=true) {
  sortInventoryByActivity();
  sortCol = null; sortDir = 1; updateSortHeader();       // default view: no column arrow
  fd = [...DB];
  if (resetPage) pg = 1;
  renderTbl();
  renderDash();
}
function refreshInventoryEditedFirst(editedIds, resetPage=true) {
  sortInventoryEditedFirst(editedIds);
  sortCol = null; sortDir = 1; updateSortHeader();       // custom order, no column arrow
  fd = [...DB];
  if (resetPage) pg = 1;
  renderTbl();
  renderDash();
}
async function syncData() {
  const btn = document.getElementById('syncBtn');
  btn.classList.add('syncing');
  // Refreshes THIS client only. Real changes already auto-broadcast to other open
  // users, so the button intentionally does NOT force everyone to full-reload — at
  // this inventory size that would cost ~8k reads per open user per click.
  try { await Promise.all([loadInventory(), loadLogs(), loadSelections()]); }
  finally { btn.classList.remove('syncing'); }
}
async function loadLogs() {
  try {
    const cachedLogs = await kvGet('logsCache');
    const cursor     = await kvGet('logsCursor');
    const lastFull   = await kvGet('logsFullAt');
    const cacheVer   = await kvGet('logsCacheVer');
    const stale      = !lastFull || (Date.now() - Date.parse(lastFull) > FULL_REFRESH_MS);
    const upgraded   = cacheVer !== LOGS_CACHE_VERSION;   // first load after a fix that may have left a bad cache → force one full reload
    if (upgraded || !cachedLogs || !cachedLogs.length || !cursor || stale) {
      const snap = await fdb.collection('logs').orderBy('datetime','desc').limit(500).get();
      LOGS = snap.docs.map(d => ({...d.data(), id:d.id}));
      await kvSet('logsFullAt', new Date().toISOString());
      await kvSet('logsCacheVer', LOGS_CACHE_VERSION);
    } else {
      LOGS = cachedLogs;
      const snap = await fdb.collection('logs').where('datetime','>', cursor).orderBy('datetime','desc').get();
      const fresh = snap.docs.map(d => ({...d.data(), id:d.id}));
      if (fresh.length) {
        const known = new Set(LOGS.map(l => l.id));
        const add = fresh.filter(l => !known.has(l.id));
        if (add.length) LOGS = [...add, ...LOGS].slice(0, 500);
      }
    }
    _logCursor = LOGS[0]?.datetime || '';
    kvSet('logsCache', LOGS); kvSet('logsCursor', _logCursor);
    fl = [...LOGS]; renderLogs();
    _logsReady = true;   // safe for addLog to persist the cache from here on
  } catch(e) {
    console.error('loadLogs:', e);
    if (!LOGS.length) {
      try { const snap = await fdb.collection('logs').orderBy('datetime','desc').limit(500).get();
            LOGS = snap.docs.map(d => ({...d.data(), id:d.id})); _logCursor = LOGS[0]?.datetime||''; fl=[...LOGS]; renderLogs(); _logsReady = true; }
      catch(e2) { console.error('loadLogs (fallback):', e2); }
    }
  }
}

// ── LIVE SYNC (lightweight cross-client refresh) ──────────
// Every open client watches ONE tiny doc (meta/syncSignal). When someone
// changes inventory they write the affected record ids here; other clients
// fetch just those docs and patch them in place. This is deliberately NOT a
// real-time listener on the whole inventory collection — only this single doc
// is watched, so idle cost is ~zero and each change costs other clients only
// the reads for the records that actually changed.
// Adds/updates beyond SYNC_LIMIT → full reload (each changed row costs a read to fetch,
// so past a few hundred it's cheaper to just reload all). Deletes are free for receivers
// to apply (the ids ride inside the signal), so they get a much higher cap — bounded only
// by the signal doc's size, not by read cost.
const SYNC_LIMIT = 300;
const DEL_LIMIT  = 1000;
// Unique to this page load. Multiple people/devices can intentionally share one
// Firebase account, so the account UID cannot identify which client originated a
// change. A per-session id lets only the exact source tab ignore its own signal.
const SYNC_SOURCE_ID = (() => {
  try { return crypto.randomUUID(); }
  catch(e) { return `${deviceId()}-${Date.now()}-${Math.random().toString(16).slice(2)}`; }
})();
// If the ONE watched doc's listener dies by ERROR (not a normal network blip — the SDK
// auto-recovers those for free), re-arm it with bounded exponential backoff so live sync
// heals itself instead of silently staying dead until someone reloads. Terminal auth errors
// are NOT retried (they'd loop forever, burning reads); a healthy re-attach resets the count.
const SYNC_RETRY_MAX     = 5;
const SYNC_RETRY_BASE_MS = 2000;
async function broadcastSync(ids = [], del = [], full = false) {
  if (!currentUser) return;
  const tooBig = ids.length > SYNC_LIMIT || del.length > DEL_LIMIT;
  try {
    await fdb.collection('meta').doc('syncSignal').set({
      at:   new Date().toISOString(),
      by:   currentUser.uid || '',
      source: SYNC_SOURCE_ID,
      ids:  (full || tooBig) ? [] : ids.filter(Boolean),
      del:  (full || tooBig) ? [] : del.filter(Boolean),
      full: full || tooBig
    });
  } catch(e) { console.error('broadcastSync:', e); }
}
function startSyncListener() {
  if (_syncUnsub) return;
  _syncPrimed = false;
  _syncUnsub = fdb.collection('meta').doc('syncSignal').onSnapshot(snap => {
    const sig = snap.data();
    // First callback is the doc's current state at attach — baseline only; a healthy attach
    // also means we're connected, so clear any backoff left over from a prior failure.
    if (!_syncPrimed) { _syncPrimed = true; _syncRetry = 0; _lastSyncAt = sig?.at || ''; return; }
    if (!sig || !sig.at || sig.at === _lastSyncAt) return;
    _lastSyncAt = sig.at;
    // Skip only the tab that sent this signal. Do not compare Firebase UIDs here:
    // several legitimate users share one login and therefore have the same UID.
    if (sig.source && sig.source === SYNC_SOURCE_ID) return;
    applyRemoteSync(sig);
  }, err => {
    console.error('sync listener:', err);
    // The listener is dead now. Clear the handle so startSyncListener() can re-arm — its
    // `if (_syncUnsub) return` guard would otherwise refuse forever. Then retry with backoff,
    // unless the error is terminal (auth) or we've signed out / exhausted attempts.
    _syncUnsub = null; _syncPrimed = false;
    if (err?.code === 'permission-denied' || err?.code === 'unauthenticated') return;
    if (!currentUser || _syncRetry >= SYNC_RETRY_MAX) return;
    const delay = Math.min(SYNC_RETRY_BASE_MS * 2 ** _syncRetry, 30000);
    _syncRetry++;
    setTimeout(() => { if (currentUser && !_syncUnsub) startSyncListener(); }, delay);
  });
}
function stopSyncListener() {
  if (_syncUnsub) { _syncUnsub(); _syncUnsub = null; }
  _syncPrimed = false; _lastSyncAt = ''; _syncRetry = 0;
}
function isInvFilterActive() {
  return ['fSearch','fClient','fStatus','fProduct','fProvider','fDateFrom','fDateTo']
    .some(id => document.getElementById(id)?.value) || showDupes;
}
async function applyRemoteSync(sig) {
  if (_invLoading) return;   // an initial/explicit load is in flight and will capture this change
  const btn = document.getElementById('syncBtn');
  btn?.classList.add('syncing');
  try {
    if (sig.full) {
      const keepPg = pg;
      await loadInventory();            // delta reload (picks up the changed rows cheaply)
      await refreshLogsIncremental();   // pull only NEW logs, not a full 500-doc re-read
      pg = keepPg; remoteRerender();    // keep the viewer's page/search instead of jumping to page 1
      return;
    }
    // Deletes: ids ride in the signal, so no reads needed to drop them locally.
    const goneIds = [...(sig.del || [])];
    if (sig.del?.length) {
      const gone = new Set(sig.del);
      DB = DB.filter(r => !gone.has(r.id));
      sig.del.forEach(id => persistentSelIds.delete(id));
    }
    // Adds/updates: fetch just the affected records (documentId 'in' → chunk by 10, in parallel).
    const ids = (sig.ids || []).filter(Boolean);
    const chunks = [];
    for (let i = 0; i < ids.length; i += 10) chunks.push(ids.slice(i, i + 10));
    const results = await Promise.all(chunks.map(chunk =>
      fdb.collection('inventory').where(firebase.firestore.FieldPath.documentId(), 'in', chunk).get()
        .then(qs => ({ chunk, qs }))
    ));
    const fetched = [];
    for (const { chunk, qs } of results) {
      const found = new Set();
      qs.forEach(d => {
        found.add(d.id);
        const rec = {...d.data(), id:d.id};
        fetched.push(rec);
        const idx = DB.findIndex(r => r.id === d.id);
        if (idx > -1) DB[idx] = rec; else DB.push(rec);
      });
      // Requested but not returned → deleted after the ping; drop it locally.
      chunk.forEach(id => { if (!found.has(id)) { goneIds.push(id); DB = DB.filter(r => r.id !== id); persistentSelIds.delete(id); } });
    }
    cachePutInv(fetched);            // keep the local cache in step with the remote change
    cacheDelInv(goneIds);
    remoteRerender();
    await refreshLogsIncremental();
  } catch(e) { console.error('applyRemoteSync:', e); }
  finally { btn?.classList.remove('syncing'); }
}
// Re-render after a remote patch without yanking the viewer around: keep their
// active search/filter and their current page (clamped) instead of resetting.
function remoteRerender() {
  const keepPg = pg;
  if (isInvFilterActive()) applyF();          // rebuilds fd from current filters (sets pg=1)
  else refreshInventoryRecent(false);         // no filter: fd=DB, keep page
  const sz = parseInt(EL?.pgSize?.value || 50);
  const tp = Math.max(1, Math.ceil(fd.length / sz));
  pg = Math.min(Math.max(1, keepPg), tp);
  renderTbl();
  renderDash();
}
async function refreshLogsIncremental() {
  try {
    if (!_logCursor) { _logCursor = LOGS[0]?.datetime || ''; return; }
    const snap = await fdb.collection('logs')
      .where('datetime', '>', _logCursor).orderBy('datetime', 'desc').get();
    if (snap.empty) return;
    const known = new Set(LOGS.map(l => l.id));
    const add = snap.docs.map(d => ({...d.data(), id:d.id})).filter(l => !known.has(l.id));
    if (!add.length) return;
    LOGS = [...add, ...LOGS].slice(0, 500);
    _logCursor = LOGS[0]?.datetime || _logCursor;
    kvSet('logsCache', LOGS); kvSet('logsCursor', _logCursor);
    fl = [...LOGS]; renderLogs();
  } catch(e) { console.error('refreshLogsIncremental:', e); }
}

// ── NAVIGATION ────────────────────────────────────────
function go(tab, btn) {
  if (tab==='admin' && currentRole!=='admin') return;
  if (tab==='logs'  && currentRole==='viewer') return;
  document.querySelectorAll('.page').forEach(el => {
    el.classList.remove('on');
    el.setAttribute('aria-hidden', 'true');
  });
  document.querySelectorAll('.nav-btn').forEach(el => {
    el.classList.remove('on');
    el.removeAttribute('aria-current');
  });
  const page = document.getElementById('page-'+tab);
  page.classList.add('on');
  page.setAttribute('aria-hidden', 'false');
  btn.classList.add('on');
  btn.setAttribute('aria-current', 'page');
  if (tab==='dashboard') renderDash();
  if (tab==='inventory') renderTbl();
  if (tab==='logs')      renderLogs();
  if (tab==='admin')     { loadUsers(); renderAutoBackupCard(); }
}

// ── DASHBOARD ─────────────────────────────────────────
function renderDash() {
  const counts = {}; STATUSES.forEach(s => counts[s]=0);
  DB.forEach(r => counts[r.status] = (counts[r.status]||0)+1);
  if (EL.sTotal)    EL.sTotal.textContent    = DB.length.toLocaleString();
  if (EL.sActive)   EL.sActive.textContent   = (counts['Active']||0).toLocaleString();
  if (EL.sAvail)    EL.sAvail.textContent    = (counts['Available']||0).toLocaleString();
  if (EL.sReserved) EL.sReserved.textContent = (counts['Reserved']||0).toLocaleString();

  if (EL.dRecent) {
    if (!recentViewed.length) {
      EL.dRecent.innerHTML = '<p style="color:var(--t3);font-size:12px">No recently viewed numbers.</p>';
    } else {
      EL.dRecent.innerHTML = recentViewed.slice(0,6).map(r => `
        <div class="li" onclick="openSP('${esc(r.id)}')" style="cursor:pointer">
          <div class="li-left"><div class="li-name">${esc(r.number)}</div><div class="li-sub">${esc(r.client)} · ${esc(r.product)}</div></div>
          <span class="badge ${bclass(r.status)}">${esc(r.status)}</span>
        </div>`).join('');
    }
  }

  const total = DB.length || 1;
  const colors = {Active:'#ff7043',Available:'#65c878',Reserved:'#e8bd59',Inactive:'#8d5bea'};
  if (EL.dStatus) {
    EL.dStatus.innerHTML = Object.entries(counts).map(([s,c]) => `
      <div class="sbar">
        <div class="sbar-row"><span>${esc(s)}</span><span>${c} (${Math.round(c/total*100)}%)</span></div>
        <div class="sbar-track"><div class="sbar-fill" style="width:${c/total*100}%;background:${colors[s]}"></div></div>
      </div>`).join('');
  }

  if (EL.dClients) {
    const cc = {}; DB.forEach(r => cc[r.client] = (cc[r.client]||0)+1);
    EL.dClients.innerHTML = Object.entries(cc).sort((a,b) => b[1]-a[1]).slice(0,5)
      .map(([c,n]) => `<div class="li"><span class="li-name">${esc(c)}</span><span style="color:var(--t2);font-size:12px">${n} numbers</span></div>`).join('');
  }

  if (EL.dProducts) {
    const pc = {}; DB.forEach(r => pc[r.product] = (pc[r.product]||0)+1);
    EL.dProducts.innerHTML = Object.entries(pc).sort((a,b) => b[1]-a[1]).slice(0,5)
      .map(([p,n]) => `<div class="li"><span class="li-name">${esc(p)}</span><span style="color:var(--t2);font-size:12px">${n} numbers</span></div>`).join('');
  }

  setTimeout(drawChart, 60);
}

function drawChart() {
  const canvas = document.getElementById('chart');
  if (!canvas) return;
  const days = parseInt(document.getElementById('chartDays')?.value || '14');
  const rect  = canvas.parentElement.getBoundingClientRect();
  const dpr   = window.devicePixelRatio || 1;
  canvas.width  = rect.width  * dpr;
  canvas.height = rect.height * dpr;
  const ctx = canvas.getContext('2d'); ctx.scale(dpr, dpr);
  const W = rect.width, H = rect.height;
  // The chart uses the fixed minimalist dashboard palette in both themes.
  const tc = '#e4e4e3';
  const gc = '#4e4e4c';
  const labels=[], act=[], deact=[];
  const now = Date.now();
  for (let i = days-1; i >= 0; i--) {
    const d  = new Date(now - i*864e5);
    const ds = d.toISOString().split('T')[0];
    labels.push(d.toLocaleDateString('en-US',{month:'short',day:'numeric'}));
    act.push(DB.filter(r => r.actDate===ds).length);
    deact.push(DB.filter(r => r.deactDate===ds).length);
  }
  const pad = {l:32,r:10,t:8,b:26};
  const cW = W-pad.l-pad.r, cH = H-pad.t-pad.b;
  const maxV = Math.max(...act,...deact,4)+2;
  const bW   = (cW/days)*0.33;
  const labelEvery = Math.max(1, Math.round(days/7));
  ctx.clearRect(0,0,W,H);
  for (let i=0; i<=4; i++) {
    const y = pad.t+(cH/4)*i;
    ctx.strokeStyle=gc; ctx.lineWidth=1;
    ctx.beginPath(); ctx.moveTo(pad.l,y); ctx.lineTo(W-pad.r,y); ctx.stroke();
    ctx.fillStyle=tc; ctx.font=`600 10px 'Manrope',system-ui`; ctx.textAlign='right';
    ctx.fillText(Math.round(maxV-(maxV/4)*i), pad.l-3, y+3);
  }
  labels.forEach((day,i) => {
    const x  = pad.l+(cW/days)*i+(cW/days)*0.1;
    const aH = act[i]/maxV*cH, dH = deact[i]/maxV*cH;
    ctx.fillStyle='#e4e4e3'; ctx.fillRect(x, pad.t+cH-aH, bW, aH);
    if (dH > 0) {
      ctx.fillStyle='#11110f'; ctx.fillRect(x+bW+2, pad.t+cH-dH, bW, dH);
      ctx.strokeStyle='#e4e4e3'; ctx.lineWidth=1;
      ctx.strokeRect(x+bW+2.5, pad.t+cH-dH+.5, Math.max(0,bW-1), Math.max(0,dH-1));
    }
    if (i % labelEvery === 0) {
      ctx.fillStyle=tc; ctx.font=`600 9px 'Manrope',system-ui`; ctx.textAlign='center';
      ctx.fillText(day, x+bW, H-5);
    }
  });
}

// ── FILTERS ───────────────────────────────────────────
function wildcardToRegex(s) {
  if (!s.includes('*')) return new RegExp(s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'), 'i');
  const esc2 = s.split('*').map(p => p.replace(/[.+?^${}()|[\]\\]/g,'\\$&')).join('.*');
  const anchored = (s[0]!=='*' ? '^' : '') + esc2 + (s[s.length-1]!=='*' ? '$' : '');
  return new RegExp(anchored, 'i');
}
function getPhoneNorms(record) {
  if (!record.number || isNAEntry(record)) return [];
  return String(record.number).split('/').map(p => normalizePhone(p.trim())).filter(Boolean);
}
function getDupeSet() {
  const counts = {};
  DB.forEach(r => {
    getPhoneNorms(r).forEach(key => {
      counts[key] = (counts[key] || 0) + 1;
    });
  });
  const dupeKeys = new Set(Object.keys(counts).filter(k => counts[k] > 1));
  return dupeKeys;
}
function applyF() {
  const s  = document.getElementById('fSearch').value.toLowerCase();
  const cl = document.getElementById('fClient').value;
  const st = document.getElementById('fStatus').value;
  const pr = document.getElementById('fProduct').value;
  const pv = document.getElementById('fProvider').value;
  const df = document.getElementById('fDateFrom').value;
  const dt = document.getElementById('fDateTo').value;
  const sRe = s ? wildcardToRegex(s) : null;
  const dupeSet = showDupes ? getDupeSet() : null;
  fd = DB.filter(r => {
    if (sRe) {
      const SKIP = new Set(['id','createdBy','updatedBy','createdAt','updatedAt','clientOSF','clientMRC','clientOTRF','clientCF','clientCPM','prevClient']);
      // Match against the canonical Posted Status label shown in the table (e.g. legacy
      // "Not Yet"/"Yes" display as "For Posting"/"Posted"), not just the raw stored value.
      const hit = Object.entries(r).some(([k,v]) => !SKIP.has(k) && v != null && sRe.test(String(v).toLowerCase()))
                || sRe.test(canonPostedStatus(r.postedStatus).toLowerCase());
      if (!hit) return false;
    }
    if (cl && r.client!==cl)   return false;
    if (st && r.status!==st)   return false;
    if (pr && r.product!==pr)  return false;
    if (pv && r.provider!==pv) return false;
    if (df && (!r.actDate || r.actDate < df)) return false;
    if (dt && (!r.actDate || r.actDate > dt)) return false;
    if (dupeSet) {
      const norms = getPhoneNorms(r);
      if (!norms.length || !norms.some(k => dupeSet.has(k))) return false;
    }
    return true;
  });
  pg=1; renderTbl(); updateInventoryFilterUI();
}
function updateInventoryFilterUI() {
  const advancedCount = ['fDateFrom','fDateTo'].reduce((count,id) => count + (document.getElementById(id)?.value ? 1 : 0), 0) + (showDupes ? 1 : 0);
  const count = document.getElementById('advancedFilterCount');
  if (count) {
    count.textContent = String(advancedCount);
    count.hidden = advancedCount === 0;
  }
  const more = document.getElementById('moreBtn');
  more?.classList.toggle('has-active-filters', advancedCount > 0);
  const dupes = document.getElementById('btnDupes');
  dupes?.setAttribute('aria-pressed', showDupes ? 'true' : 'false');
}
function clearF() {
  ['fSearch','fDateFrom','fDateTo'].forEach(id => document.getElementById(id).value='');
  ['fClient','fStatus','fProduct','fProvider'].forEach(id => document.getElementById(id).value='');
  if (showDupes) {
    showDupes = false;
    document.getElementById('btnDupes').classList.remove('active');
  }
  sortInventoryByActivity();     // back to the default most-recent-on-top order
  sortCol=null; sortDir=1;
  updateSortHeader();
  fd=[...DB]; pg=1; renderTbl(); updateInventoryFilterUI();
}
function toggleDupes() {
  showDupes = !showDupes;
  const button = document.getElementById('btnDupes');
  button.classList.toggle('active', showDupes);
  button.setAttribute('aria-pressed', showDupes ? 'true' : 'false');
  if (showDupes) {
    document.getElementById('fDateFrom').value = '';
    document.getElementById('fDateTo').value = '';
  }
  applyF();
}
function toggleMore() {
  moreOpen = !moreOpen;
  document.getElementById('moreRow').classList.toggle('on', moreOpen);
  const button = document.getElementById('moreBtn');
  button.classList.toggle('is-open', moreOpen);
  button.setAttribute('aria-expanded', moreOpen ? 'true' : 'false');
}

// ── SORT ──────────────────────────────────────────────
const colIdx = {client:2,product:3,number:4,status:5,postedStatus:6,remarks:7};
function sortBy(col) {
  if (sortCol===col) sortDir*=-1; else { sortCol=col; sortDir=1; }
  const pinnedFd   = fd.filter(r => pinnedIds.has(r.id));
  const unpinnedFd = fd.filter(r => !pinnedIds.has(r.id));
  unpinnedFd.sort((a,b) => invCompare(a,b,col,sortDir));   // numeric-aware manual sort
  fd = [...pinnedFd, ...unpinnedFd];
  updateSortHeader();
  renderTbl();
}

// ── RENDER TABLE ──────────────────────────────────────
// True when anything is narrowing the inventory list, so the empty state can tell
// "nothing matches your filters" apart from "there's no data at all".
function invFiltersActive() {
  return showDupes || ['fSearch','fClient','fStatus','fProduct','fProvider','fDateFrom','fDateTo']
    .some(id => (document.getElementById(id)?.value || '') !== '');
}
function invEmptyState() {
  if (invFiltersActive()) return `<tr class="tbl-empty"><td colspan="9">
      <div class="te-icon">🔍</div>
      <div class="te-title">No records match these filters</div>
      <div class="te-sub">${DB.length.toLocaleString()} record${DB.length===1?'':'s'} in total — try widening or clearing your filters.</div>
      <button class="btn btn-sm" onclick="clearF()">Clear filters</button>
    </td></tr>`;
  return `<tr class="tbl-empty"><td colspan="9">
      <div class="te-icon">📋</div>
      <div class="te-title">No entries yet</div>
      <div class="te-sub">${currentRole==='viewer' ? 'Nothing has been added to the inventory yet.' : 'Add an entry or upload a CSV to get started.'}</div>
      ${currentRole==='viewer' ? '' : '<button class="btn btn-sm btn-p" onclick="openAdd()">+ Add Entry</button>'}
    </td></tr>`;
}
function renderTbl() {
  const sz = parseInt(EL.pgSize?.value || 50);
  const s = (pg-1)*sz, e = s+sz, total = fd.length, tp = Math.ceil(total/sz)||1;
  if (EL.tInfo)    EL.tInfo.textContent    = `Showing ${Math.min(s+1,total)}–${Math.min(e,total)} of ${total} records`;
  if (EL.pgInfo)   EL.pgInfo.textContent   = `Page ${pg} of ${tp}`;
  if (EL.pgFirst)  EL.pgFirst.disabled     = pg<=1;
  if (EL.pgPrev)   EL.pgPrev.disabled      = pg<=1;
  if (EL.pgNext)   EL.pgNext.disabled      = pg>=tp;
  if (EL.pgLast)   EL.pgLast.disabled      = pg>=tp;
  if (EL.invBody && !total) { EL.invBody.innerHTML = invEmptyState(); updateSelBar(); updateLastPosted(); return; }
  if (EL.invBody)  EL.invBody.innerHTML    = fd.slice(s,e).map((r,i) => {
    const isPinned = pinnedIds.has(r.id);
    const isSelected = persistentSelIds.has(r.id);
    const postedTime = recordPostingTime(r);
    const copyLabel = entryTypeOf(r) === 'Other' ? 'Copy description' : 'Copy number';
    const rowClasses = [isPinned?'tr-pinned':'', isSelected?'tr-selected':''].filter(Boolean).join(' ');
    return `
    <tr style="--row-i:${i}" class="${rowClasses}" aria-selected="${isSelected?'true':'false'}" onclick="rowClick(event,'${esc(r.id)}')">
      <td class="cb-cell" onclick="event.stopPropagation()"><label><input type="checkbox" class="rcb" data-id="${esc(r.id)}" ${isSelected?'checked':''} onchange="toggleRowSel(this)"></label></td>
      <td class="row-num">${isPinned?`<span class="pin-ind" data-tooltip="Pinned" aria-label="Pinned">${ACTION_ICONS.pin}</span>`:s+i+1}</td>
      <td>${esc(r.client)}</td>
      <td>${esc(r.product)}</td>
      <td class="num-cell"><span class="num-val">${esc(r.number)}</span><button type="button" class="num-copy" data-tooltip="${copyLabel}" aria-label="${copyLabel}" onclick="event.stopPropagation();copyNumber(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg></button></td>
      <td><span class="badge ${bclass(r.status)}">${esc(r.status)}</span></td>
      <td><span class="badge ${postedClass(r.postedStatus)}">${esc(canonPostedStatus(r.postedStatus) || 'No')}</span>${postedTime ? `<span class="posted-time">${postedTime.time}</span>` : ''}</td>
      <td class="remarks-cell"${r.remarks ? ` data-tooltip="${esc(r.remarks)}" data-tip-label="Remarks" data-tip-variant="note" data-tip-clip="1"` : ''}>${esc(r.remarks)}</td>
      <td onclick="event.stopPropagation()">
        <div class="act-btns inventory-actions">
          <button type="button" class="act-btn pin-btn${isPinned?' pinned':''}" data-tooltip="${isPinned?'Unpin this entry':'Pin this entry'}" aria-label="${isPinned?'Unpin this entry':'Pin this entry'}" onclick="togglePin('${esc(r.id)}')">${ACTION_ICONS.pin}<span class="act-label">${isPinned?'Unpin':'Pin'}</span></button>
          ${currentRole!=='viewer'?`<button type="button" class="act-btn" data-tooltip="Copy as new entry" aria-label="Copy as new entry" onclick="openCopyById('${esc(r.id)}')">${ACTION_ICONS.copy}<span class="act-label">Copy</span></button><button type="button" class="act-btn" data-tooltip="Edit" aria-label="Edit entry" onclick="openEditById('${esc(r.id)}')">${ACTION_ICONS.edit}<span class="act-label">Edit</span></button><button type="button" class="act-btn del" data-tooltip="Delete" aria-label="Delete entry" onclick="delRec('${esc(r.id)}')">${ACTION_ICONS.remove}<span class="act-label">Delete</span></button>`:''}
        </div>
      </td>
    </tr>`;
  }).join('');
  updateSelBar();
  updateLastPosted();
}
// Copy the number or description shown in the table cell.
function copyNumber(btn) {
  const cell = btn.closest('.num-cell');
  const val = cell ? (cell.querySelector('.num-val')?.textContent || '').trim() : '';
  if (!val) { showToast('Nothing to copy.', 'warning'); return; }
  const done = () => showToast('Copied to clipboard.', 'success');
  const fail = () => showToast('Could not copy to clipboard.', 'error');
  if (navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(val).then(done).catch(fail);
  } else {
    try {
      const ta = document.createElement('textarea');
      ta.value = val; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      document.execCommand('copy'); ta.remove(); done();
    } catch(e) { fail(); }
  }
}
function changePg(d) {
  const sz = parseInt(EL.pgSize?.value || 50);
  const tp = Math.ceil(fd.length/sz)||1;
  pg = Math.max(1, Math.min(pg+d, tp)); renderTbl();
}
function goToPage(target) {
  const sz = parseInt(EL.pgSize?.value || 50);
  const tp = Math.ceil(fd.length/sz)||1;
  pg = target === 'first' ? 1 : tp; renderTbl();
}
function selAllRows(cb) {
  if (cb.checked) {
    document.querySelectorAll('.rcb').forEach(c => {
      c.checked=true; persistentSelIds.add(c.dataset.id);
      c.closest('tr')?.classList.add('tr-selected');
      c.closest('tr')?.setAttribute('aria-selected','true');
    });
  } else {
    persistentSelIds.clear();
    document.querySelectorAll('.rcb').forEach(c => {
      c.checked=false;
      c.closest('tr')?.classList.remove('tr-selected');
      c.closest('tr')?.setAttribute('aria-selected','false');
    });
  }
  updateSelBar();
}
function toggleRowSel(cb) {
  if (cb.checked) persistentSelIds.add(cb.dataset.id);
  else persistentSelIds.delete(cb.dataset.id);
  cb.closest('tr')?.classList.toggle('tr-selected', cb.checked);
  cb.closest('tr')?.setAttribute('aria-selected', cb.checked ? 'true' : 'false');
  updateSelBar();
}
function getCheckedIds() { return [...persistentSelIds]; }

function togglePin(id) {
  if (pinnedIds.has(id)) pinnedIds.delete(id);
  else pinnedIds.add(id);
  savePinned();
  refreshInventoryRecent(false);
  updatePinBtnState(editId);
  updateSPPinBtn();
}
function pinEntries(ids) {
  ids.forEach(id => pinnedIds.add(id));
  savePinned();
  refreshInventoryRecent(false);
}
function unpinEntries(ids) {
  ids.forEach(id => pinnedIds.delete(id));
  savePinned();
  refreshInventoryRecent(false);
}
function updatePinBtnState(id) {
  const btn = document.getElementById('mPinBtn');
  if (!btn) return;
  if (!id) { btn.style.display = 'none'; return; }
  btn.style.display = '';
  btn.textContent = pinnedIds.has(id) ? 'Unpin' : 'Pin';
}
function togglePinModal() {
  if (!editId) return;
  togglePin(editId);
}
function togglePinSP() {
  if (!curRec) return;
  togglePin(curRec.id);
}
function updateSPPinBtn() {
  const btn = document.getElementById('btnSpPin');
  if (!btn || !curRec) return;
  btn.textContent = pinnedIds.has(curRec.id) ? 'Unpin' : 'Pin';
}
function pinSelected() {
  const ids = getCheckedIds(); if (!ids.length) return;
  pinEntries(ids);
  showToast(`Pinned ${ids.length} record${ids.length!==1?'s':''}`, 'success');
}
function unpinSelected() {
  const ids = getCheckedIds(); if (!ids.length) return;
  unpinEntries(ids);
  showToast(`Unpinned ${ids.length} record${ids.length!==1?'s':''}`, 'success');
}
function updateSelBar() {
  const count = persistentSelIds.size;
  const total = document.querySelectorAll('.rcb').length;
  const checkedOnPage = document.querySelectorAll('.rcb:checked').length;
  if (EL.selCount) EL.selCount.textContent = `${count} row${count!==1?'s':''} selected`;
  if (EL.selBar)   EL.selBar.classList.toggle('on', count>0);
  if (EL.selAll) {
    EL.selAll.indeterminate = checkedOnPage>0 && checkedOnPage<total;
    EL.selAll.checked = total>0 && checkedOnPage===total;
  }
}
function rowClick(e, id) {
  if (e.target.tagName==='INPUT') return;
  openSP(id);
  const r = DB.find(x => x.id===id);
  if (r && !recentViewed.find(x => x.id===id)) { recentViewed.unshift(r); recentViewed=recentViewed.slice(0,6); }
}

// ── SIDE PANEL ────────────────────────────────────────
function activationSnapshot(r={}) {
  return {
    client: r.client || '',
    product: r.product || '',
    status: r.status || '',
    remarks: r.remarks || '',
    effDate: r.effDate || '',
    actDate: r.actDate || '',
    provider: r.provider || '',
    arrDate: r.arrDate || '',
    provActDate: r.provActDate || '',
    route: r.route || ''
  };
}
function isReservedRecord(r={}) {
  return String(r.status || '').trim().toLowerCase() === 'reserved';
}
function reservationEntryMatches(entry, record={}) {
  const snapshot = entry?.reservation || {};
  return isReservedRecord(snapshot) && (snapshot.client || '') === (record.client || '');
}
function applyReservationHistory(existing, nextRecord, updateTarget, changedAt, changedBy) {
  const history = [...(existing?.reservationHistory || [])];
  let changed = false;
  const append = (record, reservedAt, reservedBy) => {
    history.push({
      reservation: {...activationSnapshot(record), status:'Reserved'},
      reservedBy: reservedBy || 'system',
      reservedAt: reservedAt || new Date().toISOString()
    });
    changed = true;
  };
  const oldReserved = isReservedRecord(existing || {});
  const nextReserved = isReservedRecord(nextRecord || {});
  const clientChanged = (existing?.client || '') !== (nextRecord?.client || '');

  // Backfill an older reservation the first time it is edited or leaves Reserved.
  if (oldReserved && (!history.length || !reservationEntryMatches(history.at(-1), existing))) {
    append(existing, existing.updatedAt || existing.createdAt || changedAt, existing.updatedBy || existing.createdBy || changedBy);
  }
  // A transition into Reserved—or reserving it to a different client—is a new event.
  if (nextReserved && (!oldReserved || clientChanged)) {
    append(nextRecord, changedAt, changedBy);
  }
  // A newly created Reserved record has no existing state.
  if (!existing && nextReserved && !changed) append(nextRecord, changedAt, changedBy);
  if (changed) updateTarget.reservationHistory = history;
}
function hasActivationSnapshot(a={}) {
  return !!(a.client || a.product || a.remarks || a.effDate || a.actDate || a.provider || a.arrDate || a.provActDate || a.route);
}
function historyStatusStyle(status) {
  const normalized = String(status || 'Active').trim().toLowerCase();
  if (normalized === 'reserved') return {label:'Reserved', color:'var(--warn)'};
  if (normalized === 'inactive') return {label:'Inactive', color:'var(--err)'};
  if (normalized === 'available') return {label:'Available', color:'var(--t2)'};
  return {label:'Active', color:'var(--ok)'};
}
function activationRowsHTML(a={}) {
  if (!hasActivationSnapshot(a)) return '';
  const status = historyStatusStyle(a.status);
  // A reservation has no route assignment yet, so the field is noise on Reserved entries.
  const showRoute = status.label !== 'Reserved';
  return `
    ${a.client ? `<div class="deact-hist-row"><span style="color:var(--t3)">Client</span> ${esc(a.client)}</div>` : ''}
    ${a.product ? `<div class="deact-hist-row"><span style="color:var(--t3)">Product</span> ${esc(a.product)}</div>` : ''}
    <div class="deact-hist-row"><span style="color:var(--t3)">Status</span> <span style="color:${status.color};font-weight:600">${status.label}</span></div>
    ${a.remarks ? `<div class="deact-hist-row"><span style="color:var(--t3)">Remarks</span> ${esc(a.remarks)}</div>` : ''}
    ${a.effDate ? `<div class="deact-hist-row"><span style="color:var(--t3)">Effective Date</span> ${fmt(a.effDate)}</div>` : ''}
    ${a.actDate ? `<div class="deact-hist-row"><span style="color:var(--t3)">Activated Date</span> ${fmt(a.actDate)}</div>` : ''}
    ${a.provider ? `<div class="deact-hist-row"><span style="color:var(--t3)">Provider</span> ${esc(a.provider)}</div>` : ''}
    ${a.arrDate ? `<div class="deact-hist-row"><span style="color:var(--t3)">Arrival Date</span> ${fmt(a.arrDate)}</div>` : ''}
    ${a.provActDate ? `<div class="deact-hist-row"><span style="color:var(--t3)">Provider Activation</span> ${fmt(a.provActDate)}</div>` : ''}
    ${(showRoute && a.route) ? `<div class="deact-hist-row"><span style="color:var(--t3)">Route Request by</span> ${esc(a.route)}</div>` : ''}`;
}
// Audit timestamps (reservedAt/deactivatedAt/updatedAt) are stored as UTC ISO, while the
// record's own date fields are plain YYYY-MM-DD run through fmt(). Showing one as
// "Sep 22, 2026" next to the other as "09/18/2026" made the history read like two
// different logs, so timestamps are converted to the viewer's local day and then
// formatted as MM/DD/YYYY like every other date in the app.
function metaDate(v) {
  if (!v) return '—';
  const d = new Date(v);
  if (isNaN(d.getTime())) return '—';
  return fmt(d.toLocaleDateString('en-CA'));
}
// Sort key for the merged history timeline: the calendar day shown on the card, as a
// local YYYY-MM-DD string so it compares lexicographically. Stored date fields
// (deactDate) are already that shape; audit timestamps are UTC ISO and have to be
// converted to the viewer's local day first, same as the log date filters.
function historySortDay(v) {
  if (!v) return '';
  const s = String(v);
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  return isNaN(d.getTime()) ? '' : d.toLocaleDateString('en-CA');
}
// Newest first, falling back to the recorded timestamp when two entries share a day.
// Entries with no date at all sink to the bottom.
function historyNewestFirst(a, b) {
  return (b.day || '').localeCompare(a.day || '') || String(b.at || '').localeCompare(String(a.at || ''));
}
function currentActivationHTML(r) {
  // Provider/product details can legitimately remain on an Available number.
  // They do not represent a current client activation once the client is cleared.
  if (!r.client && String(r.status || '').trim().toLowerCase() === 'available') return '';
  const a = activationSnapshot(r);
  if (!hasActivationSnapshot(a)) return '';
  const isReserved = String(a.status).trim().toLowerCase() === 'reserved';
  const currentTitle = isReserved ? 'Current Reservation' : 'Current Activation';
  return `
    <div class="deact-hist-entry ${isReserved ? 'res-hist-entry' : 'act-hist-entry'}">
      <div class="deact-hist-top">
        <span class="deact-hist-client">${esc(a.client || 'Activation Details')}</span>
        <span class="deact-hist-date">${isReserved ? metaDate(r.updatedAt || r.createdAt) : fmt(a.actDate || a.effDate)}</span>
      </div>
      <div class="hist-subtitle">${currentTitle}</div>
      ${activationRowsHTML(a)}
      <div class="deact-hist-meta">last updated by ${esc(r.updatedBy || r.createdBy || '—')} · ${metaDate(r.updatedAt || r.createdAt)}</div>
    </div>`;
}
function canDeleteHistoryEntry() {
  return currentRole === 'admin' &&
    (currentUser?.email || '').trim().toLowerCase() === HISTORY_DELETE_ADMIN_EMAIL;
}
function historySectionHTML(r, sectionIndex='04') {
  const current = currentActivationHTML(r);
  const history = Array.isArray(r.deactivationHistory) ? r.deactivationHistory : [];
  const reservationHistory = Array.isArray(r.reservationHistory) ? r.reservationHistory : [];
  // The current reservation card already represents the latest open reservation.
  // Keep it out of the archived list until the status/client changes.
  const currentIsReserved = String(r.status || '').trim().toLowerCase() === 'reserved';
  let currentReservationIndex = -1;
  if (currentIsReserved) {
    for (let i=reservationHistory.length-1; i>=0; i--) {
      const snapshot = reservationHistory[i]?.reservation || {};
      if ((snapshot.client || '') === (r.client || '')) { currentReservationIndex = i; break; }
    }
  }
  const reserved = reservationHistory
    .map((h,index) => ({h,index}))
    .filter(({index}) => index !== currentReservationIndex)
    .reverse()
    .map(({h,index}) => {
      const reservation = {...(h.reservation || {}), status:'Reserved'};
      return {
        day: historySortDay(h.reservedAt),
        at: h.reservedAt || '',
        html: `
        <div class="deact-hist-entry res-hist-entry">
          <div class="deact-hist-top">
            <span class="deact-hist-client">${esc(reservation.client || 'Reservation Details')}</span>
            <span class="deact-hist-tools">
              <span class="deact-hist-date">${metaDate(h.reservedAt)}</span>
              ${canDeleteHistoryEntry() ? `<button class="hist-delete-btn" type="button" data-tooltip="Delete this reservation history entry" aria-label="Delete reservation history entry" onclick="event.stopPropagation();confirmDeleteHistoryEntry('${esc(r.id)}',${index},'reservationHistory')">&#128465;</button>` : ''}
            </span>
          </div>
          <div class="hist-subtitle">Reservation Details</div>
          ${activationRowsHTML(reservation)}
          <div class="deact-hist-meta">reserved by ${esc(h.reservedBy || '—')} · ${metaDate(h.reservedAt)}</div>
        </div>`
      };
    });
  const deact = history.map((h, index) => ({h, index})).reverse().map(({h, index}) => {
    // Older history entries may have the client only in previousClient. Use it as
    // a display fallback so both Activation and Deactivation details identify the client.
    const activation = {...(h.activation || {}), client:(h.activation?.client || h.previousClient || '')};
    // Posted state captured at deactivation time (absent on entries recorded before this was tracked).
    const postedCaptured = ('postedStatus' in h) || ('postedDate' in h) || ('postedHour' in h);
    const postedLabel = canonPostedStatus(h.postedStatus) || 'No';
    const postedDT = (h.postedDate || h.postedHour)
      ? `${h.postedDate ? fmt(h.postedDate) : ''}${h.postedHour ? ` ${h.postedHour}:${h.postedMin||'00'}` : ''}`.trim()
      : '';
    return {
      day: historySortDay(h.deactDate || h.deactivatedAt),
      at: h.deactivatedAt || '',
      html: `
      <div class="deact-hist-entry">
        <div class="deact-hist-top">
          <span class="deact-hist-client">${esc(h.previousClient || activation.client || '—')}</span>
          <span class="deact-hist-tools">
            <span class="deact-hist-date">${fmt(h.deactDate)}</span>
            ${canDeleteHistoryEntry() ? `<button class="hist-delete-btn" type="button" data-tooltip="Delete this history entry" aria-label="Delete history entry" onclick="event.stopPropagation();confirmDeleteHistoryEntry('${esc(r.id)}',${index})">&#128465;</button>` : ''}
          </span>
        </div>
        ${hasActivationSnapshot(activation) ? `<div class="hist-subtitle">${String(activation.status).toLowerCase()==='reserved' ? 'Reservation' : 'Activation'} Details</div>${activationRowsHTML(activation)}` : ''}
        <div class="hist-subtitle">Deactivation Details</div>
        ${(h.previousClient || activation.client) ? `<div class="deact-hist-row"><span style="color:var(--t3)">Client</span> ${esc(h.previousClient || activation.client)}</div>` : ''}
        <div class="deact-hist-row"><span style="color:var(--t3)">Status</span> <span style="color:var(--err);font-weight:600">Inactive</span></div>
        ${h.requestedBy ? `<div class="deact-hist-row"><span style="color:var(--t3)">Requested by</span> ${esc(h.requestedBy)}</div>` : ''}
        ${postedCaptured ? `<div class="deact-hist-row"><span style="color:var(--t3)">Previously Posted</span> ${esc(postedLabel)}</div>${postedDT ? `<div class="deact-hist-row"><span style="color:var(--t3)">Posted Date &amp; Time</span> ${esc(postedDT)}</div>` : ''}` : ''}
        ${h.remarks ? `<div class="deact-hist-row"><span style="color:var(--t3)">Remarks</span> ${esc(h.remarks)}</div>` : ''}
        <div class="deact-hist-meta">by ${esc(h.deactivatedBy||'—')} · ${metaDate(h.deactivatedAt)}</div>
      </div>`
    };
  });
  // Reservations and deactivations live in two separate arrays on the record. Rendering
  // one group after the other puts every reservation above every deactivation regardless
  // of date, which buries the newest event in the middle of the list — so merge them
  // into a single timeline and sort by the date each card actually shows.
  const timeline = [...reserved, ...deact].sort(historyNewestFirst).map(e => e.html).join('');
  return (current || timeline) ? `<div class="ds entry-section entry-history-section">${entrySectionHeading(sectionIndex,'Record history','Reservations, activations, and deactivations in reverse chronological order.')}${current}${timeline}</div>` : '';
}

// Canonical (key-order independent) serialisation, used to tell "the same history entry"
// from "a different one". Firestore returns map fields with their keys sorted, while the
// copies this app writes locally — and caches in IndexedDB — keep the order they were built
// in (previousClient, activation, deactDate, …). A plain JSON.stringify comparison therefore
// reports "changed" for two entries holding identical data, which blocked deleting history
// from any record whose cached copy came from a local write.
function stableStringify(value) {
  if (Array.isArray(value)) return '[' + value.map(stableStringify).join(',') + ']';
  if (value && typeof value === 'object') {
    return '{' + Object.keys(value).sort()
      .filter(k => value[k] !== undefined)
      .map(k => JSON.stringify(k) + ':' + stableStringify(value[k]))
      .join(',') + '}';
  }
  return JSON.stringify(value === undefined ? null : value);
}
function confirmDeleteHistoryEntry(recordId, historyIndex, historyField='deactivationHistory') {
  if (!canDeleteHistoryEntry()) {
    showToast(`Only ${HISTORY_DELETE_ADMIN_EMAIL} can delete history entries.`, 'warning');
    return;
  }
  if (!['deactivationHistory','reservationHistory'].includes(historyField)) return;
  const record = DB.find(r => r.id === recordId);
  const history = Array.isArray(record?.[historyField]) ? record[historyField] : [];
  const entry = history[historyIndex];
  if (!record || !entry) {
    showToast('That history entry is no longer available. Reload and try again.', 'warning');
    return;
  }

  const activation = entry.activation || entry.reservation || {};
  const isReservation = historyField === 'reservationHistory';
  document.getElementById('delHistInfo').innerHTML = `
    <div><span style="color:var(--t2)">Number:</span> <strong>${esc(record.number || recordId)}</strong></div>
    ${(entry.previousClient || activation.client) ? `<div><span style="color:var(--t2)">Client:</span> ${esc(entry.previousClient || activation.client)}</div>` : ''}
    ${isReservation && entry.reservedAt ? `<div><span style="color:var(--t2)">Reserved date:</span> ${esc(metaDate(entry.reservedAt))}</div>` : ''}
    ${!isReservation && entry.deactDate ? `<div><span style="color:var(--t2)">Deactivation date:</span> ${esc(fmt(entry.deactDate))}</div>` : ''}`.trim();
  document.getElementById('delHistOv').classList.add('on');

  const button = document.getElementById('delHistConfirmBtn');
  const freshButton = button.cloneNode(true);
  button.replaceWith(freshButton);
  const expectedEntry = stableStringify(entry);
  freshButton.onclick = async () => {
    if (!canDeleteHistoryEntry()) {
      document.getElementById('delHistOv').classList.remove('on');
      showToast(`Only ${HISTORY_DELETE_ADMIN_EMAIL} can delete history entries.`, 'warning');
      return;
    }
    freshButton.disabled = true;
    freshButton.textContent = 'Deleting…';
    try {
      const ref = fdb.collection('inventory').doc(recordId);
      const snap = await ref.get();
      if (!snap.exists) throw new Error('The inventory record no longer exists.');
      const latest = snap.data();
      const latestHistory = Array.isArray(latest[historyField]) ? latest[historyField] : [];
      // Delete the entry that was actually on screen: prefer the index it was rendered from,
      // and fall back to a content match so a concurrent delete elsewhere in the same list
      // (which shifts every index after it) doesn't block this one. No match at all means the
      // entry really was changed or removed server-side.
      const targetIndex = stableStringify(latestHistory[historyIndex]) === expectedEntry
        ? historyIndex
        : latestHistory.findIndex(h => stableStringify(h) === expectedEntry);
      if (targetIndex < 0) {
        console.debug('history delete mismatch', {expected: expectedEntry, server: stableStringify(latestHistory[historyIndex])});
        throw new Error('The history changed since you opened it. Reload and try again.');
      }

      const nextHistory = [...latestHistory];
      const [removed] = nextHistory.splice(targetIndex, 1);
      const updatedAt = new Date().toISOString();
      const updatedBy = currentUser.email;
      await ref.update({[historyField]: nextHistory, updatedAt, updatedBy});

      const localIndex = DB.findIndex(r => r.id === recordId);
      if (localIndex > -1) DB[localIndex] = {...DB[localIndex], [historyField]:nextHistory, updatedAt, updatedBy};
      const removedSnapshot = removed.activation || removed.reservation || {};
      await addLog('Updated', `Deleted a ${isReservation ? 'reservation ' : ''}history entry from number ${record.number}`,
        {records:[{number:record.number || '', client:removed.previousClient || removedSnapshot.client || '', product:removedSnapshot.product || '', status:'History deleted'}]});
      refreshInventoryRecent();
      renderTbl();
      propagateChange([recordId]);
      document.getElementById('delHistOv').classList.remove('on');
      openSP(recordId);
      showToast('History entry deleted.', 'success');
    } catch(e) {
      freshButton.disabled = false;
      freshButton.textContent = 'Delete';
      showToast('History delete error: ' + e.message, 'error', 7000);
    }
  };
}
function openSP(id) {
  const r = DB.find(x => x.id===id); if (!r) return;
  curRec = r;
  document.getElementById('spTitle').textContent = r.number;
  const postedDateTime = (r.postedDate || r.postedHour)
    ? `${r.postedDate ? fmt(r.postedDate) : ''}${r.postedHour ? ` ${r.postedHour}:${r.postedMin||'00'}` : ''}`.trim()
    : '—';
  const historyHTML = historySectionHTML(r, '04');
  const auditSectionIndex = historyHTML ? '05' : '04';
  document.getElementById('spBody').innerHTML = `
    <div class="entry-summary">
      <div class="entry-summary-item entry-summary-client"><span>Client</span><strong>${esc(r.client||'Unassigned')}</strong></div>
      <div class="entry-summary-item"><span>Product</span><strong>${esc(r.product||'—')}</strong></div>
      <div class="entry-summary-item"><span>Status</span><strong><span class="badge ${bclass(r.status)}">${esc(r.status||'—')}</span></strong></div>
    </div>
    <div class="ds entry-section">
      ${entrySectionHeading('01','Client & posting','Commercial terms, posting state, and activation timing.')}
      <div class="entry-detail-grid">
        ${dr('Remarks',r.remarks||'—','entry-field-wide')}
        ${dr('Posted status',canonPostedStatus(r.postedStatus)||'—')}
        ${dr('Posted date & time',postedDateTime)}
        ${dr('Client OSF',entryFee(r.clientOSF))}${dr('Client MRC',entryFee(r.clientMRC))}
        ${dr('Client OTRF',entryFee(r.clientOTRF))}${dr('Channel fee',entryFee(r.clientCF))}
        ${dr('Client CPM',r.clientCPM||'—')}${dr('Effective date',fmt(r.effDate))}
        ${dr('Activated date',fmt(r.actDate))}<div class="entry-grid-filler" aria-hidden="true"></div>
      </div>
    </div>
    <div class="ds entry-section">
      ${entrySectionHeading('02','Provider information','Provisioning source, timing, and provider-side charges.')}
      <div class="entry-detail-grid">
        ${dr('Provider',r.provider||'—','entry-field-wide')}${dr('Arrival date',fmt(r.arrDate))}
        ${dr('Provider activation',fmt(r.provActDate))}
        ${dr('Provider OSF',entryFee(r.provOSF))}${dr('Provider MRC',entryFee(r.provMRC))}
        ${dr('Provider OTRF',entryFee(r.provOTRF))}${dr('Provider CPM',r.provCPM||'—')}
        ${dr('Type / session',r.typeSession||'—','entry-field-wide')}
      </div>
    </div>
    <div class="ds entry-section">
      ${entrySectionHeading('03','Routing & previous client','Request ownership and the most recent deactivation context.')}
      <div class="entry-detail-grid">
        ${dr('Route requested by',r.route||'—')}
        ${dr('Deactivation date',fmt(r.deactDate))}
        ${dr('Previous client',r.prevClient||'—','entry-field-wide')}
      </div>
    </div>
    ${historyHTML}
    <div class="ds entry-section entry-audit-section">
      ${entrySectionHeading(auditSectionIndex,'Audit details','Record ownership for administrative review.')}
      <div class="entry-detail-grid">
        ${dr('Created by',r.createdBy||'—')}${dr('Updated by',r.updatedBy||'—')}
      </div>
    </div>`;
  document.getElementById('spOv').classList.add('on');
  document.getElementById('sp').classList.add('on');
  document.getElementById('spBody').scrollTop = 0;
  updateSPPinBtn();
}
function closeSP() {
  document.getElementById('spOv').classList.remove('on');
  document.getElementById('sp').classList.remove('on');
  curRec = null;
}

// ── MODAL ─────────────────────────────────────────────
const mMap = {
  mClient:'client',mProduct:'product',mEntryType:'entryType',mNumber:'number',mStatus:'status',mRemarks:'remarks',
  mPosted:'postedStatus',mPostedDate:'postedDate',mPostedHour:'postedHour',mPostedMin:'postedMin',
  mClientOSF:'clientOSF',mClientMRC:'clientMRC',
  mClientOTRF:'clientOTRF',mClientCF:'clientCF',mClientCPM:'clientCPM',mEffDate:'effDate',
  mActDate:'actDate',mProvider:'provider',mArrDate:'arrDate',mProvActDate:'provActDate',
  mProvOSF:'provOSF',mProvMRC:'provMRC',mProvOTRF:'provOTRF',mProvCPM:'provCPM',
  mTypeSession:'typeSession',mRoute:'route',mDeactDate:'deactDate',mPrevClient:'prevClient'
};
const FEE_FIELDS = [
  ['mClientOSFSel','mClientOSF'],['mClientMRCSel','mClientMRC'],
  ['mClientOTRFSel','mClientOTRF'],['mClientCPMSel','mClientCPM'],
  ['mProvOSFSel','mProvOSF'],['mProvMRCSel','mProvMRC'],
  ['mProvOTRFSel','mProvOTRF'],['mProvCPMSel','mProvCPM']
];
const BE_FEE_FIELDS = [
  ['beClientOSFSel','beClientOSF'],['beClientMRCSel','beClientMRC'],
  ['beClientOTRFSel','beClientOTRF'],['beClientCPMSel','beClientCPM'],
  ['beProvOSFSel','beProvOSF'],['beProvMRCSel','beProvMRC'],
  ['beProvOTRFSel','beProvOTRF'],['beProvCPMSel','beProvCPM']
];
function bindDateMirror(effId, actId, isActTouched, setEffTouched, setActTouched) {
  const eff = document.getElementById(effId);
  const act = document.getElementById(actId);
  if (!eff || !act || eff.dataset.mirrorBound) return;
  const mirror = () => {
    setEffTouched(true);
    if (!isActTouched()) act.value = eff.value;
  };
  eff.addEventListener('input', mirror);
  eff.addEventListener('change', mirror);
  act.addEventListener('input', () => setActTouched(true));
  act.addEventListener('change', () => setActTouched(true));
  eff.dataset.mirrorBound = '1';
}
function fillTimeSelects(hourId, minId) {
  const hourSel = document.getElementById(hourId);
  const minSel  = document.getElementById(minId);
  if (!hourSel || !minSel || hourSel.dataset.init) return;
  for (let h = 0; h < 24; h++) {
    const o = document.createElement('option');
    o.value = o.textContent = String(h).padStart(2,'0');
    hourSel.appendChild(o);
  }
  for (let m = 0; m < 60; m++) {
    const o = document.createElement('option');
    o.value = o.textContent = String(m).padStart(2,'0');
    minSel.appendChild(o);
  }
  hourSel.dataset.init = '1';
}
function initPostedTimeSelects() {
  fillTimeSelects('mPostedHour', 'mPostedMin');
  fillTimeSelects('bePostedHour', 'bePostedMin');
  fillTimeSelects('rtStartHour', 'rtStartMin');
}
function initDateMirrors() {
  bindDateMirror('mEffDate','mActDate',() => actDateTouched,v => { effDateTouched=v; },v => { actDateTouched=v; });
  bindDateMirror('beEffDate','beActDate',() => bulkActDateTouched,v => { bulkEffDateTouched=v; },v => { bulkActDateTouched=v; });
}
function resetDateMirror(scope) {
  if (scope === 'bulk') {
    bulkEffDateTouched = false;
    bulkActDateTouched = false;
  } else {
    effDateTouched = false;
    actDateTouched = false;
  }
}
function onFeeSel(sel) {
  const inputId = sel.id.replace('Sel','');
  const inp = document.getElementById(inputId);
  if (!inp) return;
  if (sel.value === '__amt__') {
    inp.style.display = '';
    inp.value = '';
    inp.focus();
  } else {
    inp.style.display = 'none';
    inp.value = sel.value;
  }
}
function initFeeField(selId, inputId, val) {
  const sel = document.getElementById(selId);
  const inp = document.getElementById(inputId);
  if (!sel || !inp) return;
  if (!val) {
    sel.value = ''; inp.value = ''; inp.style.display = 'none';
  } else if (['Waived','POC','NA'].includes(val)) {
    sel.value = val; inp.value = val; inp.style.display = 'none';
  } else {
    sel.value = '__amt__'; inp.value = val; inp.style.display = '';
  }
}
function resetFeeSelects(fieldPairs) {
  fieldPairs.forEach(([selId, inputId]) => {
    const sel = document.getElementById(selId);
    const inp = document.getElementById(inputId);
    if (sel) sel.value = '';
    if (inp) { inp.value = ''; inp.style.display = 'none'; }
  });
}
function setSelectVal(el, val) {
  el.value = val;
  if (el.tagName==='SELECT' && el.value!==val) {
    const opt = document.createElement('option'); opt.value=val; opt.textContent=val;
    el.appendChild(opt); el.value=val;
  }
}
function updateEntryTypeField() {
  const isOther = document.getElementById('mEntryType').value === 'Other';
  const input = document.getElementById('mNumber');
  document.getElementById('mNumberLabel').textContent = isOther ? 'Description' : 'Number';
  input.placeholder = isOther ? 'e.g. 5 SESSIONS' : '+1 555 000 0000 or NA';
  input.classList.toggle('is-description', isOther);
  input.classList.remove('err');
  input.removeAttribute('aria-invalid');
}
function clearMo() {
  resetDateMirror('single');
  Object.keys(mMap).forEach(id => {
    const el = document.getElementById(id); if (el) el.value = id==='mStatus'?'Available':id==='mPosted'?'No':id==='mEntryType'?'Number':'';
  });
  resetFeeSelects(FEE_FIELDS);
  resetPostedTimeAct();
  updateEntryTypeField();
}
// The time action is a one-shot instruction, never a stored field — it always opens at "none"
// so reopening an entry can't silently re-clear or re-stamp it.
function resetPostedTimeAct() {
  const el = document.getElementById('mPostedTimeAct'); if (el) el.value = '';
}
function fillMo(r) {
  _editUpdatedAt = r.updatedAt || null;
  resetDateMirror('single');
  resetPostedTimeAct();
  Object.entries(mMap).forEach(([id,key]) => {
    const el = document.getElementById(id); if (!el) return;
    const raw = r[key];
    // Reset (don't skip) fields the record doesn't define, so no stale value from a
    // previously-opened entry lingers in the form — e.g. imported records with no posted time.
    let v = (raw === undefined || raw === null) ? '' : (DATE_FIELDS.has(id) ? sanitizeDate(raw) : raw);
    if (id === 'mStatus') v = v || 'Available';
    if (id === 'mPosted') v = canonPostedStatus(v) || 'No';
    if (id === 'mEntryType') v = entryTypeOf(r);
    if (el.tagName==='SELECT') setSelectVal(el,v); else el.value=v;
  });
  updateEntryTypeField();
  FEE_FIELDS.forEach(([selId, inputId]) => {
    const key = mMap[inputId];
    if (key !== undefined) initFeeField(selId, inputId, r[key] || '');
  });
}
function openAdd() {
  editId=null; document.getElementById('moTitle').textContent='Add Entry';
  clearMo(); resetDeactSection('single');
  const btn = document.getElementById('mDeactBtn'); if (btn) btn.style.display = 'none';
  updatePinBtnState(null);
  openMoOverlay();
  document.getElementById('mNumber').focus();
}
function openEdit() { if (curRec) openEditById(curRec.id); }
function openCopy() { if (curRec) openCopyById(curRec.id); }
function openCopyById(id) {
  const r = DB.find(x => x.id===id); if (!r) return;
  // A copy saves as a brand-new Firestore document. fillMo() copies only editable
  // business fields, so the source id, metadata and history stay with the original.
  editId=null;
  document.getElementById('moTitle').textContent='Copy Entry';
  fillMo(r); _editUpdatedAt=null; resetDeactSection('single');
  const btn = document.getElementById('mDeactBtn'); if (btn) btn.style.display = 'none';
  updatePinBtnState(null);
  openMoOverlay();
  document.getElementById('mRemarks')?.focus();
}
function openEditById(id) {
  const r = DB.find(x => x.id===id); if (!r) return;
  editId=id; document.getElementById('moTitle').textContent='Edit Entry';
  fillMo(r); resetDeactSection('single');
  const btn = document.getElementById('mDeactBtn'); if (btn) btn.style.display = '';
  updatePinBtnState(id);
  openMoOverlay();
}
// The modal keeps its scroll position between opens; always start at the top.
// The offsetHeight read flushes the display:none -> flex change from .on, so callers
// can focus a field straight after: focus() is a silent no-op while it is still hidden.
function openMoOverlay() {
  const ov = document.getElementById('moOv');
  ov.classList.add('on');
  void ov.offsetHeight;
  const mo = ov.querySelector('.mo');
  if (mo) mo.scrollTop = 0;
  const body = mo?.querySelector('.mo-body');
  if (body) body.scrollTop = 0;
}
function closeMo() { document.getElementById('moOv').classList.remove('on'); }
function resetDeactSection(mode) {
  const isSingle = mode === 'single';
  const sec = document.getElementById(isSingle ? 'mDeactSection' : 'bDeactSection');
  const btn = document.getElementById(isSingle ? 'mDeactBtn' : 'bDeactBtn');
  if (sec) { sec.style.display = 'none'; sec.classList.remove('deact-flash'); }
  if (btn) { btn.classList.remove('active'); btn.textContent = isSingle ? 'Deactivate' : 'Deactivate selected'; }
  const d = document.getElementById(isSingle ? 'dDeactDate' : 'bdDeactDate');
  const r = document.getElementById(isSingle ? 'dRoute' : 'bdRoute');
  const m = document.getElementById(isSingle ? 'dRemarks' : 'bdRemarks');
  if (d) d.value = ''; if (r) r.value = ''; if (m) m.value = '';
}
// The panel sits at the bottom of a long scrolling form, so un-hiding it is not
// enough — pull it into view inside the modal body and arm the required field.
function revealDeactSection(sec, dateId) {
  const body = sec.closest('.mo-body');
  const still = window.matchMedia?.('(prefers-reduced-motion: reduce)').matches;
  requestAnimationFrame(() => {
    if (body) {
      const bTop = body.getBoundingClientRect().top;
      const sTop = sec.getBoundingClientRect().top;
      body.scrollTo({ top: Math.max(0, body.scrollTop + (sTop - bTop) - 12), behavior: still ? 'auto' : 'smooth' });
    } else {
      sec.scrollIntoView({ behavior: still ? 'auto' : 'smooth', block: 'nearest' });
    }
    sec.classList.remove('deact-flash');
    void sec.offsetWidth;            // restart the ring on a re-open
    sec.classList.add('deact-flash');
    // Date inputs are wrapped by enhancePremiumDate(); the native field is
    // aria-hidden, so the focusable control is its trigger button.
    const date = document.getElementById(dateId);
    (date?.closest('.pdate')?.querySelector('.pdate-trigger') || date)?.focus({ preventScroll: true });
  });
}
function toggleDeactivate(mode) {
  const isSingle = mode === 'single';
  const sec = document.getElementById(isSingle ? 'mDeactSection' : 'bDeactSection');
  const btn = document.getElementById(isSingle ? 'mDeactBtn' : 'bDeactBtn');
  const isOn = sec.style.display === 'block';
  if (isOn) {
    resetDeactSection(mode);
  } else {
    sec.style.display = 'block';
    btn.classList.add('active');
    btn.textContent = '✕ Cancel deactivation';
    revealDeactSection(sec, isSingle ? 'dDeactDate' : 'bdDeactDate');
  }
}

async function saveRec() {
  // ── Validation ───
  const numEl = document.getElementById('mNumber');
  const numVal = numEl?.value.trim();
  if (!numVal) {
    numEl?.classList.add('err');
    numEl?.setAttribute('aria-invalid', 'true');
    const isOther = document.getElementById('mEntryType').value === 'Other';
    showToast(isOther ? 'Enter a description.' : 'Enter a number or NA.', 'warning');
    numEl?.focus();
    return;
  }
  numEl?.classList.remove('err');
  numEl?.removeAttribute('aria-invalid');

  if (effDateTouched && !actDateTouched) {
    document.getElementById('mActDate').value = document.getElementById('mEffDate').value;
  }
  const nd = {};
  Object.entries(mMap).forEach(([id,key]) => { const el=document.getElementById(id); if(el) nd[key]=el.value; });
  nd.number = numVal;
  nd.entryType = entryTypeOf(nd);
  nd.updatedBy = currentUser?.email || 'system';
  nd.updatedAt = new Date().toISOString();
  const currentRec = editId ? DB.find(r => r.id === editId) : null;

  // ── Deactivation ───
  const isDeact = editId && document.getElementById('mDeactSection')?.style.display === 'block';
  if (isDeact) {
    const deactDateVal = document.getElementById('dDeactDate').value;
    if (!deactDateVal) { showToast('Deactivation date is required.', 'warning'); document.getElementById('dDeactDate').focus(); return; }
    const histEntry = {
      previousClient: currentRec?.client || '',
      activation: activationSnapshot(currentRec || {}),
      deactDate: deactDateVal,
      requestedBy: document.getElementById('dRoute').value,
      remarks: document.getElementById('dRemarks').value,
      postedStatus: currentRec?.postedStatus || '',
      postedDate: currentRec?.postedDate || '',
      postedHour: currentRec?.postedHour || '',
      postedMin: currentRec?.postedMin || '',
      deactivatedBy: currentUser?.email || 'system',
      deactivatedAt: nd.updatedAt
    };
    nd.client = ''; nd.status = 'Available'; nd.remarks = ''; nd.postedStatus = '';
    nd.postedDate = ''; nd.postedHour = ''; nd.postedMin = ''; nd.postedTimeAt = ''; nd.postedTimeHold = '';
    nd.clientOSF = ''; nd.clientMRC = ''; nd.clientOTRF = '';
    nd.clientCF = ''; nd.clientCPM = ''; nd.effDate = ''; nd.actDate = '';
    nd.deactDate = deactDateVal;
    nd.route = document.getElementById('dRoute').value;
    nd.prevClient = currentRec?.client || '';
    nd.deactivationHistory = [...(currentRec?.deactivationHistory || []), histEntry];
  }
  applyReservationHistory(currentRec, nd, nd, nd.updatedAt, nd.updatedBy);

  // Persist Posted Status in canonical form. A "For Posting" entry saved without a time picks
  // one up from assignPostingTimes() below; a time already set here or on another entry stays.
  nd.postedStatus = canonPostedStatus(nd.postedStatus);

  // Posting-time action, the single-entry twin of the Clear / Reset buttons in the selection
  // bar. Blank leaves things as they were; a time typed into the selects above always wins and
  // lifts any hold, so the two controls can't contradict each other.
  const timeAct = document.getElementById('mPostedTimeAct')?.value || '';
  if (timeAct === 'clear' || timeAct === 'reset') {
    nd.postedHour = ''; nd.postedMin = ''; nd.postedTimeAt = '';
    nd.postedTimeHold = timeAct === 'clear';   // held blank, or released for the restamp below
  } else if (nd.postedHour) {
    nd.postedTimeHold = '';
  }
  if (!('postedTimeAt' in nd)) stampEditedPostingTime(currentRec, nd);

  try {
    if (editId) {
      // Save old state for undo
      const idx = DB.findIndex(r => r.id===editId);
      const oldRec = idx>-1 ? {...DB[idx]} : null;
      // ── Concurrent edit detection ───
      try {
        const snap = await fdb.collection('inventory').doc(editId).get();
        if (snap.exists && snap.data().updatedAt && _editUpdatedAt && snap.data().updatedAt !== _editUpdatedAt) {
          showToast('This record was modified by another user. Please reload and try again.', 'error', 7000);
          return;
        }
      } catch(e) { /* proceed on check failure */ }
      await fdb.collection('inventory').doc(editId).update(nd);
      if (idx>-1) DB[idx] = {...DB[idx], ...nd};
      // Record the field-level before/after so this edit can be reverted later from the Logs
      // page (not just from the transient toast below). Matches the bulk-edit log shape.
      const upFields = diffRecordChanges(oldRec, nd);
      await addLog('Updated', `Updated entry ${nd.number}`,
        upFields.length ? {records:[updateChangeSummary(oldRec, nd, upFields)], fields:upFields} : {});
      refreshInventoryRecent();
      const stamped = await assignPostingTimes();
      renderTbl(); closeMo();
      openSP(editId);
      propagateChange([editId, ...stamped]);
      if (oldRec) {
        showUndoToast(`Updated ${nd.number}`, async () => {
          try {
            const {id:rid, ...oldData} = oldRec;
            oldData.entryType = entryTypeOf(oldRec);
            if ('postedTimeAt' in nd || stamped.includes(rid)) oldData.postedTimeAt ??= '';
            await fdb.collection('inventory').doc(rid).update(oldData);
            const i = DB.findIndex(r => r.id===rid);
            if (i>-1) DB[i] = {...oldRec, entryType:oldData.entryType};
            refreshInventoryRecent();
            propagateChange([rid]);
            await addLog('Updated', `Reverted ${oldRec.number} (undo edit)`);
            showToast(`Reverted ${oldRec.number}`, 'success');
          } catch(e) { showToast('Revert failed: '+e.message, 'error'); }
        }, 6000, 'Updated');
      } else {
        showToast(`Updated ${nd.number}`, 'success');
      }
    } else {
      nd.createdBy = currentUser?.email || 'system';
      nd.createdAt = new Date().toISOString();
      const ref = await fdb.collection('inventory').add(nd);
      nd.id = ref.id; DB.push(nd);
      await addLog('Added', `Added entry ${nd.number}`);
      refreshInventoryRecent();
      const stamped = await assignPostingTimes();
      renderTbl(); closeMo();
      propagateChange([ref.id, ...stamped], [], false, 1);
      showToast(`Added ${nd.number}`, 'success');
    }
  } catch(e) { showToast('Save error: '+e.message, 'error'); }
}

// ── DELETE ────────────────────────────────────────────
function delRec(id) {
  const r = DB.find(x => x.id===id);
  document.getElementById('delRecTitle').textContent = 'Delete this record?';
  document.getElementById('delRecInfo').innerHTML = `
    <div><span style="color:var(--t2)">Number:</span> <strong>${esc(r?.number||id)}</strong></div>
    ${r?.client  ? `<div><span style="color:var(--t2)">Client:</span> ${esc(r.client)}</div>`  : ''}
    ${r?.product ? `<div><span style="color:var(--t2)">Product:</span> ${esc(r.product)}</div>` : ''}
    ${r?.status  ? `<div><span style="color:var(--t2)">Status:</span> ${esc(r.status)}</div>`  : ''}`.trim();
  document.getElementById('delRecOv').classList.add('on');
  const btn   = document.getElementById('delRecConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = 'Delete';
  fresh.onclick = async () => {
    document.getElementById('delRecOv').classList.remove('on');
    const savedRec = r ? {...r} : null;
    try {
      await fdb.collection('inventory').doc(id).delete();
      DB = DB.filter(x => x.id!==id); fd = fd.filter(x => x.id!==id);
      persistentSelIds.delete(id);
      if (r) await addLog('Deleted', `Deleted entry ${r.number}`);
      renderTbl(); closeSP();
      propagateChange([], [id]);
      if (savedRec) {
        showUndoToast(`Deleted ${savedRec.number}`, async () => {
          try {
            const {id:rid, ...data} = savedRec;
            await fdb.collection('inventory').doc(rid).set({...data, id:rid});
            DB.push(savedRec);
            refreshInventoryRecent();
            propagateChange([rid], [], false, 1);
            await addLog('Added', `Restored ${savedRec.number} (undo delete)`);
            showToast(`Restored ${savedRec.number}`, 'success');
          } catch(e) { showToast('Restore failed: '+e.message, 'error'); }
        });
      }
    } catch(e) { showToast('Delete error: '+e.message, 'error'); }
  };
}

// ── CSV / EXPORT ──────────────────────────────────────
async function handleCSV(e) {
  const f = e.target.files[0]; if (!f) return;
  const text  = await readCSVText(f);
  const lines = text.split(/\r?\n/).filter(l => l.trim());
  if (lines.length < 2) { showToast('CSV has no data rows.','warning'); e.target.value=''; return; }
  const hdr = parseCSVLine(lines[0]);
  const colMap = {};
  hdr.forEach((h,i) => {
    const field = CSV_FIELD_MAP[h.trim()];
    if (field) colMap[i] = field;
  });
  if (!Object.values(colMap).includes('number')) { showToast('CSV must have a "Number" column.','warning'); e.target.value=''; return; }

  const ops=[], warnings=[];
  // One timestamp identifies this import as one batch. Normal refreshes can then
  // keep the batch together and sort its records Number ascending on every client.
  const batchUpdatedAt = new Date().toISOString();
  for (let i=1; i<lines.length; i++) {
    if (!lines[i].trim()) continue;
    const cols = parseCSVLine(lines[i]);
    const nd   = {};
    Object.entries(colMap).forEach(([idx,field]) => {
      const v = cols[idx]||'';
      nd[field] = (['client','product','provider','route'].includes(field)) ? v.toUpperCase() : v;
    });
    nd.number = nd.number.trim();
    if (!nd.number) { warnings.push(`Row ${i+1}: missing number or description — skipped`); continue; }
    const type = (nd.entryType || '').trim().toLowerCase();
    if (type && type !== 'number' && type !== 'other') {
      warnings.push(`Row ${i+1}: Entry Type must be Number or Other — skipped`);
      continue;
    }
    nd.entryType = entryTypeOf(nd);
    if (nd.status) {
      const trimmed = nd.status.trim();
      const matched = ['Active','Available','Reserved','Inactive'].find(s => s.toLowerCase() === trimmed.toLowerCase());
      if (matched) {
        nd.status = matched;
      } else {
        warnings.push(`Row ${i+1}: invalid status "${nd.status}" — cleared`);
        nd.status = '';
      }
    }
    // Normalize Posted Status to a current label ("Not Yet" → "For Posting", "Yes" → "Posted")
    // so imported rows store consistently and are searchable by the label shown in the table.
    if (nd.postedStatus) nd.postedStatus = canonPostedStatus(nd.postedStatus);
    DATE_CSV_FIELDS.forEach(field => {
      if (nd[field]) {
        const clean = sanitizeDate(nd[field]);
        if (!clean) { warnings.push(`Row ${i+1}: invalid date in ${field} — cleared`); nd[field]=''; }
        else nd[field] = clean;
      }
    });
    nd.updatedBy = currentUser?.email||'system';
    nd.updatedAt = batchUpdatedAt;
    const ndNorm = isNAEntry(nd) ? '' : normalizePhone(nd.number);
    const existing = ndNorm ? DB.find(r => !isNAEntry(r) && normalizePhone(r.number) === ndNorm) : null;
    if (existing) {
      // ── Deactivation via upload ──
      // A row bringing a NEW Deactivation Date, for a record that currently holds a
      // client and isn't being (re)activated, is treated exactly like the in-app
      // Deactivate button: snapshot the active client into deactivationHistory, then
      // clear the client-side fields. Guards keep this transition-only —
      //   • existing.client : only records that actually have a client to deactivate
      //   • status !== Active: a row explicitly marked Active is an activation, not this
      //   • deactDate is new : a round-tripped export (same date already stored) won't
      //                        re-deactivate, and re-uploading the same file is a no-op.
      const isDeactUpload = !!nd.deactDate && !!existing.client
        && nd.status !== 'Active' && nd.deactDate !== (existing.deactDate || '');
      if (isDeactUpload) {
        const requestedBy = nd.route || existing.route || '';
        const histEntry = {
          previousClient: existing.client || '',
          activation: activationSnapshot(existing),
          deactDate: nd.deactDate,
          requestedBy,
          remarks: nd.remarks || '',
          postedStatus: existing.postedStatus || '',
          postedDate: existing.postedDate || '',
          postedHour: existing.postedHour || '',
          postedMin: existing.postedMin || '',
          deactivatedBy: currentUser?.email || 'system',
          deactivatedAt: nd.updatedAt
        };
        // Cascade-clear the client side (mirrors saveRec's Deactivation branch). These
        // must overwrite even with blanks, so they bypass the strip-empties logic below.
        const updateData = {
          client: '', status: 'Available', remarks: '', postedStatus: '',
          postedDate: '', postedHour: '', postedMin: '', postedTimeAt: '', postedTimeHold: '',
          clientOSF: '', clientMRC: '', clientOTRF: '', clientCF: '', clientCPM: '',
          effDate: '', actDate: '',
          deactDate: nd.deactDate,
          route: requestedBy,
          prevClient: existing.client || '',
          deactivationHistory: [...(existing.deactivationHistory || []), histEntry],
          updatedBy: nd.updatedBy, updatedAt: nd.updatedAt
        };
        applyReservationHistory(existing, {...existing, ...updateData}, updateData, nd.updatedAt, nd.updatedBy);
        ops.push({type:'update', ref:fdb.collection('inventory').doc(existing.id), data:updateData, id:existing.id, deact:true});
      } else {
        // Strip empty-string values so existing non-blank data is not overwritten.
        // Always keep the existing number format — never overwrite with the CSV's format.
        const updateData = {updatedBy: nd.updatedBy, updatedAt: nd.updatedAt};
        Object.entries(nd).forEach(([k, v]) => {
          if (k === 'number') return;
          if (k !== 'updatedBy' && k !== 'updatedAt' && v !== '' && v !== null && v !== undefined) {
            updateData[k] = v;
          }
        });
        applyReservationHistory(existing, {...existing, ...updateData}, updateData, nd.updatedAt, nd.updatedBy);
        ops.push({type:'update', ref:fdb.collection('inventory').doc(existing.id), data:updateData, id:existing.id});
      }
    } else {
      nd.createdBy = currentUser?.email||'system';
      nd.createdAt = batchUpdatedAt;
      applyReservationHistory(null, nd, nd, nd.updatedAt, nd.updatedBy);
      const ref = fdb.collection('inventory').doc();
      nd.id = ref.id;
      ops.push({type:'set', ref, data:nd});
    }
  }
  if (!ops.length) { showToast('No valid rows found.','warning'); e.target.value=''; return; }
  if (warnings.length) {
    console.warn('CSV import warnings:', warnings);
    showToast(`${warnings.length} row(s) had issues and were skipped or corrected. Check the browser console for details.`, 'warning', 7000);
  }
  try {
    const CHUNK = 400;
    for (let i=0; i<ops.length; i+=CHUNK) {
      const b = fdb.batch();
      ops.slice(i,i+CHUNK).forEach(op => op.type==='update' ? b.update(op.ref,op.data) : b.set(op.ref,op.data));
      await b.commit();
    }
    let added=0, updated=0, deactivated=0;
    ops.forEach(op => {
      if (op.type==='update') { const idx=DB.findIndex(r=>r.id===op.id); if(idx>-1) DB[idx]={...DB[idx],...op.data}; updated++; if(op.deact) deactivated++; }
      else { DB.push(op.data); added++; }
    });
    // Rows this import actually touched: lifted to the top in Number order below,
    // and (further down) the only rows we broadcast unless the set is too large.
    const csvIds = ops.map(o => o.type === 'update' ? o.id : o.data.id).filter(Boolean);
    refreshInventoryEditedFirst(csvIds);   // uploaded rows on top, low→high by Number
    // Uploaded "For Posting" rows arrive without a time — stamp those now (same as a modal
    // save) so they get chronological HH:MM instead of staying blank. Rows that came in with
    // a time, and everything already on the board, keep theirs.
    const stamped = await assignPostingTimes();
    renderTbl();
    const deactMsg = deactivated ? `, ${deactivated} deactivated` : '';
    await addLog('CSV Upload', `"${f.name}": ${added} added, ${updated} updated${deactMsg}`);
    // broadcastSync escalates to a full reload on its own if this set exceeds the cap.
    propagateChange([...csvIds, ...stamped], [], false, added);
    showToast(`Upload complete — ${added} added, ${updated} updated${deactMsg}`, 'success');
  } catch(err) { showToast('Import error: '+err.message, 'error'); }
  e.target.value='';
}

function dlSample() {
  const row = ['TOKU','DID Local','+15550001234','Active','Sample','No','','','100.00','50.00','25.00','10.00','0.0050','2024-01-01','2024-01-15','Twilio','2023-12-15','2024-01-15','80.00','40.00','20.00','0.0040','SIP','Katherine Serrano','','DIDLOGIC','Number'];
  dlCSV([CSV_HEADERS,row], 'sample_inventory.csv');
  addLog('Exported','Downloaded sample CSV template');
}

function exportAll() {
  dlCSV([CSV_HEADERS,...DB.map(inventoryCSVRow)], 'inventory_export.csv');
  closeExportMenu();
  addLog('Exported', `Exported ${DB.length} records to CSV`);
}

// ── SHARED EXCEL STYLING ──────────────────────────────
// Black header w/ white bold text, sensible column widths, and a narrow wrapped Remarks column.
// (Requires the xlsx-js-style build; the plain SheetJS build silently ignores the `.s` styles.)
const XL_HEADER_STYLE = {
  fill: { patternType: 'solid', fgColor: { rgb: '000000' } },
  font: { color: { rgb: 'FFFFFF' }, bold: true },
  alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
};
// Column width (in characters) by header name — Remarks kept narrow and wrapped so it doesn't hog space.
const XL_COL_WIDTHS = {
  'Client': 16, 'Product': 18, 'Number': 16, 'Status': 12, 'Remarks': 32,
  'Posted Status': 13, 'Posted Date': 13, 'Posted Time': 11,
  'Client OSF': 11, 'Client MRC': 11, 'Client OTRF': 11, 'Client Channel Fee': 16, 'Client CPM': 11,
  'Effective Date': 14, 'Activated Date': 14, 'Provider': 16, 'Arrival Date': 13,
  'Provider Activation Date': 22, 'Provider OSF': 12, 'Provider MRC': 12, 'Provider OTRF': 12, 'Provider CPM': 12,
  'Type / Session': 14, 'Route Request by': 18, 'Deactivation Date': 16, 'Previous Client': 16
};
function styleExcelSheet(ws) {
  if (!ws || !ws['!ref']) return ws;
  const range = XLSX.utils.decode_range(ws['!ref']);
  // Read header names from the first row to map columns
  const headers = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: range.s.r, c });
    headers[c] = ws[addr] ? String(ws[addr].v) : '';
  }
  const remarksCol = headers.indexOf('Remarks');
  // Column widths
  ws['!cols'] = headers.map(h => ({ wch: XL_COL_WIDTHS[h] || 14 }));
  // Style the header row (black background, white bold text)
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: range.s.r, c });
    if (ws[addr]) ws[addr].s = XL_HEADER_STYLE;
  }
  // Wrap the Remarks column body cells
  if (remarksCol !== -1) {
    for (let r = range.s.r + 1; r <= range.e.r; r++) {
      const addr = XLSX.utils.encode_cell({ r, c: remarksCol });
      if (ws[addr]) ws[addr].s = { alignment: { wrapText: true, vertical: 'top' } };
    }
  }
  return ws;
}

function exportExcel() {
  if (typeof XLSX === 'undefined') { showToast('Excel library not loaded yet. Try again in a moment.','warning'); return; }
  const rows = DB.map(r => ({'Client':r.client,'Product':r.product,'Number':r.number,'Status':r.status,'Remarks':r.remarks,'Posted Status':canonPostedStatus(r.postedStatus),'Posted Date':r.postedDate,'Posted Time':r.postedHour?(r.postedHour+':'+(r.postedMin||'00')):'','Client OSF':r.clientOSF,'Client MRC':r.clientMRC,'Client OTRF':r.clientOTRF,'Client Channel Fee':r.clientCF,'Client CPM':r.clientCPM,'Effective Date':r.effDate,'Activated Date':r.actDate,'Provider':r.provider,'Arrival Date':r.arrDate,'Provider Activation Date':r.provActDate,'Provider OSF':r.provOSF,'Provider MRC':r.provMRC,'Provider OTRF':r.provOTRF,'Provider CPM':r.provCPM,'Type / Session':r.typeSession,'Route Request by':r.route,'Deactivation Date':r.deactDate,'Previous Client':r.prevClient}));
  const ws = XLSX.utils.json_to_sheet(rows);
  styleExcelSheet(ws);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Inventory');
  XLSX.writeFile(wb, 'inventory_export.xlsx');
  closeExportMenu();
  addLog('Exported', `Exported ${DB.length} records to Excel`);
}

// ── GOOGLE SHEETS SYNC ────────────────────────────────
const GS_INTL_PREFIXES = [
  'USA','AUSTRALIA','UK','UNITED KINGDOM','SINGAPORE','CANADA','JAPAN',
  'HONG KONG','MALAYSIA','INDONESIA','INDIA','CHINA','KOREA','TAIWAN',
  'THAILAND','VIETNAM','NEW ZEALAND','GERMANY','FRANCE','ITALY','SPAIN',
  'BRAZIL','MEXICO','SAUDI','UAE','DUBAI','INTERNATIONAL','INTL'
];
const gsIsIntl  = p => { const u = String(p||'').toUpperCase().trim(); return u.endsWith(' DID') || GS_INTL_PREFIXES.some(x => u.startsWith(x)); };

let _gsTokenClient = null;
let _gsAccessToken = null;

function gsRecordToRow(r) {
  return [
    r.client ?? '', r.product ?? '', r.number ?? '', r.status ?? '', r.remarks ?? '',
    canonPostedStatus(r.postedStatus), r.postedDate ?? '', r.postedHour ? (r.postedHour+':'+(r.postedMin||'00')) : '', r.clientOSF ?? '', r.clientMRC ?? '',
    r.clientOTRF ?? '', r.clientCF ?? '', r.clientCPM ?? '', r.effDate ?? '', r.actDate ?? '',
    r.provider ?? '', r.arrDate ?? '', r.provActDate ?? '', r.provOSF ?? '', r.provMRC ?? '',
    r.provOTRF ?? '', r.provCPM ?? '', r.typeSession ?? '', r.route ?? '',
    r.deactDate ?? '', r.prevClient ?? ''
  ];
}
function inventoryCSVRow(record) {
  return [...gsRecordToRow(record), entryTypeOf(record)];
}

function inventorySheetTabs(records) {
  const international = [];
  const naNumbers = [];
  const products = new Map();
  for (const record of records) {
    const isInternational = gsIsIntl(record.product);
    if (isInternational) international.push(record);
    if (isNAEntry(record)) {
      naNumbers.push(record);
    } else if (record.product && !isInternational) {
      if (!products.has(record.product)) products.set(record.product, []);
      products.get(record.product).push(record);
    }
  }
  return [
    {name:'All Data', records},
    ...(international.length ? [{name:'International', records:international}] : []),
    ...(naNumbers.length ? [{name:'NA Numbers', records:naNumbers}] : []),
    ...[...products.keys()].sort().map(name => ({name, records:products.get(name)}))
  ];
}

async function gsAPI(method, url, body) {
  const opts = { method, headers: { 'Authorization': `Bearer ${_gsAccessToken}` } };
  if (body !== undefined) {
    opts.headers['Content-Type'] = 'application/json';
    opts.body = JSON.stringify(body);
  }
  const resp = await fetch(url, opts);
  if (!resp.ok) {
    const err = await resp.json().catch(() => ({}));
    throw new Error(err?.error?.message || `HTTP ${resp.status}`);
  }
  return resp.json();
}

function openGSSettings() {
  closeExportMenu();
  const { clientId, spreadsheetId } = gsGetSettings();
  document.getElementById('gsClientId').value = clientId;
  document.getElementById('gsSpreadsheetId').value = spreadsheetId;
  document.getElementById('gsOriginHint').textContent = location.origin;
  document.getElementById('gsSettingsOv').classList.add('on');
}
function closeGSSettings() { document.getElementById('gsSettingsOv').classList.remove('on'); }

function gsGetSettings() {
  return {
    clientId: localStorage.getItem('gs-client-id') || '',
    spreadsheetId: localStorage.getItem('gs-spreadsheet-id') || ''
  };
}

function saveGSSettings() {
  const clientId = document.getElementById('gsClientId').value.trim();
  let raw = document.getElementById('gsSpreadsheetId').value.trim();
  const m = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  const spreadsheetId = m ? m[1] : raw;
  if (!clientId || !spreadsheetId) { showToast('Both fields are required.', 'warning'); return; }
  localStorage.setItem('gs-client-id', clientId);
  localStorage.setItem('gs-spreadsheet-id', spreadsheetId);
  _gsTokenClient = null; // reset so it re-initialises with new client ID
  closeGSSettings();
  showToast('Google Sheets settings saved.', 'success');
}

function syncToGoogleSheets() {
  closeExportMenu();
  const { clientId, spreadsheetId } = gsGetSettings();
  if (!clientId || !spreadsheetId) {
    openGSSettings();
    showToast('Configure your Google Sheets settings first.', 'info');
    return;
  }
  if (typeof google === 'undefined' || !google.accounts) {
    showToast('Google library not loaded yet. Try again in a moment.', 'warning'); return;
  }
  if (!_gsTokenClient) {
    _gsTokenClient = google.accounts.oauth2.initTokenClient({
      client_id: clientId,
      scope: 'https://www.googleapis.com/auth/spreadsheets',
      callback: async resp => {
        if (resp.error) { showToast('Google auth failed: ' + resp.error, 'error'); return; }
        _gsAccessToken = resp.access_token;
        await doGSSync(spreadsheetId);
      }
    });
  }
  _gsTokenClient.requestAccessToken({ prompt: _gsAccessToken ? '' : 'consent' });
}

function gsDismissSyncingToast() {
  document.querySelectorAll('.toast.t-info').forEach(t => {
    if (t.querySelector('.toast-msg')?.textContent?.includes('Syncing')) dismissToast(t);
  });
}

async function doGSSync(spreadsheetId) {
  try {
    showToast('Syncing to Google Sheets…', 'info', 60000);
    const base = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}`;

    const HEADERS = INVENTORY_SHEET_HEADERS;
    const tabs = inventorySheetTabs(DB).map(tab => ({...tab, name:tab.name.slice(0,100)}));

    // 1 — Get existing sheets
    const info = await gsAPI('GET', base);
    const existing = new Map(info.sheets.map(s => [s.properties.title, s.properties.sheetId]));

    // 2 — Create missing tabs in one batch call
    const toCreate = tabs.filter(t => !existing.has(t.name));
    if (toCreate.length) {
      const created = await gsAPI('POST', `${base}:batchUpdate`, {
        requests: toCreate.map(t => ({ addSheet: { properties: { title: t.name } } }))
      });
      (created.replies || []).forEach(rep => {
        const p = rep.addSheet && rep.addSheet.properties;
        if (p) existing.set(p.title, p.sheetId);
      });
    }

    // 3 — Batch clear all tab ranges (1 API call)
    await gsAPI('POST', `${base}/values:batchClear`, {
      ranges: tabs.map(t => `'${t.name}'!A:Z`)
    });

    // 4 — Batch write all tabs (1 API call)
    await gsAPI('POST', `${base}/values:batchUpdate`, {
      valueInputOption: 'RAW',
      data: tabs.map(t => ({
        range: `'${t.name}'!A1`,
        values: [HEADERS, ...t.records.map(gsRecordToRow)]
      }))
    });

    // 5 — Format every tab: black header w/ white text, auto-sized columns, narrow wrapped Remarks (1 API call)
    const remarksCol = HEADERS.indexOf('Remarks');
    const fmtRequests = [];
    tabs.forEach(t => {
      const sheetId = existing.get(t.name);
      if (sheetId === undefined) return;
      // Header row: black fill, white bold text, centered
      fmtRequests.push({
        repeatCell: {
          range: { sheetId, startRowIndex: 0, endRowIndex: 1 },
          cell: { userEnteredFormat: {
            backgroundColor: { red: 0, green: 0, blue: 0 },
            textFormat: { foregroundColor: { red: 1, green: 1, blue: 1 }, bold: true },
            horizontalAlignment: 'CENTER', verticalAlignment: 'MIDDLE'
          } },
          fields: 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)'
        }
      });
      // Freeze the header row
      fmtRequests.push({
        updateSheetProperties: {
          properties: { sheetId, gridProperties: { frozenRowCount: 1 } },
          fields: 'gridProperties.frozenRowCount'
        }
      });
      // Auto-size every column except Remarks so nothing looks compact
      if (remarksCol > 0) {
        fmtRequests.push({ autoResizeDimensions: { dimensions: { sheetId, dimension: 'COLUMNS', startIndex: 0, endIndex: remarksCol } } });
      }
      fmtRequests.push({ autoResizeDimensions: { dimensions: { sheetId, dimension: 'COLUMNS', startIndex: remarksCol + 1, endIndex: HEADERS.length } } });
      // Remarks: fixed width + wrap
      fmtRequests.push({
        updateDimensionProperties: {
          range: { sheetId, dimension: 'COLUMNS', startIndex: remarksCol, endIndex: remarksCol + 1 },
          properties: { pixelSize: 260 }, fields: 'pixelSize'
        }
      });
      fmtRequests.push({
        repeatCell: {
          range: { sheetId, startColumnIndex: remarksCol, endColumnIndex: remarksCol + 1 },
          cell: { userEnteredFormat: { wrapStrategy: 'WRAP' } },
          fields: 'userEnteredFormat.wrapStrategy'
        }
      });
    });
    if (fmtRequests.length) {
      await gsAPI('POST', `${base}:batchUpdate`, { requests: fmtRequests });
    }

    gsDismissSyncingToast();
    showToast(`Synced — ${DB.length} records across ${tabs.length} tabs`, 'success', 6000);
    addLog('Exported', `Synced ${DB.length} records to Google Sheets (${tabs.length} tabs)`);
  } catch(e) {
    gsDismissSyncingToast();
    showToast('Sync failed: ' + e.message, 'error', 8000);
    console.error('GS sync error:', e);
  }
}

function exportGoogleSheets() {
  if (typeof XLSX === 'undefined') { showToast('Excel library not loaded yet. Try again in a moment.','warning'); return; }

  // Safe Excel sheet name: max 31 chars, no \ / ? * [ ] :
  const usedNames = new Set();
  function sheetName(raw) {
    let n = String(raw).replace(/[\\\/\?\*\[\]:]/g,'_').slice(0,31);
    if (!usedNames.has(n)) { usedNames.add(n); return n; }
    // deduplicate with a numeric suffix
    for (let i=2; i<100; i++) {
      const s = n.slice(0,28)+'_'+i;
      if (!usedNames.has(s)) { usedNames.add(s); return s; }
    }
    return n;
  }

  const wb = XLSX.utils.book_new();
  const tabs = inventorySheetTabs(DB);
  for (const {name, records} of tabs) {
    const rows = [INVENTORY_SHEET_HEADERS, ...records.map(gsRecordToRow)];
    const sheet = styleExcelSheet(XLSX.utils.aoa_to_sheet(rows));
    XLSX.utils.book_append_sheet(wb, sheet, sheetName(name));
  }

  XLSX.writeFile(wb, 'inventory_sheets.xlsx');
  closeExportMenu();
  addLog('Exported', `Exported to Google Sheets format — ${DB.length} records across ${tabs.length} tabs`);
}

function exportPDF() {
  const jsPDFCls = (window.jspdf && window.jspdf.jsPDF) || window.jsPDF;
  if (!jsPDFCls) { showToast('PDF library not loaded yet. Try again in a moment.','warning'); return; }
  const doc  = new jsPDFCls({orientation:'landscape',unit:'mm',format:'a4'});
  const cols = ['#','Client','Product','Number','Status','Remarks','Act. Date','Provider'];
  const rows = DB.map((r,i) => [i+1,r.client||'',r.product||'',r.number||'',r.status||'',r.remarks||'',r.actDate||'',r.provider||'']);
  doc.setFontSize(14); doc.text('CS Inventory', 14, 14);
  doc.setFontSize(9);  doc.text(`Exported: ${new Date().toLocaleString()} — ${DB.length} records`, 14, 20);
  doc.autoTable({head:[cols],body:rows,startY:25,styles:{fontSize:8},headStyles:{fillColor:[26,115,232]}});
  doc.save('inventory_export.pdf');
  closeExportMenu();
  addLog('Exported', `Exported ${DB.length} records to PDF`);
}

// Turn a 2-D array of rows into a UTF-8 CSV string (BOM + quoted/escaped cells).
function csvString(rows) {
  return '\uFEFF' + rows.map(r => r.map(c => `"${String(c==null?'':c).replace(/"/g,'""')}"`).join(',')).join('\n');
}
function dlCSV(rows, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csvString(rows)],{type:'text/csv;charset=utf-8'}));
  a.download = name; a.click();
}

// \u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550
// AUTO BACKUP \u2014 weekly inventory CSV emailed to the logged-in address
// \u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550

// ISO-8601 week key, e.g. "2026-W28". Fri/Sat/Sun all share one week's key.
function isoWeekKey(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const day = d.getUTCDay() || 7;                 // Mon=1 \u2026 Sun=7
  d.setUTCDate(d.getUTCDate() + 4 - day);         // shift to the week's Thursday
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const week = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return d.getUTCFullYear() + '-W' + String(week).padStart(2, '0');
}

// Due only on Friday, Saturday or Sunday of a week we haven't emailed yet.
function isBackupDue() {
  if (!AB || !AB.enabled) return false;
  const now = new Date();
  const dow = now.getDay();                        // 0 Sun \u2026 5 Fri \u2026 6 Sat
  if (!(dow === 5 || dow === 6 || dow === 0)) return false;   // Mon\u2013Thu: not yet
  return AB.lastSentWeek !== isoWeekKey(now);
}

// Whole-inventory CSV (same columns/order as the manual "Export to CSV").
function buildBackupCSV() {
  return csvString([CSV_HEADERS, ...DB.map(inventoryCSVRow)]);
}

// UTF-8-safe base64 (handles the BOM and any non-Latin1 characters).
function toB64Utf8(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

// Read config once at sign-in, refresh the Admin card, and arm the checks.
async function initAutoBackup() {
  try {
    const snap = await fdb.collection('meta').doc('autoBackup').get();
    AB = snap.exists ? (snap.data() || {}) : { enabled:false, recipient:'', lastSentWeek:'', lastSentAt:'' };
  } catch (e) { console.error('initAutoBackup:', e); AB = { enabled:false }; }
  if (!AB.recipient && currentUser?.email) AB.recipient = currentUser.email;
  renderAutoBackupCard();
  if (_abTimer) clearInterval(_abTimer);
  _abTimer = setInterval(maybeRunAutoBackup, 60 * 60 * 1000);   // re-check hourly for long-open sessions
  maybeRunAutoBackup();
}

// Gate everything, then wait until the inventory is actually loaded before sending.
function maybeRunAutoBackup() {
  if (!AB || !AB.enabled) return;
  if (!(currentRole === 'admin' || currentRole === 'semi-admin')) return;  // only editors can write meta / send
  if (!isBackupDue()) return;
  if (_invLoading || !DB.length) { clearTimeout(_abDeferT); _abDeferT = setTimeout(maybeRunAutoBackup, 5000); return; }
  runWeeklyBackup();
}

// Claim the week (transaction \u2192 one sender), build the file, email it, log it.
async function runWeeklyBackup(opts = {}) {
  if (_abSending) return false;
  const manual = !!opts.manual;
  const recipient = (AB && AB.recipient) || currentUser?.email || '';
  if (!recipient)        { if (manual) showToast('No recipient email found.', 'warning'); return false; }
  if (!BACKUP_MAILER_URL || !BACKUP_MAILER_KEY){ showToast('Backup email isn\u2019t set up yet \u2014 paste your SECRET into BACKUP_MAILER_KEY.', 'warning'); return; }
  if (!DB.length)        { if (manual) showToast('No inventory loaded yet.', 'warning'); return false; }

  _abSending = true;
  const ref = fdb.collection('meta').doc('autoBackup');
  const wk  = isoWeekKey(new Date());
  let prevWeek = (AB && AB.lastSentWeek) || '';
  try {
    if (!manual) {
      // Atomically claim this week so a second open tab / device won't double-send.
      let claimed = false;
      await fdb.runTransaction(async tx => {
        const snap = await tx.get(ref);
        const d = snap.exists ? (snap.data() || {}) : {};
        if (!d.enabled) return;
        if (d.lastSentWeek === wk) return;         // someone already sent this week
        prevWeek = d.lastSentWeek || '';
        tx.set(ref, { lastSentWeek: wk }, { merge:true });
        claimed = true;
      });
      if (!claimed) return false;
      AB.lastSentWeek = wk;
    }

    const csv   = buildBackupCSV();
    const fname = `CS-Inventory-Backup-${new Date().toISOString().slice(0,10)}.csv`;
    await deliverBackupEmail(recipient, fname, csv, DB.length, manual);

    const stamp = new Date().toISOString();
    if (!manual) {
      try { await ref.set({ lastSentAt: stamp, lastSentBy: currentUser?.email || '' }, { merge:true }); } catch(_){}
      AB.lastSentAt = stamp;
    }
    await addLog('Backup', `${manual ? 'Manual' : 'Weekly'} backup emailed to ${recipient} (${DB.length} records)`);
    showToast(`Backup emailed to ${recipient} \u2713`, 'success');
    renderAutoBackupCard();
    return true;
  } catch (err) {
    console.error('runWeeklyBackup:', err);
    if (!manual) {                                  // network failure \u2192 release the claim so it retries next open
      try { await ref.set({ lastSentWeek: prevWeek }, { merge:true }); } catch(_){}
      AB.lastSentWeek = prevWeek;
    }
    showToast('Backup could not be sent \u2014 will retry.', 'error');
    renderAutoBackupCard();
    return false;
  } finally { _abSending = false; }
}

// Fire-and-forget POST to the Apps Script mailer. `no-cors` keeps it a "simple"
// cross-origin request (no preflight); it resolves unless the network truly fails.
// Shared by the weekly inventory backup and the log archive below.
async function postToMailer(payload) {
  await fetch(BACKUP_MAILER_URL, {
    method: 'POST',
    mode: 'no-cors',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // avoids CORS preflight
    body: JSON.stringify({ token: BACKUP_MAILER_KEY, ...payload })
  });
}
async function deliverBackupEmail(to, filename, csvText, count, manual) {
  const today = new Date();
  await postToMailer({
    to,
    subject: `CS Inventory \u2014 ${manual ? 'Manual' : 'Weekly'} Backup (${today.toISOString().slice(0,10)})`,
    body: `${manual ? 'Manual' : 'Automated weekly'} backup of CS Inventory.\n\n`
        + `Records: ${count}\nGenerated: ${today.toLocaleString()}\n\n`
        + `The full inventory is attached as a CSV file.`,
    filename,
    mimeType: 'text/csv',
    dataB64: toB64Utf8(csvText)
  });
}

// Admin toggle handler.
async function setAutoBackupEnabled(on) {
  if (currentRole !== 'admin') { showToast('Only admins can change this.', 'warning'); renderAutoBackupCard(); return; }
  try {
    await fdb.collection('meta').doc('autoBackup').set({
      enabled: !!on,
      recipient: (AB && AB.recipient) || currentUser?.email || '',
      updatedAt: new Date().toISOString(),
      updatedBy: currentUser?.email || ''
    }, { merge:true });
    AB = AB || {}; AB.enabled = !!on; if (!AB.recipient) AB.recipient = currentUser?.email || '';
    await addLog('Backup', `Automatic weekly backup turned ${on ? 'ON' : 'OFF'}`);
    showToast(`Automatic backup ${on ? 'enabled' : 'disabled'}.`, 'success');
    renderAutoBackupCard();
    if (on) maybeRunAutoBackup();
  } catch (e) {
    console.error('setAutoBackupEnabled:', e);
    showToast('Could not update the setting.', 'error');
    renderAutoBackupCard();
  }
}

// Manual "Send backup now" button with progress tied to the email request.
async function sendBackupNow() {
  if (currentRole !== 'admin') { showToast('Only admins can do this.', 'warning'); return; }
  if (_abSending) return;
  const btn = document.getElementById('abSendBtn');
  const label = btn?.querySelector('.ab-send-label');
  const startedAt = performance.now();
  btn?.classList.remove('is-complete');
  btn?.classList.add('is-loading');
  btn?.setAttribute('aria-busy', 'true');
  if (label) label.textContent = 'Sending…';
  try {
    const sent = await runWeeklyBackup({ manual:true });
    if (sent) {
      const remaining = Math.max(0, 500 - (performance.now() - startedAt));
      if (remaining) await new Promise(resolve => setTimeout(resolve, remaining));
      btn?.classList.add('is-complete');
      if (label) label.textContent = 'Backup sent ✓';
      await new Promise(resolve => setTimeout(resolve, 650));
    }
  } finally {
    btn?.classList.remove('is-loading', 'is-complete');
    btn?.removeAttribute('aria-busy');
    if (label) label.textContent = 'Send backup now';
  }
}

// Paint the Admin \u25B8 Automatic Backup card from current state.
function renderAutoBackupCard() {
  const t = document.getElementById('abToggle');
  if (!t) return;                                   // card not on screen yet
  t.checked = !!(AB && AB.enabled);
  const rec = document.getElementById('abRecipient');
  if (rec) rec.textContent = (AB && AB.recipient) || currentUser?.email || '\u2014';
  const st = document.getElementById('abStatus');
  if (st) {
    const last = (AB && AB.lastSentAt) ? new Date(AB.lastSentAt).toLocaleString() : 'Never';
    const head = (AB && AB.enabled) ? 'On \u2014 a backup is emailed every Friday.' : 'Off \u2014 no automatic backups.';
    st.innerHTML = `${esc(head)}<br>Last sent: ${esc(last)}`;
  }
  const warn = document.getElementById('abWarn');
  if (warn) warn.style.display = (BACKUP_MAILER_URL && BACKUP_MAILER_KEY) ? 'none' : '';
}

function toggleExportMenu(e) {
  e.stopPropagation();
  const menu = document.getElementById('exportMenu');
  const open = menu.classList.toggle('on');
  document.getElementById('btnExportAll')?.setAttribute('aria-expanded', open ? 'true' : 'false');
}
function closeExportMenu() {
  document.getElementById('exportMenu')?.classList.remove('on');
  document.getElementById('btnExportAll')?.setAttribute('aria-expanded', 'false');
}

// ── LOGS ──────────────────────────────────────────────
async function addLog(action, details, extra={}) {
  const log = {datetime:new Date().toISOString(), user:currentUser?.email||'system', action, details,
               device:deviceLabel(), deviceId:deviceId(), ...extra};
  try {
    const ref = await fdb.collection('logs').add(log);
    log.id = ref.id; LOGS.unshift(log); fl=[...LOGS]; renderLogs();
    _logCursor = LOGS[0]?.datetime || _logCursor;
    // Only persist once loadLogs() has filled LOGS. Writing before that would save a
    // partial (often 1-entry) list over the real cached history — see onAuthStateChanged.
    if (_logsReady) { kvSet('logsCache', LOGS.slice(0, 500)); kvSet('logsCursor', _logCursor); }
  } catch(e) { console.error('addLog:', e); }
}
function toggleLF(force) {
  const body = document.getElementById('lfBody');
  if (!body) return;
  const open = typeof force === 'boolean' ? force : !body.classList.contains('on');
  body.classList.toggle('on', open);
  document.getElementById('lfArrow')?.classList.toggle('on', open);
  document.getElementById('lfHead')?.setAttribute('aria-expanded', open ? 'true' : 'false');
  updateLFState();
}
// The panel is collapsed most of the time, so its header carries the state:
// which filters are on, and whether the two clearing actions can do anything.
function updateLFState() {
  const {act, df, dt, summary} = getLogFilterState();
  const active = !!(act || df || dt);
  document.getElementById('lfPanel')?.classList.toggle('is-active', active);
  const sum = document.getElementById('lfSummary');
  if (sum) {
    sum.textContent = summary;
    sum.dataset.tooltip = summary;
    sum.hidden = !active;
  }
  const hint = document.getElementById('lfHint');
  if (hint) hint.hidden = active;
  const reset = document.getElementById('lfReset');
  if (reset) reset.disabled = !active;
  const clearMatch = document.getElementById('lfClearMatch');
  if (clearMatch) {
    clearMatch.disabled = !active || !fl.length;
    clearMatch.dataset.tooltip = !active
      ? 'Set a filter first — this clears only what matches'
      : `Delete the ${fl.length.toLocaleString()} log${fl.length===1?'':'s'} matching these filters`;
  }
}
function applyLF() {
  const act = document.getElementById('lAction').value;
  const df  = document.getElementById('lFrom').value;
  const dt  = document.getElementById('lTo').value;
  fl = LOGS.filter(r => {
    if (act && r.action!==act) return false;
    const d = new Date(r.datetime).toLocaleDateString('en-CA'); // local YYYY-MM-DD, matches the date shown in the table
    if (df && d<df) return false;
    if (dt && d>dt) return false;
    return true;
  });
  lpg=1; renderLogs();
}
function clearLF() {
  ['lAction','lFrom','lTo'].forEach(id => document.getElementById(id).value='');
  fl=[...LOGS]; lpg=1; renderLogs();
}
function exportLogs() {
  dlCSV([['#','Date & Time','User','Action','Details','Device'],...fl.map((r,i) => [i+1,r.datetime,r.user,r.action,r.details,r.device||''])], 'logs_export.csv');
}
function getLogFilterState() {
  const act = document.getElementById('lAction').value;
  const df  = document.getElementById('lFrom').value;
  const dt  = document.getElementById('lTo').value;
  const parts = [];
  if (act) parts.push(`Action: ${act}`);
  if (df) parts.push(`From: ${fmt(df)}`);
  if (dt) parts.push(`To: ${fmt(dt)}`);
  return {act, df, dt, summary: parts.join(', ')};
}
async function deleteLogsByIds(ids) {
  const CHUNK = 400;
  for (let i=0; i<ids.length; i+=CHUNK) {
    const batch = fdb.batch();
    ids.slice(i,i+CHUNK).forEach(id => batch.delete(fdb.collection('logs').doc(id)));
    await batch.commit();
  }
  const gone = new Set(ids);
  LOGS = LOGS.filter(r => !gone.has(r.id));
  applyLF();
}

// ── LOG RETENTION ─────────────────────────────────────
// Nothing bounded the logs collection: addLog() appends on every action forever, while the
// UI only ever reads the newest 500 (loadLogs' limit) — so everything older was unreachable
// weight that surfaced only as cost, most sharply in clearAllLogs(), which pays one read per
// document in the entire collection. This trims the tail on a daily, per-browser schedule and
// reads only what it is about to delete.
const LOG_RETENTION_DAYS   = 90;
const LOG_PRUNE_BATCH      = 400;                // one Firestore batch commit
const LOG_PRUNE_MAX_ROUNDS = 3;                  // ≤1,200 docs/run, so a first-time backlog drains over days
const LOG_PRUNE_EVERY_MS   = 24 * 60 * 60 * 1000;
// Expiring entries are emailed out as CSV before deletion, because they are otherwise
// unrecoverable — buildBackupCSV() covers inventory only, so logs have never been in the
// weekly backup. Pruning therefore stays OFF until the mailer is configured: nothing is
// deleted that wasn't archived first. Set this true to prune without keeping an archive.
const LOG_PRUNE_WITHOUT_ARCHIVE = false;

async function pruneOldLogs() {
  if (!(currentRole === 'admin' || currentRole === 'semi-admin')) return;   // rules: only editors may delete
  const archiveReady = !!(BACKUP_MAILER_URL && BACKUP_MAILER_KEY);
  if (!archiveReady && !LOG_PRUNE_WITHOUT_ARCHIVE) {
    console.warn('pruneOldLogs: skipped — set BACKUP_MAILER_URL/KEY so expiring logs are archived first, '
               + 'or set LOG_PRUNE_WITHOUT_ARCHIVE = true to prune without an archive.');
    return;
  }
  const last = await kvGet('logPruneAt');
  if (last && Date.now() - last < LOG_PRUNE_EVERY_MS) return;
  await kvSet('logPruneAt', Date.now());   // claim before working, so a failure can't hot-loop

  const cutoff = new Date(Date.now() - LOG_RETENTION_DAYS * 24 * 60 * 60 * 1000).toISOString();
  let pruned = 0;
  try {
    for (let round = 0; round < LOG_PRUNE_MAX_ROUNDS; round++) {
      // Filtered query, so once the tail is drained this returns nothing and the daily
      // cost settles at a single empty-result read.
      const snap = await fdb.collection('logs')
        .where('datetime', '<', cutoff).orderBy('datetime', 'asc').limit(LOG_PRUNE_BATCH).get();
      if (snap.empty) break;
      const rows = snap.docs.map(d => ({...d.data(), id: d.id}));
      // Archive FIRST — a batch is deleted only once its copy is on its way out.
      if (archiveReady && !(await archivePrunedLogs(rows))) break;
      const b = fdb.batch();
      snap.docs.forEach(d => b.delete(d.ref));
      await b.commit();
      pruned += snap.size;
      if (snap.size < LOG_PRUNE_BATCH) break;
    }
  } catch(e) { console.error('pruneOldLogs:', e); }

  if (pruned) {
    // Low-activity periods can leave entries this old still inside the newest-500 window.
    LOGS = LOGS.filter(r => !r.datetime || r.datetime >= cutoff);
    if (_logsReady) { kvSet('logsCache', LOGS.slice(0, 500)); }
    fl = [...LOGS]; renderLogs();
    await addLog('Backup', `Archived and removed ${pruned} log entr${pruned===1?'y':'ies'} older than ${LOG_RETENTION_DAYS} days`);
  }
}

// Email one batch of expiring logs as CSV. Returns false if it couldn't be sent, which
// stops the prune so the entries stay put until the next run.
async function archivePrunedLogs(rows) {
  const to = (AB && AB.recipient) || currentUser?.email || '';
  if (!to) return false;
  const first = rows[0]?.datetime?.slice(0,10) || '';
  const last  = rows[rows.length-1]?.datetime?.slice(0,10) || '';
  const csv = csvString([
    ['Date & Time','User','Action','Details','Device'],
    ...rows.map(r => [r.datetime, r.user, r.action, r.details, r.device || ''])
  ]);
  try {
    await postToMailer({
      to,
      subject: `CS Inventory — Log Archive (${first} to ${last})`,
      body: `${rows.length} log entries older than ${LOG_RETENTION_DAYS} days, archived before removal from the app.\n\n`
          + `Range: ${first} to ${last}\nGenerated: ${new Date().toLocaleString()}\n\n`
          + `The entries are attached as a CSV file.`,
      filename: `CS-Inventory-Logs-${first}_to_${last}.csv`,
      mimeType: 'text/csv',
      dataB64: toB64Utf8(csv)
    });
    return true;
  } catch(e) { console.error('archivePrunedLogs:', e); return false; }
}

function openClearLogsConfirm({title, question, desc, note, buttonText, onConfirm}) {
  const ov = document.getElementById('clearLogsOv');
  document.getElementById('clearLogsTitle').textContent = title;
  document.getElementById('clearLogsQuestion').textContent = question;
  document.getElementById('clearLogsDesc').textContent = desc;
  document.getElementById('clearLogsNote').textContent = note;
  const btn = document.getElementById('clearLogsConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = buttonText;
  fresh.onclick = async function() {
    ov.classList.remove('on');
    await onConfirm();
  };
  ov.classList.add('on');
}
function clearFilteredLogs() {
  const {act, df, dt, summary} = getLogFilterState();
  if (!act && !df && !dt) {
    showToast('Choose a log filter first, or use Clear All.', 'warning');
    return;
  }
  const ids = fl.map(r => r.id).filter(Boolean);
  if (!ids.length) {
    showToast('No matching logs to clear.', 'warning');
    return;
  }
  openClearLogsConfirm({
    title: 'Clear Matching Logs',
    question: `Clear ${ids.length} matching log${ids.length!==1?'s':''}?`,
    desc: `This will permanently delete logs matching: ${summary}.`,
    note: 'This cannot be undone.',
    buttonText: `Clear ${ids.length}`,
    onConfirm: async () => {
      try {
        await deleteLogsByIds(ids);
        showToast(`Cleared ${ids.length} matching log${ids.length!==1?'s':''}.`, 'info');
      } catch(e) { showToast('Error: '+e.message, 'error'); }
    }
  });
}
function clearAllLogs() {
  openClearLogsConfirm({
    title: 'Clear All Logs',
    question: 'Clear all logs?',
    desc: 'This will permanently delete all log entries.',
    note: 'This cannot be undone.',
    buttonText: 'Clear All',
    onConfirm: async () => {
      try {
        // Page through instead of pulling the whole collection into one query. Firestore
        // bills a read per document either way, but an unbounded .get() on a collection
        // that has grown for months can exhaust memory or time out before deleting
        // anything. Retention pruning above is what keeps this number small.
        let cleared = 0;
        for (;;) {
          const snap = await fdb.collection('logs').limit(LOG_PRUNE_BATCH).get();
          if (snap.empty) break;
          const b = fdb.batch();
          snap.docs.forEach(d => b.delete(d.ref));
          await b.commit();
          cleared += snap.size;
          if (snap.size < LOG_PRUNE_BATCH) break;
        }
        LOGS = []; fl = []; renderLogs();
        if (_logsReady) { kvSet('logsCache', LOGS); }
        showToast(`Cleared ${cleared.toLocaleString()} log${cleared!==1?'s':''}.`, 'info');
      } catch(e) { showToast('Error: '+e.message, 'error'); }
    }
  });
}
function logRecordSummary(r) {
  return {
    id: r?.id || '',
    number: r?.number || '',
    entryType: entryTypeOf(r),
    client: r?.client || '',
    product: r?.product || '',
    status: r?.status || '',
    changes: Array.isArray(r?.changes) ? r.changes : []
  };
}
function formatLogValue(v) {
  const s = String(v == null ? '' : v).trim();
  return s || 'blank';
}
function changeSummary(changes) {
  return changes.map(c => {
    if (c.field === 'status') return `From ${esc(formatLogValue(c.from))} status to ${esc(formatLogValue(c.to))} status`;
    return `${esc(c.label || FIELD_LABELS[c.field] || c.field || 'Field')}: ${esc(formatLogValue(c.from))} &rarr; ${esc(formatLogValue(c.to))}`;
  }).join('<br>');
}
function inferredLogChanges(r, log) {
  if (log?.action !== 'Updated' || !Array.isArray(log.fields)) return [];
  const current = findRevertTarget(r);
  if (!current) return [];
  return log.fields.map(field => {
    if (!(field in r)) return null;
    const from = r[field] ?? '';
    const to = current[field] ?? '';
    if (String(from) === String(to)) return null;
    return {field, label:FIELD_LABELS[field] || field, from, to};
  }).filter(Boolean);
}
function logRecordDetail(r, log) {
  if (Array.isArray(r.changes) && r.changes.length) return changeSummary(r.changes);
  const inferred = inferredLogChanges(r, log);
  if (inferred.length) return changeSummary(inferred);
  if (log?.action === 'Updated' && Array.isArray(log.fields) && log.fields.length) {
    return `${esc(log.fields.map(f => FIELD_LABELS[f] || f).join(', '))} updated`;
  }
  return r.status ? `<span class="badge ${bclass(r.status)}">${esc(r.status)}</span>` : '—';
}
function logRecordList(log) {
  if (Array.isArray(log?.records) && log.records.length) {
    return log.records.map(logRecordSummary).filter(r => r.number || r.id);
  }
  const oldDelete = String(log?.details || '').match(/^Bulk deleted \d+ records?:\s*(.+)$/i);
  if (oldDelete) {
    return oldDelete[1].split(',').map(n => ({number:n.trim(), client:'', product:'', status:''})).filter(r => r.number);
  }
  return [];
}
function renderLogDetails(log) {
  const details = String(log.details || '');
  const records = logRecordList(log);
  const m = details.match(/^(.*?)(\d+\s+records?)(.*)$/i);
  const main = (!records.length || !m || !log.id)
    ? esc(details)
    : `${esc(m[1])}<button type="button" class="log-rec-link" onclick="event.stopPropagation();openLogRecords('${esc(log.id)}')">${esc(m[2])}</button>${esc(m[3])}`;
  const dev = log.device ? `<div class="log-device" data-tooltip="Device that performed this action">🖥 ${esc(log.device)}</div>` : '';
  return main + dev + logRevertControl(log);
}
function openLogRecords(logId) {
  const log = LOGS.find(r => r.id === logId) || fl.find(r => r.id === logId);
  if (!log) return;
  const records = logRecordList(log);
  const ov = document.getElementById('logRecordsOv');
  const title = document.getElementById('logRecordsTitle');
  const meta = document.getElementById('logRecordsMeta');
  const body = document.getElementById('logRecordsBody');
  const lastHead = document.getElementById('logRecordsLastHead');
  if (!ov || !title || !meta || !body) return;
  const showDetails = log.action === 'Updated';
  if (lastHead) lastHead.textContent = showDetails ? 'Details' : 'Status';
  title.textContent = `${log.action || 'Log'} - ${records.length} record${records.length!==1?'s':''}`;
  meta.textContent = log.details || '';
  body.innerHTML = records.length ? records.map((r,i) => `
    <tr>
      <td class="row-num">${i+1}</td>
      <td class="num-cell">${esc(r.number || '—')}</td>
      <td>${esc(r.client || '—')}</td>
      <td>${esc(r.product || '—')}</td>
      <td>${showDetails ? logRecordDetail(r, log) : (r.status ? `<span class="badge ${bclass(r.status)}">${esc(r.status)}</span>` : '—')}</td>
    </tr>`).join('') : '<tr><td colspan="5" style="text-align:center;color:var(--t3);padding:20px">No record list stored for this log.</td></tr>';
  ov.classList.add('on');
}
function closeLogRecords() {
  document.getElementById('logRecordsOv')?.classList.remove('on');
}
function bulkChangeSummary(r, fields, updates) {
  return {
    ...logRecordSummary(r),
    changes: fields.map(field => ({
      field,
      label: FIELD_LABELS[field] || field,
      from: r?.[field] ?? '',
      to: updates?.[field] ?? ''
    }))
  };
}
function reverseBulkChanges(records) {
  return records.map(r => ({
    ...r,
    changes: (r.changes || []).map(c => ({...c, from:c.to, to:c.from}))
  }));
}

// ── REVERT FROM LOGS ──────────────────────────────────
// An "Updated" log carries a `records` array whose entries hold `changes:[{field,from,to}]`.
// That's enough to undo the edit at any time from the Logs page (the toast Undo only lives a
// few seconds). We restore each field to its `from` value, write a NEW log for the revert, and
// flag the original as reverted. Available to any editor (admin + semi-admin), never viewers.

// Which business fields actually changed between the old record and the new data being written.
function diffRecordChanges(oldRec, newData) {
  const out = [];
  Object.keys(FIELD_LABELS).forEach(f => {
    if (!(f in newData)) return;                        // field wasn't part of this write
    if (f === 'entryType' && entryTypeOf(oldRec) === entryTypeOf(newData)) return;
    const from = oldRec?.[f] ?? '', to = newData[f] ?? '';
    if (String(from) !== String(to)) out.push(f);
  });
  return out;
}
// Build one affected-record summary for a single-record update: identity from the new values,
// change rows carrying the real from (old) → to (new) per changed field.
function updateChangeSummary(oldRec, newData, fields) {
  return {
    id:      oldRec?.id || '',
    number:  (newData.number  ?? oldRec?.number)  || '',
    entryType: entryTypeOf({entryType: newData.entryType ?? oldRec?.entryType}),
    client:  (newData.client  ?? oldRec?.client)  || '',
    product: (newData.product ?? oldRec?.product) || '',
    status:  (newData.status  ?? oldRec?.status)  || '',
    changes: fields.map(f => ({
      field: f,
      label: FIELD_LABELS[f] || f,
      from: f === 'entryType' ? entryTypeOf(oldRec) : (oldRec?.[f] ?? ''),
      to: f === 'entryType' ? entryTypeOf(newData) : (newData[f] ?? '')
    }))
  };
}
function canRevertLog(log) {
  if (!log || currentRole === 'viewer') return false;   // editors only; viewers never reach logs anyway
  if (log.reverted) return false;                        // already undone
  if (log.action !== 'Updated') return false;            // only edits carry restorable field values
  return Array.isArray(log.records) && log.records.some(r => Array.isArray(r.changes) && r.changes.length);
}
function logRevertControl(log) {
  if (!log) return '';
  if (log.reverted) {
    const t = 'Reverted' + (log.revertedBy ? ' by ' + log.revertedBy : '') +
              (log.revertedAt ? ' · ' + new Date(log.revertedAt).toLocaleString() : '');
    return `<div class="log-revert-wrap"><span class="log-reverted-tag" data-tooltip="${esc(t)}">↩ Reverted</span></div>`;
  }
  if (!canRevertLog(log)) return '';
  return `<div class="log-revert-wrap"><button type="button" class="log-revert-btn" data-tooltip="Restore the values this change replaced" onclick="event.stopPropagation();revertLog('${esc(log.id)}')">↩ Revert</button></div>`;
}
// Use the id for descriptions and NA, since either can be shared by multiple entries.
function findRevertTarget(rec) {
  return (rec.id && DB.find(r => r.id === rec.id)) ||
         (rec.number && !isNAEntry(rec) && DB.find(r => !isNAEntry(r) && r.number === rec.number)) || null;
}
function revertLog(logId) {
  const log = LOGS.find(l => l.id === logId) || fl.find(l => l.id === logId);
  if (!log) return;
  if (!canRevertLog(log)) { showToast('This entry can’t be reverted.', 'warning'); return; }
  const recs = (log.records || []).filter(r => Array.isArray(r.changes) && r.changes.length);
  const title = document.getElementById('revertLogTitle');
  const meta  = document.getElementById('revertLogMeta');
  const list  = document.getElementById('revertLogList');
  if (!title || !meta || !list) return;
  title.textContent = `Revert ${recs.length} record${recs.length!==1?'s':''}?`;
  meta.textContent  = `${log.action} · ${new Date(log.datetime).toLocaleString()} · ${log.user || ''}`;
  list.innerHTML = recs.map(rec => {
    const cur  = findRevertTarget(rec);
    const rows = rec.changes.map(c => {
      const now = cur ? (cur[c.field] ?? '') : c.to;    // value as it stands right now
      return `<div class="rv-row"><span class="rv-field">${esc(c.label||FIELD_LABELS[c.field]||c.field)}</span>` +
             `<span class="rv-now">${esc(formatLogValue(now))}</span><span class="rv-arrow">→</span>` +
             `<span class="rv-to">${esc(formatLogValue(c.from))}</span></div>`;
    }).join('');
    const gone = cur ? '' : `<span class="rv-gone">no longer exists — will be skipped</span>`;
    return `<div class="rv-rec"><div class="rv-rec-head">${esc(rec.number||'—')} ${gone}</div>${rows}</div>`;
  }).join('');
  const btn = document.getElementById('revertLogConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = 'Revert';
  fresh.onclick = () => performLogRevert(logId);
  document.getElementById('revertLogOv').classList.add('on');
}
function closeRevertLog() { document.getElementById('revertLogOv')?.classList.remove('on'); }
async function performLogRevert(logId) {
  const log = LOGS.find(l => l.id === logId) || fl.find(l => l.id === logId);
  if (!log || !canRevertLog(log)) { closeRevertLog(); return; }
  const recs = (log.records || []).filter(r => Array.isArray(r.changes) && r.changes.length);
  const now = new Date().toISOString();
  const by  = currentUser?.email || 'system';
  const revertsPostingTime = recs.some(r => r.changes.some(c => c.field === 'postedHour' || c.field === 'postedMin'));
  const postingStamp = revertsPostingTime ? new Date(nextPostingStampMs()).toISOString() : undefined;
  const ops = [], revRecords = [], missing = [];
  for (const rec of recs) {
    const target = findRevertTarget(rec);
    if (!target) { missing.push(rec.number || rec.id || '?'); continue; }
    const upd = {};
    rec.changes.forEach(c => { upd[c.field] = c.from ?? ''; });
    stampEditedPostingTime(target, upd, postingStamp);
    upd.updatedBy = by; upd.updatedAt = now;
    ops.push({ id: target.id, upd });
    revRecords.push(updateChangeSummary(target, upd, rec.changes.map(c => c.field)));
  }
  if (!ops.length) {
    showToast('Nothing to revert — record' + (missing.length!==1?'s':'') + ' no longer exist.', 'warning');
    closeRevertLog(); return;
  }
  try {
    const CHUNK = 400;
    for (let i = 0; i < ops.length; i += CHUNK) {
      const b = fdb.batch();
      ops.slice(i, i + CHUNK).forEach(o => b.update(fdb.collection('inventory').doc(o.id), o.upd));
      await b.commit();
    }
    ops.forEach(o => { const idx = DB.findIndex(r => r.id === o.id); if (idx > -1) DB[idx] = {...DB[idx], ...o.upd}; });
    const changedIds = ops.map(o => o.id);
    const fields = [...new Set(revRecords.flatMap(r => r.changes.map(c => c.field)))];
    refreshInventoryRecent();
    renderTbl();
    await addLog('Updated', `Reverted ${revRecords.length} record${revRecords.length!==1?'s':''} from a log entry`,
      {records: revRecords, fields});
    propagateChange(changedIds);
    // Flag the original log so its Revert button becomes a "Reverted" tag (this client immediately;
    // other clients pick it up on their next full log reload — the revert's own new log syncs live).
    log.reverted = true; log.revertedBy = by; log.revertedAt = now;
    try { await fdb.collection('logs').doc(logId).update({reverted:true, revertedBy:by, revertedAt:now}); }
    catch(e) { console.error('mark log reverted:', e); }
    if (_logsReady) { kvSet('logsCache', LOGS.slice(0, 500)); }
    fl = [...LOGS]; renderLogs();
    closeRevertLog();
    const extra = missing.length ? ` (${missing.length} skipped — no longer exist)` : '';
    showToast(`Reverted ${revRecords.length} record${revRecords.length!==1?'s':''}${extra}.`, 'success');
  } catch(e) { showToast('Revert failed: ' + e.message, 'error'); closeRevertLog(); }
}
function sortL(col) {
  if (lSortCol===col) lSortDir*=-1; else { lSortCol=col; lSortDir=1; }
  fl.sort((a,b) => (a[col]||'').localeCompare(b[col]||'')*lSortDir);
  renderLogs();
}
function logEmptyState() {
  if (getLogFilterState().summary) return `<tr class="tbl-empty"><td colspan="5">
      <div class="te-icon">🔍</div>
      <div class="te-title">No logs match these filters</div>
      <div class="te-sub">${LOGS.length.toLocaleString()} log entr${LOGS.length===1?'y':'ies'} in total — try widening or clearing your filters.</div>
      <button class="btn btn-sm" onclick="clearLF()">Clear filters</button>
    </td></tr>`;
  return `<tr class="tbl-empty"><td colspan="5">
      <div class="te-icon">🗒️</div>
      <div class="te-title">No activity logged yet</div>
      <div class="te-sub">Activity will appear here as changes are made.</div>
    </td></tr>`;
}
function renderLogs() {
  const sz = parseInt(EL.lPgSize?.value || 25);
  const total = fl.length, tp = Math.ceil(total/sz)||1;
  lpg = Math.max(1, Math.min(lpg, tp));
  const s=(lpg-1)*sz, e=s+sz;
  if (EL.logBody && !total) EL.logBody.innerHTML = logEmptyState();
  else if (EL.logBody) EL.logBody.innerHTML = fl.slice(s,e).map((r,i) => `
    <tr>
      <td class="row-num">${s+i+1}</td>
      <td>${new Date(r.datetime).toLocaleString()}</td>
      <td>${esc(r.user)}</td>
      <td><span class="badge ${ACT_LABELS[r.action]||'b-available'}">${esc(r.action)}</span></td>
      <td>${renderLogDetails(r)}</td>
    </tr>`).join('');
  if (EL.lInfo)    EL.lInfo.textContent    = `Showing ${Math.min(s+1,total)||0}–${Math.min(e,total)} of ${total} records`;
  if (EL.lPgInfo)  EL.lPgInfo.textContent  = `Page ${lpg} of ${tp}`;
  if (EL.lPgFirst) EL.lPgFirst.disabled    = lpg<=1;
  if (EL.lPgPrev)  EL.lPgPrev.disabled     = lpg<=1;
  if (EL.lPgNext)  EL.lPgNext.disabled     = lpg>=tp;
  if (EL.lPgLast)  EL.lPgLast.disabled     = lpg>=tp;
  updateLFState();
}
function changeLPg(d) {
  const sz = parseInt(EL.lPgSize?.value || 25);
  const tp = Math.ceil(fl.length/sz)||1;
  lpg = Math.max(1, Math.min(lpg+d, tp)); renderLogs();
}
function goToLPage(target) {
  const sz = parseInt(EL.lPgSize?.value || 25);
  const tp = Math.ceil(fl.length/sz)||1;
  lpg = target === 'first' ? 1 : tp; renderLogs();
}

// ── DOWNLOAD SELECTED ─────────────────────────────────
function dlSelected() {
  const ids = getCheckedIds(); if (!ids.length) return;
  const rows = ids.map(id => DB.find(r => r.id===id)).filter(Boolean);
  dlCSV([CSV_HEADERS,...rows.map(inventoryCSVRow)], `selected_${ids.length}_entries.csv`);
  addLog('Exported', `Downloaded ${ids.length} selected record${ids.length!==1?'s':''}`);
}

// ── BULK DELETE ───────────────────────────────────────
function delSelected() {
  const ids = getCheckedIds(); if (!ids.length) return;
  const count   = ids.length;
  const preview = ids.slice(0,5).map(id => DB.find(r => r.id===id)?.number).filter(Boolean);
  document.getElementById('delRecTitle').textContent = `Delete ${count} selected record${count!==1?'s':''}?`;
  document.getElementById('delRecInfo').innerHTML = `
    <div><span style="color:var(--t2)">Records to delete:</span> <strong>${count}</strong></div>
    ${preview.length?`<div style="margin-top:4px"><span style="color:var(--t2)">Numbers:</span> ${preview.map(n=>esc(n)).join(', ')}${count>5?` <em>+${count-5} more</em>`:''}</div>`:''}`.trim();
  document.getElementById('delRecOv').classList.add('on');
  const btn   = document.getElementById('delRecConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = `Delete ${count}`;
  fresh.onclick = async () => {
    document.getElementById('delRecOv').classList.remove('on');
    const savedRecs = ids.map(id => ({...DB.find(r => r.id===id)})).filter(r => r.id);
    const affectedRecords = savedRecs.map(logRecordSummary);
    try {
      const CHUNK = 400;
      for (let i=0; i<ids.length; i+=CHUNK) {
        const b = fdb.batch();
        ids.slice(i,i+CHUNK).forEach(id => b.delete(fdb.collection('inventory').doc(id)));
        await b.commit();
      }
      DB = DB.filter(r => !ids.includes(r.id)); fd = fd.filter(r => !ids.includes(r.id));
      ids.forEach(id => persistentSelIds.delete(id));
      await addLog('Deleted', `Bulk deleted ${ids.length} records`, {records: affectedRecords});
      renderTbl(); closeSP();
      propagateChange([], ids);
      showUndoToast(`Deleted ${ids.length} records`, async () => {
        try {
          const CHUNK = 400;
          for (let i=0; i<savedRecs.length; i+=CHUNK) {
            const b = fdb.batch();
            savedRecs.slice(i,i+CHUNK).forEach(rec => {
              const {id, ...data} = rec;
              b.set(fdb.collection('inventory').doc(id), {...data, id});
            });
            await b.commit();
          }
          savedRecs.forEach(rec => { if (!DB.find(r => r.id===rec.id)) DB.push(rec); });
          refreshInventoryRecent();
          propagateChange(savedRecs.map(r => r.id), [], false, savedRecs.length);
          await addLog('Added', `Restored ${savedRecs.length} records (undo bulk delete)`, {records: affectedRecords});
          showToast(`Restored ${savedRecs.length} records`, 'success');
        } catch(e) { showToast('Restore failed: '+e.message, 'error'); }
      });
    } catch(err) { showToast('Delete error: '+err.message, 'error'); }
  };
}

// ── BULK EDIT ─────────────────────────────────────────
const BE_FIELD_MAP = {
  beStatus:'status',bePosted:'postedStatus',beClient:'client',beProduct:'product',beProvider:'provider',
  beRoute:'route',bePrevClient:'prevClient',beRemarks:'remarks',
  beClientOSF:'clientOSF',beClientMRC:'clientMRC',beClientOTRF:'clientOTRF',beClientCF:'clientCF',beClientCPM:'clientCPM',
  beEffDate:'effDate',beActDate:'actDate',bePostedDate:'postedDate',bePostedHour:'postedHour',bePostedMin:'postedMin',
  beArrDate:'arrDate',beProvActDate:'provActDate',beProvOSF:'provOSF',beProvMRC:'provMRC',
  beProvOTRF:'provOTRF',beProvCPM:'provCPM',beTypeSession:'typeSession',beDeactDate:'deactDate'
};
function openBulkEdit() {
  const ids = getCheckedIds(); if (!ids.length) return;
  document.getElementById('beTitle').textContent = `Bulk Edit — ${ids.length} record${ids.length!==1?'s':''}`;
  resetDateMirror('bulk');
  Object.keys(BE_FIELD_MAP).forEach(id => { const el=document.getElementById(id); if(el) el.value=''; });
  resetFeeSelects(BE_FEE_FIELDS);
  resetDeactSection('bulk');
  const ov = document.getElementById('beOv');
  ov.classList.add('on');
  void ov.offsetHeight;
  const body = ov.querySelector('.mo-body');
  if (body) body.scrollTop = 0;
}
function closeBE() { document.getElementById('beOv').classList.remove('on'); }
async function saveBulkEdit() {
  const ids = getCheckedIds(); if (!ids.length) return;

  // ── Bulk deactivation ───
  if (document.getElementById('bDeactSection')?.style.display === 'block') {
    const deactDateVal = document.getElementById('bdDeactDate').value;
    if (!deactDateVal) { showToast('Deactivation date is required.', 'warning'); document.getElementById('bdDeactDate').focus(); return; }
    const requestedBy = document.getElementById('bdRoute').value;
    const bdRemarks = document.getElementById('bdRemarks').value;
    const deactivatedBy = currentUser?.email || 'system';
    const deactivatedAt = new Date().toISOString();
    const deactUpdates = {client:'', status:'Available', deactDate:deactDateVal, route:requestedBy};
    const affectedRecords = ids.map(id => DB.find(r => r.id===id)).filter(Boolean).map(r => bulkChangeSummary(r, ['client','status','deactDate','route'], deactUpdates));
    try {
      const CHUNK = 400;
      for (let i=0; i<ids.length; i+=CHUNK) {
        const b = fdb.batch();
        ids.slice(i,i+CHUNK).forEach(id => {
          const rec = DB.find(r => r.id===id);
          const histEntry = { previousClient: rec?.client||'', activation: activationSnapshot(rec || {}), deactDate: deactDateVal, requestedBy, remarks: bdRemarks, postedStatus: rec?.postedStatus||'', postedDate: rec?.postedDate||'', postedHour: rec?.postedHour||'', postedMin: rec?.postedMin||'', deactivatedBy, deactivatedAt };
          const updateData = {
            client:'', status:'Available', remarks:'', postedStatus:'', postedDate:'',
            postedHour:'', postedMin:'', postedTimeAt:'', postedTimeHold:'',
            clientOSF:'', clientMRC:'', clientOTRF:'', clientCF:'', clientCPM:'',
            effDate:'', actDate:'', deactDate: deactDateVal, route: requestedBy,
            prevClient: rec?.client||'',
            deactivationHistory: [...(rec?.deactivationHistory||[]), histEntry],
            updatedBy: deactivatedBy, updatedAt: deactivatedAt
          };
          applyReservationHistory(rec, {...rec, ...updateData}, updateData, deactivatedAt, deactivatedBy);
          b.update(fdb.collection('inventory').doc(id), updateData);
        });
        await b.commit();
      }
      ids.forEach(id => {
        const idx = DB.findIndex(r => r.id===id);
        if (idx>-1) {
          const rec = DB[idx];
          const histEntry = { previousClient: rec.client||'', activation: activationSnapshot(rec), deactDate: deactDateVal, requestedBy, remarks: bdRemarks, postedStatus: rec.postedStatus||'', postedDate: rec.postedDate||'', postedHour: rec.postedHour||'', postedMin: rec.postedMin||'', deactivatedBy, deactivatedAt };
          const updateData = {client:'', status:'Available', remarks:'', postedStatus:'', postedDate:'', postedHour:'', postedMin:'', postedTimeAt:'', postedTimeHold:'', clientOSF:'', clientMRC:'', clientOTRF:'', clientCF:'', clientCPM:'', effDate:'', actDate:'', deactDate: deactDateVal, route: requestedBy, prevClient: rec.client||'', deactivationHistory:[...(rec.deactivationHistory||[]),histEntry], updatedBy:deactivatedBy, updatedAt:deactivatedAt};
          applyReservationHistory(rec, {...rec, ...updateData}, updateData, deactivatedAt, deactivatedBy);
          DB[idx] = {...rec, ...updateData};
        }
      });
      refreshInventoryEditedFirst(ids);   // deactivated rows on top, low→high by Number
      await addLog('Updated', `Bulk deactivated ${ids.length} record${ids.length!==1?'s':''}`, {records:affectedRecords, fields:['client','status','deactDate','route']});
      propagateChange(ids);
      closeBE();
      showToast(`Deactivated ${ids.length} record${ids.length!==1?'s':''}`, 'success');
    } catch(err) { showToast('Bulk deactivation error: '+err.message, 'error'); }
    return;
  }

  if (bulkEffDateTouched && !bulkActDateTouched) {
    document.getElementById('beActDate').value = document.getElementById('beEffDate').value;
  }
  const updates = {};
  Object.entries(BE_FIELD_MAP).forEach(([elId,field]) => {
    const el = document.getElementById(elId); if (!el) return;
    const v = el.value.trim ? el.value.trim() : el.value;
    if (v) updates[field] = v;
  });
  if (!Object.keys(updates).length) { closeBE(); return; }
  if (updates.postedStatus) updates.postedStatus = canonPostedStatus(updates.postedStatus);
  updates.updatedBy = currentUser?.email||'system';
  updates.updatedAt = new Date().toISOString();

  // Save original field values for undo
  const dataFields = Object.keys(updates).filter(k => k!=='updatedBy' && k!=='updatedAt');
  const editsPostingTime = 'postedHour' in updates || 'postedMin' in updates;
  const postingStamp = editsPostingTime ? new Date(nextPostingStampMs()).toISOString() : undefined;
  const savedRecs = ids.map(id => {
    const r = DB.find(x => x.id===id); if (!r) return null;
    const saved = {id};
    dataFields.forEach(f => { saved[f] = r[f] !== undefined ? r[f] : ''; });
    if (editsPostingTime) saved.postedTimeAt = r.postedTimeAt || '';
    return saved;
  }).filter(Boolean);
  const affectedRecords = ids.map(id => DB.find(r => r.id===id)).filter(Boolean).map(r => bulkChangeSummary(r, dataFields, updates));

  try {
    const CHUNK = 400;
    const perRecordUpdates = new Map();
    for (let i=0; i<ids.length; i+=CHUNK) {
      const b = fdb.batch();
      ids.slice(i,i+CHUNK).forEach(id => {
        const rec = DB.find(r => r.id===id);
        const recordUpdates = {...updates};
        stampEditedPostingTime(rec, recordUpdates, postingStamp);
        applyReservationHistory(rec, {...rec, ...recordUpdates}, recordUpdates, updates.updatedAt, updates.updatedBy);
        perRecordUpdates.set(id, recordUpdates);
        b.update(fdb.collection('inventory').doc(id), recordUpdates);
      });
      await b.commit();
    }
    ids.forEach(id => { const idx=DB.findIndex(r=>r.id===id); if(idx>-1) DB[idx]={...DB[idx],...(perRecordUpdates.get(id)||updates)}; });
    refreshInventoryEditedFirst(ids);   // edited rows on top, low→high by Number
    const stamped = await assignPostingTimes();
    renderTbl();
    await addLog('Updated', `Bulk edited ${ids.length} records: ${dataFields.join(', ')}`, {records: affectedRecords, fields:dataFields});
    propagateChange([...ids, ...stamped]);
    closeBE();
    showUndoToast(`Bulk updated ${ids.length} record${ids.length!==1?'s':''}`, async () => {
      try {
        const CHUNK2 = 400;
        for (let i=0; i<savedRecs.length; i+=CHUNK2) {
          const b = fdb.batch();
          savedRecs.slice(i,i+CHUNK2).forEach(rec => {
            const {id, ...data} = rec;
            b.update(fdb.collection('inventory').doc(id), {
              ...data,
              updatedBy: currentUser?.email||'system',
              updatedAt: new Date().toISOString()
            });
          });
          await b.commit();
        }
        savedRecs.forEach(rec => {
          const idx = DB.findIndex(r => r.id===rec.id);
          if (idx>-1) DB[idx] = {...DB[idx], ...rec};
        });
        refreshInventoryEditedFirst(savedRecs.map(r => r.id));   // reverted rows on top, low→high by Number
        propagateChange(savedRecs.map(r => r.id));
        await addLog('Updated', `Reverted bulk edit of ${savedRecs.length} records (undo)`, {records: reverseBulkChanges(affectedRecords), fields:dataFields});
        showToast(`Reverted ${savedRecs.length} record${savedRecs.length!==1?'s':''}`, 'success');
      } catch(e) { showToast('Revert failed: '+e.message, 'error'); }
    }, 6000, 'Updated');
  } catch(err) { showToast('Bulk edit error: '+err.message, 'error'); }
}

// ── BULK POSTING TIME: CLEAR / RESET ──────────────────
// Two selection-bar actions sharing one dialog, both confined to "For Posting" rows — a time
// that has already gone out on a "Posted" row is never disturbed by either.
//
//   Clear Time  empties HH:MM and stops there. The rows keep their "For Posting" status and
//               simply show no time.
//   Reset Time  renumbers the selected rows using Last posted or a manually
//               chosen starting time.
function clearSelectedPostingTimes() { openPostingTimeDialog('clear'); }
function resetSelectedPostingTimes() { openPostingTimeDialog('reset'); }

function openPostingTimeDialog(mode) {
  const reset = mode === 'reset';
  const ids = getCheckedIds(); if (!ids.length) return;
  // Clear only has work where a time exists; Reset also takes rows that are already blank —
  // the normal case, since Clear will usually have just emptied them.
  const targets = ids.map(id => DB.find(r => r.id === id)).filter(r =>
    r && canonPostedStatus(r.postedStatus) === 'For Posting'
      && (reset || (r.postedHour !== '' && r.postedHour != null)));
  if (!targets.length) {
    showToast(reset ? 'No “For Posting” rows in that selection.'
                    : 'No “For Posting” rows with a time in that selection.', 'warning');
    return;
  }
  const skipped = ids.length - targets.length;

  document.getElementById('resetTimeHead').textContent  = reset ? 'Reset Posting Time' : 'Clear Posting Time';
  document.getElementById('resetTimeTitle').textContent =
    `${reset ? 'Reset' : 'Clear'} the posting time on ${targets.length} record${targets.length!==1?'s':''}?`;
  document.getElementById('resetTimeFoot').textContent = reset
    ? 'Times are assigned from the bottom row up. You can undo the change after saving.'
    : 'The rows keep their “For Posting” status — only the time is emptied. Use Reset Time next to renumber them.';

  let defaultStart = '';
  // Leave the generated start automatic unless the user changes it.
  const currentSeed = () => {
    if (!reset) return null;
    const hh = document.getElementById('rtStartHour').value;
    const mm = document.getElementById('rtStartMin').value;
    if (!hh || `${hh}:${mm || '00'}` === defaultStart) return null;
    return {h: Number(hh), m: Number(mm || '00')};
  };
  const targetIds = new Set(targets.map(r => r.id));
  const pendingRows = () => orderEditedFirst([...targetIds]).filter(r => targetIds.has(r.id) || (
    canonPostedStatus(r.postedStatus) === 'For Posting'
    && (r.postedHour === '' || r.postedHour == null) && !r.postedTimeHold));
  // Shows each row as "now → next". The projection runs the real planner over the order the
  // rows will actually land in after the save, so what is listed is what gets written.
  const renderPreview = () => {
    const plan = reset ? planPostingTimes(pendingRows(), currentSeed()) : null;
    const rows = targets.slice(0,5).map(r => {
      const from = r.postedHour ? `${r.postedHour}:${r.postedMin || '00'}` : 'blank';
      const to   = reset ? (plan.get(r.id) || '—') : 'blank';
      return `<div style="margin-top:3px;display:flex;gap:8px;align-items:baseline">
        <span style="color:var(--t3);min-width:96px">${esc(r.number)}</span>
        <span>${esc(from)}</span><span style="color:var(--t3)">→</span><strong style="color:var(--t1)">${esc(to)}</strong>
      </div>`;
    }).join('');
    document.getElementById('resetTimeInfo').innerHTML = `
      <div><span style="color:var(--t2)">${reset ? 'Rows to renumber' : 'Rows to clear'}:</span> <strong>${targets.length}</strong></div>
      ${skipped?`<div style="margin-top:4px"><span style="color:var(--t2)">Skipped — not “For Posting”${reset?'':', or no time set'}:</span> <strong>${skipped}</strong></div>`:''}
      <div style="margin-top:8px">${rows}${targets.length>5?`<div style="margin-top:4px;color:var(--t3)"><em>+${targets.length-5} more</em></div>`:''}</div>`.trim();
  };

  // The start time only belongs to Reset; Clear has nothing to seed.
  document.getElementById('rtStartWrap').style.display = reset ? '' : 'none';
  if (reset) {
    defaultStart = planPostingTimes(pendingRows()).values().next().value;
    const [hour, minute] = defaultStart.split(':');
    document.getElementById('rtStartHour').value = hour;
    document.getElementById('rtStartMin').value  = minute;
    const posted = latestConfirmedPosting();
    document.getElementById('rtStartNote').textContent = posted
      ? `Based on Last posted (${posted.time}). Times already assigned to other queued rows are kept.`
      : 'Based on the latest assigned time or the current clock. You can enter a different start time.';
    // Retype the start and the listed times follow. Assigned (not addEventListener) so
    // reopening the dialog replaces the handler instead of stacking another one.
    document.getElementById('rtStartHour').onchange = renderPreview;
    document.getElementById('rtStartMin').onchange  = renderPreview;
  }
  renderPreview();

  document.getElementById('resetTimeOv').classList.add('on');
  const btn   = document.getElementById('resetTimeConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = `${reset ? 'Reset' : 'Clear'} ${targets.length}`;
  fresh.onclick = () => {
    const seed = currentSeed();
    document.getElementById('resetTimeOv').classList.remove('on');
    applyPostingTimeChange(targets.map(r => r.id), reset, seed);
  };
}
// `restamp` false = Clear (rows are left blank); true = Reset (assignPostingTimes fills them
// straight back in, from `seed` when the dialog's start time was changed).
async function applyPostingTimeChange(ids, restamp, seed) {
  const verb = restamp ? 'Reset' : 'Cleared';
  // Original times, kept for both the toast Undo and the revert-from-Logs payload below.
  const savedRecs = ids.map(id => {
    const r = DB.find(x => x.id === id); if (!r) return null;
    return { id, postedHour: r.postedHour || '', postedMin: r.postedMin || '',
             postedTimeAt: r.postedTimeAt || '', postedTimeHold: r.postedTimeHold || '' };
  }).filter(Boolean);
  const before  = new Map(savedRecs.map(r => [r.id, r]));
  const fields  = ['postedHour','postedMin'];   // postedTimeAt is internal, not worth logging
  // Clear parks the row (held blank until something lifts it); Reset lifts the hold so
  // assignPostingTimes() below will stamp the row.
  const cleared = { postedHour:'', postedMin:'', postedTimeAt:'', postedTimeHold: restamp ? '' : true };
  const updatedBy = currentUser?.email || 'system';
  const updatedAt = new Date().toISOString();
  // Rows already blank need no write — unless this is a Reset and they are being held, in
  // which case the hold has to come off or the restamp would skip right past them.
  const toWrite = ids.filter(id => {
    const r = DB.find(x => x.id === id); if (!r) return false;
    const hasTime = r.postedHour !== '' && r.postedHour != null;
    return hasTime || (restamp ? !!r.postedTimeHold : !r.postedTimeHold);
  });

  try {
    const CHUNK = 400;
    for (let i = 0; i < toWrite.length; i += CHUNK) {
      const b = fdb.batch();
      toWrite.slice(i, i + CHUNK).forEach(id =>
        b.update(fdb.collection('inventory').doc(id), {...cleared, updatedBy, updatedAt}));
      await b.commit();
    }
    toWrite.forEach(id => { const i = DB.findIndex(r => r.id===id); if (i>-1) DB[i] = {...DB[i], ...cleared, updatedBy, updatedAt}; });
    refreshInventoryEditedFirst(ids);   // affected rows on top, low→high by Number
    const stamped = restamp ? await assignPostingTimes(seed) : [];
    renderTbl();
    // Logged after the restamp so "to" is the time the row actually ended up with, not the
    // momentary blank — which also makes the Logs-page revert restore the right values.
    const affectedRecords = ids.map(id => DB.find(r => r.id===id)).filter(Boolean).map(r => ({
      ...logRecordSummary(r),
      changes: fields.map(f => ({ field:f, label: FIELD_LABELS[f] || f, from: before.get(r.id)?.[f] ?? '', to: r[f] ?? '' }))
    }));
    await addLog('Updated', `${verb} posting time on ${ids.length} record${ids.length!==1?'s':''}`, {records: affectedRecords, fields});
    propagateChange([...ids, ...stamped]);
    showUndoToast(`${verb} posting time on ${ids.length} record${ids.length!==1?'s':''}`, async () => {
      try {
        const CHUNK2 = 400;
        const by = currentUser?.email || 'system', at = new Date().toISOString();
        for (let i = 0; i < savedRecs.length; i += CHUNK2) {
          const b = fdb.batch();
          savedRecs.slice(i, i + CHUNK2).forEach(rec => {
            const {id, ...data} = rec;
            b.update(fdb.collection('inventory').doc(id), {...data, updatedBy: by, updatedAt: at});
          });
          await b.commit();
        }
        savedRecs.forEach(rec => { const i = DB.findIndex(r => r.id===rec.id); if (i>-1) DB[i] = {...DB[i], ...rec}; });
        refreshInventoryEditedFirst(savedRecs.map(r => r.id));
        propagateChange(savedRecs.map(r => r.id));
        await addLog('Updated', `Reverted posting time change on ${savedRecs.length} record${savedRecs.length!==1?'s':''} (undo)`,
          {records: reverseBulkChanges(affectedRecords), fields});
        showToast(`Reverted ${savedRecs.length} record${savedRecs.length!==1?'s':''}`, 'success');
      } catch(e) { showToast('Revert failed: '+e.message, 'error'); }
    }, 6000, 'Updated');
  } catch(err) { showToast(`${restamp ? 'Reset' : 'Clear'} error: `+err.message, 'error'); }
}

// ── ROLES & RESTRICTIONS ──────────────────────────────
function getSecondApp() {
  if (!_secondApp) _secondApp = firebase.initializeApp(firebaseConfig,'secondary');
  return _secondApp;
}
async function loadUserRole(user) {
  try {
    const doc = await fdb.collection('users').doc(user.uid).get();
    if (doc.exists) {
      currentRole = doc.data().role || 'viewer';
    } else {
      const snap = await fdb.collection('users').get();
      if (snap.empty) {
        currentRole = 'admin';
        await fdb.collection('users').doc(user.uid).set({uid:user.uid,email:user.email,alias:'',role:'admin',addedDate:new Date().toISOString(),addedBy:'system'});
      } else {
        currentRole = 'viewer';
        await fdb.collection('users').doc(user.uid).set({uid:user.uid,email:user.email,alias:'',role:'viewer',addedDate:new Date().toISOString(),addedBy:'system'});
      }
    }
  } catch(e) { console.error('loadUserRole:', e); currentRole='viewer'; }
}
function applyRoleRestrictions() {
  const isViewer = currentRole==='viewer';
  const isAdmin  = currentRole==='admin';
  const nl = document.getElementById('navLogs');
  const na = document.getElementById('navAdmin');
  if (nl) nl.style.display = isViewer ? 'none' : '';
  if (na) na.style.display = isAdmin  ? '' : 'none';
  ['mNewClientBtn','beNewClientBtn'].forEach(id => {
    const button = document.getElementById(id);
    if (button) button.hidden = !canAddClient();
  });
  ['btnAdd','btnUpload','btnExportWrap'].forEach(id => {
    const el = document.getElementById(id); if (el) el.style.display = isViewer ? 'none' : '';
  });
  ['btnBulkEdit','btnBulkClearTime','btnBulkResetTime','btnBulkDel'].forEach(id => {
    const el = document.getElementById(id); if (el) el.style.display = isViewer ? 'none' : '';
  });
  ['btnSpEdit','btnSpCopy'].forEach(id => {
    const el = document.getElementById(id); if (el) el.style.display = isViewer ? 'none' : '';
  });
  if (!isAdmin && document.getElementById('page-admin').classList.contains('on')) {
    document.querySelectorAll('.page').forEach(p => p.classList.remove('on'));
    document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('on'));
    document.getElementById('page-dashboard').classList.add('on');
    document.querySelector('.nav-btn').classList.add('on');
  }
}

// ── USER MANAGEMENT ───────────────────────────────────
// go('admin') used to refetch this whole collection on EVERY Admin tab click. Every local
// add/edit/delete already patches USERS in place, so the only thing a refetch can reveal is
// another admin's change on a different device — worth a short freshness window, not a read
// per click. Callers that must see the server state now (none today) can pass force.
const USERS_TTL_MS = 5 * 60 * 1000;
let _usersAt = 0;
async function loadUsers(force = false) {
  if (!force && USERS.length && Date.now() - _usersAt < USERS_TTL_MS) { renderUsers(); return; }
  try {
    const snap = await fdb.collection('users').get();
    USERS = snap.docs.map(d => ({...d.data(), uid:d.id}));
    _usersAt = Date.now();
    renderUsers();
  } catch(e) { console.error('loadUsers:', e); }
}
function renderUsers() {
  const tbody = document.getElementById('umBody'); if (!tbody) return;
  const self = currentUser?.uid;
  const html = !USERS.length
    ? '<tr><td colspan="7" style="text-align:center;color:var(--t3);padding:20px">No users found.</td></tr>'
    : USERS.map((u,i) => `
    <tr>
      <td class="row-num">${i+1}</td>
      <td>${esc(u.email||'—')}</td>
      <td style="font-family:'DM Mono',monospace;color:var(--t3);font-size:12px">••••••••</td>
      <td>${esc(u.alias||'—')}</td>
      <td>${roleBadge(u.role)}</td>
      <td style="font-size:12px;color:var(--t2)">${u.addedDate?new Date(u.addedDate).toLocaleDateString():'—'}</td>
      <td>
        <div class="act-btns">
          <button type="button" class="act-btn" data-tooltip="Edit" aria-label="Edit user" onclick="openEditUser('${esc(u.uid)}')">${ACTION_ICONS.edit}</button>
          ${u.uid===self?'<span style="color:var(--t3);padding:3px 5px;font-size:12px" data-tooltip="Cannot delete own account">—</span>':`<button type="button" class="act-btn del" data-tooltip="Delete" aria-label="Delete user" onclick="deleteUser('${esc(u.uid)}')">${ACTION_ICONS.remove}</button>`}
        </div>
      </td>
    </tr>`).join('');
  // Rebuilding the rows restarts their row-in animation. loadUsers() refetches on every
  // Admin tab click, so an unchanged result would re-animate rows that are already on
  // screen — a visible flash. Only touch the DOM when the markup actually differs.
  if (html === _umSig) return;
  _umSig = html;
  tbody.innerHTML = html;
}
function openAddUser() {
  umEditUid=null;
  document.getElementById('umTitle').textContent='Add User';
  document.getElementById('umEmail').value=''; document.getElementById('umEmail').disabled=false;
  document.getElementById('umPass').value='';
  document.getElementById('umPassFg').style.display=''; document.getElementById('umResetFg').style.display='none';
  document.getElementById('umAlias').value=''; document.getElementById('umAliasFg').style.display='';
  document.getElementById('umRole').value='viewer'; document.getElementById('umRole').disabled=false;
  document.getElementById('umSelfNote').style.display='none';
  document.getElementById('umOv').classList.add('on');
}
function openEditUser(uid) {
  const u = USERS.find(x => x.uid===uid); if (!u) return;
  umEditUid=uid;
  document.getElementById('umTitle').textContent='Edit User';
  document.getElementById('umEmail').value=u.email; document.getElementById('umEmail').disabled=true;
  document.getElementById('umPassFg').style.display='none'; document.getElementById('umResetFg').style.display='';
  document.getElementById('umAlias').value=u.alias||''; document.getElementById('umAliasFg').style.display='';
  const isSelf = currentUser && currentUser.uid===uid;
  document.getElementById('umRole').value=u.role||'viewer'; document.getElementById('umRole').disabled=isSelf;
  document.getElementById('umSelfNote').style.display=isSelf?'':'none';
  document.getElementById('umOv').classList.add('on');
}
function closeUM() { document.getElementById('umOv').classList.remove('on'); document.getElementById('umRole').disabled=false; umEditUid=null; }
async function sendUserResetEmail() {
  const email = document.getElementById('umEmail').value; if (!email) return;
  try { await fauth.sendPasswordResetEmail(email); showToast(`Password reset email sent to ${email}`,'info'); }
  catch(e) { showToast('Error: '+e.message,'error'); }
}
async function saveUser() {
  const email = document.getElementById('umEmail').value.trim();
  const alias = document.getElementById('umAlias').value.trim();
  const role  = document.getElementById('umRole').value;
  if (!umEditUid) {
    const pass = document.getElementById('umPass').value;
    if (!email||!pass) { showToast('Email and password are required.','warning'); return; }
    if (pass.length<6) { showToast('Password must be at least 6 characters.','warning'); return; }
    try {
      const auth2 = getSecondApp().auth();
      const cred  = await auth2.createUserWithEmailAndPassword(email,pass);
      const uid   = cred.user.uid;
      await auth2.signOut();
      const userData = {uid,email,alias,role,addedDate:new Date().toISOString(),addedBy:currentUser?.email||'system'};
      await fdb.collection('users').doc(uid).set(userData);
      USERS.push(userData); renderUsers();
      await addLog('Added',`Added user ${email} (${role})`);
      showToast(`User ${email} created`,'success'); closeUM();
    } catch(e) { showToast('Error creating user: '+e.message,'error'); }
  } else {
    const updates = {alias};
    if (!document.getElementById('umRole').disabled) updates.role=role;
    try {
      await fdb.collection('users').doc(umEditUid).update(updates);
      const idx = USERS.findIndex(u => u.uid===umEditUid);
      if (idx>-1) USERS[idx]={...USERS[idx],...updates};
      renderUsers();
      await addLog('Updated',`Updated user ${email}`);
      showToast(`User ${email} updated`,'success'); closeUM();
    } catch(e) { showToast('Error updating user: '+e.message,'error'); }
  }
}
async function deleteUser(uid) {
  const u = USERS.find(x => x.uid===uid); if (!u) return;
  if (currentUser && currentUser.uid===uid) { showToast('You cannot delete your own account.','warning'); return; }
  document.getElementById('delRecTitle').textContent = 'Remove this user?';
  document.getElementById('delRecInfo').innerHTML = `
    <div><span style="color:var(--t2)">Email:</span> <strong>${esc(u.email)}</strong></div>
    <div><span style="color:var(--t2)">Role:</span> ${esc(u.role)}</div>
    <div style="margin-top:8px;font-size:11.5px;color:var(--t3)">This removes their access. To fully delete from Firebase Auth, use the Firebase Console.</div>`.trim();
  document.getElementById('delRecOv').classList.add('on');
  const btn   = document.getElementById('delRecConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = 'Remove User';
  fresh.onclick = async () => {
    document.getElementById('delRecOv').classList.remove('on');
    try {
      await fdb.collection('users').doc(uid).delete();
      USERS = USERS.filter(x => x.uid!==uid); renderUsers();
      await addLog('Deleted',`Removed user ${u.email}`);
      showToast(`User ${u.email} removed`,'info');
    } catch(e) { showToast('Error: '+e.message,'error'); }
  };
}

// ── SELECTION MANAGEMENT ──────────────────────────────
let clientListUnsubscribe = null;
let clientNameEditor = null;

function canAddClient() {
  return !!currentUser && (currentRole === 'admin' || currentRole === 'semi-admin');
}
function receiveClientList(items) {
  if (items.length === SELECTIONS.clients.length && items.every((item, i) => item === SELECTIONS.clients[i])) return;
  SELECTIONS.clients = items;
  populateDropdowns();
  renderSelections('clients');
}
function startClientListListener() {
  stopClientListListener();
  clientListUnsubscribe = fdb.collection('selections').doc('clients').onSnapshot({includeMetadataChanges:true}, snapshot => {
    if (snapshot.metadata.hasPendingWrites) return;
    receiveClientList(snapshot.exists ? (snapshot.data().items || []) : []);
  }, error => console.error('Client list sync:', error));
}
function stopClientListListener() {
  clientListUnsubscribe?.();
  clientListUnsubscribe = null;
}

async function saveClientOption(rawName, oldName = null) {
  if (!canAddClient() || (oldName !== null && currentRole !== 'admin')) {
    throw new Error('You do not have permission to make this change.');
  }
  const name = rawName.trim().toUpperCase();
  if (!name) throw new Error('Enter a client name.');
  if (name.length > 120) throw new Error('Use 120 characters or fewer.');

  const ref = fdb.collection('selections').doc('clients');
  return fdb.runTransaction(async transaction => {
    const snapshot = await transaction.get(ref);
    const items = snapshot.exists ? (snapshot.data().items || []) : [];
    if (oldName !== null && !items.includes(oldName)) {
      throw new Error('This client was already renamed or removed. Reopen the client list and try again.');
    }
    if (oldName === name) return {name, items, changed:false};
    const existing = items.find(item => item !== oldName && item.trim().toUpperCase() === name);
    if (existing) {
      if (oldName !== null) throw new Error('A client with that name already exists.');
      return {name:existing, items, changed:false};
    }
    const updated = oldName === null ? [...items, name] : items.map(item => item === oldName ? name : item);
    transaction.set(ref, {items:updated}, {merge:true});
    return {name, items:updated, changed:true};
  });
}

function openNewClient(selectId, trigger) {
  if (!canAddClient() || !['mClient','beClient'].includes(selectId)) return;
  openClientNameDialog({selectId, trigger, oldName:null});
}
function openRenameClient(trigger) {
  if (currentRole !== 'admin' || !currentUser) return;
  openClientNameDialog({trigger, oldName:trigger.dataset.val});
}
function openClientNameDialog(editor) {
  const dialog = document.getElementById('clientNameDialog');
  if (dialog.open) return;
  clientNameEditor = editor;
  const renaming = editor.oldName !== null;
  document.getElementById('clientNameTitle').textContent = renaming ? 'Rename Client' : 'New Client';
  document.getElementById('clientNameHint').hidden = !renaming;
  document.getElementById('clientNameInput').value = editor.oldName ?? '';
  document.getElementById('clientNameSave').textContent = renaming ? 'Save Name' : 'Add Client';
  setClientNameBusy(false);
  setClientNameError('');
  dialog.showModal();
  document.getElementById('clientNameInput').select();
}
function setClientNameBusy(busy) {
  ['clientNameSave','clientNameCancel','clientNameInput'].forEach(id => {
    document.getElementById(id).disabled = busy;
  });
  document.getElementById('clientNameDialog').setAttribute('aria-busy', String(busy));
}
function setClientNameError(message) {
  const error = document.getElementById('clientNameError');
  error.hidden = !message;
  error.textContent = message;
  document.getElementById('clientNameInput').setAttribute('aria-invalid', String(!!message));
}
function closeClientNameDialog() {
  if (document.getElementById('clientNameSave').disabled) return;
  document.getElementById('clientNameDialog').close();
  clientNameEditor?.trigger.focus();
  clientNameEditor = null;
}
async function saveClientName() {
  const editor = clientNameEditor;
  const dialog = document.getElementById('clientNameDialog');
  if (!editor || !dialog.open || document.getElementById('clientNameSave').disabled) return;
  const input = document.getElementById('clientNameInput');
  setClientNameError('');
  setClientNameBusy(true);
  let result;
  try {
    result = await saveClientOption(input.value, editor.oldName);
  } catch (error) {
    if (clientNameEditor !== editor || !dialog.open) return;
    setClientNameBusy(false);
    setClientNameError(error.message);
    input.focus();
    return;
  }
  if (clientNameEditor !== editor || !dialog.open) return;
  receiveClientList(result.items);
  if (editor.selectId) {
    const select = document.getElementById(editor.selectId);
    setSelectVal(select, result.name);
    select.dispatchEvent(new Event('change', {bubbles:true}));
  }
  setClientNameBusy(false);
  closeClientNameDialog();
  if (!editor.selectId) {
    const renameButton = [...document.querySelectorAll('#selItems-clients .sel-chip-edit')]
      .find(button => button.dataset.val === result.name);
    renameButton?.focus();
  }
  if (result.changed) {
    showToast(editor.selectId ? `${result.name} added and selected.` : `Renamed to ${result.name}.`, 'success');
    await addLog('Updated', editor.selectId
      ? `Added client "${result.name}"`
      : `Renamed client "${editor.oldName}" to "${result.name}"`);
  } else if (editor.selectId) {
    showToast(`${result.name} already exists and is selected.`, 'info');
  }
}

async function loadSelections() {
  try {
    const types = ['clients','products','providers','routes'];
    const snaps = await Promise.all(types.map(t => fdb.collection('selections').doc(t).get()));
    snaps.forEach((s,i) => { SELECTIONS[types[i]] = s.exists ? (s.data().items||[]) : []; });
    populateDropdowns(); renderSelections();
  } catch(e) { console.error('loadSelections:', e); }
}
function renderSelections(onlyType) {
  const types = onlyType ? [onlyType] : ['clients','products','providers','routes'];
  types.forEach(type => {
    const el = document.getElementById('selItems-'+type); if (!el) return;
    const query = document.getElementById('selSearch-'+type)?.value.trim().toLowerCase() || '';
    const items = SELECTIONS[type];
    const sorted = items.filter(item => item.toLowerCase().includes(query)).sort();
    const count = document.getElementById('selCount-'+type);
    if (count) {
      count.textContent = query ? `${sorted.length} of ${items.length} items` : '';
    }
    el.innerHTML = sorted.length
      ? sorted.map(v => {
        const name = esc(v);
        const edit = type === 'clients' && currentRole === 'admin'
          ? `<button type="button" class="sel-chip-edit" data-val="${name}" data-tooltip="Rename client" aria-label="Rename client ${name}" aria-haspopup="dialog" onclick="openRenameClient(this)">${ACTION_ICONS.edit}</button>` : '';
        return `<span class="sel-chip"><span>${name}</span>${edit}<button type="button" class="sel-chip-del" data-tooltip="Remove" aria-label="Remove ${name}" data-type="${esc(type)}" data-val="${name}" onclick="removeSelItemBtn(this)">✕</button></span>`;
      }).join('')
      : `<span class="sel-empty">${query ? 'No matching items.' : 'No items added.'}</span>`;
  });
}
function filterSelections(type) {
  renderSelections(type);
  document.getElementById('selItems-'+type).scrollTop = 0;
}
function populateDropdowns() {
  [['clients','fClient','All Clients'],['products','fProduct','All Products'],['providers','fProvider','All Providers']].forEach(([type,id,lbl]) => {
    const el = document.getElementById(id); if (!el) return;
    const val = el.value;
    el.innerHTML = `<option value="">${lbl}</option>` + [...SELECTIONS[type]].sort().map(v => `<option>${esc(v)}</option>`).join('');
    el.value = val;
  });
  const modalSelMap = [['clients','mClient','— select client —'],['products','mProduct','— select product —'],['providers','mProvider','— select provider —'],['routes','mRoute','— select —'],['clients','mPrevClient','— select prev client —'],['routes','dRoute','— select —'],['routes','bdRoute','— select —']];
  modalSelMap.forEach(([type,id,lbl]) => {
    const el = document.getElementById(id); if (!el) return;
    const val = el.value;
    el.innerHTML = `<option value="">${lbl}</option>` + [...SELECTIONS[type]].sort().map(v => `<option value="${esc(v)}">${esc(v)}</option>`).join('');
    if (val) setSelectVal(el, val);
  });
  const beSelMap = [['clients','beClient'],['products','beProduct'],['providers','beProvider'],['routes','beRoute'],['clients','bePrevClient']];
  beSelMap.forEach(([type,id]) => {
    const el = document.getElementById(id); if (!el) return;
    const val = el.value;
    el.innerHTML = `<option value="">— keep existing —</option>` + [...SELECTIONS[type]].sort().map(v => `<option value="${esc(v)}">${esc(v)}</option>`).join('');
    el.value = SELECTIONS[type].includes(val) ? val : '';
  });
}
function toggleSel(type) {
  document.getElementById('selBody-'+type).classList.toggle('on');
  document.getElementById('selArrow-'+type).classList.toggle('on');
}
async function addSelItem(type) {
  const inp = document.getElementById('selInput-'+type);
  const raw = inp.value.trim(); if (!raw) return;
  if (type === 'clients') {
    try {
      const result = await saveClientOption(raw);
      receiveClientList(result.items);
      if (!result.changed) { showToast('Client already exists.', 'warning'); return; }
      inp.value = '';
      await addLog('Updated', `Added client "${result.name}"`);
    } catch (error) { showToast(error.message, 'error'); }
    return;
  }
  const val = raw.toUpperCase();
  if (SELECTIONS[type].includes(val)) { showToast('Item already exists.','warning'); return; }
  try {
    await fdb.collection('selections').doc(type).set({items:firebase.firestore.FieldValue.arrayUnion(val)},{merge:true});
    SELECTIONS[type].push(val); inp.value='';
    populateDropdowns(); renderSelections();
    await addLog('Updated', `Added "${val}" to ${type}`);
  } catch(e) { showToast('Error: '+e.message,'error'); }
}
function removeSelItemBtn(btn) { removeSelItem(btn.dataset.type, btn.dataset.val); }
function removeSelItem(type, val) {
  document.getElementById('rmSelMsg').textContent = `"${val}"`;
  const ov  = document.getElementById('rmSelOv');
  ov.classList.add('on');
  const btn    = document.getElementById('rmSelConfirmBtn');
  const newBtn = btn.cloneNode(true); btn.parentNode.replaceChild(newBtn, btn);
  newBtn.onclick = async function() {
    ov.classList.remove('on');
    try {
      await fdb.collection('selections').doc(type).update({items:firebase.firestore.FieldValue.arrayRemove(val)});
      SELECTIONS[type] = SELECTIONS[type].filter(v => v!==val);
      populateDropdowns(); renderSelections();
      await addLog('Updated', `Removed "${val}" from ${type}`);
    } catch(e) { showToast('Error: '+e.message,'error'); }
  };
}
async function handleSelCSV(e, type) {
  const f = e.target.files[0]; if (!f) return;
  const text  = await readCSVText(f);
  const lines = text.split(/\r?\n/).filter(l => l.trim());
  const rawItems = lines.slice(1).map(l => parseCSVLine(l)[0]?.trim()).filter(Boolean);
  const items    = rawItems.map(v => v.toUpperCase());
  const toAdd    = items.filter(v => !SELECTIONS[type].includes(v));
  if (!toAdd.length) { showToast('No new items found.','warning'); e.target.value=''; return; }
  try {
    await fdb.collection('selections').doc(type).set({items:firebase.firestore.FieldValue.arrayUnion(...toAdd)},{merge:true});
    SELECTIONS[type].push(...toAdd);
    populateDropdowns(); renderSelections();
    await addLog('Updated', `CSV upload: added ${toAdd.length} item(s) to ${type}`);
    showToast(`Added ${toAdd.length} item${toAdd.length!==1?'s':''} to ${type}.`,'success');
  } catch(err) { showToast('Error: '+err.message,'error'); }
  e.target.value='';
}
function dlSelSample(type) {
  const labels  = {clients:'Client',products:'Product',providers:'Provider',routes:'Route Requested by'};
  const samples = {clients:'TOKU',products:'DID Local',providers:'Twilio',routes:'Katherine Serrano'};
  dlCSV([[labels[type]],[samples[type]]], `sample_${type}.csv`);
}
async function delAllSelItems(type) {
  const labels = {clients:'Client',products:'Product',providers:'Provider',routes:'Route Requested by'};
  const count  = SELECTIONS[type].length;
  if (!count) { showToast(`No ${labels[type]} items to delete.`, 'warning'); return; }
  document.getElementById('delRecTitle').textContent = `Delete all ${labels[type]} items?`;
  document.getElementById('delRecInfo').innerHTML = `
    <div><span style="color:var(--t2)">Items to delete:</span> <strong>${count}</strong></div>
    <div style="margin-top:4px;font-size:11.5px;color:var(--t3)">All ${count} item${count!==1?'s':''} will be permanently removed from the ${labels[type]} selection list.</div>`.trim();
  document.getElementById('delRecOv').classList.add('on');
  const btn   = document.getElementById('delRecConfirmBtn');
  const fresh = btn.cloneNode(true); btn.replaceWith(fresh);
  fresh.textContent = 'Delete All';
  fresh.onclick = async () => {
    document.getElementById('delRecOv').classList.remove('on');
    try {
      await fdb.collection('selections').doc(type).set({items:[]});
      SELECTIONS[type] = [];
      populateDropdowns(); renderSelections();
      await addLog('Updated', `Deleted all ${count} item${count!==1?'s':''} from ${type}`);
      showToast(`Deleted all ${count} item${count!==1?'s':''} from ${labels[type]}.`, 'success');
    } catch(e) { showToast('Error: '+e.message, 'error'); }
  };
}

// ── EVENT LISTENERS ───────────────────────────────────
document.getElementById('beOv').addEventListener('click', function(e) { if(e.target===this) closeBE(); });
document.getElementById('umOv').addEventListener('click', function(e) { if(e.target===this) closeUM(); });
document.getElementById('logRecordsOv').addEventListener('click', function(e) { if(e.target===this) closeLogRecords(); });
document.addEventListener('click', () => closeExportMenu());
window.addEventListener('resize', () => {
  if (document.getElementById('page-dashboard').classList.contains('on')) drawChart();
});

// ── KEYBOARD SHORTCUTS ────────────────────────────────
document.addEventListener('keydown', e => {
  if (document.getElementById('clientNameDialog').open) return;
  const typing = document.activeElement && (
    ['INPUT','SELECT','TEXTAREA'].includes(document.activeElement.tagName) ||
    document.activeElement.classList.contains('pselect-trigger') ||
    document.activeElement.closest('.pselect-menu')
  );
  if (e.key === 'Escape') {
    if (document.getElementById('moOv').classList.contains('on'))        { closeMo();  return; }
    if (document.getElementById('beOv').classList.contains('on'))        { closeBE();  return; }
    if (document.getElementById('umOv').classList.contains('on'))        { closeUM();  return; }
    if (document.getElementById('logRecordsOv').classList.contains('on')){ closeLogRecords(); return; }
    if (document.getElementById('sp').classList.contains('on'))          { closeSP();  return; }
    if (document.getElementById('exportMenu').classList.contains('on'))  { closeExportMenu(); return; }
  }
  if (typing) return;
  if (e.key === '/' || (e.ctrlKey && e.key === 'k')) {
    if (document.getElementById('page-inventory').classList.contains('on')) {
      e.preventDefault(); document.getElementById('fSearch').focus();
    }
  }
  if ((e.ctrlKey || e.metaKey) && e.key === 'n') {
    if (document.getElementById('page-inventory').classList.contains('on') && currentRole !== 'viewer') {
      e.preventDefault(); openAdd();
    }
  }
});

// ── INIT ──────────────────────────────────────────────
function initAccessibility() {
  document.querySelectorAll('.page').forEach(page => {
    page.setAttribute('aria-hidden', page.classList.contains('on') ? 'false' : 'true');
  });
  document.querySelectorAll('.nav-btn').forEach(button => {
    if (button.classList.contains('on')) button.setAttribute('aria-current', 'page');
    else button.removeAttribute('aria-current');
  });
  document.querySelectorAll('.mo-ov > .mo').forEach(dialog => {
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('tabindex', '-1');
    const title = dialog.querySelector('.mo-title');
    if (!title) return;
    if (title.id) dialog.setAttribute('aria-labelledby', title.id);
    else dialog.setAttribute('aria-label', title.textContent.trim());
  });
}

initEL();
initAccessibility();
initDateMirrors();
initPostedTimeSelects();
initPremiumSelects();
initPremiumDates();
initPremiumTooltips();
loadPinned();
if (EL.pgSize) EL.pgSize.value = '50';
updateInventoryFilterUI();
updateSortHeader();
renderDash(); renderTbl(); renderLogs();
