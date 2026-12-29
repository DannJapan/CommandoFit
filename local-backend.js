(function(){ /* on-device backend */
// Minimal in-memory mock of the Apps Script services Code.gs uses (test only).
(function (g) {
  function Sheet(name) { this.name = name; this.data = []; }
  Sheet.prototype.getLastRow = function () { let n = this.data.length; while (n && !(this.data[n - 1] || []).some(v => v !== '' && v !== null && v !== undefined)) n--; return n; };
  Sheet.prototype.getLastColumn = function () { return this.data.reduce((m, r) => Math.max(m, r.length), 0); };
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.setFrozenRows = function () {};
  Sheet.prototype.deleteRow = function (r) { this.data.splice(r - 1, 1); };
  Sheet.prototype.getRange = function (r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); };
  function coerce(v) {
    if (typeof v === 'string' && v[0] === "'") return v.slice(1);
    if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return new Date(v + 'T00:00:00+09:00');
    return v;
  }
  function Range(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Range.prototype.getValues = function () {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sh.data[this.r - 1 + i] || [];
      const o = [];
      for (let j = 0; j < this.nc; j++) { const v = row[this.c - 1 + j]; o.push(v === undefined ? '' : v); }
      out.push(o);
    }
    return out;
  };
  Range.prototype.setValues = function (vals) {
    if (vals.length !== this.nr || vals[0].length !== this.nc) throw new Error('setValues dims mismatch ' + vals.length + 'x' + vals[0].length + ' vs ' + this.nr + 'x' + this.nc + ' on ' + this.sh.name);
    vals.forEach((row, i) => {
      const R = this.sh.data[this.r - 1 + i] = this.sh.data[this.r - 1 + i] || [];
      row.forEach((v, j) => { R[this.c - 1 + j] = coerce(v); });
    });
    return this;
  };
  Range.prototype.setValue = function (v) { return this.setValues([[v]]); };
  Range.prototype.setFontWeight = function () { return this; };
  Range.prototype.clearContent = function () { for (let i = 0; i < this.nr; i++) { const R = this.sh.data[this.r - 1 + i]; if (R) for (let j = 0; j < this.nc; j++) R[this.c - 1 + j] = ''; } return this; };
  Range.prototype.createTextFinder = function (txt) {
    const vals = this.getValues();
    let exact = false;
    return { matchEntireCell(b) { exact = b; return this; },
      findNext() { for (const r of vals) for (const v of r) if (exact ? String(v) === txt : String(v).includes(txt)) return {}; return null; } };
  };
  const sheets = [new Sheet('Sheet1')];
  const ss = {
    getSheetByName: n => sheets.find(s => s.name === n) || null,
    insertSheet: n => { const s = new Sheet(n); sheets.push(s); return s; },
    getSheets: () => sheets.slice(),
    getId: () => 'SSID', getName: () => 'BARKER Training Log',
    deleteSheet: s => sheets.splice(sheets.indexOf(s), 1)
  };
  g.__sheets = sheets;
  g.SpreadsheetApp = { getActive: () => ss };
  g.Utilities = {
    formatDate(d, tz, f) {
      const x = new Date(d.getTime() + 9 * 3600e3); const p = n => String(n).padStart(2, '0');
      const s = x.getUTCFullYear() + '-' + p(x.getUTCMonth() + 1) + '-' + p(x.getUTCDate());
      return f.indexOf('HH') >= 0 ? s + ' ' + p(x.getUTCHours()) + ':' + p(x.getUTCMinutes()) : s;
    },
    base64Decode: b => b, newBlob: (b, m, n) => ({ b, m, n })
  };
  g.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  const props = {};
  g.PropertiesService = { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) };
  let files = 0;
  const folder = { getId: () => 'F1', createFile: b => ({ getUrl: () => 'https://drive/' + (++files) + '/' + b.n }) };
  g.__copies = [];
  g.DriveApp = { getFileById: () => ({ makeCopy: n => { g.__copies.push(n); } }), getFolderById: () => folder, getFoldersByName: () => ({ hasNext: () => false }), createFolder: () => folder };
  g.HtmlService = {};
  g.__mail = []; g.__push = []; g.__triggers = [];
  g.MailApp = { sendEmail: (to, t, b) => g.__mail.push({ to, t, b }) };
  g.UrlFetchApp = { fetch: (u, o) => { g.__push.push({ u, t: o.headers.Title, b: o.payload }); return {}; } };
  g.Session = { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) };
  g.Logger = { log() {} };
  g.ScriptApp = { getProjectTriggers: () => g.__triggers, deleteTrigger: t => { g.__triggers = g.__triggers.filter(x => x !== t); },
    newTrigger: fn => ({ timeBased: () => ({ everyHours: () => ({ create: () => { const t = { getHandlerFunction: () => fn }; g.__triggers.push(t); return t; } }) }) }) };
})(window);

window.ContentService = { MimeType: { JSON: 'json' }, createTextOutput: t => ({ t, setMimeType(){ return this; }, getContent(){ return this.t; } }) };
window.Logger = { log() {} };
window.Utilities.getUuid = () => 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
/**
 * COMMANDO FIT — Training Log (backend)
 * Paste into Extensions > Apps Script of the BARKER Training Log sheet.
 * The app itself is hosted on GitHub Pages and talks to this script with a passphrase.
 * 1) Run setup() once. 2) Run showKey() and copy the passphrase from the log.
 * 3) Deploy > Web app > Execute as: Me, Who has access: Anyone.
 */

const TZ = 'Asia/Tokyo';
const SCREENSHOT_FOLDER = 'BARKER Screenshots';

const TABS = {
  Sessions:   ['session_id','date','start_time','type','template','phase','duration_min','bodyweight_kg','rpe','notes','logged_at'],
  Sets:       ['session_id','date','phase','template','exercise','set_no','round','measure','reps','split','weight_kg','load_note','time_s','distance_m','cadence','target_reps','target_weight','status','niggle','note'],
  Runs:       ['run_id','date','phase','run_type','surface','distance_km','workout_time','workout_s','elapsed_time','pace','pace_s_km','avg_hr','z1_s','z2_s','z3_s','z4_s','z5_s','z2_pct','z2_range','cadence_spm','power_w','elev_m','effort','hr_drop_1min','hr_drop_2min','screenshots','status','notes','logged_at','mission','reps'],
  Splits:     ['run_id','date','split_no','distance_km','time','time_s','pace','avg_hr'],
  Swims:      ['swim_id','date','phase','swim_type','distance_m','time','time_s','pace_100m','pool_m','avg_hr','screenshots','status','notes','logged_at'],
  Daily:      ['date','phase','commute_walk','stretch_sessions','deadbugs','work_pushups','bodyweight_kg','notes','logged_at','deadbug_reps'],
  Water:      ['date','ml','target_ml','anchors','logged_at'],
  Benchmarks: ['date','phase','test','result','unit','notes','logged_at'],
  Events:     ['date','name','type','status','duration_h','distance_km','kit_kg','result','notes','logged_at','countdown'],
  Phases:     ['start','end','phase','notes'],
  Targets:    ['exercise','sets','reps','weight_kg','note','updated'],
  Exercises:  ['exercise','measure','load_note','cadence','category'],
  Templates:  ['template','kind','rounds','rest_s','order','exercise','sets','reps','weight_kg','time_s','distance_m','cadence','note'],
  Schedule:   ['day','plan','note'],
  Overrides:  ['date','plan','note'],
  Ranks:      ['order','rank','min_xp','maint_xp_28d','bleep','press_ups','sit_ups','pull_ups','note'],
  PlanLog:    ['date','plan','logged_at'],
  InBody:     ['date','weight_kg','smm_kg','bfm_kg','pbf_pct','bmi','visceral_level','inbody_score','bmr_kcal','tbw_l','protein_kg','minerals_kg','ffm_kg',
               'ecw_ratio','whr','target_weight_kg','weight_control_kg','fat_control_kg','muscle_control_kg','segmental_lean','segmental_fat','photos','status','notes','logged_at']
};
const INBODY_NUM = ['weight_kg','smm_kg','bfm_kg','pbf_pct','bmi','visceral_level','inbody_score','bmr_kcal','tbw_l','protein_kg','minerals_kg','ffm_kg',
                    'ecw_ratio','whr','target_weight_kg','weight_control_kg','fat_control_kg','muscle_control_kg'];

// Plan items are joined with " + ". An item is a template name, "Run: …", "Swim: …", "Rest" or "Event: …".
let SEED_SCHEDULE = [
  ['Mon','Push/Pull',''], ['Tue','Legs & Core',''], ['Wed','Run: Zone 2 treadmill + Swim: Recovery',''],
  ['Thu','Push/Pull',''], ['Fri','Run: Zone 2',''], ['Sat','Pre-race circuit',''], ['Sun','Rest','']
];
let SEED_OVERRIDES = [['2026-11-14','Event: Spartan race','Race day']];
// Sergeant = Royal Marines Candidate Preparation Course pass (bleep 10.8, 30 press-ups, 40 sit-ups, 4 pull-ups).
let SEED_RANKS = [
  [0,'Recruit',0,0,'','','','','Starting rank'],
  [1,'Marine',500,600,"'7.0",15,20,2,''],
  [2,'Lance Corporal',1500,900,"'8.5",20,28,3,''],
  [3,'Corporal',3000,1100,"'9.7",25,34,4,''],
  [4,'Sergeant',5000,1300,"'10.8",30,40,4,'Candidate Preparation Course pass standard']
];
const TEST_KEYS = { 'Bleep test': 'bleep', 'Press-ups (RMC cadence)': 'press_ups', 'Sit-ups (RMC cadence)': 'sit_ups', 'Pull-ups (RMC cadence)': 'pull_ups' };
const RETEST_DAYS = 42, GRACE_DAYS = 7;
const EASY_PHASES = ['Taper', 'Race', 'Recovery', 'Deload', 'Stand down', 'Medical'];
// Days in these phases don't count for or against anything: the streak holds and the rank clock stops.
const PAUSE_PHASES = ['Stand down', 'Medical'];
// Running standard for the upper ranks: runs of 20+ minutes in the last 28 days that count (yomps don't).
// Paused days (stand-downs, medical chits, the FOB) are skipped, so the 28 days reach further back instead.
const RUN_REQ = { 'Corporal': 6, 'Sergeant': 8 };
const RUN_MIN_S = 1200;
// XP rules
const XP = { gym: 50, circuit: 60, run: 40, run_per_km: 5, run_cap: 100, swim: 30, daily: 10, daily_full_stretch: 5,
             bench: 25, pb: 50, airsoft: 75, race: 150, event: 40, target_hit: 5, plan_complete: 15, inbody: 20, water: 10 };

// measure: reps_weight | reps | time | distance | distance_load
let SEED_EXERCISES = [
  ['Lat pulldown','reps_weight','stack','RMC pull-up','Pull'],
  ['Bench press','reps_weight','bar total','','Push'],
  ['Iso-lateral row (plate)','reps_weight','plates, both sides','','Pull'],
  ['DB shoulder press','reps_weight','per DB','','Push'],
  ['Cable Pallof press','reps_weight','stack, reps per side','','Core'],
  ['Pull-ups','reps','bodyweight','RMC pull-up','Pull'],
  ['Push-ups','reps','bodyweight','RMC press-up','Push'],
  ['Seated leg press','reps_weight','machine','','Legs'],
  ['Seated leg extension','reps_weight','stack','','Legs'],
  ['Seated leg curl','reps_weight','stack','','Legs'],
  ['Deadbugs','reps','bodyweight','','Core'],
  ['SkiErg','time','','','Conditioning'],
  ['Sled push','distance_load','sled total','','Conditioning'],
  ['Row (erg)','distance','','','Conditioning'],
  ["Farmer's carry",'distance_load','per hand','','Conditioning']
];

// template, kind, rounds, rest_s, order, exercise, sets, reps, weight, time_s, distance_m, cadence, note
let SEED_TEMPLATES = [
  ['Push/Pull','gym',1,90,1,'Lat pulldown',4,10,77.5,'','','RMC pull-up',''],
  ['Push/Pull','gym',1,90,2,'Bench press',4,10,80,'','','',''],
  ['Push/Pull','gym',1,90,3,'Iso-lateral row (plate)',3,10,150,'','','',''],
  ['Push/Pull','gym',1,90,4,'DB shoulder press',3,10,22,'','','',''],
  ['Push/Pull','gym',1,90,5,'Cable Pallof press',3,12,21.25,'','','','12 per side'],
  ['Push/Pull','gym',1,90,6,'Pull-ups',1,10,'','','','RMC pull-up','~10 total, split as needed'],
  ['Legs & Core','gym',1,90,1,'Seated leg press',4,10,160,'','','','Test load'],
  ['Legs & Core','gym',1,90,2,'Seated leg extension',3,10,58,'','','','Test load 58–59'],
  ['Legs & Core','gym',1,90,3,'Seated leg curl',3,10,72.5,'','','','Test load'],
  ['Legs & Core','gym',1,90,4,'Cable Pallof press',3,12,21.75,'','','','12 per side'],
  ['Pre-race circuit','circuit',3,120,1,'SkiErg',1,'','',45,'','','Hard but steady'],
  ['Pre-race circuit','circuit',3,120,2,'Push-ups',1,15,'','','','RMC press-up',''],
  ['Pre-race circuit','circuit',3,120,3,'Sled push',1,'','','',30,'','2 × 15 m, load you can keep moving'],
  ['Pre-race circuit','circuit',3,120,4,'Pull-ups',1,5,'','','','RMC pull-up',''],
  ['Pre-race circuit','circuit',3,120,5,'Row (erg)',1,'','','',250,'',''],
  ['Pre-race circuit','circuit',3,120,6,"Farmer's carry",1,'','','',40,'','2 × 20 m, heavy']
];

let SEED_PHASES = [
  ['2026-11-09','2026-11-13','Taper','Spartan race taper'],
  ['2026-11-14','2026-11-14','Race','Spartan race']
];

let SEED_EVENTS = [
  ['2026-11-14','Spartan race','Race','upcoming','','','','','2nd Spartan, non-competitive with friends',''],
  ['2027-02-21','Shadow Strike 4','Airsoft','upcoming','','','','','Next fitness target','']
];

/* ---------- Web app (JSON API) ---------- */

const API_VER = 61;   // the app checks this and asks for a new paste when it is behind

const API = {
  getBootstrap: function (p) { return getBootstrap(p); },
  saveSession: function (p) { return saveSession(p); },
  saveRun: function (p) { return saveRun(p); },
  saveSwim: function (p) { return saveSwim(p); },
  saveDaily: function (p) { return saveDaily(p); },
  saveWater: function (p) { return saveWater(p); },
  saveBenchmark: function (p) { return saveBenchmark(p); },
  saveEvent: function (p) { return saveEvent(p); },
  saveSchedule: function (p) { return saveSchedule(p); },
  saveInBody: function (p) { return saveInBody(p); },
  saveTargets: function (p) { return saveTargets(p); },
  saveTemplate: function (p) { return saveTemplate(p); },
  saveExercise: function (p) { return saveExercise(p); },
  savePhases: function (p) { return savePhases(p); },
  updateEntry: function (p) { return updateEntry(p); },
  deleteEntry: function (p) { return deleteEntry(p); },
  replaceSets: function (p) { return replaceSets(p); },
  healthRun: function (p) { return healthRun(p); },
  backup: function () { return backup(); },
  saveNudges: function (p) { return saveNudges(p); },
  testNudge: function () { return testNudge(); }
};

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// A plain visit to the URL reveals nothing.
function doGet() { return json_({ ok: true, app: 'COMMANDO FIT', note: 'API only' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || req.key !== key) return json_({ ok: false, error: 'Wrong passphrase' });
    const fn = API[req.fn];
    if (!fn) return json_({ ok: false, error: 'Unknown action' });
    ensureSchema_();
    return json_({ ok: true, result: fn(req.payload || null) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// Run this once to see (or create) the passphrase the app needs.
function showKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('API_KEY', key);
  }
  Logger.log('BARKER passphrase: ' + key);
  return key;
}

// Run this if the passphrase ever leaks: makes a new one (re-enter it in the app).
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
  return showKey();
}

/* ---------- Setup ---------- */

function setup() {
  const ss = SpreadsheetApp.getActive();
  if (ss.setSpreadsheetTimeZone) ss.setSpreadsheetTimeZone(TZ);
  Object.keys(TABS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = TABS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      // add any missing headers on the right (safe upgrades)
      const existing = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      headers.forEach(function (h) {
        if (existing.indexOf(h) === -1) {
          sh.getRange(1, sh.getLastColumn() + 1).setValue(h).setFontWeight('bold');
        }
      });
    }
  });
  seedIfEmpty_('Exercises', SEED_EXERCISES);
  seedIfEmpty_('Templates', SEED_TEMPLATES);
  seedIfEmpty_('Phases', SEED_PHASES);
  seedIfEmpty_('Events', SEED_EVENTS);
  seedIfEmpty_('Schedule', SEED_SCHEDULE);
  seedIfEmpty_('Overrides', SEED_OVERRIDES);
  seedIfEmpty_('Ranks', SEED_RANKS);
  // seed targets from gym templates
  const tgt = ss.getSheetByName('Targets');
  if (tgt.getLastRow() <= 1) {
    const seen = {};
    const rows = [];
    SEED_TEMPLATES.forEach(function (t) {
      if (t[1] !== 'gym' || seen[t[5]] || t[8] === '') return;
      seen[t[5]] = true;
      rows.push([t[5], t[6], t[7], t[8], t[12], today_()]);
    });
    if (rows.length) tgt.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
  // remove default empty Sheet1
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('シート1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  addLunchDrill_();
  lunchCadence_();
  lunchOrder_();
  decPlan_();
  dedupe_();
  getFolder_();
  showKey();
  return 'Setup complete';
}

// One-off: the weekday Lunch Drill (guided stretches + glute/core bodyweight work) and its exercises
const LUNCH_EXERCISES = [
  ['Guided stretches','time','','','Mobility'],
  ['Cat-cow','time','warm-up','','Mobility'],
  ['Single-leg glute bridge','reps','reps per side','','Core'],
  ['Side plank','time','per side','','Core'],
  ['Bird dog','reps','reps per side','','Core']
];
const LUNCH_TEMPLATE = [
  ['Lunch Drill','drill',1,45,0,'Cat-cow',1,'','',30,'','','Warm-up: slow, with your breathing'],
  ['Lunch Drill','drill',1,45,2,'Push-ups',3,15,'','','','RMC press-up',''],
  ['Lunch Drill','drill',1,45,3,'Deadbugs',2,20,'','','','Deadbugs','Alternating: 10 per side'],
  ['Lunch Drill','drill',1,45,4,'Single-leg glute bridge',2,10,'','','','Single-leg glute bridge','10 per side, 2 s squeeze at the top'],
  ['Lunch Drill','drill',1,45,5,'Side plank',2,'','',30,'','','30 s per side'],
  ['Lunch Drill','drill',1,45,6,'Bird dog',2,8,'','','','Bird dog','8 per side, hips level'],
  ['Lunch Drill','drill',1,45,99,'Guided stretches',1,'','',420,'','','Cool-down: press play for the guided routine']
];
// One-off: cadences for the Lunch Drill's deadbugs, glute bridges and bird dogs
function lunchCadence_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIG_LUNCH_CAD') === '1') return;
  const sh = sheet_('Templates'), last = sh.getLastRow(), cols = sh.getLastColumn();
  if (last > 1) {
    const head = sh.getRange(1, 1, 1, cols).getValues()[0], c = function (h) { return head.indexOf(h); };
    const vals = sh.getRange(2, 1, last - 1, cols).getValues(); let changed = false;
    vals.forEach(function (r) {
      if (r[c('template')] !== 'Lunch Drill') return;
      const ex = r[c('exercise')];
      if (ex === 'Deadbugs' && !r[c('cadence')]) { r[c('cadence')] = 'Deadbugs'; if (Number(r[c('reps')]) === 10) { r[c('reps')] = 20; r[c('note')] = 'Alternating: 10 per side'; } changed = true; }
      if (ex === 'Single-leg glute bridge' && !r[c('cadence')]) { r[c('cadence')] = 'Single-leg glute bridge'; changed = true; }
      if (ex === 'Bird dog' && !r[c('cadence')]) { r[c('cadence')] = 'Bird dog'; changed = true; }
    });
    if (changed) sh.getRange(2, 1, last - 1, cols).setValues(vals);
  }
  props.setProperty('MIG_LUNCH_CAD', '1');
}
// One-off: Lunch Drill becomes cat-cow warm-up → strength → guided stretches as the cool-down
function lunchOrder_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIG_LUNCH_ORDER') === '1') return;
  if (!readObjects_('Exercises').some(function (e) { return e.exercise === 'Cat-cow'; })) { const ex = sheet_('Exercises'); ex.getRange(ex.getLastRow() + 1, 1, 1, 5).setValues([['Cat-cow','time','warm-up','','Mobility']]); }
  const sh = sheet_('Templates'), last = sh.getLastRow(), cols = sh.getLastColumn();
  if (last > 1) {
    const head = sh.getRange(1, 1, 1, cols).getValues()[0], c = function (h) { return head.indexOf(h); };
    const vals = sh.getRange(2, 1, last - 1, cols).getValues(); let drill = false, cat = false;
    vals.forEach(function (r) { if (r[c('template')] !== 'Lunch Drill') return; drill = true;
      if (r[c('exercise')] === 'Guided stretches') { r[c('order')] = 99; r[c('note')] = 'Cool-down: press play for the guided routine'; r[c('time_s')] = 420; }
      if (r[c('exercise')] === 'Cat-cow') cat = true; });
    sh.getRange(2, 1, last - 1, cols).setValues(vals);
    if (drill && !cat) { const row = TABS.Templates.map(function (h) { return { template: 'Lunch Drill', kind: 'drill', rounds: 1, rest_s: 45, order: 0, exercise: 'Cat-cow', sets: 1, time_s: 30, note: 'Warm-up: slow, with your breathing' }[h]; }).map(function (v) { return v === undefined ? '' : v; });
      sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]); }
  }
  props.setProperty('MIG_LUNCH_ORDER', '1');
}
function addLunchDrill_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIG_LUNCH') === '1') return;
  const ex = readObjects_('Exercises').map(function (e) { return e.exercise; });
  const addEx = LUNCH_EXERCISES.filter(function (r) { return ex.indexOf(r[0]) === -1; });
  if (addEx.length) { const sh = sheet_('Exercises'); sh.getRange(sh.getLastRow() + 1, 1, addEx.length, addEx[0].length).setValues(addEx); }
  if (!readObjects_('Templates').some(function (t) { return t.template === 'Lunch Drill'; })) {
    const sh = sheet_('Templates'), H = TABS.Templates, rows = LUNCH_TEMPLATE.map(function (r) { const o = []; H.forEach(function (h, i) { o.push(r[i] === undefined ? '' : r[i]); }); return o; });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, H.length).setValues(rows);
  }
  const sch = readObjects_('Schedule');
  if (sch.length && !sch.some(function (r) { return /lunch drill/i.test(r.plan || ''); })) {
    writeRows_('Schedule', sch.map(function (r) {
      const wk = ['Mon','Tue','Wed','Thu','Fri'].indexOf(r.day) >= 0 && !/^rest/i.test(r.plan || '');
      return [r.day, wk ? (r.plan ? r.plan + ' + Lunch Drill' : 'Lunch Drill') : r.plan, r.note || ''];
    }));
  }
  props.setProperty('MIG_LUNCH', '1');
}

// One-off (Dann's sheet only): glute work for legs day, a Monday single-leg RDL add-on, the December week,
// and the Bulgarian split squats from 3 Dec that were noted rather than logged.
function decPlan_() {
  if (typeof window !== 'undefined') return;                         // never in the on-device (friends) build
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIG_DEC_PLAN') === '1') return;
  const T = readObjects_('Templates');
  if (!T.some(function (t) { return t.template === 'Legs & Core'; })) { props.setProperty('MIG_DEC_PLAN', '1'); return; }
  const exNames = readObjects_('Exercises').map(function (e) { return e.exercise; });
  const addEx = [['Bulgarian split squat','reps_weight','per DB, reps per side','','Legs'], ['Single-leg RDL','reps_weight','one DB, reps per side','','Legs']]
    .filter(function (r) { return exNames.indexOf(r[0]) === -1; });
  if (addEx.length) { const ex = sheet_('Exercises'); ex.getRange(ex.getLastRow() + 1, 1, addEx.length, 5).setValues(addEx); }
  const rows = [];
  if (!T.some(function (t) { return t.template === 'Legs & Core' && t.exercise === 'Bulgarian split squat'; }))
    rows.push({ template: 'Legs & Core', kind: 'gym', rounds: 1, rest_s: 90, order: 0, exercise: 'Bulgarian split squat', sets: 3, reps: 8, weight_kg: 12, note: '8 per leg, left first. Weight is per hand' });
  if (!T.some(function (t) { return t.template === 'RDL add-on'; }))
    rows.push({ template: 'RDL add-on', kind: 'gym', rounds: 1, rest_s: 60, order: 1, exercise: 'Single-leg RDL', sets: 3, reps: 8, weight_kg: 14, note: 'One DB in the opposite hand. 8 per leg, left first' });
  appendObjects_('Templates', rows);
  upsertTargets_([{ exercise: 'Bulgarian split squat', sets: 3, reps: 8, weight_kg: 12, note: '8 per leg, left first' },
                  { exercise: 'Single-leg RDL', sets: 3, reps: 8, weight_kg: 14, note: '8 per leg, left first' }]);
  // the December week, only if the schedule still has the old Monday push/pull
  const sch = readObjects_('Schedule'), mon = sch.filter(function (r) { return r.day === 'Mon'; })[0];
  if (mon && /^push\/pull/i.test(String(mon.plan || ''))) writeRows_('Schedule', [
    ['Mon', 'Run: Easy (lunch) + RDL add-on', 'Easy run at lunch; RDL after work'], ['Tue', 'Push/Pull + Lunch Drill', ''], ['Wed', 'Run: Intervals + Lunch Drill', ''],
    ['Thu', 'Legs & Core + Lunch Drill', ''], ['Fri', 'Rest', 'Gym closed'], ['Sat', 'Run: Long', 'Swap with Sunday if there is airsoft'], ['Sun', 'Pre-race circuit', 'Optional']]);
  // 3 Dec: split squats were added to the session note, not the sets
  const ses = readObjects_('Sessions').filter(function (r) { return fmtDate_(r.date) === '2026-12-03' && r.template === 'Legs & Core'; })[0];
  if (ses && !readObjects_('Sets').some(function (r) { return r.session_id === ses.session_id && r.exercise === 'Bulgarian split squat'; })) {
    const sets = [1, 2, 3].map(function (n) { return { session_id: ses.session_id, date: '2026-12-03', phase: ses.phase, template: 'Legs & Core', exercise: 'Bulgarian split squat',
      set_no: n, measure: 'reps_weight', reps: 8, weight_kg: 12, load_note: 'per DB, reps per side', target_reps: 8, target_weight: 12, status: 'done',
      note: n === 1 ? 'First time. Added from the session note' : '' }; });
    appendObjects_('Sets', sets);
  }
  props.setProperty('MIG_DEC_PLAN', '1');
}

// New tabs appear automatically after an update: no need to re-run setup by hand.
const SCHEMA_VER = '23';   // bump when a tab gains a column, so the column is added on the next request
function ensureSchema_() {
  const ss = SpreadsheetApp.getActive();
  const missing = Object.keys(TABS).some(function (n) { return !ss.getSheetByName(n); });
  const props = PropertiesService.getScriptProperties();
  if (missing || props.getProperty('SCHEMA_VER') !== SCHEMA_VER) withLock_(function () {
    if (!missing && props.getProperty('SCHEMA_VER') === SCHEMA_VER) return;      // another request got here first
    setup(); props.setProperty('SCHEMA_VER', SCHEMA_VER);
  });
}

function seedIfEmpty_(name, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (sh.getLastRow() <= 1 && rows.length) {
    sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
}

/* ---------- Helpers ---------- */

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

function readObjects_(name) {
  const sh = sheet_(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const headers = values.shift();
  return values.map(function (r) {
    const o = {};
    headers.forEach(function (h, i) { o[h] = r[i] instanceof Date ? fmtDate_(r[i]) : r[i]; });
    return o;
  });
}

function appendObjects_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const rows = objs.map(function (o) {
    return headers.map(function (h) { return o[h] === undefined || o[h] === null ? '' : o[h]; });
  });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

// Text that looks like a time (e.g. 30:01) would be auto-converted by Sheets; force text.
function txt_(v) { return v === undefined || v === null || v === '' ? '' : "'" + String(v); }

function idExists_(name, id) {
  const sh = sheet_(name);
  if (!id || sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
}

function phaseFor_(date, phases) {
  phases = phases || readObjects_('Phases');
  for (let i = phases.length - 1; i >= 0; i--) {
    const p = phases[i];
    if (date >= fmtDate_(p.start) && date <= fmtDate_(p.end)) return p.phase;
  }
  return 'Build';
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const it = DriveApp.getFoldersByName(SCREENSHOT_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(SCREENSHOT_FOLDER);
  props.setProperty('folderId', folder.getId());
  return folder;
}

function saveShots_(shots, prefix) {
  if (!shots || !shots.length) return '';
  const folder = getFolder_();
  return shots.map(function (s, i) {
    const bytes = Utilities.base64Decode(s.data);
    const blob = Utilities.newBlob(bytes, s.mime || 'image/jpeg', prefix + '_' + (i + 1) + '.jpg');
    return folder.createFile(blob).getUrl();
  }).join('\n');
}

/* ---------- API: read ---------- */

// What the app says about the running campaign: { start, hold (last day of the final objective), paused: [[from, to]] }.
// Kept in the script's own storage so the reminders, which run without the app, see the same picture.
function opsInfo_(p) {
  const props = PropertiesService.getScriptProperties(), was = props.getProperty('OPS') || '';
  if (p && p.ops !== undefined) { const now = p.ops ? JSON.stringify(p.ops) : ''; if (now !== was) props.setProperty('OPS', now); return p.ops || null; }
  try { return was ? JSON.parse(was) : null; } catch (e) { return null; }
}

function getBootstrap(p) {
  const ops = opsInfo_(p);
  const exercises = readObjects_('Exercises');
  const templatesRaw = readObjects_('Templates');
  const targetsRaw = readObjects_('Targets');
  const phases = readObjects_('Phases');
  const events = readObjects_('Events');
  const sets = readObjects_('Sets');
  const today = today_();

  const templates = {};
  templatesRaw.forEach(function (t) {
    if (!t.template) return;
    if (!templates[t.template]) {
      templates[t.template] = { name: t.template, kind: t.kind || 'gym', rounds: Number(t.rounds) || 1, rest_s: Number(t.rest_s) || 90, items: [] };
    }
    templates[t.template].items.push(t);
  });
  Object.keys(templates).forEach(function (k) {
    templates[k].items.sort(function (a, b) { return Number(a.order) - Number(b.order); });
  });

  const targets = {};
  targetsRaw.forEach(function (t) { if (t.exercise) targets[t.exercise] = t; });

  // last performance per exercise: rows are append-only, so the last session_id seen wins
  const last = {};
  sets.forEach(function (s) {
    if (!s.exercise) return;
    let L = last[s.exercise];
    if (!L || L.session_id !== s.session_id) {
      L = last[s.exercise] = { session_id: s.session_id, date: fmtDate_(s.date), sets: [] };
    }
    L.sets.push({ reps: s.reps, split: s.split, weight: s.weight_kg, time_s: s.time_s, distance_m: s.distance_m, status: s.status, niggle: s.niggle });
  });

  const daily = readObjects_('Daily').filter(function (d) { return fmtDate_(d.date) === today; })[0] || null;

  const upcoming = events
    .filter(function (e) { return fmtDate_(e.date) >= today && e.status !== 'done'; })
    .sort(function (a, b) { return fmtDate_(a.date) < fmtDate_(b.date) ? -1 : 1; });

  const runs = readObjects_('Runs'), swims = readObjects_('Swims'), sessions = readObjects_('Sessions');
  const dailyAll = readObjects_('Daily'), benches = readObjects_('Benchmarks'), inbody = readObjects_('InBody'), water = readObjects_('Water');
  const pending = runs.filter(function (r) { return r.distance_km === '' && r.screenshots; }).length +
                  swims.filter(function (r) { return r.distance_m === '' && r.screenshots; }).length;
  const schedule = readObjects_('Schedule'), overrides = readObjects_('Overrides');
  const ranks = readObjects_('Ranks').sort(function (a, b) { return Number(a.order) - Number(b.order); });
  const progress = computeProgress_({ sessions: sessions, sets: sets, runs: runs, swims: swims, daily: dailyAll, benches: benches,
    events: events, phases: phases, ranks: ranks, schedule: schedule, overrides: overrides, templates: templates, today: today,
    planlog: readObjects_('PlanLog'), inbody: inbody, water: water, ops: ops });
  if (progress.new_plan_log) {
    withLock_(function () { appendObjects_('PlanLog', [{ date: progress.new_plan_log.date, plan: progress.new_plan_log.plan, logged_at: now_() }]); });
  }

  const recent = sessions.slice(-6).reverse().map(function (s) {
    return { date: fmtDate_(s.date), type: s.type, template: s.template, phase: s.phase };
  });

  return {
    api: API_VER,
    today: today,
    phase: phaseFor_(today, phases),
    phases: phases,
    exercises: exercises,
    templates: templates,
    targets: targets,
    last: last,
    daily: daily,
    upcoming: upcoming,
    pending: pending,
    recent: recent,
    schedule: schedule.map(function (r) { return { day: r.day, plan: r.plan, note: r.note }; }),
    overrides: overrides.map(function (r) { return { date: fmtDate_(r.date), plan: r.plan, note: r.note }; })
                        .filter(function (r) { return r.date >= today; }),
    ranks: ranks.map(function (r) { return { order: Number(r.order), rank: r.rank, min_xp: Number(r.min_xp) || 0, maint_xp_28d: Number(r.maint_xp_28d) || 0,
      bleep: String(r.bleep || ''), press_ups: r.press_ups, sit_ups: r.sit_ups, pull_ups: r.pull_ups, note: r.note }; }),
    progress: progress,
    inbody: inbody.map(function (r) { const o = { date: fmtDate_(r.date), status: r.status, photos: r.photos ? String(r.photos).split('\n').length : 0, notes: r.notes };
      INBODY_NUM.forEach(function (k) { o[k] = r[k] === '' ? null : Number(r[k]); });
      o.segmental_lean = r.segmental_lean || ''; o.segmental_fat = r.segmental_fat || ''; return o; })
      .sort(function (a, b) { return a.date < b.date ? -1 : 1; }),
    xpRules: XP,
    nudges: nudgeCfg_(),
    overrides_all: overrides.map(function (r) { return { date: fmtDate_(r.date), plan: r.plan }; }),
    history: buildHistory_({ sessions: sessions, sets: sets, runs: runs, swims: swims, daily: dailyAll, benches: benches, events: events, today: today, water: water })
  };
}

function buildHistory_(d) {
  const from = addDays_(d.today, -400);
  const keep = function (r) { return fmtDate_(r.date) >= from; };
  const n = function (v) { return v === '' || v === null || v === undefined ? null : Number(v); };
  const lifts = [], idx = {};
  d.sets.filter(keep).forEach(function (r) {
    if (!r.exercise) return;
    const k = r.session_id + '|' + r.exercise;
    let L = idx[k];
    if (!L) { L = idx[k] = { sid: r.session_id, date: fmtDate_(r.date), phase: r.phase, template: r.template, ex: r.exercise, measure: r.measure,
      load_note: r.load_note, cadence: r.cadence, tr: n(r.target_reps), tw: n(r.target_weight), niggle: r.niggle || '', note: r.note || '', sets: [] }; lifts.push(L); }
    L.sets.push({ reps: n(r.reps), split: String(r.split || ''), w: n(r.weight_kg), t: n(r.time_s), d: n(r.distance_m), status: r.status, round: r.round });
  });
  return {
    sessions: d.sessions.filter(keep).map(function (r) { return { id: r.session_id, date: fmtDate_(r.date), template: r.template, type: r.type, phase: r.phase,
      rpe: n(r.rpe), dur: n(r.duration_min), bw: n(r.bodyweight_kg), notes: r.notes || '', start: String(r.start_time || '') }; }),
    lifts: lifts,
    runs: d.runs.filter(keep).map(function (r) { return { id: r.run_id, date: fmtDate_(r.date), phase: r.phase, type: r.run_type, surface: r.surface, km: n(r.distance_km),
      s: n(r.workout_s), pace: n(r.pace_s_km), hr: n(r.avg_hr), z2: n(r.z2_s), z2p: n(r.z2_pct), drop1: n(r.hr_drop_1min), notes: r.notes || '', shots: r.screenshots ? 1 : 0,
      effort: n(r.effort), z2r: String(r.z2_range || ''), mission: String(r.mission || ''), reps: String(r.reps || '') }; }),
    swims: d.swims.filter(keep).map(function (r) { return { id: r.swim_id, date: fmtDate_(r.date), type: r.swim_type, m: n(r.distance_m), s: n(r.time_s), notes: r.notes || '' }; }),
    benches: d.benches.filter(keep).map(function (r) { return { date: fmtDate_(r.date), test: r.test, result: String(r.result), logged_at: String(r.logged_at || ''), notes: r.notes || '' }; }),
    events: d.events.map(function (r) { return { date: fmtDate_(r.date), name: r.name, type: r.type, status: r.status, result: String(r.result || ''), notes: r.notes || '',
      duration_h: n(r.duration_h), distance_km: n(r.distance_km), kit_kg: n(r.kit_kg), logged_at: String(r.logged_at || '') }; }),
    daily: d.daily.filter(keep).map(function (r) { return { date: fmtDate_(r.date), walk: r.commute_walk === 'yes', stretch: n(r.stretch_sessions) || 0, deadbugs: r.deadbugs === 'yes',
      pushups: n(r.work_pushups), bw: n(r.bodyweight_kg), notes: r.notes || '' }; }),
    water: (d.water || []).filter(keep).map(function (r) { return { date: fmtDate_(r.date), ml: n(r.ml) || 0, target: n(r.target_ml), anchors: String(r.anchors || '') }; })
  };
}

/* ---------- API: write ---------- */

function saveSession(p) {
  return withLock_(function () {
    if (idExists_('Sessions', p.id)) return { ok: true, dup: true };
    const phase = phaseFor_(p.date);
    appendObjects_('Sessions', [{
      session_id: p.id, date: p.date, start_time: txt_(p.start_time), type: p.type, template: p.template,
      phase: phase, duration_min: p.duration_min, bodyweight_kg: p.bodyweight, rpe: p.rpe, notes: p.notes, logged_at: now_()
    }]);
    appendObjects_('Sets', (p.sets || []).map(function (s) {
      return {
        session_id: p.id, date: p.date, phase: phase, template: p.template, exercise: s.exercise,
        set_no: s.set_no, round: s.round, measure: s.measure, reps: s.reps, split: txt_(s.split),
        weight_kg: s.weight, load_note: s.load_note, time_s: s.time_s, distance_m: s.distance_m,
        cadence: s.cadence, target_reps: s.target_reps, target_weight: s.target_weight,
        status: s.status, niggle: s.niggle, note: s.note
      };
    }));
    return { ok: true };
  });
}

function saveRun(p) {
  return withLock_(function () {
    if (idExists_('Runs', p.id)) return { ok: true, dup: true };
    const shots = saveShots_(p.shots, 'run_' + p.date + '_' + p.id);
    const phase = phaseFor_(p.date);
    appendObjects_('Runs', [{
      run_id: p.id, date: p.date, phase: phase, run_type: p.run_type, surface: p.surface,
      distance_km: p.distance_km, workout_time: txt_(p.workout_time), workout_s: p.workout_s,
      elapsed_time: txt_(p.elapsed_time), pace: txt_(p.pace), pace_s_km: p.pace_s_km, avg_hr: p.avg_hr,
      z1_s: p.z1_s, z2_s: p.z2_s, z3_s: p.z3_s, z4_s: p.z4_s, z5_s: p.z5_s, z2_pct: p.z2_pct,
      z2_range: txt_(p.z2_range), cadence_spm: p.cadence_spm, power_w: p.power_w, elev_m: p.elev_m,
      effort: p.effort, hr_drop_1min: p.hr_drop_1min, hr_drop_2min: p.hr_drop_2min,
      screenshots: shots, status: (shots && !p.distance_km) ? 'needs numbers' : 'complete', notes: p.notes, logged_at: now_(),
      mission: p.mission || '', reps: txt_(p.reps || '')
    }]);
    appendObjects_('Splits', (p.splits || []).map(function (s, i) {
      return { run_id: p.id, date: p.date, split_no: i + 1, distance_km: s.distance_km, time: txt_(s.time), time_s: s.time_s, pace: txt_(s.pace), avg_hr: s.avg_hr };
    }));
    return { ok: true };
  });
}

function saveSwim(p) {
  return withLock_(function () {
    if (idExists_('Swims', p.id)) return { ok: true, dup: true };
    const shots = saveShots_(p.shots, 'swim_' + p.date + '_' + p.id);
    appendObjects_('Swims', [{
      swim_id: p.id, date: p.date, phase: phaseFor_(p.date), swim_type: p.swim_type, distance_m: p.distance_m,
      time: txt_(p.time), time_s: p.time_s, pace_100m: txt_(p.pace_100m), pool_m: p.pool_m, avg_hr: p.avg_hr,
      screenshots: shots, status: (shots && !p.distance_m) ? 'needs numbers' : 'complete', notes: p.notes, logged_at: now_()
    }]);
    return { ok: true };
  });
}

// one row per day, replaced on every save (the phone sends the day's running total)
function saveWater(p) {
  return withLock_(function () {
    const sh = sheet_('Water');
    const row = [p.date, Number(p.ml) || 0, Number(p.target_ml) || '', String(p.anchors || ''), now_()];
    if (sh.getLastRow() >= 2) {
      const dates = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = dates.length - 1; i >= 0; i--) if (fmtDate_(dates[i][0]) === p.date) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return { ok: true, updated: true }; }
    }
    appendObjects_('Water', [{ date: row[0], ml: row[1], target_ml: row[2], anchors: row[3], logged_at: row[4] }]); return { ok: true };
  });
}
function saveDaily(p) {
  return withLock_(function () {
    const sh = sheet_('Daily');
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const row = {
      date: p.date, phase: phaseFor_(p.date), commute_walk: p.commute_walk ? 'yes' : 'no',
      stretch_sessions: p.stretch_sessions, deadbugs: p.deadbugs ? 'yes' : 'no',
      work_pushups: p.work_pushups, bodyweight_kg: p.bodyweight, notes: p.notes, logged_at: now_(), deadbug_reps: p.deadbug_reps
    };
    const values = headers.map(function (h) { return row[h] === undefined || row[h] === null ? '' : row[h]; });
    // upsert by date
    if (sh.getLastRow() >= 2) {
      const dates = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < dates.length; i++) {
        if (fmtDate_(dates[i][0]) === p.date) {
          sh.getRange(i + 2, 1, 1, headers.length).setValues([values]);
          return { ok: true, updated: true };
        }
      }
    }
    sh.getRange(sh.getLastRow() + 1, 1, 1, headers.length).setValues([values]);
    return { ok: true };
  });
}

// One row per scan date: a later save (e.g. the translated data after photo-only) fills in the same row.
function saveInBody(p) {
  return withLock_(function () {
    const sh = sheet_('InBody');
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    let rowIdx = -1, existing = {};
    if (sh.getLastRow() >= 2) {
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
      for (let i = 0; i < vals.length; i++) if (fmtDate_(vals[i][0]) === p.date) {
        rowIdx = i + 2; headers.forEach(function (h, j) { existing[h] = vals[i][j]; }); break;
      }
    }
    const shots = saveShots_(p.shots, 'inbody_' + p.date);
    const row = Object.assign({}, existing, { date: p.date });
    INBODY_NUM.forEach(function (k) { if (p[k] !== undefined && p[k] !== null && p[k] !== '') row[k] = Number(p[k]); });
    ['segmental_lean', 'segmental_fat'].forEach(function (k) { if (p[k]) row[k] = typeof p[k] === 'string' ? p[k] : JSON.stringify(p[k]); });
    if (p.notes) row.notes = p.notes;
    if (shots) row.photos = [existing.photos, shots].filter(String).join('\n');
    row.status = (row.weight_kg !== undefined && row.weight_kg !== '') ? 'complete' : 'photos pending';
    row.logged_at = now_();
    const values = headers.map(function (h) { return row[h] === undefined || row[h] === null ? '' : row[h]; });
    if (rowIdx > 0) sh.getRange(rowIdx, 1, 1, headers.length).setValues([values]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, headers.length).setValues([values]);
    return { ok: true, updated: rowIdx > 0 };
  });
}

function saveBenchmark(p) {
  return withLock_(function () {
    appendObjects_('Benchmarks', [{ date: p.date, phase: phaseFor_(p.date), test: p.test, result: txt_(p.result), unit: p.unit, notes: p.notes, logged_at: now_() }]);
    return { ok: true };
  });
}

function saveEvent(p) {
  return withLock_(function () {
    const row = {
      date: p.date, name: p.name, type: p.type, status: p.status || 'done', duration_h: p.duration_h,
      distance_km: p.distance_km, kit_kg: p.kit_kg, result: txt_(p.result), notes: p.notes, logged_at: now_(),
      countdown: p.countdown === false || p.countdown === 'no' ? 'no' : 'yes'
    };
    if (row.status === 'upcoming' && p.add_to_plan && row.name) addPlanItem_(row.date, 'Event: ' + row.name);
    // If this completes an upcoming event on the same date and of the same type, fill that row in.
    // If the same event is already logged as done, add the new details to it instead of logging it twice.
    const sh = sheet_('Events');
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    if (sh.getLastRow() >= 2) {
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
      const iD = headers.indexOf('date'), iT = headers.indexOf('type'), iS = headers.indexOf('status'), iN = headers.indexOf('name');
      for (let i = 0; i < vals.length; i++) {
        if (fmtDate_(vals[i][iD]) === p.date && vals[i][iT] === p.type && vals[i][iS] === 'upcoming') {
          if (!row.name) row.name = vals[i][iN];
          const iC = headers.indexOf('countdown'); if (iC >= 0 && vals[i][iC]) row.countdown = vals[i][iC];
          sh.getRange(i + 2, 1, 1, headers.length).setValues([headers.map(function (h) { return row[h] === undefined ? '' : row[h]; })]);
          return { ok: true, updated: true };
        }
      }
      if (row.status === 'done') for (let i = 0; i < vals.length; i++) {
        if (fmtDate_(vals[i][iD]) !== p.date || vals[i][iT] !== p.type || vals[i][iS] !== 'done' || (row.name && vals[i][iN] && row.name !== vals[i][iN])) continue;
        const old = {}; headers.forEach(function (h, j) { old[h] = vals[i][j]; });
        sh.getRange(i + 2, 1, 1, headers.length).setValues([headers.map(function (h) { return mergeCell_(h, old[h], row[h]); })]);
        return { ok: true, updated: true };
      }
    }
    appendObjects_('Events', [row]);
    return { ok: true };
  });
}


// Two logs of the same event: the newer value wins, a blank never wipes something, and different notes are both kept.
function mergeCell_(h, old, now) {
  const has = function (v) { return v !== '' && v !== null && v !== undefined; };
  const text = function (v) { return h === 'result' && String(v).charAt(0) !== "'" ? txt_(v) : v; };   // keep "30:01" as text
  if (!has(now)) return has(old) ? text(old) : '';
  if (h === 'notes' && has(old) && String(old) !== String(now)) return String(old) + ' ' + String(now);
  return text(now);
}

// Tidy-ups that are safe to run on every update: doubled plan items, doubled exercises and doubled events.
function dedupe_() {
  const once = function (name, keyOf) {
    const sh = sheet_(name); if (!sh || sh.getLastRow() < 3) return;
    const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), head = vals.shift(), seen = {}, dead = [];
    vals.forEach(function (r, i) { const o = {}; head.forEach(function (h, j) { o[h] = r[j]; }); const k = keyOf(o); if (!k) return; if (seen[k]) dead.push(i + 2); else seen[k] = true; });
    dead.reverse().forEach(function (r) { sh.deleteRow(r); });
  };
  once('Exercises', function (o) { return String(o.exercise || ''); });
  once('Templates', function (o) { return o.template ? [o.template, o.exercise, o.order].join('|') : ''; });
  const sh = sheet_('Events'); if (!sh || sh.getLastRow() < 3) return;
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), head = vals.shift(), first = {}, dead = [];
  const c = function (h) { return head.indexOf(h); };
  vals.forEach(function (r, i) {
    if (r[c('status')] !== 'done' || !r[c('name')]) return;
    const k = [fmtDate_(r[c('date')]), r[c('type')], r[c('name')]].join('|');
    if (first[k] === undefined) { first[k] = i; return; }
    const a = vals[first[k]], m = head.map(function (h, j) { return mergeCell_(h, a[j], r[j]); });
    vals[first[k]] = m; sh.getRange(first[k] + 2, 1, 1, head.length).setValues([m]); dead.push(i + 2);
  });
  dead.reverse().forEach(function (r) { sh.deleteRow(r); });
}

// Adds one item to that day's one-off plan (keeps anything already planned that day)
function addPlanItem_(date, item) {
  const sh = sheet_('Overrides');
  if (sh.getLastRow() >= 2) {
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (fmtDate_(vals[i][0]) === date) {
        const items = String(vals[i][1] || '').split(' + ').filter(String);
        if (items.indexOf(item) < 0) sh.getRange(i + 2, 2).setValue(items.concat([item]).join(' + '));
        return;
      }
    }
  }
  appendObjects_('Overrides', [{ date: date, plan: item, note: 'Added with the event' }]);
}
function removePlanItem_(date, item) {
  const sh = sheet_('Overrides'); if (sh.getLastRow() < 2) return;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (fmtDate_(vals[i][0]) !== date) continue;
    const items = String(vals[i][1] || '').split(' + ').filter(function (x) { return x && x !== item; });
    if (items.length) sh.getRange(i + 2, 2).setValue(items.join(' + ')); else sh.deleteRow(i + 2);
  }
}

/* ---------- Schedule ---------- */

function saveSchedule(p) {
  return withLock_(function () {
    const write = function (name, rows) {
      const sh = sheet_(name);
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
      if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    };
    if (p.week) write('Schedule', p.week.map(function (d) { return [d.day, d.plan || 'Rest', d.note || '']; }));
    if (p.overrides) write('Overrides', p.overrides.filter(function (o) { return o.date && o.plan; })
      .map(function (o) { return [o.date, o.plan, o.note || '']; }));
    return { ok: true };
  });
}

/* ---------- Progress: XP, rank, streak ---------- */

const REPAIR_DAYS = 7;   // how far back a missed day can still be logged to repair the streak

function addDays_(d, n) {
  const t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n);
  return t.toISOString().slice(0, 10);
}
function daysBetween_(a, b) { return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 864e5); }
function weekday_(d) { return ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][new Date(d + 'T00:00:00Z').getUTCDay()]; }

// "10.8" -> level 10, shuttle 8 -> 1008 (so 9.10 > 9.9)
function bleepVal_(v) {
  const m = String(v || '').trim().match(/^(\d+)(?:\s*[.\-\/:,]\s*(\d+))?$/);
  return m ? Number(m[1]) * 100 + (m[2] ? Number(m[2]) : 0) : NaN;
}
function testVal_(key, v) {
  if (key === 'bleep') return bleepVal_(v);
  const n = parseFloat(String(v).replace(/[^\d.]/g, ''));
  return isNaN(n) ? NaN : n;
}
function timeVal_(v) {
  const p = String(v || '').trim().split(':').map(Number);
  return p.some(isNaN) ? NaN : p.reduce(function (a, b) { return a * 60 + b; }, 0);
}

function planFor_(date, scheduleRows, overrideRows) {
  for (let i = 0; i < overrideRows.length; i++) if (fmtDate_(overrideRows[i].date) === date) return String(overrideRows[i].plan || '');
  const wd = weekday_(date);
  for (let i = 0; i < scheduleRows.length; i++) if (scheduleRows[i].day === wd) return String(scheduleRows[i].plan || '');
  return '';
}

function computeProgress_(d) {
  const today = d.today;
  const xpByDay = {};          // date -> xp
  const active = {};           // date -> true (anything logged)
  const done = {};             // date -> {templates:{}, run, swim, daily, bench, event}
  const add = function (date, xp) { date = fmtDate_(date); if (!date) return; xpByDay[date] = (xpByDay[date] || 0) + xp; active[date] = true; };
  const mark = function (date, key, val) { date = fmtDate_(date); if (!date) return; done[date] = done[date] || { templates: {} };
    if (key === 'template') done[date].templates[val] = true; else done[date][key] = true; };

  d.sessions.forEach(function (s) {
    add(s.date, s.type === 'Circuit' ? XP.circuit : XP.gym); mark(s.date, 'template', s.template);
  });
  // target hits: per session+exercise, every set done at or above target, no splits, nothing skipped
  const byEx = {};
  d.sets.forEach(function (r) {
    if (!r.exercise || r.target_reps === '' || r.target_reps === undefined) return;
    const k = r.session_id + '|' + r.exercise;
    const e = byEx[k] = byEx[k] || { date: r.date, ok: true, n: 0 };
    e.n++;
    if (r.status !== 'done' || String(r.split || '') !== '' || Number(r.reps) < Number(r.target_reps) ||
        (r.target_weight !== '' && Number(r.weight_kg) < Number(r.target_weight))) e.ok = false;
  });
  Object.keys(byEx).forEach(function (k) { if (byEx[k].ok && byEx[k].n) add(byEx[k].date, XP.target_hit); });
  d.runs.forEach(function (r) {
    const km = Number(r.distance_km) || 0;
    add(r.date, Math.min(XP.run_cap, XP.run + Math.round(km * XP.run_per_km))); mark(r.date, 'run');
  });
  d.swims.forEach(function (r) { add(r.date, XP.swim); mark(r.date, 'swim'); });
  d.daily.forEach(function (r) {
    add(r.date, XP.daily + (Number(r.stretch_sessions) >= 2 ? XP.daily_full_stretch : 0)); mark(r.date, 'daily');
  });
  (d.inbody || []).forEach(function (r) { add(r.date, XP.inbody); mark(r.date, 'inbody'); });
  (d.water || []).forEach(function (r) { const t = Number(r.target_ml), dt = fmtDate_(r.date);
    if (dt && t && Number(r.ml) >= t) xpByDay[dt] = (xpByDay[dt] || 0) + XP.water; });
  d.events.forEach(function (e) {
    if (e.status !== 'done') return;
    add(e.date, e.type === 'Race' ? XP.race : e.type === 'Airsoft' ? XP.airsoft : XP.event); mark(e.date, 'event');
  });

  // benchmarks: XP, personal bests, latest result per test
  const best = {}, latest = {};
  d.benches.slice().sort(function (a, b) { return fmtDate_(a.date) < fmtDate_(b.date) ? -1 : 1; }).forEach(function (b) {
    const date = fmtDate_(b.date); let xp = XP.bench; mark(date, 'bench');
    const key = TEST_KEYS[b.test];
    let v = key ? testVal_(key, b.result) : (b.test === '2.4 km run' ? -timeVal_(b.result) : NaN);
    if (!isNaN(v)) {
      if (best[b.test] !== undefined && v > best[b.test]) xp += XP.pb;
      if (best[b.test] === undefined || v > best[b.test]) best[b.test] = v;
    }
    add(date, xp);
    latest[b.test] = { date: date, result: String(b.result) };
  });

  // following the plan: recorded on the day it happens (PlanLog), so editing the schedule never rewrites past XP
  const planLogged = {};
  (d.planlog || []).forEach(function (r) { planLogged[fmtDate_(r.date)] = true; });
  Object.keys(planLogged).forEach(function (date) { if (active[date]) add(date, XP.plan_complete); });
  let newPlanLog = null;
  const todayPlan = planFor_(today, d.schedule, d.overrides);
  const tItems = todayPlan.split('+').map(function (x) { return x.trim(); }).filter(String);
  const tDone = done[today];
  if (tDone && tItems.length && !planLogged[today] && tItems.every(function (it) {
      if (/^rest/i.test(it)) return !!tDone.daily;
      if (/^run/i.test(it)) return !!tDone.run;
      if (/^swim/i.test(it)) return !!tDone.swim;
      if (/^event/i.test(it)) return !!tDone.event;
      return !!tDone.templates[it];
    })) { add(today, XP.plan_complete); newPlanLog = { date: today, plan: todayPlan }; }

  // paused days: stand-downs, medical chits and the campaign's FOB weeks
  const paused = {}, medDay = {}, ops = d.ops || {};
  const pause = function (a, b, med) { a = fmtDate_(a); b = fmtDate_(b); for (let x = a, i = 0; x && b && x <= b && i < 400; x = addDays_(x, 1), i++) { paused[x] = true; if (med) medDay[x] = true; } };
  (d.phases || []).forEach(function (q) { if (PAUSE_PHASES.indexOf(q.phase) >= 0) pause(q.start, q.end, q.phase === 'Medical'); });
  (ops.paused || []).forEach(function (q) { pause(q[0], q[1]); });
  const pausedSince = function (date) { let n = 0; for (let x = addDays_(date, 1), i = 0; x <= today && i < 400; x = addDays_(x, 1), i++) if (paused[x]) n++; return n; };

  // streak with freezes (1 earned per 7-day run, bank of 2); today not logged yet doesn't break it
  // Logging a missed day later (any entry dated that day) repairs the streak, because it is always recounted from the dates.
  const days = Object.keys(active).sort();
  function runStreak(act, award) {
    let st = 0, best = 0, fz = 0; const fr = [];
    const first = Object.keys(act).sort()[0];
    if (first) {
      for (let day = first; day <= today; day = addDays_(day, 1)) {
        if (act[day]) {
          st++; best = Math.max(best, st);
          if (st % 7 === 0) fz = Math.min(2, fz + 1);
          if (award) add(day, Math.min(10, 2 * Math.floor(st / 7)));    // streak bonus
        } else if (day === today) {
          // still time today
        } else if (paused[day]) {
          // stood down, on a chit or at the FOB: the streak holds
        } else if (/^rest\b/i.test(planFor_(day, d.schedule, d.overrides))) {
          // scheduled rest day: stand easy, the streak holds
        } else if (fz > 0 && st > 0) {
          fz--; fr.push(day);
        } else {
          st = 0;
        }
      }
    }
    return { streak: st, best: best, freezes: fz, frozen: fr };
  }
  const SR = runStreak(active, true);
  const streak = SR.streak, bestStreak = SR.best, freezes = SR.freezes, frozen = SR.frozen;
  // missed days in the last week that can still be logged late
  const missed = [], patched = {};
  Object.keys(active).forEach(function (k) { patched[k] = active[k]; });
  if (days.length) {
    for (let i = REPAIR_DAYS; i >= 1; i--) {
      const day = addDays_(today, -i);
      if (day > days[0] && !active[day] && !paused[day] && !/^rest\b/i.test(planFor_(day, d.schedule, d.overrides))) { missed.push({ date: day, frozen: frozen.indexOf(day) >= 0, plan: planFor_(day, d.schedule, d.overrides) }); patched[day] = true; }
    }
  }
  const repaired = missed.length ? runStreak(patched, false) : null;

  // XP totals
  const xpTotal = Object.keys(xpByDay).reduce(function (a, k) { return k <= today ? a + xpByDay[k] : a; }, 0);
  // the last 28 days that count: paused days are skipped, so the window reaches further back
  const xp28 = function (end) { let t = 0; for (let i = 0, n = 0; i < 200 && n < 28; i++) { const x = addDays_(end, -i); t += xpByDay[x] || 0; if (!paused[x]) n++; } return t; };
  const xpNow28 = xp28(today);
  const phase = phaseFor_(today, d.phases);
  const easy = EASY_PHASES.indexOf(phase) >= 0;

  // rank: highest rank whose XP, test standards and recent activity are all met
  // While a campaign is running its final objective is the retest, so results from just before or during it hold until a week after.
  const holdEnd = ops.hold ? addDays_(ops.hold, GRACE_DAYS) : '';
  const heldTill = function (date) { return ops.hold && ops.start && today <= holdEnd && date >= addDays_(ops.start, -21) ? holdEnd : ''; };
  const ranks = d.ranks;
  const testStatus = function (r) {
    return Object.keys(TEST_KEYS).filter(function (t) { return r[TEST_KEYS[t]] !== '' && r[TEST_KEYS[t]] !== undefined; }).map(function (t) {
      const key = TEST_KEYS[t], need = r[key], L = latest[t];
      const age = L ? daysBetween_(L.date, today) - pausedSince(L.date) : null, held = L ? heldTill(L.date) : '';
      const met = !!L && testVal_(key, L.result) >= testVal_(key, need);
      const left = L ? Math.max(held ? daysBetween_(today, held) : 0, RETEST_DAYS + GRACE_DAYS - age) : 0;
      return { test: t, need: String(need), latest: L ? L.result : '', date: L ? L.date : '', age: age, left: Math.max(0, left),
               met: met, fresh: L ? age <= RETEST_DAYS + GRACE_DAYS || !!held : false,
               due: L ? age > RETEST_DAYS && !(held && today < addDays_(ops.hold, -6)) : true };
    });
  };
  // runs of 20+ minutes in the last 28 days that count
  const runDays = {};
  d.runs.forEach(function (r) { if (r.run_type !== 'Yomp' && Number(r.workout_s) >= RUN_MIN_S) { const k = fmtDate_(r.date); runDays[k] = (runDays[k] || 0) + 1; } });
  const runWin = function (end) { let n = 0, med = 0; for (let i = 0, c = 0; i < 200 && c < 28; i++) { const x = addDays_(end, -i); n += runDays[x] || 0; if (medDay[x]) med++; if (!paused[x]) c++; } return { n: n, med: med }; };
  const runNeed = function (r) { return RUN_REQ[r.rank] || 0; };
  const runsOk = function (r) {
    if (!RUN_REQ[r.rank]) return true;
    for (let i = 0; i < 7; i++) { const end = addDays_(today, -i); if (runWin(end).n >= runNeed(r, end)) return true; }
    return false;
  };
  const maintOk = function (r) {
    if (!r.maint_xp_28d || easy) return true;
    for (let i = 0; i < 7; i++) if (xp28(addDays_(today, -i)) >= r.maint_xp_28d) return true;
    return false;
  };
  let rankIdx = 0;
  for (let i = ranks.length - 1; i > 0; i--) {
    const r = ranks[i];
    const tests = testStatus(r);
    if (xpTotal >= r.min_xp && tests.every(function (t) { return t.met && t.fresh; }) && maintOk(r) && runsOk(r)) { rankIdx = i; break; }
  }
  const cur = ranks[rankIdx] || { rank: 'Recruit', order: 0 };
  const next = ranks[rankIdx + 1] || null;

  // warnings for the current rank
  const warnings = [];
  if (rankIdx > 0) {
    if (!easy && cur.maint_xp_28d && xpNow28 < cur.maint_xp_28d) {
      let lastOk = null;
      for (let i = 0; i < 7; i++) if (xp28(addDays_(today, -i)) >= cur.maint_xp_28d) { lastOk = i; break; }
      warnings.push({ type: 'activity', text: 'Activity below ' + cur.rank + ' standard: ' + xpNow28 + ' / ' + cur.maint_xp_28d +
        ' XP in the last 28 days. ' + (lastOk === null ? '' : days_(7 - lastOk) + ' to recover before demotion.') });
    }
    if (RUN_REQ[cur.rank] && runWin(today).n < runNeed(cur, today)) {
      let lastOk = null;
      for (let i = 0; i < 7; i++) { const end = addDays_(today, -i); if (runWin(end).n >= runNeed(cur, end)) { lastOk = i; break; } }
      warnings.push({ type: 'runs', text: 'Running below ' + cur.rank + ' standard: ' + runWin(today).n + ' / ' + runNeed(cur, today) +
        ' runs of 20+ min in the last 28 days. ' + (lastOk === null ? '' : days_(7 - lastOk) + ' to recover before demotion.') });
    }
    testStatus(cur).forEach(function (t) {
      if (t.due) warnings.push({ type: 'retest', test: t.test, left: t.left, text: 'Retest due: ' + t.test + ' (last ' + (t.date ? daysBetween_(t.date, today) + ' days ago' : 'never') +
        '). ' + days_(t.left) + ' before it counts against your rank.' });
    });
  }

  const pd = done[today] || { templates: {} };
  return {
    xp_total: xpTotal, xp_28: xpNow28, xp_today: xpByDay[today] || 0,
    xp_days: (function () { const o = {}; Object.keys(xpByDay).forEach(function (k) { if (k <= today && daysBetween_(k, today) <= 120) o[k] = xpByDay[k]; }); return o; })(),
    rank: cur.rank, rank_index: rankIdx, phase: phase, easy_phase: easy,
    runs_28: runWin(today).n, medical_28: runWin(today).med, medical_today: !!medDay[today], paused_today: !!paused[today],
    run_need_cur: rankIdx > 0 ? runNeed(cur, today) : 0,
    next: next ? { rank: next.rank, min_xp: next.min_xp, maint_xp_28d: next.maint_xp_28d, tests: testStatus(next), run_need: runNeed(next, today),
                   xp_ok: xpTotal >= next.min_xp } : null,
    current_tests: rankIdx > 0 ? testStatus(cur) : [],
    floor_xp: cur.min_xp || 0,
    warnings: warnings,
    streak: streak, best_streak: bestStreak, freezes: freezes, logged_today: !!active[today],
    missed_recent: missed, repair_days: REPAIR_DAYS,
    repair_streak: repaired ? repaired.streak : streak, repair_freezes: repaired ? repaired.freezes : freezes,
    frozen_recent: frozen.filter(function (f) { return daysBetween_(f, today) <= 14; }),
    latest_tests: latest,
    today_done: { templates: Object.keys(pd.templates), run: !!pd.run, swim: !!pd.swim, daily: !!pd.daily, bench: !!pd.bench, event: !!pd.event },
    today_plan: todayPlan,
    plan_complete_today: !!(planLogged[today] || newPlanLog),
    new_plan_log: newPlanLog,
    tomorrow_plan: planFor_(addDays_(today, 1), d.schedule, d.overrides)
  };
}


function days_(n) { return n + (n === 1 ? ' day' : ' days'); }

/* ---------- Editing: targets, plans, exercises, phases ---------- */

function writeRows_(name, rows) {
  const sh = sheet_(name);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function upsertTargets_(list) {
  const cur = readObjects_('Targets'), by = {};
  cur.forEach(function (t) { if (t.exercise) by[t.exercise] = t; });
  list.forEach(function (t) {
    if (!t.exercise) return;
    const o = by[t.exercise] || { exercise: t.exercise, note: '' };
    ['sets', 'reps', 'weight_kg', 'note'].forEach(function (k) { if (t[k] !== undefined && t[k] !== null) o[k] = t[k]; });
    o.updated = today_(); by[t.exercise] = o;
  });
  writeRows_('Targets', Object.keys(by).map(function (k) { const o = by[k];
    return [o.exercise, o.sets === undefined ? '' : o.sets, o.reps === undefined ? '' : o.reps, o.weight_kg === undefined ? '' : o.weight_kg, o.note || '', fmtDate_(o.updated)]; }));
}

function saveTargets(p) {
  return withLock_(function () { upsertTargets_(p.targets || []); return { ok: true }; });
}

function saveExercise(p) {
  return withLock_(function () {
    const rows = readObjects_('Exercises').filter(function (e) { return e.exercise && e.exercise !== p.exercise && e.exercise !== p.old_name; });
    if (!p.remove) rows.push({ exercise: p.exercise, measure: p.measure || 'reps_weight', load_note: p.load_note || '', cadence: p.cadence || '', category: p.category || '' });
    writeRows_('Exercises', rows.map(function (e) { return [e.exercise, e.measure, e.load_note, e.cadence, e.category]; }));
    return { ok: true };
  });
}

// Replaces one session plan. Also keeps Targets in step for gym plans, and renames it in the schedule.
function saveTemplate(p) {
  return withLock_(function () {
    const old = p.old_name || p.name;
    const keep = readObjects_('Templates').filter(function (t) { return t.template && t.template !== old && t.template !== p.name; });
    const H = TABS.Templates;
    const rows = keep.map(function (t) { return H.map(function (h) { return t[h] === undefined ? '' : t[h]; }); });
    if (!p.remove) {
      (p.items || []).forEach(function (it, i) {
        rows.push([p.name, p.kind || 'gym', Number(p.rounds) || 1, Number(p.rest_s) || 90, i + 1, it.exercise,
          it.sets === undefined || it.sets === '' ? 1 : it.sets, it.reps === undefined ? '' : it.reps, it.weight_kg === undefined ? '' : it.weight_kg,
          it.time_s === undefined ? '' : it.time_s, it.distance_m === undefined ? '' : it.distance_m, it.cadence || '', it.note || '']);
      });
      if ((p.kind || 'gym') === 'gym') {
        upsertTargets_((p.items || []).filter(function (it) { return it.reps !== '' && it.reps !== undefined; })
          .map(function (it) { return { exercise: it.exercise, sets: it.sets, reps: it.reps, weight_kg: it.weight_kg === undefined ? '' : it.weight_kg, note: it.note || '' }; }));
      }
    }
    writeRows_('Templates', rows);
    if (old !== p.name || p.remove) {
      const swap = function (plan) { return String(plan || '').split('+').map(function (x) { x = x.trim(); return x === old ? (p.remove ? '' : p.name) : x; }).filter(String).join(' + ') || 'Rest'; };
      writeRows_('Schedule', readObjects_('Schedule').map(function (r) { return [r.day, swap(r.plan), r.note || '']; }));
      writeRows_('Overrides', readObjects_('Overrides').map(function (r) { return [fmtDate_(r.date), swap(r.plan), r.note || '']; }));
    }
    return { ok: true };
  });
}

function savePhases(p) {
  return withLock_(function () {
    writeRows_('Phases', (p.phases || []).filter(function (x) { return x.start && x.end && x.phase; })
      .sort(function (a, b) { return a.start < b.start ? -1 : 1; })
      .map(function (x) { return [x.start, x.end, x.phase, x.notes || '']; }));
    return { ok: true };
  });
}

/* ---------- Editing: past entries ---------- */

const EDITABLE = { Sessions: 1, Runs: 1, Swims: 1, Benchmarks: 1, Events: 1, Daily: 1, InBody: 1 };
const TEXT_COLS = { workout_time: 1, elapsed_time: 1, pace: 1, time: 1, pace_100m: 1, result: 1, start_time: 1, split: 1, z2_range: 1 };

function matchRows_(name, match) {
  const sh = sheet_(name);
  if (sh.getLastRow() < 2) return { sh: sh, headers: [], rows: [] };
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const headers = vals[0], rows = [];
  const same = function (a, b) { return (a instanceof Date ? fmtDate_(a) : String(a)) === String(b); };
  for (let i = 1; i < vals.length; i++) {
    if (Object.keys(match).every(function (k) { const j = headers.indexOf(k); return j >= 0 && same(vals[i][j], match[k]); })) rows.push(i + 1);
  }
  return { sh: sh, headers: headers, rows: rows };
}
function deleteMatching_(name, match) {
  const m = matchRows_(name, match);
  m.rows.sort(function (a, b) { return b - a; }).forEach(function (r) { m.sh.deleteRow(r); });
  return m.rows.length;
}

function deleteEntry(p) {
  return withLock_(function () {
    if (!EDITABLE[p.tab] || !p.match || !Object.keys(p.match).length) throw new Error('Cannot delete that');
    const n = deleteMatching_(p.tab, p.match);
    if (p.tab === 'Sessions' && p.match.session_id) deleteMatching_('Sets', { session_id: p.match.session_id });
    if (p.tab === 'Runs' && p.match.run_id) deleteMatching_('Splits', { run_id: p.match.run_id });
    if (p.tab === 'Events' && p.match.name && p.match.date) removePlanItem_(p.match.date, 'Event: ' + p.match.name);
    return { ok: true, deleted: n };
  });
}

function updateEntry(p) {
  return withLock_(function () {
    if (!EDITABLE[p.tab] || !p.match || !Object.keys(p.match).length) throw new Error('Cannot edit that');
    const m = matchRows_(p.tab, p.match);
    m.rows.forEach(function (r) {
      Object.keys(p.fields || {}).forEach(function (k) {
        const j = m.headers.indexOf(k); if (j < 0) return;
        const v = p.fields[k];
        m.sh.getRange(r, j + 1).setValue(v === null || v === undefined ? '' : (TEXT_COLS[k] ? txt_(v) : v));
      });
    });
    if (p.tab === 'Runs' && p.match.run_id && p.fields && p.fields.distance_km) {
      matchRows_('Runs', p.match).rows.forEach(function (r) { m.sh.getRange(r, m.headers.indexOf('status') + 1).setValue('complete'); });
    }
    return { ok: true, updated: m.rows.length };
  });
}

// Rewrites the sets of one past session (after editing it in the app)
function replaceSets(p) {
  return withLock_(function () {
    const S = readObjects_('Sessions').filter(function (r) { return String(r.session_id) === String(p.session_id); })[0];
    if (!S) throw new Error('Session not found');
    deleteMatching_('Sets', { session_id: p.session_id });
    appendObjects_('Sets', (p.sets || []).map(function (s) {
      return { session_id: p.session_id, date: fmtDate_(S.date), phase: S.phase, template: S.template, exercise: s.exercise, set_no: s.set_no, round: s.round,
        measure: s.measure, reps: s.reps, split: txt_(s.split), weight_kg: s.weight, load_note: s.load_note, time_s: s.time_s, distance_m: s.distance_m,
        cadence: s.cadence, target_reps: s.target_reps, target_weight: s.target_weight, status: s.status || 'done', niggle: s.niggle, note: s.note };
    }));
    return { ok: true };
  });
}

/* ---------- Apple Health shortcut + backup ---------- */

// For an iPhone Shortcut: { date, distance_km, duration_s, avg_hr, run_type, surface }
function healthRun(p) {
  const km = Number(p.distance_km) || 0, sec = Math.round(Number(p.duration_s) || 0);
  if (!p.date || !km || !sec) throw new Error('healthRun needs date, distance_km and duration_s');
  const f = function (t) { t = Math.round(t); const h = Math.floor(t / 3600), m = Math.floor(t % 3600 / 60), s2 = t % 60;
    return (h ? h + ':' + ('0' + m).slice(-2) : m) + ':' + ('0' + s2).slice(-2); };
  const pace = Math.floor(sec / km);
  return saveRun({ id: 'h' + String(p.date).replace(/-/g, '') + sec, date: p.date, run_type: p.run_type || 'Zone 2', surface: p.surface || 'Road',
    distance_km: Math.round(km * 100) / 100, workout_time: f(sec), workout_s: sec, pace: f(pace), pace_s_km: pace, avg_hr: p.avg_hr ? Math.round(Number(p.avg_hr)) : '',
    notes: 'From Apple Health' });
}

function backup() {
  const ss = SpreadsheetApp.getActive();
  const name = 'Commando Fit backup ' + now_();
  DriveApp.getFileById(ss.getId()).makeCopy(name);
  return { ok: true, name: name };
}


/* ---------- Reminders ("nudges") ----------
   One-time setup: in the Apps Script editor pick setupNudges in the function list and press Run, then allow the permissions.
   After that everything (on/off, times, phone push) is controlled from Settings in the app.
   Messages go to your own Gmail address. Optional real phone banners: install the free "ntfy" app, subscribe to a
   hard-to-guess topic name, and type that same topic in Settings. */

const NUDGE_DEFAULT = { on: true, morning: 7, evening: 21, email: true, ntfy: '' };

function nudgeCfg_() {
  const props = PropertiesService.getScriptProperties();
  let c = {};
  try { c = JSON.parse(props.getProperty('NUDGE_CFG') || '{}'); } catch (e) {}
  const o = {};
  Object.keys(NUDGE_DEFAULT).forEach(function (k) { o[k] = c[k] === undefined ? NUDGE_DEFAULT[k] : c[k]; });
  o.installed = props.getProperty('NUDGE_INSTALLED') === 'yes';
  return o;
}

function saveNudges(p) {
  const c = nudgeCfg_();
  const o = {
    on: p.on === undefined ? c.on : !!p.on,
    morning: p.morning === undefined ? c.morning : Math.max(-1, Math.min(23, Number(p.morning))),
    evening: p.evening === undefined ? c.evening : Math.max(-1, Math.min(23, Number(p.evening))),
    email: p.email === undefined ? c.email : !!p.email,
    ntfy: p.ntfy === undefined ? c.ntfy : String(p.ntfy || '').trim().replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64)
  };
  PropertiesService.getScriptProperties().setProperty('NUDGE_CFG', JSON.stringify(o));
  return { ok: true, nudges: nudgeCfg_() };
}

// Run this once from the editor. Safe to run again.
function setupNudges() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'nudgeTick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nudgeTick').timeBased().everyHours(1).create();
  PropertiesService.getScriptProperties().setProperty('NUDGE_INSTALLED', 'yes');
  const to = Session.getEffectiveUser().getEmail();
  nudgeSend_('COMMANDO FIT: reminders are live', 'Reminders are switched on. Morning orders and an evening streak check will arrive here. Change the times or switch them off in Settings in the app.');
  Logger.log('Reminders installed. Test message sent to ' + to);
}

function stopNudges() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'nudgeTick') ScriptApp.deleteTrigger(t); });
  PropertiesService.getScriptProperties().setProperty('NUDGE_INSTALLED', 'no');
}

function nudgeSend_(title, body) {
  const c = nudgeCfg_(); const sent = [];
  if (c.email) { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), title, body); sent.push('email'); }
  if (c.ntfy) {
    UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(c.ntfy), { method: 'post', payload: body, headers: { Title: title, Tags: 'crossed_swords' }, muteHttpExceptions: true });
    sent.push('phone push');
  }
  return sent;
}

function nudgeText_(slot, P, today) {
  const day = weekday_(today), plan = P.today_plan || 'Rest', rest = /^rest/i.test(plan), off = !!P.paused_today && rest;
  const s = P.streak || 0, fz = P.freezes || 0, days = s === 1 ? 'day' : 'days';
  const pick = function (a) { return a[daysBetween_('2026-01-01', today) % a.length]; };
  if (slot === 'morning') {
    let b = off ? 'Stood down. Rest and recover: the streak holds.' : rest ? 'Rest day. Stand easy: the streak holds.' : "Today's orders: " + plan + '.';
    b += s ? ' Streak: ' + s + ' ' + days + '.' : ' No streak running. Today is day one.';
    const broke = (P.missed_recent || []).filter(function (m) { return !m.frozen; });
    if (broke.length) b += ' ' + broke.length + ' unlogged day' + (broke.length > 1 ? 's' : '') + ' this week. Log late in the app to restore ' + P.repair_streak + ' days.';
    if (P.warnings && P.warnings.length) b += ' WARNING: ' + P.warnings[0].text;
    return { title: 'ORDERS ' + day.toUpperCase() + ': ' + (off ? 'Stand easy' : plan), body: b + ' ' + pick(['Crack on.', 'No dramas. Get it done.', 'First to move, last to quit.', 'Stand to.', 'Make it count.']) };
  }
  if (P.logged_today || rest || P.paused_today) return null;      // evening: only if nothing is logged on a training day that counts
  if (s > 0 && fz > 0) return { title: 'STREAK CHECK: nothing logged today', body: s + ' ' + days + ' on the line. A freeze will cover you (' + fz + ' banked), but freezes are for emergencies. Ten minutes of the Lunch Drill keeps it earned. ' + pick(['Get it logged.', 'Do not waste the freeze.', 'Admin is part of the job.']) };
  if (s > 0) return { title: 'STREAK AT RISK: ' + s + ' ' + days, body: 'Nothing logged today and no freezes banked. Log anything before midnight, even the Lunch Drill, or the streak resets. ' + pick(['Move.', 'On your feet.', 'Do not let it go quietly.', 'Last man standing wins.']) };
  return { title: 'NO LOG TODAY', body: 'No streak to lose, which is the problem. Do the Lunch Drill before lights out and start one. ' + pick(['Day one starts now.', 'Get after it.']) };
}

// Runs every hour; sends at most one message per slot per day.
function nudgeTick() {
  const c = nudgeCfg_(); if (!c.on) return;
  const hour = Number(Utilities.formatDate(new Date(), TZ, 'H')), today = today_();
  const slot = hour === Number(c.morning) ? 'morning' : hour === Number(c.evening) ? 'evening' : null;
  if (!slot) return;
  const props = PropertiesService.getScriptProperties(), mark = today + ':' + slot;
  if (props.getProperty('NUDGE_LAST_' + slot) === mark) return;
  props.setProperty('NUDGE_LAST_' + slot, mark);
  const m = nudgeText_(slot, getBootstrap().progress, today);
  if (m) nudgeSend_(m.title, m.body);
}

// "Send a test" in the app: shows what tonight's message would say right now.
function testNudge() {
  const today = today_(), P = getBootstrap().progress;
  const m = nudgeText_('evening', P, today) || nudgeText_('morning', P, today);
  const sent = nudgeSend_('[TEST] ' + m.title, m.body);
  return { ok: true, sent: sent, title: m.title, body: m.body };
}
;(function(){
  // ---- on-device backend: Code.gs runs in the page against a spreadsheet kept on this phone
  const NS = window.LOCAL_NS, LS = { get(k){ try { return localStorage.getItem(NS + k); } catch (e) { return null; } }, set(k, v){ try { localStorage.setItem(NS + k, v); return true; } catch (e) { return false; } }, del(k){ try { localStorage.removeItem(NS + k); } catch (e) {} } };
  const props = PropertiesService.getScriptProperties();
  const pad = n => String(n).padStart(2, '0'), isoD = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const dump = () => { const o = {}; __sheets.forEach(sh => { o[sh.name] = sh.data.map(r => r.map(v => v instanceof Date ? { $d: v.getTime() } : v)); }); return o; };
  const load = o => __sheets.forEach(sh => { if (o[sh.name]) sh.data = o[sh.name].map(r => r.map(v => v && typeof v === 'object' && '$d' in v ? new Date(v.$d) : v)); });
  const propKeys = ['API_KEY', 'MIG_LUNCH', 'MIG_LUNCH_CAD', 'MIG_LUNCH_ORDER', 'SCHEMA_VER'];
  const persist = () => { const p = {}; propKeys.forEach(k => { const v = props.getProperty(k); if (v != null) p[k] = v; });
    if (!LS.set('sheets', JSON.stringify(dump())) || !LS.set('props', JSON.stringify(p))) console.warn('storage full'); };
  // never seed Dann's own events, race phases, overrides or plans into a friend's log
  SEED_OVERRIDES = []; SEED_EVENTS = []; SEED_PHASES = [];
  const RMC_RANKS = SEED_RANKS, BASE_EX = SEED_EXERCISES;
  const saved = LS.get('sheets');
  if (saved) { SEED_TEMPLATES = []; SEED_SCHEDULE = []; }
  if (saved) { try { const p = JSON.parse(LS.get('props') || '{}'); Object.keys(p).forEach(k => props.setProperty(k, p[k])); setup(); load(JSON.parse(saved)); } catch (e) { console.error('restore failed', e); } }

  // ---- plans built from the setup answers
  const EXTRA_EX = [
    ['Seated cable row','reps_weight','stack','','Pull'], ['DB bench press','reps_weight','per DB','','Push'], ['DB row','reps_weight','per DB, reps per side','','Pull'],
    ['Goblet squat','reps_weight','DB','','Legs'], ['DB Romanian deadlift','reps_weight','per DB','','Legs'], ['DB reverse lunge','reps_weight','per DB, reps per side','','Legs'],
    ['Reverse lunge','reps','bodyweight, reps per side','','Legs'], ['Bodyweight squat','reps','bodyweight','','Legs'], ['Inverted row','reps','under a sturdy table or low bar','','Pull'],
    ['Pike push-up','reps','bodyweight','','Push'], ['Chair dip','reps','bodyweight','','Push'], ['Glute bridge','reps','bodyweight','','Legs'], ['Plank','time','','','Core']
  ];
  const RANKS_BASIC = [
    [0,'Recruit',0,0,'','','','','Starting rank'], [1,'Marine',500,450,"'4.0",5,10,'',''], [2,'Lance Corporal',1500,700,"'5.5",10,15,1,''],
    [3,'Corporal',3000,900,"'6.5",15,20,2,''], [4,'Sergeant',5000,1100,"'7.5",20,25,3,'Basic track top standard']
  ];
  function templates(c){
    const rmc = c.track === 'rmc', S = rmc ? 4 : 3, row = (t, o, ex, sets, reps, note, cad, time) => [t, 'gym', 1, rmc ? 90 : 75, o, ex, sets, reps === '' ? '' : reps, '', time || '', '', cad || '', note || ''];
    let A, B;
    if (c.kit === 'gym') {
      A = 'Upper body'; B = 'Lower body & core';
      return [row(A,1,'Lat pulldown',S,10,'','RMC pull-up'), row(A,2,'Bench press',S,10), row(A,3,'Seated cable row',3,10), row(A,4,'DB shoulder press',3,10),
        row(A,5,'Push-ups',rmc ? 3 : 2,rmc ? 15 : 8,'','RMC press-up')].concat(rmc ? [row(A,6,'Pull-ups',1,10,'Total reps, split as needed','RMC pull-up')] : [])
        .concat([row(B,1,'Seated leg press',S,10), row(B,2,'Goblet squat',3,10), row(B,3,'Seated leg curl',3,10), row(B,4,'Deadbugs',2,20,'Alternating: 10 per side','Deadbugs'), row(B,5,'Plank',2,'','','',rmc ? 45 : 30)]);
    }
    if (c.kit === 'db') {
      A = 'Upper body (dumbbells)'; B = 'Lower body (dumbbells)';
      return [row(A,1,'DB bench press',S,10), row(A,2,'DB row',S,10,'10 per side'), row(A,3,'DB shoulder press',3,10), row(A,4,'Push-ups',rmc ? 3 : 2,rmc ? 15 : 8,'','RMC press-up')]
        .concat(rmc ? [row(A,5,'Pull-ups',1,10,'Bar or park rings. Total reps, split as needed','RMC pull-up')] : [])
        .concat([row(B,1,'Goblet squat',S,12), row(B,2,'DB Romanian deadlift',S,10), row(B,3,'DB reverse lunge',3,8,'8 per side'), row(B,4,'Deadbugs',2,20,'Alternating: 10 per side','Deadbugs'), row(B,5,'Plank',2,'','','',rmc ? 45 : 30)]);
    }
    A = 'Upper body (bodyweight)'; B = 'Lower body (bodyweight)';
    return [row(A,1,'Push-ups',S,rmc ? 15 : 8,'','RMC press-up'), row(A,2,'Inverted row',S,rmc ? 12 : 8), row(A,3,'Pike push-up',3,rmc ? 10 : 6), row(A,4,'Chair dip',3,rmc ? 12 : 8)]
      .concat(rmc ? [row(A,5,'Pull-ups',1,10,'Bar or park rings. Total reps, split as needed','RMC pull-up')] : [])
      .concat([row(B,1,'Bodyweight squat',S,rmc ? 20 : 12), row(B,2,'Reverse lunge',3,rmc ? 12 : 8,'Per side'), row(B,3,'Glute bridge',3,15), row(B,4,'Deadbugs',2,20,'Alternating: 10 per side','Deadbugs'), row(B,5,'Plank',2,'','','',rmc ? 45 : 30)]);
  }
  function schedule(c, tpl){
    const names = [...new Set(tpl.map(r => r[0]))], days = ['Mon','Tue','Wed','Thu','Fri','Sat','Sun'];
    const runs = { new: ['Run: Run/walk 20 min'], some: ['Run: Zone 2 20–30 min'], regular: ['Run: Zone 2', 'Run: Intervals'] }[c.run] || ['Run: Zone 2'];
    let si = 0, ri = 0;
    return days.map((d, i) => { const k = c.week[i], it = [];
      if (k === 'str' || k === 'both') it.push(names[si++ % names.length]);
      if (k === 'run' || k === 'both') it.push(runs[ri++ % runs.length]);
      if (c.lunch && i < 5) it.push('Lunch Drill');
      return [d, it.length ? it.join(' + ') : 'Rest', ''];
    });
  }
  function provision(c){
    SEED_RANKS = c.track === 'rmc' ? RMC_RANKS : RANKS_BASIC;
    SEED_EXERCISES = BASE_EX.concat(EXTRA_EX);
    SEED_TEMPLATES = templates(c); SEED_SCHEDULE = schedule(c, SEED_TEMPLATES);
    props.setProperty('API_KEY', 'local');
    if (!c.lunch) { props.setProperty('MIG_LUNCH', '1'); props.setProperty('MIG_LUNCH_CAD', '1'); props.setProperty('MIG_LUNCH_ORDER', '1'); }
    setup(); props.setProperty('SCHEMA_VER', SCHEMA_VER); persist();
  }
  const real = window.fetch.bind(window);
  window.fetch = async (u, o) => {
    if (String(u).indexOf('local.invalid') >= 0) {
      const out = doPost({ postData: { contents: o && o.body } }); persist();
      return new Response(out.getContent(), { status: 200, headers: { 'Content-Type': 'application/json' } });
    }
    return real(u, o);
  };
  window.__localDB = { provisioned: !!saved, provision, dump, persist, isoD,
    snapshot(){ return { sheets: dump(), props: JSON.parse(LS.get('props') || '{}') }; },
    restore(o){ LS.set('sheets', JSON.stringify(o.sheets)); LS.set('props', JSON.stringify(o.props || {})); } };
})();

})();
