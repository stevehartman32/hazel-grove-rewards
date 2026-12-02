/**
 * @OnlyCurrentDoc
 * Limits this script to the one spreadsheet it's attached to (the
 * "Loyalty App" sheet). It cannot see, edit, create or delete any of
 * your other Google Sheets or Drive files.
 */
/* =====================================================================
   Hazel Grover Rewards: backend (Google Apps Script, bound to the
   private "Loyalty App" Google Sheet). The public website on GitHub
   Pages talks only to this script; the Sheet itself stays private.

   ONE-TIME SETUP: run setup() from the editor, then Deploy > New
   deployment > Web app (Execute as: Me, Who has access: Anyone).

   Tabs it uses (setup() creates them):
     Members    one row per member (the app keeps Visits etc. up to date)
     Check-ins  one row per visit (append-only log)
     Rewards    the reward rules you edit
     Settings   a few knobs you can change
     Feedback   notes people send from the "Enter feedback" link (made on first use)
   Secrets (check-in code secret, tablet key) live in Script Properties,
   never in the Sheet or the website.

   Light on Google quotas: no triggers, no formulas; each request reads
   one member row (TextFinder) and writes at most two rows.
   ===================================================================== */

/* =====================================================================
   ONE-TIME SETUP. Run this once from the Apps Script editor.
   Creates the four tabs, copies members from the old "users" tab
   (duplicates left as-is), loads the reward rules, makes the secrets,
   and writes the tablet link into Settings. Safe to run again: it never
   overwrites a tab that already has data.
   ===================================================================== */
function setup() {
  var book = ss();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty("CODE_SECRET")) props.setProperty("CODE_SECRET", Utilities.getUuid() + Utilities.getUuid());
  if (!props.getProperty("TABLET_KEY")) props.setProperty("TABLET_KEY", Utilities.getUuid().replace(/-/g, ""));

  // Old Replit tabs can share a name with the new ones (sheet names ignore case, so
  // "rewards" == "Rewards"). Anything with the wrong headers gets renamed out of the way,
  // and formatting a previous setup run may have added to it is removed. Data is untouched.
  [[TABS.rewards, REWARD_COLS], [TABS.members, MEMBER_COLS], [TABS.checkins, CHECKIN_COLS], [TABS.settings, ["Setting", "Value"]]].forEach(function (t) {
    var sh = book.getSheetByName(t[0]);
    if (!sh || sh.getLastRow() === 0) return;
    var first = String(sh.getRange(1, 1).getValue()).trim();
    if (first === t[1][0]) return;                                     // already the new tab
    var newName = "Old " + sh.getName(), n = 2;
    while (book.getSheetByName(newName)) newName = "Old " + sh.getName() + " " + n++;
    sh.setName(newName);
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), 1), Math.min(sh.getMaxColumns(), 8)).setDataValidation(null);
    var g1 = sh.getMaxColumns() >= 7 ? sh.getRange("G1") : null;
    if (g1 && /^How rules work/.test(String(g1.getValue()))) g1.clearContent();
  });

  function makeTab(name, cols, widths) {
    var sh = book.getSheetByName(name) || book.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold").setBackground("#2E2B28").setFontColor("#D9DBB2");
      sh.setFrozenRows(1);
      (widths || []).forEach(function (w, i) { if (w) sh.setColumnWidth(i + 1, w); });
    }
    return sh;
  }

  // Members (+ import from the old "users" tab)
  var mem = makeTab(TABS.members, MEMBER_COLS, [110, 100, 110, 200, 80, 60, 150, 120, 150, 110, 100, 80, 200]);
  mem.getRange("A:A").setNumberFormat("@"); mem.getRange("E:E").setNumberFormat("@");
  mem.getRange("H:H").setNumberFormat("@"); mem.getRange("K:K").setNumberFormat("@");
  var imported = 0;
  var old = book.getSheets().filter(function (s) { return s.getName().toLowerCase() === "users"; })[0];
  if (mem.getLastRow() === 1 && old && old.getLastRow() > 1) {
    var v = old.getDataRange().getValues(), oh = v[0].map(function (x) { return String(x).trim().toLowerCase(); });
    var c = function (n) { return oh.indexOf(n); };
    var rows = v.slice(1).filter(function (r) { return String(r[c("username")]).trim() !== ""; }).map(function (r) {
      var user = String(r[c("username")]).trim(), digits = cleanPhone(user);
      var lastStr = String(r[c("last_check_in")] || "").replace(/"/g, ""), last = lastStr ? new Date(lastStr) : "";
      if (r[c("last_check_in")] instanceof Date) last = r[c("last_check_in")];
      var row = {};
      row.Phone = digits.length >= 10 ? digits : user.toLowerCase();       // the one name-style username stays as typed
      row.First = r[c("first_name")]; row.Last = r[c("last_name")]; row.Email = r[c("email")];
      row.Birthday = bdayText(r[c("birthday")]); row.Visits = +r[c("check_in_count")] || 0;
      row["Last Visit"] = last && !isNaN(last) ? last : ""; row["Legacy ID"] = r[c("id")];
      return MEMBER_COLS.map(function (k) { return row[k] === undefined ? "" : row[k]; });
    });
    if (rows.length) mem.getRange(2, 1, rows.length, MEMBER_COLS.length).setValues(rows);
    imported = rows.length;
  }
  mem.getRange("G:G").setNumberFormat("m/d/yyyy h:mm am/pm"); mem.getRange("I:I").setNumberFormat("m/d/yyyy");

  // Check-ins log
  var ck = makeTab(TABS.checkins, CHECKIN_COLS, [160, 110, 160, 70, 110, 220]);
  ck.getRange("A:A").setNumberFormat("m/d/yyyy h:mm am/pm"); ck.getRange("B:B").setNumberFormat("@");

  // Rewards rules
  var rw = makeTab(TABS.rewards, REWARD_COLS, [50, 150, 70, 200, 420]);
  if (rw.getLastRow() === 1) {
    var R = [
      [true, "Every nth visit", 7, "Free HGB Draft Beer", "Seventh heaven! This one's on us."],
      [true, "On visit #", 25, "Free HGB Four Pack", "25 visits! Take some Hazel Grove home."],
      [true, "On visit #", 50, "Free HGB Tee Shirt", "Half a century of visits. Wear it proud!"],
      [true, "On visit #", 100, "Free HGB Hoodie", "Congrats on 100 visits! Enjoy a free HGB hoodie!"],
      [true, "Birthday", 7, "Free HGB Birthday Beer", "Happy birthday, {first}! Cheers to you."],
      [true, "Birthday heads-up", 30, "", "Your birthday's coming up! Visit between {start} and {end} for a free birthday beer."]
    ];
    rw.getRange(2, 1, R.length, 5).setValues(R);
  }
  rw.getRange("A2:A50").insertCheckboxes();
  rw.getRange("B2:B50").setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(Object.keys(TYPE_NAMES).map(function (k) { return TYPE_NAMES[k]; }), true).build());
  rw.getRange("G1").setValue("How rules work: Every nth visit = reward on every Nth visit. On visit # = once, on that visit. " +
    "Birthday = within N days before/after the birthday, once a year. Birthday heads-up = a message (no reward) from N days " +
    "before the birthday until the reward window opens; {start} and {end} fill in the dates. {first} = the member's first name.").setWrap(true);
  rw.setColumnWidth(7, 380);

  makeTab(TABS.feedback, FEEDBACK_COLS, [150, 160, 110, 110, 520]);

  // Settings
  var st = makeTab(TABS.settings, ["Setting", "Value"], [300, 520]);
  if (st.getLastRow() === 1) {
    st.getRange(2, 1, 3, 2).setValues([
      ["Code changes every (minutes)", 10],
      ["New day starts at (hour, 0-23)", 4],
      ["Game lobby timeout (minutes)", 10]
    ]);
  }
  var link = SITE_URL + "taproom.html?key=" + props.getProperty("TABLET_KEY");
  var found = st.getRange(1, 1, st.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).indexOf("Tablet setup link (open once on the tablet; keep private)");
  if (found < 0) st.appendRow(["Tablet setup link (open once on the tablet; keep private)", link]);
  else st.getRange(found + 1, 2).setValue(link);

  var msg = "Setup done. Members imported: " + imported + ". Next: Deploy > New deployment > Web app.";
  console.log(msg); console.log("Tablet link: " + link);
  return msg;
}


var SITE_URL = "https://rewards.hazelgrovebrewing.com/";
var TABS = { members: "Members", checkins: "Check-ins", rewards: "Rewards", settings: "Settings", feedback: "Feedback" };
var FEEDBACK_COLS = ["Date", "User", "Phone", "Page", "Feedback"];
var MEMBER_COLS = ["Phone", "First", "Last", "Email", "Birthday", "Visits", "Last Visit", "Last Check-in Day",
                   "Joined", "Bday Reward Year", "Hockey Day", "Legacy ID", "Notes"];
var CHECKIN_COLS = ["Time", "Phone", "Name", "Visit #", "Type", "Rewards"];
var REWARD_COLS = ["On", "Type", "Number", "Reward", "Message"];
var TYPE_NAMES = { "every": "Every nth visit", "visit": "On visit #", "birthday": "Birthday", "birthday-headsup": "Birthday heads-up" };

/* ---------------------------------------------------------------- web app */
function doPost(e) {
  if (!e || !e.postData) return "doPost is for the website. To set things up, pick setup in the function list and click Run.";
  var out;
  try {
    var req = JSON.parse(e.postData.contents || "{}");
    var fn = API[req.action];
    out = fn ? fn(req.data || {}) : { ok: false, error: "action", message: "Unknown request." };
  } catch (err) {
    console.error(err && err.stack || err);
    out = { ok: false, error: "server", message: "Something went sideways on our end. Please try again in a moment." };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: "Hazel Grover Rewards" })).setMimeType(ContentService.MimeType.JSON);
}

var API = {
  rules: function () { return { ok: true, rules: readRules() }; },

  /* "Enter feedback" from any page. The name comes from the Members tab when the
     phone is known (so nobody can sign someone else's name), else what they typed. */
  feedback: function (f) {
    var text = String(f.text == null ? "" : f.text).replace(/\r\n?/g, "\n").replace(/[\u0000-\u0009\u000b-\u001f]/g, "").trim().slice(0, 2000);
    if (text.length < 2) return { ok: false, error: "empty", message: "Type a little something first. We're all ears!" };
    var phone = cleanPhone(f.phone), cache = CacheService.getScriptCache(), key = "fb:" + (phone || "anon"), n = +(cache.get(key) || 0);
    if (n >= 5 || +(cache.get("fb:all") || 0) >= 100) return { ok: false, error: "slow", message: "Thanks for all the notes! Give it a few minutes before sending more." };
    cache.put(key, String(n + 1), 600); cache.put("fb:all", String(+(cache.get("fb:all") || 0) + 1), 3600);
    var m = phone ? findMember(phone) : null;
    var user = m ? (m.First + " " + m.Last).trim() : (clean(f.name, 60) || "Anonymous");
    return withLock(function () {
      appendObj(feedbackTab(), { "Date": new Date(), "User": user, "Phone": m ? m.Phone : "", "Page": clean(f.page, 40), "Feedback": text });
      return { ok: true };
    });
  },

  /* the tablet's code; only a tablet holding the key gets it */
  code: function (f) {
    if (!f.key || f.key !== prop("TABLET_KEY")) return { ok: false, error: "tablet", message: "This screen isn't set up as the taproom tablet yet. Open the tablet link from the Settings tab." };
    var mins = setting("Code changes every (minutes)", 10), slot = Math.floor(Date.now() / (mins * 60000));
    return { ok: true, code: codeFor(slot), nextChange: (slot + 1) * mins * 60000, minutes: mins };
  },

  register: function (f) {
    var phone = cleanPhone(f.phone), first = clean(f.first, 40), last = clean(f.last, 40), email = clean(f.email, 120), bday = clean(f.bday, 5);
    if (phone.length !== 10) return { ok: false, error: "phone", message: "Please enter a 10-digit phone number." };
    if (!first || !last) return { ok: false, error: "name", message: "We need your first and last name." };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: "email", message: "That email doesn't look quite right." };
    if (!/^\d\d\/\d\d$/.test(bday)) return { ok: false, error: "bday", message: "Pick your birthday month and day." };
    return withLock(function () {
      if (findMember(phone)) return { ok: false, error: "exists", message: "That number is already a Hazel Grover. Head to Check In!" };
      var sh = tab(TABS.members), row = {};
      row.Phone = phone; row.First = first; row.Last = last; row.Email = email; row.Birthday = bday;
      row.Visits = 0; row.Joined = new Date();
      appendObj(sh, row);
      return { ok: true, member: { phone: phone, first: first, visits: 0 } };
    });
  },

  lookup: function (f) {
    var m = findMember(cleanPhone(f.phone));
    return m ? { ok: true, member: pub(m) } : { ok: false, error: "unknown", message: "We couldn't find that number." };
  },

  checkin: function (f) {
    var phone = cleanPhone(f.phone), code = String(f.code || "").replace(/\D/g, "");
    if (tooManyTries(phone)) return { ok: false, error: "slow", message: "Whoa, lots of tries! Take a breather and try again in a few minutes." };
    return withLock(function () {
      var m = findMember(phone);
      if (!m) return { ok: false, error: "unknown", message: "We couldn't find that number. New here? Sign up first!" };
      if (!codeOk(code)) { countTry(phone); return { ok: false, error: "code", message: "That code doesn't match the taproom screen. Give it another look!" }; }
      var rules = readRules(), today = dayKey();
      if (m["Last Check-in Day"] === today) {                         // one regular check-in per day
        var ev0 = HGBRules.evaluate(rules, m.Visits, memberForRules(m));
        return { ok: true, already: true, member: pub(m), visit: m.Visits, rewards: [], messages: ev0.messages, upcoming: ev0.upcoming, cycle: ev0.cycle, rules: rules };
      }
      m["Last Check-in Day"] = today;
      return addVisit(m, rules, "code");
    });
  },

  /* ---- phone hockey: two members, both checked in today, play on player 1's phone.
     Games live in the script cache (no Sheet writes until there's a result).
     Each player's first finished game of the day is their one bonus shot.      */
  newGame: function (f) {
    var host = findMember(cleanPhone(f.phone)), today = dayKey();
    if (!host || host["Last Check-in Day"] !== today) return { ok: false, error: "not-checked-in", message: "Check in first, then challenge a friend!" };
    var id = Utilities.getUuid().replace(/-/g, "").slice(0, 16), prev = f.rematch ? getGame(f.rematch) : null;
    var g = { host: host.Phone, hostFirst: host.First, day: today, created: Date.now(), p2: null, p2First: "", result: null, next: null,
              p1Chance: hasChance(host), p2Chance: null };
    if (prev && prev.host === host.Phone && prev.p2 && prev.result) {
      var p2 = findMember(prev.p2);
      g.p2 = prev.p2; g.p2First = prev.p2First; g.p2Chance = hasChance(p2);
      prev.next = id; putGame(f.rematch, prev);
    }
    putGame(id, g);
    return { ok: true, token: id, p2First: g.p2First, p1Chance: g.p1Chance, p2Chance: g.p2Chance };
  },

  joinGame: function (f) {
    var g = getGame(f.token), phone = cleanPhone(f.phone), lobbyMs = setting("Game lobby timeout (minutes)", 10) * 60000;
    if (!g || g.day !== dayKey() || (!g.p2 && Date.now() - g.created > lobbyMs))
      return { ok: false, error: "expired", message: "This game timed out while you were finding your phone. Ask Player 1 to start a fresh one. The puck is waiting!" };
    if (phone === g.host) return { ok: false, error: "self", message: "That's your own game! Hand this QR to a friend who's checked in today. Every hero needs a rival." };
    if (g.p2 && g.p2 !== phone) return { ok: false, error: "full", message: "Somebody beat you to Player 2! Cheer them on, then call next game." };
    var m = findMember(phone);
    if (!m) return { ok: false, error: "unknown", host: g.hostFirst, message: "New challenger! Grab a free Hazel Grover account and you're in." };
    if (m["Last Check-in Day"] !== dayKey()) return { ok: false, error: "not-checked-in", first: m.First, host: g.hostFirst, message: "Almost there, " + m.First + "! Check in with today's code from the taproom screen and you're in the game." };
    g.p2 = phone; g.p2First = m.First; g.p2Chance = hasChance(m); putGame(f.token, g);
    return { ok: true, host: g.hostFirst, member: pub(m), p2Chance: g.p2Chance };
  },

  gameStatus: function (f) {
    var g = getGame(f.token), lobbyMs = setting("Game lobby timeout (minutes)", 10) * 60000;
    if (!g) return { ok: false, error: "expired" };
    return { ok: true, p2First: g.p2First, joined: !!g.p2, result: g.result, next: g.next, hostFirst: g.hostFirst,
             p1Chance: g.p1Chance, p2Chance: g.p2Chance, expired: !g.p2 && Date.now() - g.created > lobbyMs };
  },

  gameResult: function (f) {
    return withLock(function () {
      var g = getGame(f.token);
      if (!g || !g.p2 || g.host !== cleanPhone(f.phone)) return { ok: false, error: "game", message: "Hmm, that game got lost. Start a new one!" };
      if (g.result) return Object.assign({ ok: true }, g.result);
      var winner = f.winner === 2 ? 2 : 1, h = findMember(g.host), p2 = findMember(g.p2), today = dayKey();
      var res = { winner: winner, winnerFirst: winner === 1 ? h.First : p2.First, p1Chance: hasChance(h), p2Chance: hasChance(p2) };
      res.counted = winner === 1 ? res.p1Chance : res.p2Chance;
      if (res.p1Chance) { h["Hockey Day"] = today; writeMember(h); }
      if (res.p2Chance) { p2["Hockey Day"] = today; writeMember(p2); }
      if (res.counted) res.bonus = addVisit(winner === 1 ? findMember(g.host) : findMember(g.p2), readRules(), "hockey bonus", { bonus: true });
      g.result = res; putGame(f.token, g);
      return Object.assign({ ok: true }, res);
    });
  }
};

/* ---------------------------------------------------------------- visits */
function addVisit(m, rules, type, extra) {
  m.Visits = (+m.Visits || 0) + 1;
  m["Last Visit"] = new Date();
  var ev = HGBRules.evaluate(rules, m.Visits, memberForRules(m));
  if (ev.bdayClaimYear) m["Bday Reward Year"] = ev.bdayClaimYear;
  writeMember(m);
  appendObj(tab(TABS.checkins), { "Time": new Date(), "Phone": m.Phone, "Name": m.First + " " + m.Last, "Visit #": m.Visits, "Type": type,
                                  "Rewards": ev.rewards.map(function (r) { return r.reward; }).join(", ") });
  return Object.assign({ ok: true, member: pub(m), visit: m.Visits, rewards: ev.rewards, messages: ev.messages,
                         upcoming: ev.upcoming, cycle: ev.cycle, rules: rules }, extra || {});
}
function memberForRules(m) { return { first: m.First, bday: m.Birthday, bdayClaimYear: m["Bday Reward Year"] }; }
function pub(m) { return { phone: m.Phone, first: m.First, visits: +m.Visits || 0 }; }
function hasChance(m) { return !!m && m["Hockey Day"] !== dayKey(); }

/* ---------------------------------------------------------------- the code */
function codeFor(slot) {
  var sig = Utilities.computeHmacSha256Signature(String(slot), prop("CODE_SECRET"));
  var n = ((sig[0] & 255) << 24 | (sig[1] & 255) << 16 | (sig[2] & 255) << 8 | (sig[3] & 255)) >>> 0;
  return String(1000 + n % 9000);
}
function codeOk(code) {
  var mins = setting("Code changes every (minutes)", 10), now = Date.now(), slot = Math.floor(now / (mins * 60000));
  if (code === codeFor(slot)) return true;
  // grace: the previous code still works for 2 minutes after it changes
  return now - slot * mins * 60000 < 120000 && code === codeFor(slot - 1);
}
function tooManyTries(phone) { return +(CacheService.getScriptCache().get("tries:" + phone) || 0) >= 8; }
function countTry(phone) { var c = CacheService.getScriptCache(), k = "tries:" + phone; c.put(k, String(+(c.get(k) || 0) + 1), 600); }

/* ---------------------------------------------------------------- games (cache) */
function getGame(id) { var v = id && CacheService.getScriptCache().get("game:" + id); return v ? JSON.parse(v) : null; }
function putGame(id, g) { CacheService.getScriptCache().put("game:" + id, JSON.stringify(g), 21600); }

/* ---------------------------------------------------------------- sheet helpers */
function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab(name) { return ss().getSheetByName(name); }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function withLock(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function clean(s, n) { return String(s == null ? "" : s).replace(/[\u0000-\u001f]/g, "").trim().slice(0, n); }
function cleanPhone(p) { var d = String(p || "").replace(/\D/g, ""); if (d.length === 11 && d.charAt(0) === "1") d = d.slice(1); return d; }
function tz() { return Session.getScriptTimeZone() || "America/New_York"; }
// A "day" runs from the Settings hour (default 4am) to the same hour the next day.
function dayKey() {
  var hr = setting("New day starts at (hour, 0-23)", 4);
  return Utilities.formatDate(new Date(Date.now() - hr * 3600000), tz(), "yyyy-MM-dd");
}
function headers(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); }
function appendObj(sh, obj) {
  var h = headers(sh);
  sh.appendRow(h.map(function (k) { return obj[k] === undefined ? "" : asText(obj[k]); }));
}
// Typed text starting with = + - @ would turn into a formula in the Sheet; a leading ' keeps it plain text.
function asText(v) { return typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v; }
function feedbackTab() {
  var sh = tab(TABS.feedback);
  if (sh) return sh;
  sh = ss().insertSheet(TABS.feedback);
  sh.getRange(1, 1, 1, FEEDBACK_COLS.length).setValues([FEEDBACK_COLS]).setFontWeight("bold").setBackground("#2E2B28").setFontColor("#D9DBB2");
  sh.setFrozenRows(1); sh.setColumnWidth(5, 520);
  return sh;
}
// Members are found by phone with a TextFinder on the Phone column. If a phone
// appears more than once (old duplicates), the entry with the latest visit wins.
function findMember(phone) {
  if (!phone) return null;
  var sh = tab(TABS.members), h = headers(sh), col = h.indexOf("Phone") + 1, last = sh.getLastRow();
  if (last < 2) return null;
  var hits = sh.getRange(2, col, last - 1, 1).createTextFinder(phone).matchEntireCell(true).findAll();
  if (!hits.length) return null;
  var best = null;
  hits.forEach(function (cell) {
    var r = cell.getRow(), vals = sh.getRange(r, 1, 1, h.length).getValues()[0], m = { _row: r };
    h.forEach(function (k, i) { m[k] = vals[i]; });
    m.Phone = String(m.Phone); m.Birthday = bdayText(m.Birthday); m["Last Check-in Day"] = String(m["Last Check-in Day"] || "");
    m["Hockey Day"] = String(m["Hockey Day"] || ""); m.Visits = +m.Visits || 0;
    var t = m["Last Visit"] instanceof Date ? m["Last Visit"].getTime() : 0;
    if (!best || t > best._t) { best = m; best._t = t; }
  });
  return best;
}
function writeMember(m) {
  var sh = tab(TABS.members), h = headers(sh);
  sh.getRange(m._row, 1, 1, h.length).setValues([h.map(function (k) { return m[k] === undefined ? "" : m[k]; })]);
}
function bdayText(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz(), "MM/dd");
  var m = /^(\d{1,2})\/(\d{1,2})/.exec(String(v || ""));
  return m ? ("0" + m[1]).slice(-2) + "/" + ("0" + m[2]).slice(-2) : "";
}
var _settings = null;
function setting(name, dflt) {
  if (!_settings) {
    _settings = {};
    var sh = tab(TABS.settings);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { _settings[String(r[0]).trim()] = r[1]; });
  }
  var v = _settings[name];
  return v === "" || v == null || isNaN(+v) ? dflt : +v;
}
var _rules = null;
function readRules() {
  if (_rules) return _rules;
  var sh = tab(TABS.rewards), back = {};
  Object.keys(TYPE_NAMES).forEach(function (k) { back[TYPE_NAMES[k].toLowerCase()] = k; back[k] = k; });
  _rules = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return r[1] !== "" && r[2] !== ""; })
    .map(function (r) {
      return { on: r[0] === true || String(r[0]).toUpperCase() === "TRUE", type: back[String(r[1]).trim().toLowerCase()] || "",
               n: +r[2] || 0, reward: String(r[3] || ""), message: String(r[4] || "") };
    })
    .filter(function (r) { return r.type; });
  return _rules;
}

/* Reward rules engine. Plain JavaScript with no browser code, so the exact
   same file runs in the Apps Script backend and in the preview/mock mode.

   A rule (one row of the Rewards tab):
     { on: true, type: "every" | "visit" | "birthday" | "birthday-headsup",
       n: 7, reward: "Free HGB Draft Beer", message: "Seventh heaven!" }
     every            reward on every nth visit
     visit            reward only on visit number n
     birthday         reward within n days before/after the birthday, once a year
     birthday-headsup message only, from n days before the birthday until the
                      birthday reward window opens (hidden once claimed)        */
var HGBRules = (function () {
  var DAY = 86400000;
  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  function active(rules, type) {
    return rules.filter(function (r) { return r.on !== false && r.type === type && r.n > 0; });
  }
  function midnight(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function fmt(d) { return MONTHS[d.getMonth()] + " " + d.getDate(); }

  // The birthday occurrence nearest to `today` (last year's, this year's or next year's).
  function nearestBirthday(bday, today) {
    var m = /^(\d{1,2})\/(\d{1,2})/.exec(bday || "");
    if (!m) return null;
    var t = midnight(today), best = null;
    [-1, 0, 1].forEach(function (k) {
      var d = new Date(t.getFullYear() + k, +m[1] - 1, +m[2]);
      if (!best || Math.abs(d - t) < Math.abs(best - t)) best = d;
    });
    return best;
  }

  function fill(text, vars) {
    return String(text || "").replace(/\{(\w+)\}/g, function (all, k) { return k in vars ? vars[k] : all; });
  }

  /* Everything that happens on one check-in.
       visit             the visit number being logged (already counted)
       member            { first, bday: "MM/DD", bdayClaimYear }
     Returns rewards earned now, messages to show, the upcoming rewards and
     bdayClaimYear to save when a birthday reward was given.                   */
  function evaluate(rules, visit, member, today) {
    today = today || new Date();
    var out = { rewards: [], messages: [], upcoming: upcoming(rules, visit, 3), cycle: cycle(rules), bdayClaimYear: null };
    var vars = { first: member.first || "", visit: visit };

    active(rules, "every").forEach(function (r) {
      if (visit % r.n === 0) out.rewards.push({ kind: "every", reward: r.reward, message: fill(r.message, vars) });
    });
    active(rules, "visit").forEach(function (r) {
      if (visit === r.n) out.rewards.push({ kind: "visit", reward: r.reward, message: fill(r.message, vars) });
    });

    var bd = nearestBirthday(member.bday, today);
    if (bd) {
      var days = Math.round((bd - midnight(today)) / DAY);       // + = birthday ahead, - = past
      var claimed = String(member.bdayClaimYear || "") === String(bd.getFullYear());
      var win = 0;
      active(rules, "birthday").forEach(function (r) {
        win = Math.max(win, r.n);
        if (!claimed && Math.abs(days) <= r.n) {
          out.rewards.push({ kind: "birthday", reward: r.reward, message: fill(r.message, vars) });
          out.bdayClaimYear = bd.getFullYear();
          claimed = true;
        }
      });
      active(rules, "birthday-headsup").forEach(function (r) {
        if (!claimed && days > win && days <= r.n) {
          var start = new Date(bd.getTime() - win * DAY), end = new Date(bd.getTime() + win * DAY);
          out.messages.push({ kind: "birthday-headsup",
            message: fill(r.message, { first: vars.first, start: fmt(start), end: fmt(end), days: days }) });
        }
      });
    }
    return out;
  }

  // The next few reward visits after `visit` (each visit listed once).
  function upcoming(rules, visit, count) {
    var list = [], horizon = visit + 400;
    for (var v = visit + 1; v <= horizon && list.length < count; v++) {
      var here = [];
      active(rules, "visit").forEach(function (r) { if (r.n === v) here.push(r.reward); });
      active(rules, "every").forEach(function (r) { if (v % r.n === 0) here.push(r.reward); });
      if (here.length) list.push({ visit: v, rewards: here, inVisits: v - visit });
    }
    return list;
  }

  // Punch-card size: the smallest "every" rule (7 by default).
  function cycle(rules) {
    var ns = active(rules, "every").map(function (r) { return r.n; });
    return ns.length ? Math.min.apply(null, ns) : 7;
  }

  return { evaluate: evaluate, upcoming: upcoming, cycle: cycle, nearestBirthday: nearestBirthday, fill: fill };
})();
if (typeof module !== "undefined") module.exports = HGBRules;
