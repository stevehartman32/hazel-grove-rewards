/* Talks to the Apps Script backend. Until API_URL is filled in, everything
   runs in PREVIEW mode: a pretend database in this browser's localStorage,
   seeded with sample members, so every screen can be tried out safely.     */
var HGB = window.HGB || {};
HGB.BUILD = "20261129-1";
HGB.API_URL = "https://script.google.com/macros/s/AKfycbxhoB6rvipQVK1udYz1VHsZ8YmN2SAMG6EFILrb1tDANDZ-RAw9c9r6yUFurB_adlKcEA/exec";                       // Apps Script web-app URL goes here at launch
HGB.PREVIEW = !HGB.API_URL;
HGB.SITE_URL = "https://rewards.hazelgrovebrewing.com/";   // what the tablet's QR code opens

// Default reward rules (the Rewards tab replaces these once the backend is live).
HGB.DEFAULT_RULES = [
  { on: true, type: "every", n: 7, reward: "Free HGB Draft Beer", message: "Seventh heaven! This one's on us." },
  { on: true, type: "visit", n: 25, reward: "Free HGB Four Pack", message: "25 visits! Take some Hazel Grove home." },
  { on: true, type: "visit", n: 50, reward: "Free HGB Tee Shirt", message: "Half a century of visits. Wear it proud!" },
  { on: true, type: "visit", n: 100, reward: "Free HGB Hoodie", message: "Congrats on 100 visits! Enjoy a free HGB hoodie!" },
  { on: true, type: "birthday", n: 7, reward: "Free HGB Birthday Beer", message: "Happy birthday, {first}! Cheers to you." },
  { on: true, type: "birthday-headsup", n: 30, reward: "", message: "Your birthday's coming up! Visit between {start} and {end} for a free birthday beer." }
];

HGB.store = {
  get: function (k) { try { return JSON.parse(localStorage.getItem("hgb." + k)); } catch (e) { return null; } },
  set: function (k, v) { localStorage.setItem("hgb." + k, JSON.stringify(v)); },
  del: function (k) { localStorage.removeItem("hgb." + k); }
};
HGB.digits = function (s) { return String(s || "").replace(/\D/g, ""); };

/* ---------- the remembered member on this phone ---------- */
HGB.me = function () { return HGB.store.get("me"); };
HGB.remember = function (m) { HGB.store.set("me", { phone: m.phone, first: m.first }); };
HGB.forget = function () { HGB.store.del("me"); HGB.store.del("today"); };

/* ---------- today's check-in, kept on the phone ----------
   A "day" runs 4am to 4am so a late night doesn't count as two days.
   If this phone already checked in today, the check-in page opens straight
   to the punch card (and today's reward ticket, if one was earned) instead of
   asking for the code again. The backend still enforces one per day.     */
HGB.dayKey = function (d) {
  d = new Date((d || new Date()).getTime() - 4 * 3600000);
  return d.getFullYear() + "-" + (d.getMonth() + 1) + "-" + d.getDate();
};
HGB.saveToday = function (r) {
  var prev = HGB.store.get("today");
  // keep the reward from the first check-in of the day if a later screen has none
  var rewards = r.rewards && r.rewards.length ? r.rewards : (prev && prev.day === HGB.dayKey() && prev.phone === r.member.phone ? prev.result.rewards : []);
  HGB.store.set("today", { day: HGB.dayKey(), phone: r.member.phone, result: Object.assign({}, r, { rewards: rewards || [] }) });
};
// Phone hockey: remember on this phone when a member has used today's one bonus shot (display only; the backend decides)
HGB.markHockey = function (phone) { var h = HGB.store.get("hockeyDays") || {}; h[phone] = HGB.dayKey(); HGB.store.set("hockeyDays", h); };
HGB.hockeyUsed = function (phone) { var h = HGB.store.get("hockeyDays") || {}; return h[phone] === HGB.dayKey(); };
HGB.today = function () {
  var t = HGB.store.get("today"), me = HGB.me();
  return t && me && t.phone === me.phone && t.day === HGB.dayKey() ? t.result : null;
};

/* ---------- calls ---------- */
HGB.call = function (action, data) {
  if (HGB.PREVIEW) return Promise.resolve(HGB.mock[action](data || {}));
  // text/plain keeps this a "simple" request, so the browser skips the CORS preflight Apps Script can't answer
  return fetch(HGB.API_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" },
                              body: JSON.stringify({ action: action, data: data || {} }) })
    .then(function (r) { return r.json(); })
    .catch(function () { return { ok: false, error: "network", message: "Can't reach Hazel Grove right now. Check your signal and try again." }; });
};

/* ---------- preview mode ---------- */
HGB.mock = (function () {
  var SAMPLE = [
    { phone: "4125550006", first: "Sam", last: "Sample", email: "sam@example.com", bday: "06/15", visits: 6 },
    { phone: "4125550024", first: "Riley", last: "Regular", email: "riley@example.com", bday: "02/02", visits: 24 },
    { phone: "4125550001", first: "Bea", last: "Birthday", email: "bea@example.com", bday: "", visits: 3 }
  ];
  function db() {
    var d = HGB.store.get("mockdb");
    if (!d) {
      d = {};
      SAMPLE.forEach(function (m) { d[m.phone] = m; });
      // Bea's birthday is always "this week" so the birthday reward can be tried
      var t = new Date(Date.now() + 2 * 86400000);
      d["4125550001"].bday = ("0" + (t.getMonth() + 1)).slice(-2) + "/" + ("0" + t.getDate()).slice(-2);
      HGB.store.set("mockdb", d);
    }
    return d;
  }
  function save(d) { HGB.store.set("mockdb", d); }
  function addVisit(d, m, extra) {
    m.visits += 1;
    var res = HGBRules.evaluate(HGB.DEFAULT_RULES, m.visits, m);
    if (res.bdayClaimYear) m.bdayClaimYear = res.bdayClaimYear;
    save(d);
    return Object.assign({ ok: true, member: { phone: m.phone, first: m.first, visits: m.visits, joined: m.joined },
             visit: m.visits, rewards: res.rewards, messages: res.messages, upcoming: res.upcoming, cycle: res.cycle }, extra || {});
  }
  function games() { return HGB.store.get("mockgames") || {}; }
  function saveGames(g) { HGB.store.set("mockgames", g); }
  function checkedInToday(m) { return m && m.lastDay === HGB.dayKey(); }
  function hasChance(m) { return !!m && m.hockeyDay !== HGB.dayKey(); }     // today's one bonus shot still unused
  var LOBBY_MS = 10 * 60000;          // a game waiting for player 2 expires after 10 minutes

  return {
    // Preview-only code: changes every 10 minutes. The real one is made by the backend with a secret.
    code: function () {
      var slot = Math.floor(Date.now() / 600000), h = 2166136261;
      String(slot).split("").forEach(function (c) { h = Math.imul(h ^ c.charCodeAt(0), 16777619); });
      return { ok: true, code: String(1000 + (Math.abs(h) % 9000)), slot: slot,
               nextChange: (slot + 1) * 600000, minutes: 10 };
    },
    rules: function () { return { ok: true, rules: HGB.DEFAULT_RULES }; },
    register: function (f) {
      var d = db(), phone = HGB.digits(f.phone);
      if (d[phone]) return { ok: false, error: "exists", message: "That number is already a Hazel Grover. Head to Check In!" };
      d[phone] = { phone: phone, first: f.first, last: f.last, email: f.email, bday: f.bday, visits: 0, joined: Date.now() };
      save(d);
      return { ok: true, member: { phone: phone, first: f.first, visits: 0 } };
    },
    feedback: function (f) {
      if (!f.text || String(f.text).trim().length < 2) return { ok: false, error: "empty", message: "Type a little something first. We're all ears!" };
      var list = JSON.parse(localStorage.getItem("hgb.mockFeedback") || "[]");
      list.push({ date: new Date().toISOString(), phone: f.phone || "", name: f.name || "", page: f.page || "", text: f.text });
      localStorage.setItem("hgb.mockFeedback", JSON.stringify(list));
      return { ok: true };
    },
    lookup: function (f) {
      var m = db()[HGB.digits(f.phone)];
      return m ? { ok: true, member: { phone: m.phone, first: m.first, visits: m.visits } }
               : { ok: false, error: "unknown", message: "We couldn't find that number." };
    },
    checkin: function (f) {
      var d = db(), m = d[HGB.digits(f.phone)];
      if (!m) return { ok: false, error: "unknown", message: "We couldn't find that number. New here? Sign up first!" };
      if (String(f.code) !== HGB.mock.code().code && String(f.code) !== "0000")
        return { ok: false, error: "code", message: "That code doesn't match the taproom screen. Give it another look!" };
      m.lastDay = HGB.dayKey();
      return addVisit(d, m);
    },

    /* ---- air hockey: two checked-in members, one phone ----
       newGame:    player 1 (checked in today) opens a game; returns a token for player 2's QR.
                   rematch: pass the last token and player 2 comes along automatically.
       joinGame:   player 2 scans in. Must be a member who checked in today, and not player 1.
       gameStatus: both phones poll this: who joined, who won, and any rematch.
       gameResult: player 1's phone reports the winner; the winner gets a bonus check-in
                   Each player gets ONE bonus chance per day: their first finished game
                   counts, win or lose. After that, games are unlimited practice.
                   (The real backend signs the tokens.)                                         */
    newGame: function (f) {
      var d = db(), host = d[HGB.digits(f.phone)], g = games();
      if (!checkedInToday(host)) return { ok: false, error: "not-checked-in", message: "Check in first, then challenge a friend!" };
      var id = Math.random().toString(36).slice(2, 10) + Date.now().toString(36), prev = f.rematch && g[f.rematch];
      g[id] = { host: host.phone, hostFirst: host.first, day: HGB.dayKey(), created: Date.now(), p2: null, p2First: "", result: null, next: null };
      if (prev && prev.host === host.phone && prev.p2 && prev.result) { g[id].p2 = prev.p2; g[id].p2First = prev.p2First; prev.next = id; }
      saveGames(g);
      return { ok: true, token: id, p2First: g[id].p2First, p1Chance: hasChance(host), p2Chance: g[id].p2 ? hasChance(d[g[id].p2]) : null };
    },
    joinGame: function (f) {
      var d = db(), g = games(), game = g[f.token], phone = HGB.digits(f.phone), m = d[phone];
      if (!game || game.day !== HGB.dayKey() || (!game.p2 && Date.now() - game.created > LOBBY_MS))
        return { ok: false, error: "expired", message: "This game timed out while you were finding your phone. Ask Player 1 to start a fresh one. The puck is waiting!" };
      if (phone === game.host) return { ok: false, error: "self", message: "That's your own game! Hand this QR to a friend who's checked in today. Every hero needs a rival." };
      if (game.p2 && game.p2 !== phone) return { ok: false, error: "full", message: "Somebody beat you to Player 2! Cheer them on, then call next game." };
      if (!m) return { ok: false, error: "unknown", host: game.hostFirst, message: "New challenger! Grab a free Hazel Grover account and you're in." };
      if (!checkedInToday(m)) return { ok: false, error: "not-checked-in", first: m.first, host: game.hostFirst, message: "Almost there, " + m.first + "! Check in with today's code from the taproom screen and you're in the game." };
      game.p2 = phone; game.p2First = m.first; saveGames(g);
      return { ok: true, host: game.hostFirst, member: { phone: m.phone, first: m.first }, p2Chance: hasChance(m) };
    },
    gameStatus: function (f) {
      var game = games()[f.token], d = db();
      if (!game) return { ok: false, error: "expired" };
      return { ok: true, p2First: game.p2First, joined: !!game.p2, result: game.result, next: game.next, hostFirst: game.hostFirst,
               p1Chance: hasChance(d[game.host]), p2Chance: game.p2 ? hasChance(d[game.p2]) : null,
               expired: !game.p2 && Date.now() - game.created > LOBBY_MS };
    },
    gameResult: function (f) {
      var g = games(), game = g[f.token], d = db();
      if (!game || !game.p2 || game.host !== HGB.digits(f.phone)) return { ok: false, error: "game", message: "Hmm, that game got lost. Start a new one!" };
      if (game.result) return Object.assign({ ok: true }, game.result);
      var h = d[game.host], p2 = d[game.p2], m = f.winner === 1 ? h : p2;
      var res = { winner: f.winner, winnerFirst: m.first, p1Chance: hasChance(h), p2Chance: hasChance(p2) };
      res.counted = f.winner === 1 ? res.p1Chance : res.p2Chance;           // did the winner still have today's shot?
      // this game uses up today's shot for anyone who still had one, win or lose
      if (res.p1Chance) h.hockeyDay = HGB.dayKey();
      if (res.p2Chance) p2.hockeyDay = HGB.dayKey();
      if (res.counted) res.bonus = addVisit(d, m, { bonus: true }); else save(d);
      game.result = res; saveGames(g);
      return Object.assign({ ok: true }, res);
    },
    reset: function () { HGB.store.del("mockdb"); HGB.store.del("mockgames"); HGB.forget(); return { ok: true }; }
  };
})();
window.HGB = HGB;
