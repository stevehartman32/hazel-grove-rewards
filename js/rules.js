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
