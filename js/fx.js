/* Shared visual bits for both looks: punch marks, the VW bug, toasts,
   visit-number jokes, the logo easter egg. Retro-only: pixel burst. */
(function () {
  var HGB = window.HGB = window.HGB || {};
  var RETRO = window.HGB_THEME === "retro";
  var reduced = matchMedia("(prefers-reduced-motion: reduce)").matches;
  var params = new URLSearchParams(location.search);
  HGB.RETRO = RETRO;

  /* ---------- punch-card marks: the round HGB monogram ----------
     state: filled | empty | prize | prize-filled                      */
  var MARKS = RETRO
    ? { filled: "px-mono-sage.png", empty: "px-mono-dim.png", prize: "px-mono-outline-yellow.png", "prize-filled": "px-mono-yellow.png" }
    : { filled: "monogram-knockout-sage.svg", empty: "monogram-sage.svg", prize: "monogram-yellow.svg", "prize-filled": "monogram-knockout-yellow.svg" };
  HGB.mark = function (state) { return '<img class="mark" src="assets/' + MARKS[state] + '" alt="">'; };
  HGB.seal = function () { return '<img class="seal" src="assets/' + (RETRO ? "px-bug.png" : "monogram-green.svg") + '" alt="">'; };

  /* ---------- toast ---------- */
  HGB.toast = function (text, ms) {
    var t = document.querySelector(".toast");
    if (!t) { t = document.createElement("div"); t.className = "toast"; document.body.appendChild(t); }
    t.textContent = text; t.classList.add("show");
    clearTimeout(t._h); t._h = setTimeout(function () { t.classList.remove("show"); }, ms || 3200);
  };

  /* ---------- visit-number jokes ---------- */
  var QUIPS = {
    1: "Welcome to the crew!", 7: "Lucky number seven!", 13: "Lucky 13. Spooky, but lucky.",
    21: "Visit 21: officially legal around here.", 42: "The answer to life, the universe and everything.",
    50: "Half a hundred!", 69: "Nice.", 77: "Double sevens!", 99: "99 bottles of beer on the wall...",
    100: "Triple digits!", 111: "Make a wish!", 123: "Easy as 1, 2, 3.", 150: "150. Legendary.",
    200: "Two hundred. We should name a beer after you.", 365: "A whole year's worth of visits!",
    404: "Visit not found... just kidding, it counted.", 500: "Five hundred. We bow to you."
  };
  var RETRO_QUIPS = { 1: "PLAYER 1 HAS ENTERED THE GAME", 7: "LEVEL 7 COMPLETE!", 42: "THE ANSWER TO EVERYTHING", 99: "99 BOTTLES OF BEER ON THE WALL",
                      100: "NEW HIGH SCORE!", 404: "VISIT NOT FOUND... JK" };
  HGB.quip = function (v) {
    if (RETRO) return RETRO_QUIPS[v] || (v % 7 === 0 ? "LEVEL " + (v / 7) + " COMPLETE!" : (QUIPS[v] || "").toUpperCase());
    return QUIPS[v] || "";
  };

  /* ---------- the VW bug ---------- */
  function ensureBug() {
    var bug = document.getElementById("bug");
    if (bug) return bug;
    bug = document.createElement("div"); bug.id = "bug"; bug.setAttribute("aria-hidden", "true");
    bug.innerHTML = RETRO
      ? '<div class="car"><img src="assets/px-bug.png" alt=""></div>'
      : '<div class="shadow"></div><div class="car"><img class="body" src="assets/vw-bug.webp" alt=""><img class="badge" src="assets/badge-door-green.svg" alt="">' +
        '<img class="rim rear" src="assets/wheel-rear.webp" alt=""><img class="rim front" src="assets/wheel-front.webp" alt=""></div>';
    document.body.appendChild(bug);
    return bug;
  }
  var driving = false;
  // Drives left to right across the screen. ms = trip length. Returns a promise.
  HGB.driveBug = function (ms, opts) {
    opts = opts || {};
    if (reduced || driving || document.hidden) return Promise.resolve(false);
    driving = true;
    var bug = ensureBug(), w = bug.getBoundingClientRect().width || 200;
    ms = ms || (RETRO ? 5200 : 4200);
    bug.style.visibility = "visible";
    var from = -w * 1.05, to = innerWidth + w * .05, ease = RETRO ? "steps(" + Math.round(ms / 90) + ")" : "cubic-bezier(.35,.1,.6,1)";
    var move = bug.animate([{ transform: "translateX(" + from + "px)" }, { transform: "translateX(" + to + "px)" }], { duration: ms, easing: ease });
    if (!RETRO) {
      var turn = (to - from) / (158 / 1756 * w) * 180 / Math.PI;      // wheels roll exactly as far as the car goes
      bug.querySelectorAll(".rim").forEach(function (r) {
        r.animate([{ transform: "rotate(0)" }, { transform: "rotate(" + turn + "deg)" }], { duration: ms, easing: ease });
      });
      bug.querySelector(".car").animate([{ transform: "translateY(0)" }, { transform: "translateY(-1.5px) rotate(-.4deg)" }, { transform: "translateY(0)" }],
                                        { duration: 900, iterations: Math.ceil(ms / 900), easing: "ease-in-out" });
    } else {
      bug.querySelector(".car").animate([{ transform: "translateY(0)" }, { transform: "translateY(-3px)" }, { transform: "translateY(0)" }],
                                        { duration: 360, iterations: Math.ceil(ms / 360), easing: "steps(2)" });
    }
    if (opts.onMid) setTimeout(opts.onMid, ms * (opts.midAt || .5));
    return move.finished.then(function () { bug.style.visibility = "hidden"; driving = false; return true; });
  };

  /* ---------- retro: blocky pixel burst ---------- */
  HGB.burst = function (opts) {
    if (!RETRO || reduced) return;
    opts = opts || {};
    var c = document.getElementById("fx");
    if (!c) { c = document.createElement("canvas"); c.id = "fx"; document.body.appendChild(c); }
    var px = 6, w = c.width = Math.ceil(innerWidth / px), h = c.height = Math.ceil(innerHeight / px), ctx = c.getContext("2d");
    var cols = ["#EFCB69", "#E2493E", "#D9DBB2", "#307055", "#F7EFE2"], ps = [];
    for (var i = 0; i < 90; i++) {
      var a = Math.random() * 6.28, v = 1 + Math.random() * 3;
      ps.push({ x: w * (opts.x || .5), y: h * (opts.y || .4), vx: Math.cos(a) * v, vy: Math.sin(a) * v - 1.5, c: cols[i % cols.length] });
    }
    var n = 0;
    (function tick() {
      ctx.clearRect(0, 0, w, h);
      ps.forEach(function (p) { p.vy += .12; p.x += p.vx; p.y += p.vy; ctx.fillStyle = p.c; ctx.fillRect(Math.round(p.x), Math.round(p.y), 1, 1); });
      if (++n < 70) setTimeout(tick, 40); else ctx.clearRect(0, 0, w, h);       // ~25 fps on purpose: choppy is the point
    })();
  };

  /* ---------- easter egg: tap the logo 7 times ---------- */
  HGB.tapEgg = function (els) {
    var taps = 0, timer;
    (els && els.length != null ? Array.from(els) : [els]).forEach(function (el) {
      if (!el) return;
      el.addEventListener("click", function () {
        taps++; clearTimeout(timer); timer = setTimeout(function () { taps = 0; }, 1500);
        if (taps === 7) {
          taps = 0;
          if (RETRO) { HGB.burst({ y: .2 }); HGB.toast("CHEAT CODE ACCEPTED: +1 THIRST"); }
          else HGB.toast("You found the secret tap. Beep beep!");
          HGB.driveBug();
        }
      });
    });
  };

  /* ---------- retro wording: elements with data-retro="..." swap their text ---------- */
  HGB.retroText = function (root) {
    if (!RETRO) return;
    (root || document).querySelectorAll("[data-retro]").forEach(function (el) { el.textContent = el.getAttribute("data-retro"); });
  };
  HGB.retroText();

  /* ---------- tickers: text scrolls right to left and repeats after 4 spaces ----------
     <div class="marquee" data-text="..."></div>. Retro look only; the brand look and
     reduced-motion phones get the plain text. Call again after changing data-text. */
  HGB.marquee = function (el) {
    var text = el.getAttribute("data-text") || "";
    el.innerHTML = "";
    var span = document.createElement("span"); el.appendChild(span);
    if (!RETRO || reduced) { span.textContent = text; el.classList.add("still"); return; }
    if (!el.offsetParent) { span.textContent = text; return; }        // hidden right now: HGB.marquees() again when shown
    var unit = text + "    ";
    span.textContent = unit;
    var unitW = span.getBoundingClientRect().width || 1, boxW = el.getBoundingClientRect().width || innerWidth;
    var copies = Math.max(1, Math.ceil(boxW / unitW));                 // enough copies to cover the box
    var half = new Array(copies + 1).join(unit);
    span.textContent = half + half;                                   // two identical halves: slide one half's width, loop
    span.style.animationDuration = (unitW * copies / 45) + "s";        // ~45px per second, whatever the length
  };
  HGB.marquees = function (root) { (root || document).querySelectorAll(".marquee[data-text]").forEach(HGB.marquee); };
  function initMarquees() { HGB.marquees(); }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initMarquees); else initMarquees();
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(initMarquees);   // re-measure once the pixel font loads
  var mqTimer; addEventListener("resize", function () { clearTimeout(mqTimer); mqTimer = setTimeout(initMarquees, 200); });

  /* ---------- misc ---------- */
  HGB.esc = function (s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); };
  HGB.ordinal = function (n) { var s = ["th", "st", "nd", "rd"], v = n % 100; return n + (s[(v - 20) % 10] || s[v] || s[0]); };
  HGB.previewFlag = function () {
    if (!HGB.PREVIEW || params.get("embed")) return;
    var f = document.createElement("div"); f.className = "preview-flag"; f.textContent = "PREVIEW"; document.body.appendChild(f);
  };
  // perks text shared by home and tablet
  HGB.perkList = function (rules) {
    return (rules || []).filter(function (x) { return x.on !== false && x.type !== "birthday-headsup"; }).map(function (x) {
      if (x.type === "every") return { n: RETRO ? "x" + x.n : HGB.ordinal(x.n), what: x.reward, when: "Every " + HGB.ordinal(x.n) + " visit" };
      if (x.type === "visit") return { n: RETRO ? "#" + x.n : HGB.ordinal(x.n), what: x.reward, when: "On your " + HGB.ordinal(x.n) + " visit" };
      return { n: RETRO ? "B-DAY" : "B-Day", what: x.reward, when: "Within " + x.n + " days of your birthday, once a year" };
    });
  };
})();
