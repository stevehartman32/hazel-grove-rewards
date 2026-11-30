/* HGB Air Hockey: two players, one phone. Player 1 (the checked-in member)
   holds the bottom end, Player 2 the top. Drag your paddle with a thumb;
   both can play at once (multi-touch). The puck is the HGB monogram.
   First to 3 goals wins.

   HGBHockey.play({ p1: "SAM", toWin: 3 }) -> Promise resolving to 1, 2, or 0 (quit). */
var HGBHockey = (function () {
  var W = 240, H = 420;                 // low-res playfield, scaled up with crisp pixels
  var WALL = 6, GOAL = 100;             // wall thickness, goal mouth width
  var PUCK_R = 13, PAD_R = 19, MAX_V = 520, FRICTION = 0.35, PUCK_SPEED = 1.25;   // px, px/s, fraction of speed lost per second, puck pace multiplier
  var COL = { bg: "#0D0C0B", wall: "#6E7062", line: "#2c2a25", p1: "#D9DBB2", p2: "#E2493E", yellow: "#EFCB69", cream: "#F7EFE2" };

  function play(opts) {
    opts = opts || {};
    var toWin = opts.toWin || 3;
    return new Promise(function (resolve) {
      /* ---------- DOM ---------- */
      var wrap = document.createElement("div");
      wrap.className = "hockey";
      wrap.innerHTML =
        '<div class="hk-bar hk-top"><span>P2 · ' + String(opts.p2 || "PLAYER 2").toUpperCase() + '</span><button class="hk-x" aria-label="Quit">X</button></div>' +
        '<canvas width="' + W + '" height="' + H + '"></canvas>' +
        '<div class="hk-bar hk-bottom"><span>P1 · ' + String(opts.p1 || "PLAYER 1").toUpperCase() + '</span><button class="hk-mute" aria-label="Sound">SND ON</button></div>';
      document.body.appendChild(wrap);
      document.body.classList.add("hk-open");
      var cv = wrap.querySelector("canvas"), ctx = cv.getContext("2d");
      var puckImg = new Image(); puckImg.src = "assets/px-mono-yellow.png";

      /* ---------- sound: tiny square-wave bleeps ---------- */
      var ac = null, muted = false;
      try { ac = new (window.AudioContext || window.webkitAudioContext)(); } catch (e) {}
      function beep(freq, ms, vol) {
        if (!ac || muted) return;
        var o = ac.createOscillator(), g = ac.createGain();
        o.type = "square"; o.frequency.value = freq; g.gain.value = vol || .05;
        o.connect(g); g.connect(ac.destination); o.start();
        g.gain.exponentialRampToValueAtTime(.0001, ac.currentTime + ms / 1000); o.stop(ac.currentTime + ms / 1000 + .02);
      }
      wrap.querySelector(".hk-mute").onclick = function (e) { muted = !muted; e.target.textContent = muted ? "SND OFF" : "SND ON"; };

      /* ---------- state ---------- */
      var p1 = { x: W / 2, y: H - 60, vx: 0, vy: 0, tx: W / 2, ty: H - 60 };
      var p2 = { x: W / 2, y: 60, vx: 0, vy: 0, tx: W / 2, ty: 60 };
      var puck = { x: W / 2, y: H / 2, vx: 0, vy: 0 };
      var score = [0, 0, 0], phase = "count", phaseT = 0, msg = "", lastScorer = 0, done = false, hitCool = 0;

      function resetPuck(toward) {        // toward: 1 = bottom player serves... puck starts on the conceding side
        puck.x = W / 2; puck.y = toward === 1 ? H / 2 + 50 : toward === 2 ? H / 2 - 50 : H / 2; puck.vx = puck.vy = 0;
        p1.x = p1.tx = W / 2; p1.y = p1.ty = H - 60; p2.x = p2.tx = W / 2; p2.y = p2.ty = 60;
      }
      resetPuck(0);
      HGBHockey._debug = { puck: puck, p1: p1, p2: p2, score: score, skip: function () { phase = "play"; msg = ""; } };   // for testing only

      /* ---------- input: every finger drives the paddle on its half ---------- */
      var owners = {};
      function toField(e) {
        var r = cv.getBoundingClientRect();
        return { x: (e.clientX - r.left) / r.width * W, y: (e.clientY - r.top) / r.height * H };
      }
      function onDown(e) {
        if (e.target.closest("button")) return;
        e.preventDefault();
        if (ac && ac.state === "suspended") ac.resume();
        var p = toField(e); owners[e.pointerId] = p.y > H / 2 ? p1 : p2; onMove(e);
      }
      function onMove(e) {
        var pad = owners[e.pointerId]; if (!pad) return;
        e.preventDefault();
        var p = toField(e); pad.tx = p.x; pad.ty = p.y;
      }
      function onUp(e) { delete owners[e.pointerId]; }
      wrap.addEventListener("pointerdown", onDown);
      wrap.addEventListener("pointermove", onMove);
      wrap.addEventListener("pointerup", onUp);
      wrap.addEventListener("pointercancel", onUp);

      function clampPad(pad, top) {
        var minY = top ? WALL + PAD_R : H / 2 + PAD_R, maxY = top ? H / 2 - PAD_R : H - WALL - PAD_R;
        pad.tx = Math.max(WALL + PAD_R, Math.min(W - WALL - PAD_R, pad.tx));
        pad.ty = Math.max(minY, Math.min(maxY, pad.ty));
      }

      /* ---------- physics (fixed small steps so fast hits don't tunnel) ---------- */
      function step(dt) {
        [[p1, false], [p2, true]].forEach(function (a) {
          var pad = a[0]; clampPad(pad, a[1]);
          var nx = pad.x + (pad.tx - pad.x) * Math.min(1, dt * 30), ny = pad.y + (pad.ty - pad.y) * Math.min(1, dt * 30);
          pad.vx = (nx - pad.x) / dt; pad.vy = (ny - pad.y) / dt; pad.x = nx; pad.y = ny;
        });
        if (phase !== "play") return;

        puck.x += puck.vx * dt * PUCK_SPEED; puck.y += puck.vy * dt * PUCK_SPEED;
        var f = Math.pow(1 - FRICTION, dt); puck.vx *= f; puck.vy *= f;

        // side walls
        if (puck.x < WALL + PUCK_R) { puck.x = WALL + PUCK_R; puck.vx = Math.abs(puck.vx) * .9; beep(300, 40); }
        if (puck.x > W - WALL - PUCK_R) { puck.x = W - WALL - PUCK_R; puck.vx = -Math.abs(puck.vx) * .9; beep(300, 40); }
        // end walls, with a goal mouth in the middle
        var inMouth = Math.abs(puck.x - W / 2) < GOAL / 2 - 2;
        if (!inMouth) {
          if (puck.y < WALL + PUCK_R) { puck.y = WALL + PUCK_R; puck.vy = Math.abs(puck.vy) * .9; beep(300, 40); }
          if (puck.y > H - WALL - PUCK_R) { puck.y = H - WALL - PUCK_R; puck.vy = -Math.abs(puck.vy) * .9; beep(300, 40); }
        } else {
          // goal posts: bounce off the corners of the mouth
          [W / 2 - GOAL / 2, W / 2 + GOAL / 2].forEach(function (px) {
            [WALL, H - WALL].forEach(function (py) {
              var dx = puck.x - px, dy = puck.y - py, d = Math.hypot(dx, dy);
              if (d < PUCK_R && d > 0) {
                var nx = dx / d, ny = dy / d, vn = puck.vx * nx + puck.vy * ny;
                puck.x = px + nx * PUCK_R; puck.y = py + ny * PUCK_R;
                if (vn < 0) { puck.vx -= 1.8 * vn * nx; puck.vy -= 1.8 * vn * ny; }
              }
            });
          });
          if (puck.y < -PUCK_R) return goal(1);           // into the top goal: player 1 scores
          if (puck.y > H + PUCK_R) return goal(2);
        }

        // paddles
        [p1, p2].forEach(function (pad) {
          var dx = puck.x - pad.x, dy = puck.y - pad.y, d = Math.hypot(dx, dy), min = PUCK_R + PAD_R;
          if (d < min) {
            var nx = d ? dx / d : 0, ny = d ? dy / d : (pad === p1 ? -1 : 1);
            puck.x = pad.x + nx * min; puck.y = pad.y + ny * min;
            var rvx = puck.vx - pad.vx, rvy = puck.vy - pad.vy, vn = rvx * nx + rvy * ny;
            if (vn < 0) { puck.vx -= 1.9 * vn * nx; puck.vy -= 1.9 * vn * ny; }
            if (hitCool <= 0) { beep(pad === p1 ? 520 : 440, 50, .06); hitCool = .08; }
          }
        });
        var sp = Math.hypot(puck.vx, puck.vy);
        if (sp > MAX_V) { puck.vx *= MAX_V / sp; puck.vy *= MAX_V / sp; }
        hitCool -= dt;
      }

      function goal(who) {
        score[who]++; lastScorer = who;
        beep(880, 90, .07); setTimeout(function () { beep(1175, 160, .07); }, 100);
        if (score[who] >= toWin) { phase = "over"; phaseT = 0; msg = String((who === 1 ? opts.p1 : opts.p2) || "P" + who).toUpperCase().slice(0, 10) + " WINS!"; finish(who); return; }
        phase = "goal"; phaseT = 0; msg = "GOAL!";
      }

      /* ---------- drawing ---------- */
      function disc(x, y, r, color) { ctx.fillStyle = color; ctx.beginPath(); ctx.arc(Math.round(x), Math.round(y), r, 0, 6.2832); ctx.fill(); }
      function text(s, x, y, size, color, flip) {
        ctx.save(); ctx.translate(x, y); if (flip) ctx.rotate(Math.PI);
        ctx.font = size + 'px "Press Start 2P", monospace'; ctx.fillStyle = color; ctx.textAlign = "center"; ctx.textBaseline = "middle";
        ctx.fillText(s, 0, 0); ctx.restore();
      }
      function draw() {
        ctx.imageSmoothingEnabled = false;
        ctx.fillStyle = COL.bg; ctx.fillRect(0, 0, W, H);
        // center line + circle (dashed, pixel style)
        ctx.fillStyle = COL.line;
        for (var x = WALL; x < W - WALL; x += 8) ctx.fillRect(x, H / 2 - 1, 4, 2);
        ctx.strokeStyle = COL.line; ctx.lineWidth = 2; ctx.setLineDash([4, 4]); ctx.beginPath(); ctx.arc(W / 2, H / 2, 34, 0, 6.2832); ctx.stroke(); ctx.setLineDash([]);
        // creases
        ctx.beginPath(); ctx.arc(W / 2, 0, 50, 0, Math.PI); ctx.stroke(); ctx.beginPath(); ctx.arc(W / 2, H, 50, Math.PI, 0); ctx.stroke();
        // walls with goal mouths
        ctx.fillStyle = COL.wall;
        ctx.fillRect(0, 0, WALL, H); ctx.fillRect(W - WALL, 0, WALL, H);
        ctx.fillRect(0, 0, W / 2 - GOAL / 2, WALL); ctx.fillRect(W / 2 + GOAL / 2, 0, W / 2 - GOAL / 2, WALL);
        ctx.fillRect(0, H - WALL, W / 2 - GOAL / 2, WALL); ctx.fillRect(W / 2 + GOAL / 2, H - WALL, W / 2 - GOAL / 2, WALL);
        ctx.fillStyle = COL.p2; ctx.fillRect(W / 2 - GOAL / 2, 0, GOAL, 2);
        ctx.fillStyle = COL.p1; ctx.fillRect(W / 2 - GOAL / 2, H - 2, GOAL, 2);
        // scores, each readable from its own end
        text(String(score[2]), W - 22, H / 2 - 18, 12, COL.p2, true);
        text(String(score[1]), W - 22, H / 2 + 18, 12, COL.p1, false);
        // paddles: ring + knob
        [[p1, COL.p1], [p2, COL.p2]].forEach(function (a) {
          disc(a[0].x, a[0].y, PAD_R, a[1]); disc(a[0].x, a[0].y, PAD_R - 5, COL.bg); disc(a[0].x, a[0].y, 7, a[1]);
        });
        // puck: the HGB monogram
        if (phase !== "over" || lastScorer === 0) {
          if (puckImg.complete && puckImg.naturalWidth) ctx.drawImage(puckImg, Math.round(puck.x - PUCK_R), Math.round(puck.y - PUCK_R), PUCK_R * 2, PUCK_R * 2);
          else disc(puck.x, puck.y, PUCK_R, COL.yellow);
        }
        // messages, shown to both ends
        if (msg) {
          var blinkOn = Math.floor(phaseT * 4) % 2 === 0 || phase === "count";
          if (blinkOn) { text(msg, W / 2, H / 2 + 60, 14, COL.yellow, false); text(msg, W / 2, H / 2 - 60, 14, COL.yellow, true); }
        }
      }

      /* ---------- loop ---------- */
      var last = performance.now(), raf;
      function frame(now) {
        raf = requestAnimationFrame(frame);
        var dt = Math.min(.05, (now - last) / 1000); last = now;
        phaseT += dt;
        if (phase === "count") {
          var n = 3 - Math.floor(phaseT);
          var m = n > 0 ? String(n) : "GO!";
          if (m !== msg) beep(n > 0 ? 440 : 880, 120, .05);
          msg = m;
          if (phaseT > 3.6) { phase = "play"; msg = ""; }
        } else if (phase === "goal" && phaseT > 1.4) {
          resetPuck(lastScorer === 1 ? 2 : 1); phase = "play"; msg = "";
        }
        var steps = 4;
        for (var i = 0; i < steps; i++) step(dt / steps);
        draw();
      }
      raf = requestAnimationFrame(frame);

      function close(result) {
        if (done) return; done = true;
        cancelAnimationFrame(raf);
        wrap.remove(); document.body.classList.remove("hk-open");
        if (ac) ac.close();
        resolve(result);
      }
      function finish(who) {
        // play a little victory jingle, let the banner blink, then hand back
        [523, 659, 784, 1047].forEach(function (f, i) { setTimeout(function () { beep(f, 140, .06); }, 200 + i * 150); });
        setTimeout(function () { close(who); }, 2400);
      }
      wrap.querySelector(".hk-x").onclick = function () { if (confirm("Quit the game? No bonus for anyone.")) close(0); };
    });
  }
  return { play: play };
})();
