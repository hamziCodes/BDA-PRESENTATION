/* Group 8 web deck — renders PPTX shapes and Morph-animates between slides,
   mirroring the PowerPoint Morph slideshow: shared shapes (title, kicker,
   signal dot, progress line, cards, definition strips, rings, bars) glide,
   resize and recolour into their next position; new shapes rise in staggered;
   leaving shapes fade away. */
(function () {
  'use strict';
  var SLIDES = window.SLIDES || [];
  var stage = document.getElementById('stage');
  var $ = function (id) { return document.getElementById(id); };
  var reduced = matchMedia('(prefers-reduced-motion: reduce)').matches;
  var MORPH_MS = reduced ? 0 : 1650; /* slow, PowerPoint-Morph pace */
  var EASE = 'cubic-bezier(.6,.05,.2,1)';
  var cur = 0, layer = null, animating = false;

  /* Shapes that should morph into each other across slides, by role.
     PowerPoint does this for !!-named shapes; we extend it to the deck's
     repeating families (cards, definition strips, rings, bars, arrows). */
  function morphKey(name) {
    var m;
    if (/^(title|subtitle|kicker|kicker_bar|progress_track|!!progress|!!signal|foot_l|foot_r)$/.test(name)) return name;
    if ((m = name.match(/^(?:ty|c)?ring(\d)$/))) return 'ring' + m[1];
    if ((m = name.match(/^(?:ty|c)?bar(\d)$/))) return 'bar' + m[1];
    if (/^!!signal_big/.test(name)) return 'signal_big';
    if (/^def_/.test(name)) return /_t$/.test(name) ? 'deftext' : 'defbox';
    if (/^(insight|cases|question|stat_extra|kpi_note|chart_note|ctrl_note|leak)$/.test(name)) return 'defbox';
    if (/^(insight_t|cases_t|question_t|stat_extra_t|leak_t)$/.test(name)) return 'deftext';
    if ((m = name.match(/^(?:loop|stream|pipe|layer|quad|lesson|stat|gloss|tflow|aloop|node)(\d)(.*)$/)))
      return 'card' + m[1] + m[2];
    if (/(_a\d|join\d|la\d|route\d)(_head|_h)?$/.test(name)) return null;
    return null; // no morph partner: entrance/exit animation instead
  }

  function textOf(shape) {
    if (!shape.paras) return '';
    return shape.paras.map(function (p) {
      return p.runs.map(function (r) { return r.t; }).join('');
    }).join('\n');
  }

  function buildText(shape) {
    var tx = document.createElement('div');
    tx.className = 'tx';
    tx.style.justifyContent = shape.middle ? 'center' : 'flex-start';
    shape.paras.forEach(function (p) {
      var el = document.createElement('p');
      el.style.textAlign = p.align;
      el.style.lineHeight = p.lh;
      el.style.marginBottom = p.after + 'px';
      p.runs.forEach(function (r) {
        var s = document.createElement('span');
        s.textContent = r.t;
        s.dataset.fs = r.size;
        s.style.fontSize = r.size + 'px';
        s.style.color = r.color;
        s.style.fontWeight = r.bold ? 700 : 400;
        s.style.fontStyle = r.italic ? 'italic' : 'normal';
        s.style.fontFamily = r.mono
          ? "'Consolas','SF Mono',monospace"
          : "'Calibri','Carlito','Segoe UI',Arial,sans-serif";
        el.appendChild(s);
      });
      tx.appendChild(el);
    });
    return tx;
  }

  function buildShape(shape) {
    var el = document.createElement('div');
    el.className = 'shape';
    el.dataset.name = shape.name;
    el.dataset.key = morphKey(shape.name) || '';
    el._shape = shape;
    if (/ring\d$/.test(shape.name)) el.classList.add('ring');
    if (/^!!signal/.test(shape.name)) el.classList.add('signal-dot');
    if (shape.name === 'phone') el.classList.add('floaty');
    if (shape.kind === 'line') {
      el.style.left = shape.x + 'px';
      el.style.top = shape.y + 'px';
      el.style.width = shape.length + 'px';
      el.style.height = shape.lw + 'px';
      el.style.background = shape.dash
        ? 'repeating-linear-gradient(90deg,' + shape.fill + ' 0 8px,transparent 8px 14px)'
        : shape.fill;
      el.style.transform = 'rotate(' + shape.ang + 'deg)';
      el.style.transformOrigin = '0 50%';
      return el;
    }
    el.style.left = shape.x + 'px';
    el.style.top = shape.y + 'px';
    el.style.width = shape.w + 'px';
    el.style.height = shape.h + 'px';
    if (shape.fill) el.style.background = shape.fill;
    if (shape.border) el.style.border = shape.bw + 'px solid ' + shape.border;
    el.style.borderRadius = (shape.w <= 16 && shape.h >= 36) || (shape.h <= 16 && shape.w >= 60 && /_bar$/.test(shape.name))
      ? '999px' : shape.radius;
    if (shape.clip) el.style.clipPath = shape.clip;
    if (shape.rot) el.style.transform = 'rotate(' + shape.rot + 'deg)';
    if (shape.paras) el.appendChild(buildText(shape));
    return el;
  }

  function geom(el) {
    var s = el._shape;
    return s.kind === 'line'
      ? { x: s.x, y: s.y, w: s.length, h: s.lw, ang: s.ang }
      : { x: s.x, y: s.y, w: s.w, h: s.h, ang: s.rot || 0 };
  }


  function parseColor(c) {
    if (!c) return null;
    var m = c.match(/rgba?\(([^)]+)\)/);
    if (m) { var v = m[1].split(',').map(Number); return [v[0], v[1], v[2], v.length > 3 ? v[3] : 1]; }
    m = c.match(/^#([0-9a-f]{6})$/i);
    if (m) { var n = parseInt(m[1], 16); return [n >> 16 & 255, n >> 8 & 255, n & 255, 1]; }
    return null;
  }
  function lerp(a, b, t) { return a + (b - a) * t; }
  function lerpColor(a, b, t) {
    if (!a || !b) return null;
    return 'rgba(' + a.map(function (v, i) {
      return i < 3 ? Math.round(lerp(v, b[i], t)) : lerp(v, b[i], t).toFixed(3);
    }).join(',') + ')';
  }
  function avgFont(shape) {
    if (!shape.paras) return 0;
    var sum = 0, n = 0;
    shape.paras.forEach(function (p) { p.runs.forEach(function (r) { sum += r.size; n++; }); });
    return n ? sum / n : 0;
  }
  function easeMorph(t) { return t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2; }

  /* Tween one matched shape with real geometry (left/top/width/height) and
     interpolated font size, so text never squashes the way transform
     scaling does. This is what makes it feel like PowerPoint Morph. */
  function tweenMorph(el, prev) {
    var a = geom(prev), b = geom(el);
    var fillA = parseColor(prev._shape.fill), fillB = parseColor(el._shape.fill);
    var bordA = parseColor(prev._shape.border), bordB = parseColor(el._shape.border);
    var radA = parseFloat(prev._shape.radius) || 0, radB = parseFloat(el._shape.radius) || 0;
    var radPct = /%/.test(prev._shape.radius || '') || /%/.test(el._shape.radius || '');
    var fontA = avgFont(prev._shape), fontB = avgFont(el._shape);
    var fontRatio = (fontA && fontB) ? fontA / fontB : 1;
    var spans = el.querySelectorAll('.tx span');
    var isLine = el._shape.kind === 'line';
    var start = null;
    function frame(ts) {
      if (!start) start = ts;
      var t = Math.min(1, (ts - start) / MORPH_MS);
      var e = easeMorph(t);
      el.style.left = lerp(a.x, b.x, e) + 'px';
      el.style.top = lerp(a.y, b.y, e) + 'px';
      if (el._shape.radius === '50%') {
        var d = lerp(a.w, b.w, e);
        el.style.width = d + 'px'; el.style.height = d + 'px';
      } else {
        el.style.width = lerp(a.w, b.w, e) + 'px';
        el.style.height = lerp(a.h, b.h, e) + 'px';
      }
      if (isLine || a.ang || b.ang)
        el.style.transform = 'rotate(' + lerp(a.ang, b.ang, e) + 'deg)';
      if (fillA && fillB) el.style.background = lerpColor(fillA, fillB, e);
      if (bordA && bordB) el.style.borderColor = lerpColor(bordA, bordB, e);
      if (!radPct) el.style.borderRadius = lerp(radA, radB, e) + 'px';
      if (fontRatio !== 1 && spans.length) {
        var mult = lerp(fontRatio, 1, e);
        spans.forEach(function (sp) {
          sp.style.fontSize = (parseFloat(sp.dataset.fs) * mult) + 'px';
        });
      }
      if (t < 1 && el.isConnected) requestAnimationFrame(frame);
      else {
        el.style.left = b.x + 'px'; el.style.top = b.y + 'px';
        el.style.width = b.w + 'px'; el.style.height = b.h + 'px';
        if (el._shape.fill) el.style.background = el._shape.fill;
        if (el._shape.border) el.style.borderColor = el._shape.border;
        el.style.borderRadius = el._shape.radius;
        spans.forEach(function (sp) { sp.style.fontSize = sp.dataset.fs + 'px'; });
      }
    }
    /* paint the starting geometry immediately to avoid a one-frame flash */
    el.style.left = a.x + 'px'; el.style.top = a.y + 'px';
    el.style.width = a.w + 'px'; el.style.height = a.h + 'px';
    requestAnimationFrame(frame);
  }

  function renderLayer(idx) {
    var slide = SLIDES[idx];
    var div = document.createElement('div');
    div.className = 'layer';
    div.style.cssText = 'position:absolute;inset:0;background:' + slide.bg;
    slide.shapes.forEach(function (s) { div.appendChild(buildShape(s)); });
    return div;
  }

  /* The Morph itself: FLIP every matched shape from its old geometry/style
     to its new one; stagger entrances; fade exits. */
  function morphTo(idx, dir) {
    var next = renderLayer(idx);
    next.style.zIndex = 2;
    stage.appendChild(next);
    document.body.style.background = SLIDES[idx].bg;
    var old = layer;
    Array.prototype.forEach.call(stage.querySelectorAll('.layer'), function (l) {
      if (l !== next && l !== old) l.remove();
    });
    layer = next;
    if (!old || !MORPH_MS) {
      if (old) old.remove();
      return;
    }
    animating = true;
    var oldByKey = {};
    Array.prototype.forEach.call(old.children, function (el) {
      if (el.dataset.key && !oldByKey[el.dataset.key]) oldByKey[el.dataset.key] = el;
    });
    var matchedOld = new Set();
    var enterDelay = 140;
    Array.prototype.forEach.call(next.children, function (el) {
      var key = el.dataset.key;
      var prev = key ? oldByKey[key] : null;
      if (prev && !matchedOld.has(prev)) {
        matchedOld.add(prev);
        tweenMorph(el, prev);
        /* text crossfade when the words change mid-morph, like Morph does */
        var oldText = textOf(prev._shape), newText = textOf(el._shape);
        var tx = el.querySelector('.tx');
        if (tx && oldText && newText && oldText !== newText) {
          var ghost = prev.querySelector('.tx');
          if (ghost) {
            var g = ghost.cloneNode(true);
            g.classList.add('ghost');
            el.appendChild(g);
            g.animate([{ opacity: 1 }, { opacity: 0 }],
              { duration: MORPH_MS * 0.42, easing: 'ease-in-out', fill: 'forwards' })
              .onfinish = function () { g.remove(); };
          }
          tx.animate([{ opacity: 0 }, { opacity: 0, offset: 0.3 }, { opacity: 1 }],
            { duration: MORPH_MS, easing: 'ease-in-out', fill: 'backwards' });
        }
      } else {
        /* entrance: rise + fade, staggered in reading order;
           bars grow, arrows draw themselves */
        var name = el.dataset.name;
        var frames, origin = '50% 50%';
        if (/bar\d$/.test(name)) {
          frames = [{ transform: 'scaleY(0)', opacity: 0 }, { transform: 'scaleY(1)', opacity: 1 }];
          origin = '50% 100%';
        } else if (el._shape.kind === 'line') {
          frames = [{ transform: 'rotate(' + el._shape.ang + 'deg) scaleX(0)', opacity: 0 },
                    { transform: 'rotate(' + el._shape.ang + 'deg) scaleX(1)', opacity: 1 }];
          origin = '0 50%';
        } else if (/_head$|_h$/.test(name)) {
          var rot = el._shape.rot || 0;
          frames = [{ transform: 'rotate(' + rot + 'deg) scale(0)', opacity: 0 },
                    { transform: 'rotate(' + rot + 'deg) scale(1)', opacity: 1 }];
        } else {
          frames = [{ transform: 'translateY(20px) scale(.985)', opacity: 0 },
                    { transform: 'translateY(0) scale(1)', opacity: 1 }];
        }
        el.style.transformOrigin = origin;
        el.animate(frames, {
          duration: 700, delay: enterDelay, easing: EASE, fill: 'backwards'
        });
        enterDelay = Math.min(enterDelay + 34, 540);
      }
    });
    /* exits: unmatched old shapes fade/shrink away under the new layer */
    old.style.zIndex = 1;
    Array.prototype.forEach.call(old.children, function (el) {
      if (matchedOld.has(el)) {
        el.animate([{ opacity: 1 }, { opacity: 0 }],
          { duration: 420, easing: 'ease-in-out', fill: 'forwards' });
      } else {
        var erot = el._shape.kind === 'line' ? el._shape.ang : (el._shape.rot || 0);
        el.animate([
          { transform: 'translateY(0) rotate(' + erot + 'deg) scale(1)', opacity: 1 },
          { transform: 'translateY(' + (dir >= 0 ? -18 : 18) + 'px) rotate(' + erot + 'deg) scale(.97)', opacity: 0 }
        ], { duration: 750, easing: 'ease-in-out', fill: 'forwards' });
      }
    });
    setTimeout(function () { old.remove(); animating = false; }, MORPH_MS + 60);
  }


  function crossfadeTo(idx) {
    var next = renderLayer(idx);
    next.style.zIndex = 2;
    next.style.opacity = '0';
    stage.appendChild(next);
    document.body.style.background = SLIDES[idx].bg;
    var old = layer;
    layer = next;
    Array.prototype.forEach.call(stage.querySelectorAll('.layer'), function (l) {
      if (l !== next && l !== old) l.remove();
    });
    next.animate([{ opacity: 0, transform: 'scale(1.012)' },
                  { opacity: 1, transform: 'scale(1)' }],
      { duration: reduced ? 0 : 650, easing: 'ease-in-out', fill: 'forwards' })
      .onfinish = function () { next.style.opacity = '1'; };
    if (old) setTimeout(function () { old.remove(); }, reduced ? 0 : 700);
  }

  /* ---------- navigation & chrome ---------- */
  var channel = ('BroadcastChannel' in window) ? new BroadcastChannel('bda-deck') : null;
  function show(n, opts) {
    opts = opts || {};
    n = Math.max(0, Math.min(SLIDES.length - 1, n));
    var dir = n >= cur ? 1 : -1;
    var changed = n !== cur || !layer;
    var jump = Math.abs(n - cur) > 1 && !!layer;
    cur = n;
    if (changed && jump) crossfadeTo(cur);
    else if (changed) morphTo(cur, dir);
    $('counter').textContent = (cur + 1) + ' / ' + SLIDES.length;
    $('notesCounter').textContent = (cur + 1) + ' / ' + SLIDES.length;
    document.title = (cur + 1) + '. ' + SLIDES[cur].title + ' — Group 8';
    stage.setAttribute('aria-label', 'Slide ' + (cur + 1) + ': ' + SLIDES[cur].title);
    if (!opts.keepHash) history.replaceState(null, '', '#'+(cur + 1));
    renderNotes();
    markGrid();
    if (channel && !opts.remote) channel.postMessage({ slide: cur });
  }
  var next = function () { show(cur + 1); };
  var prev = function () { show(cur - 1); };
  if (channel) channel.onmessage = function (e) {
    if (e.data && typeof e.data.slide === 'number') show(e.data.slide, { remote: true });
  };

  function fit() {
    var notesW = (notesOpen() && innerWidth > 820 &&
      !document.body.classList.contains('notes-only')) ? 452 : 0;
    var availW = innerWidth - notesW;
    var availH = innerHeight - 86; /* control bar strip */
    var s = Math.min(availW / 1600, availH / 900);
    stage.style.transform = 'scale(' + s + ')';
    $('wrap').style.paddingRight = notesW + 'px';
    $('wrap').style.paddingBottom = '86px';
  }
  addEventListener('resize', fit);
  addEventListener('orientationchange', function () { setTimeout(fit, 60); });
  fit();

  /* ---------- speaker notes (explicit open/close only) ---------- */

  /* Speaker notes as scannable bullets: presenter line, say-this script
     split into one bullet per sentence, key numbers/names/tools bolded so
     eyes can jump straight to them on stage. */
  var KEY_TERMS = ['Kafka','Hadoop','Spark','NoSQL','Teradata','SAS','Ericsson',
    'Telenor','Airtel','CRM','NOC','EDW','churn score','churn','control group',
    'leakage','drift','telemetry','latency','feature','MTTR','petabytes','PB',
    'logistic regression','root cause','Jazz','Verizon'];
  function escHtml(t) {
    return t.replace(/[&<>"]/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
    });
  }
  function boldKeys(t) {
    var out = escHtml(t);
    out = out.replace(/(\d[\d,.]*\s?(?:%|million|billion|PB|GB|seconds?|minutes?|variables|records|customers|towers|radios)?\+?)/g,
      '<strong>$1</strong>');
    KEY_TERMS.forEach(function (term) {
      out = out.replace(new RegExp('\\b(' + term.replace(/ /g, '\\s') + ')\\b', 'g'),
        '<strong>$1</strong>');
    });
    out = out.replace(/&quot;([^&]{3,60})&quot;/g, '<strong>&quot;$1&quot;</strong>');
    return out;
  }
  function formatNotes(raw) {
    if (!raw) return '<p class="note-empty">(No notes for this slide.)</p>';
    var html = '';
    raw.split(/\n+/).forEach(function (line) {
      line = line.trim();
      if (!line) return;
      var m = line.match(/^(PRESENTER|SAY|TRANSITION|SOURCE|SOURCES|TIMING|NOTE|CUT|IF ASKED)[:\s-]*(.*)$/i);
      var label = m ? m[1].toUpperCase() : null;
      var body = m ? m[2] : line;
      if (label === 'PRESENTER') {
        html += '<div class="note-presenter">' + boldKeys(body) + '</div>';
        return;
      }
      if (label) html += '<div class="note-label">' + label + '</div>';
      var protectedBody = body.replace(/(\d)\.(\d)/g, '$1\u0001$2');
      var sentences = (protectedBody.match(/[^.!?]+[.!?]+["']?|[^.!?]+$/g) || [body])
        .map(function (x) { return x.replace(/\u0001/g, '.'); });
      html += '<ul class="note-bullets">';
      sentences.forEach(function (sen) {
        sen = sen.trim().replace(/^["']|["']$/g, '');
        if (sen) html += '<li>' + boldKeys(sen) + '</li>';
      });
      html += '</ul>';
    });
    return html;
  }

  function renderNotes() {
    $('notesTitle').textContent = 'Slide ' + (cur + 1) + ' — speaker notes';
    $('notesSub').textContent = SLIDES[cur].title;
    $('notesBody').innerHTML = formatNotes(SLIDES[cur].notes);
    $('notesBody').scrollTop = 0;
    $('notesNext').textContent = cur + 1 < SLIDES.length
      ? 'Next: ' + (cur + 2) + '. ' + SLIDES[cur + 1].title
      : 'Last slide.';
  }
  function notesOpen() { return $('notes').classList.contains('open'); }
  function toggleNotes(force) {
    var open = force !== undefined ? force : !notesOpen();
    $('notes').classList.toggle('open', open);
    $('notes').setAttribute('aria-hidden', String(!open));
    $('btnNotes').classList.toggle('on', open);
    $('btnNotes').setAttribute('aria-expanded', String(open));
    $('notesScrim').classList.toggle('on', open && !document.body.classList.contains('notes-only'));
    document.body.classList.toggle('notes-open', open);
    if (open) renderNotes();
    fit();
  }
  $('btnNotes').onclick = function () { toggleNotes(); };
  $('notesClose').onclick = function () { toggleNotes(false); };
  $('notesScrim').onclick = function () { toggleNotes(false); };
  $('notesPrev').onclick = prev;
  $('notesNextBtn').onclick = next;
  $('notesFont').onclick = function () {
    var big = $('notesBody').classList.toggle('big');
    $('notesFont').textContent = big ? 'A−' : 'A+';
  };

  /* ---------- overview ---------- */
  var grid = $('grid');
  SLIDES.forEach(function (s, i) {
    var d = document.createElement('button');
    d.className = 'card';
    var thumb = document.createElement('div');
    thumb.className = 'thumb';
    var mini = renderLayer(i);
    mini.style.transformOrigin = '0 0';
    thumb.appendChild(mini);
    d.appendChild(thumb);
    var cap = document.createElement('div');
    cap.innerHTML = '<div class="n">SLIDE ' + (i + 1) + '</div><div class="t"></div>';
    cap.querySelector('.t').textContent = s.title;
    d.appendChild(cap);
    requestAnimationFrame(function () {
      var w = thumb.clientWidth || 240;
      mini.style.transform = 'scale(' + (w / 1600) + ')';
    });
    d.onclick = function () { show(i); toggleOverview(false); };
    grid.appendChild(d);
  });
  function markGrid() {
    Array.prototype.forEach.call(grid.children, function (c, i) {
      c.classList.toggle('cur', i === cur);
    });
  }
  function toggleOverview(force) {
    var open = force !== undefined ? force : !$('overview').classList.contains('open');
    $('overview').classList.toggle('open', open);
    if (open) markGrid();
  }
  $('btnOverview').onclick = function () { toggleOverview(); };
  $('overviewClose').onclick = function () { toggleOverview(false); };
  $('overview').onclick = function (e) { if (e.target.id === 'overview') toggleOverview(false); };

  /* ---------- timer / fullscreen / blackout / laser ---------- */
  var timerOn = false, elapsed = 0, tick = null, laserOn = false;
  function fmt(s) {
    return String(Math.floor(s / 60)).padStart(2, '0') + ':' + String(s % 60).padStart(2, '0');
  }
  $('btnTimer').onclick = function () {
    timerOn = !timerOn;
    $('btnTimer').classList.toggle('on', timerOn);
    if (timerOn) tick = setInterval(function () { $('timer').textContent = fmt(++elapsed); }, 1000);
    else clearInterval(tick);
  };
  $('btnTimer').ondblclick = function () { elapsed = 0; $('timer').textContent = '00:00'; };
  function toggleFull() {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen().catch(function () {});
  }
  $('btnFull').onclick = toggleFull;
  $('btnNext').onclick = next;
  $('btnPrev').onclick = prev;
  $('zoneR').onclick = next;
  $('zoneL').onclick = prev;
  $('blackout').onclick = function () { $('blackout').style.display = 'none'; };

  addEventListener('keydown', function (e) {
    var k = e.key;
    if (['ArrowRight', 'ArrowDown', 'PageDown', ' '].indexOf(k) >= 0) { e.preventDefault(); next(); }
    else if (['ArrowLeft', 'ArrowUp', 'PageUp'].indexOf(k) >= 0) { e.preventDefault(); prev(); }
    else if (k === 'Home') show(0);
    else if (k === 'End') show(SLIDES.length - 1);
    else if (k === 'n' || k === 'N') toggleNotes();
    else if (k === 'o' || k === 'O') toggleOverview();
    else if (k === 'Escape') { toggleOverview(false); toggleNotes(false); }
    else if (k === 'f' || k === 'F') toggleFull();
    else if (k === 'b' || k === 'B') {
      var b = $('blackout'); b.className = '';
      b.style.display = b.style.display === 'block' ? 'none' : 'block';
    } else if (k === 'w' || k === 'W') {
      var w = $('blackout'); w.className = 'white';
      w.style.display = w.style.display === 'block' ? 'none' : 'block';
    } else if (k === 'l' || k === 'L') {
      laserOn = !laserOn;
      $('laser').style.display = laserOn ? 'block' : 'none';
      document.body.style.cursor = laserOn ? 'none' : '';
    } else if (/^[0-9]$/.test(k)) {
      var n = parseInt(k, 10);
      if (n >= 1 && n <= SLIDES.length) show(n - 1);
    }
  });

  /* touch: horizontal swipe changes slide (works in notes view too,
     vertical scrolling of notes is untouched) */
  var tx = null, ty = null;
  addEventListener('touchstart', function (e) {
    tx = e.touches[0].clientX; ty = e.touches[0].clientY;
  }, { passive: true });
  addEventListener('touchend', function (e) {
    if (tx === null) return;
    var dx = e.changedTouches[0].clientX - tx;
    var dy = e.changedTouches[0].clientY - ty;
    if (Math.abs(dx) > 55 && Math.abs(dx) > Math.abs(dy) * 1.4) {
      if (dx < 0) next(); else prev();
    }
    tx = ty = null;
  }, { passive: true });

  setTimeout(function () { $('help').classList.add('gone'); }, 6000);
  addEventListener('mousemove', function (e) {
    if (laserOn) { $('laser').style.left = e.clientX + 'px'; $('laser').style.top = e.clientY + 'px'; }
    /* control bar stays put; only the hint pill retires itself */
  });

  /* ---------- start ---------- */
  var q = new URLSearchParams(location.search);
  var start = parseInt(location.hash.replace('#', ''), 10);
  show(Number.isFinite(start) ? start - 1 : 0, { keepHash: true });
  if (q.has('notes')) {
    document.body.classList.add('notes-only');
    toggleNotes(true);
  }
  addEventListener('hashchange', function () {
    var n = parseInt(location.hash.replace('#', ''), 10);
    if (Number.isFinite(n) && n - 1 !== cur) show(n - 1, { keepHash: true });
  });
})();
