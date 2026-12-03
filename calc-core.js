/* Slide Size Calculator maths.
 *
 * Pure functions, no DOM, shared by index.html and tests/calc-core.test.js.
 *
 *   SSCalc.ratioLabel(w, h)        -> clean ratio label for any two positive numbers
 *   SSCalc.fitSlide(ratio)         -> slide size that PowerPoint will accept for a ratio
 *   SSCalc.analyseDeck(wIn, hIn)   -> reverse engineer a slide size back towards pixels
 *
 * PowerPoint limits every slide side to between 1in and 56in (2.54cm to 142.24cm),
 * so the widest slide it can make is 56:1 and the tallest is 1:56.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.SSCalc = factory();
}(typeof self !== 'undefined' ? self : this, function () {
'use strict';

var CM_PER_IN = 2.54;
var ANCHOR_IN = 7.5;      /* 19.05cm, the height the calculator anchors to */
var MIN_IN = 1;
var MAX_IN = 56;
var EPS = 1e-9;

/* A ratio is called "about p:q" when it is within this of a simple fraction. */
var APPROX_TOL = 1e-3;
var SIMPLE_MAX = 32;      /* largest term allowed in an "about" ratio */

/* Continued fraction convergents of x, simplest first. */
function convergents(x, maxQ, maxP) {
  var out = [];
  var p0 = 0, q0 = 1, p1 = 1, q1 = 0;
  var v = x;
  for (var i = 0; i < 40; i++) {
    var a = Math.floor(v + 1e-12);
    var p2 = a * p1 + p0, q2 = a * q1 + q0;
    if (q2 > maxQ || p2 > maxP) break;
    if (p2 > 0) out.push([p2, q2]);
    p0 = p1; q0 = q1; p1 = p2; q1 = q2;
    var frac = v - a;
    if (frac < 1e-10) break;
    v = 1 / frac;
    if (Math.abs(p2 / q2 - x) / x < 1e-12) break;
  }
  return out;
}

function trimNum(n, dp) {
  return n.toFixed(dp).replace(/\.?0+$/, '');
}

/* Label a ratio from the real values, never from rounded ones.
   Returns { ratio, text, approx, p, q, offPct, decimalText }.
   text is null when no sensible whole-number ratio exists. */
function ratioLabel(w, h) {
  var x = w / h;
  if (x < 1) {
    /* Portrait. Work it out landscape and turn the answer round. */
    var f = ratioLabel(h, w);
    var t = f.p; f.p = f.q; f.q = t;
    if (f.text) f.text = (f.approx ? '\u2248 ' : '') + f.p + ':' + f.q;
    f.offPct = f.approx ? (x / (f.p / f.q) - 1) * 100 : 0;
    f.decimalText = x >= 0.1 ? (f.approx ? x.toFixed(4) : x.toFixed(2)) + ':1' : '1:' + f.ratio.toFixed(2);
    f.ratio = x;
    return f;
  }
  var list = convergents(x, 1000, 99999);
  var near = null, exact = null;
  for (var i = 0; i < list.length; i++) {
    var err = Math.abs(list[i][0] / list[i][1] - x) / x;
    if (!near && err <= APPROX_TOL) near = list[i];
    if (!exact && err <= EPS) { exact = list[i]; break; }
  }
  var pick = null, approx = false;
  if (near && exact && near[0] === exact[0] && near[1] === exact[1]) {
    pick = exact;
  } else if (near && Math.max(near[0], near[1]) <= SIMPLE_MAX) {
    pick = near; approx = true;
  } else if (exact) {
    pick = exact;
  }
  var res = { ratio: x, text: null, approx: false, p: null, q: null, offPct: 0 };
  if (pick) {
    res.p = pick[0]; res.q = pick[1]; res.approx = approx;
    res.text = (approx ? '≈ ' : '') + pick[0] + ':' + pick[1];
    if (approx) res.offPct = (x / (pick[0] / pick[1]) - 1) * 100;
  }
  /* An "about" ratio shows more decimals so the difference is visible. */
  res.decimalText = (approx ? x.toFixed(4) : x.toFixed(2)) + ':1';
  return res;
}

/* Slide size PowerPoint will accept for a ratio.
   status: ok            7.5in high, the normal anchor
           width-capped  wider than 56in at 7.5in high, so pinned at 56in wide
           height-capped narrower than 1in at 7.5in high, so pinned at 56in high
           too-wide      beyond 56:1, cannot be one slide
           too-tall      beyond 1:56, cannot be one slide
   For too-wide and too-tall, sections is how many equal slides it takes and
   the returned size is the size of each of those. */
function fitSlide(ratio) {
  var r = { ratio: ratio, status: 'ok', sections: 1, sectionRatio: ratio };
  var wIn = ANCHOR_IN * ratio, hIn = ANCHOR_IN;
  if (wIn > MAX_IN + EPS) {
    wIn = MAX_IN; hIn = MAX_IN / ratio; r.status = 'width-capped';
    if (hIn < MIN_IN - EPS) {
      r.status = 'too-wide';
      r.sections = Math.ceil(ratio / (MAX_IN / MIN_IN) - EPS);
      r.sectionRatio = ratio / r.sections;
      var s = fitSlide(r.sectionRatio);
      wIn = s.wIn; hIn = s.hIn;
    }
  } else if (wIn < MIN_IN - EPS) {
    hIn = MAX_IN; wIn = MAX_IN * ratio; r.status = 'height-capped';
    if (wIn < MIN_IN - EPS) {
      r.status = 'too-tall';
      r.sections = Math.ceil((1 / ratio) / (MAX_IN / MIN_IN) - EPS);
      r.sectionRatio = ratio * r.sections;
      var t = fitSlide(r.sectionRatio);
      wIn = t.wIn; hIn = t.hIn;
    }
  }
  r.wIn = wIn; r.hIn = hIn;
  r.wCm = wIn * CM_PER_IN; r.hCm = hIn * CM_PER_IN;
  return r;
}

var PRESETS = [
  { w: 40 / 3, h: 7.5, name: 'PowerPoint Widescreen (16:9) default' },
  { w: 10, h: 7.5, name: 'PowerPoint Standard (4:3) default' },
  { w: 10, h: 5.625, name: 'PowerPoint On-screen Show (16:9)' },
  { w: 10, h: 6.25, name: 'PowerPoint On-screen Show (16:10)' }
];
var COMMON_H = [720, 1080, 1200, 1440, 2160];
var COMMON_W = [1920, 3840, 5760, 7680, 9600, 11520];

function nearInt(v, tol) {
  var n = Math.round(v);
  return n > 0 && Math.abs(v - n) <= tol ? n : null;
}

/* Reverse engineer a slide size.
   wIn, hIn  slide size in inches
   tolIn     how far the given numbers may be from the stored ones, in inches.
             Tiny for a size read from a file, half the last typed digit otherwise. */
function analyseDeck(wIn, hIn, tolIn) {
  if (!(tolIn > 0)) tolIn = 1e-5;
  var out = {
    wIn: wIn, hIn: hIn, wCm: wIn * CM_PER_IN, hCm: hIn * CM_PER_IN,
    label: ratioLabel(wIn, hIn),
    px96: { w: wIn * 96, h: hIn * 96 },
    pt72: { w: wIn * 72, h: hIn * 72 },
    flags: [], canvases: [], preset: null, match96: null, match72: null
  };
  var near = function (a, b) { return Math.abs(a - b) <= tolIn + 1e-7; };

  out.outOfBounds = wIn > MAX_IN + tolIn || hIn > MAX_IN + tolIn || wIn < MIN_IN - tolIn || hIn < MIN_IN - tolIn;
  out.pinnedW = near(wIn, MAX_IN);
  out.pinnedH = near(hIn, MAX_IN);
  out.anchored = near(hIn, ANCHOR_IN);
  for (var i = 0; i < PRESETS.length; i++) {
    if (near(wIn, PRESETS[i].w) && near(hIn, PRESETS[i].h)) { out.preset = PRESETS[i].name; break; }
  }

  /* Whole pixels at 96 or 72 per inch mean the size was probably typed as pixels.
     Coarsely typed numbers have to land almost dead on a whole pixel to count. */
  var pxTol = function (t) { return t <= 0.25 ? t : 0.02; };
  var tol96 = pxTol(tolIn * 96 + 1e-4), tol72 = pxTol(tolIn * 72 + 1e-4);
  var w96 = nearInt(out.px96.w, tol96), h96 = nearInt(out.px96.h, tol96);
  if (w96 && h96) out.match96 = { w: w96, h: h96 };
  var w72 = nearInt(out.pt72.w, tol72), h72 = nearInt(out.pt72.h, tol72);
  if (w72 && h72) out.match72 = { w: w72, h: h72 };

  if (out.outOfBounds) out.flags.push('Outside PowerPoint’s limits of 2.54cm to 142.24cm a side, so this is not a size PowerPoint can hold.');
  if (out.preset) out.flags.push('This is the ' + out.preset + ' size, so it says nothing about the screen.');
  if (out.pinnedW || out.pinnedH) {
    out.flags.push('The ' + (out.pinnedW ? 'width' : 'height') + ' is pinned at PowerPoint’s 142.24cm maximum, so the deck was scaled to fit. Only the ratio survives.');
  } else if (out.anchored && !out.preset) {
    out.flags.push('The height is the standard 19.05cm, so the deck was sized for a ratio and not for a pixel count.');
  } else if (out.match96 && !out.preset) {
    out.flags.push('Matches ' + out.match96.w + ' × ' + out.match96.h + ' typed as pixels at 96 per inch, a likely native size.');
  } else if (out.match72 && !out.preset) {
    out.flags.push('Matches ' + out.match72.w + ' × ' + out.match72.h + ' points at 72 per inch, a likely native size on Mac or from Keynote.');
  }
  if (out.label.approx) {
    out.flags.push('Not exactly ' + out.label.p + ':' + out.label.q + '. Out by ' + Math.abs(out.label.offPct).toFixed(3) + '%, about ' +
      trimNum(Math.abs(out.label.offPct) / 100 * 1080, 2) + 'px on a 1080 high canvas.');
  }

  /* Whole-pixel canvases at the clean ratio, on common heights and widths. */
  if (out.label.p) {
    var p = out.label.p, q = out.label.q, seen = {}, list = [];
    var add = function (w, h, native) {
      if (w !== Math.round(w) || h !== Math.round(h) || w < 1 || h < 1) return;
      var k = w + 'x' + h;
      if (seen[k]) { if (native) seen[k].native = true; return; }
      seen[k] = { w: w, h: h, native: !!native };
      list.push(seen[k]);
    };
    if (out.match96 && out.match96.w * q === out.match96.h * p) add(out.match96.w, out.match96.h, true);
    COMMON_H.forEach(function (h) { add(h * p / q, h); });
    COMMON_W.forEach(function (w) { add(w, w * q / p); });
    list.sort(function (a, b) { return a.w - b.w || a.h - b.h; });
    out.canvases = list.slice(0, 12);
  }
  return out;
}

/* The other pixel dimension for a known one, on the clean ratio when there is one. */
function solveKnown(label, knownW, knownH) {
  var r = label.p ? label.p / label.q : label.ratio;
  if (knownW > 0) return { w: knownW, h: knownW / r };
  if (knownH > 0) return { w: knownH * r, h: knownH };
  return null;
}

/* Half the last typed digit, as a tolerance. "28.452" gives 0.0005. */
function typedTolerance(str) {
  var m = /^\s*\d*\.(\d+)\s*$/.exec(String(str));
  if (m) return 0.5 * Math.pow(10, -m[1].length);
  if (/^\s*\d+\s*$/.test(String(str))) return 0.5;
  return 0.0005;   /* an expression such as 4/3 */
}

function fmtPx(v) {
  return Math.abs(v - Math.round(v)) < 0.005 ? String(Math.round(v)) : v.toFixed(2);
}

return {
  CM_PER_IN: CM_PER_IN, ANCHOR_IN: ANCHOR_IN, MIN_IN: MIN_IN, MAX_IN: MAX_IN,
  ratioLabel: ratioLabel, fitSlide: fitSlide, analyseDeck: analyseDeck,
  solveKnown: solveKnown, typedTolerance: typedTolerance, fmtPx: fmtPx, trimNum: trimNum
};
}));
