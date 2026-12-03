/* Slide Size Calculator maths tests.
   Run from the repository root with:  node --test tests/calc-core.test.js */
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../calc-core.js');

const cm = v => v / 2.54;
const close = (a, b, tol = 1e-6) => assert.ok(Math.abs(a - b) <= tol, a + ' is not close to ' + b);

/* ---------- ratio label ---------- */

test('exact ratios reduce from the real values', () => {
  assert.equal(C.ratioLabel(1920, 1080).text, '16:9');
  assert.equal(C.ratioLabel(1024, 768).text, '4:3');
  assert.equal(C.ratioLabel(95.25, 19.05).text, '5:1');
  assert.equal(C.ratioLabel(2560, 1080).text, '64:27');
  assert.equal(C.ratioLabel(4096, 2160).text, '256:135');
  assert.equal(C.ratioLabel(14224, 100).text, '3556:25');
  assert.equal(C.ratioLabel(1080, 1920).text, '9:16');
  assert.equal(C.ratioLabel(1080, 1920).decimalText, '0.56:1');
  assert.equal(C.ratioLabel(100, 14224).text, '25:3556');
  assert.equal(C.ratioLabel(100, 14224).decimalText, '1:142.24');
  assert.equal(C.ratioLabel(768, 1366).text, '\u2248 9:16');
});

test('decimal inputs are not rounded to whole numbers first', () => {
  /* The old behaviour rounded 142.24 x 28.452 to 142 x 28 and reported 71:14. */
  const r = C.ratioLabel(142.24, 28.452);
  assert.equal(r.text, '≈ 5:1');
  assert.equal(r.approx, true);
  assert.equal(r.decimalText, '4.9993:1');
  close(r.offPct, -0.014, 0.001);
});

test('near misses of a simple ratio are marked as about', () => {
  const r = C.ratioLabel(1366, 768);
  assert.equal(r.text, '≈ 16:9');
  assert.equal(C.ratioLabel(1920, 1080).approx, false);
  assert.equal(C.ratioLabel(1920, 1080).decimalText, '1.78:1');
});

test('a ratio with no sensible whole-number form gives no label', () => {
  const r = C.ratioLabel(Math.PI * 1000, 997.123);
  assert.equal(r.text, null);
});

/* ---------- fit to PowerPoint ---------- */

test('normal ratios anchor to 19.05cm high', () => {
  const f = C.fitSlide(16 / 9);
  assert.equal(f.status, 'ok');
  close(f.hCm, 19.05); close(f.wCm, 33.8667, 1e-3);
});

test('wide ratios pin to the 142.24cm maximum width', () => {
  const f = C.fitSlide(10);
  assert.equal(f.status, 'width-capped');
  close(f.wCm, 142.24); close(f.hCm, 14.224);
  assert.equal(C.fitSlide(56 / 7.5).status, 'ok');
  assert.equal(C.fitSlide(56).status, 'width-capped');
  close(C.fitSlide(56).hIn, 1);
});

test('beyond 56:1 is split into equal slides', () => {
  const f = C.fitSlide(14224 / 100);
  assert.equal(f.status, 'too-wide');
  assert.equal(f.sections, 3);
  close(f.sectionRatio, 47.4133, 1e-3);
  close(f.wCm, 142.24); close(f.hCm, 3.0, 1e-3);
});

test('tall ratios pin to the 142.24cm maximum height then split', () => {
  const f = C.fitSlide(1 / 10);
  assert.equal(f.status, 'height-capped');
  close(f.wIn, 5.6); close(f.hIn, 56);
  const g = C.fitSlide(100 / 14224);
  assert.equal(g.status, 'too-tall');
  assert.equal(g.sections, 3);
  close(g.hCm, 142.24);
});

/* ---------- from deck ---------- */

test('deck anchored to 19.05cm reads as a ratio, with pixel candidates', () => {
  const d = C.analyseDeck(cm(95.25), cm(19.05), cm(0.005));
  assert.equal(d.label.text, '5:1');
  assert.equal(d.anchored, true);
  assert.equal(d.pinnedW, false);
  close(d.px96.w, 3600, 1e-6); close(d.px96.h, 720, 1e-6);
  close(d.pt72.w, 2700, 1e-6);
  const names = d.canvases.map(c => c.w + 'x' + c.h);
  assert.ok(names.includes('3600x720'));
  assert.ok(names.includes('9600x1920'));
  assert.ok(names.includes('5760x1152'));
});

test('deck pinned at maximum width is flagged as scaled to fit', () => {
  const d = C.analyseDeck(cm(142.24), cm(28.452), cm(0.0005));
  assert.equal(d.pinnedW, true);
  assert.equal(d.label.text, '≈ 5:1');
  assert.equal(d.match96, null);
  assert.ok(d.flags.some(f => /pinned/.test(f)));
  assert.ok(d.flags.some(f => /Not exactly 5:1/.test(f)));
});

test('a size typed as pixels is recognised', () => {
  /* 1920 x 1200 typed into PowerPoint on Windows is 20in x 12.5in. */
  const d = C.analyseDeck(20, 12.5);
  assert.deepEqual(d.match96, { w: 1920, h: 1200 });
  assert.equal(d.label.text, '8:5');
  assert.ok(d.canvases.some(c => c.native && c.w === 1920 && c.h === 1200));
});

test('a coarsely typed size still matches when it lands on whole pixels', () => {
  const d = C.analyseDeck(cm(50.8), cm(28.575), cm(0.05));
  assert.deepEqual(d.match96, { w: 1920, h: 1080 });
});

test('the widescreen default is named', () => {
  const d = C.analyseDeck(12192000 / 914400, 6858000 / 914400);
  assert.match(d.preset, /Widescreen/);
});

test('coarse typed numbers do not claim a pixel match', () => {
  const d = C.analyseDeck(cm(50.8), cm(28.6), cm(0.05));
  assert.equal(d.match96, null);
});

test('known dimension solves the other on the clean ratio', () => {
  const lab = C.ratioLabel(142.24, 28.452);
  const k = C.solveKnown(lab, 0, 1920);
  assert.equal(k.w, 9600);
  const k2 = C.solveKnown(lab, 7680, 0);
  assert.equal(k2.h, 1536);
});

test('typed tolerance follows the digits typed', () => {
  assert.equal(C.typedTolerance('28.452'), 0.0005);
  assert.equal(C.typedTolerance('95.25'), 0.005);
  assert.equal(C.typedTolerance('20'), 0.5);
});
