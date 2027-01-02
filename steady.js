/*
 * Chrome slows down the clocks of a page in the background, and can put the page to sleep. A worker's clock is not slowed, so the clocks
 * of a second and longer run there; an open lock tells Chrome that the page is at work. Nothing is read or sent here.
 */
(function () {
  'use strict';
  try {
    var si = window.setInterval.bind(window), st = window.setTimeout.bind(window), ci = window.clearInterval.bind(window), ct = window.clearTimeout.bind(window), jobs = new Map(), n = 1e9;
    var code = 'var t={};onmessage=function(e){var m=e.data;if(m.off){clearInterval(t[m.id]);clearTimeout(t[m.id]);delete t[m.id];return}t[m.id]=(m.every?setInterval:setTimeout)(function(){postMessage(m.id)},m.ms)}';
    var w = new Worker(URL.createObjectURL(new Blob([code], { type: 'text/javascript' }))), live = false;
    w.onmessage = function (e) { var j = jobs.get(e.data); if (!j) return; if (!j.every) jobs.delete(e.data); j.f.apply(null, j.a); };
    w.onerror = function () { live = false; window.setInterval = si; window.setTimeout = st; };
    var make = function (every, old) { return function (f, ms) { var a = [].slice.call(arguments, 2); if (typeof f !== 'function' || !(ms >= 1000)) return old.apply(window, arguments); var id = ++n; jobs.set(id, { f: f, a: a, every: every }); w.postMessage({ id: id, ms: ms, every: every }); return id; }; };
    var stop = function (old) { return function (id) { if (jobs.has(id)) { jobs.delete(id); w.postMessage({ id: id, off: 1 }); } else old(id); }; };
    window.setInterval = make(true, si); window.setTimeout = make(false, st); window.clearInterval = stop(ci); window.clearTimeout = stop(ct);
    if (navigator.locks) navigator.locks.request('shift-at-work-' + Math.random(), { mode: 'shared' }, function () { return new Promise(function () {}); }).catch(function () {});
  } catch (e) { /* the usual clocks stay */ }
})();
