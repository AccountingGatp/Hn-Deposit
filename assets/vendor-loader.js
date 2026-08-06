/*
 * vendor-loader.js — loads scripts in order, trying each local path first and
 * falling back to a pinned CDN copy if the local file 404s.
 *
 * Why: vendor/xlsx.full.min.js and vendor/exceljs.min.js are ~1.8MB combined —
 * too large for some one-shot static deploy pipelines to accept inline. Hosts
 * that include the vendor/ folder (GitHub Pages, any static host, local use)
 * get fully offline behavior with zero network calls. Hosts that only deploy
 * the small app files transparently fall back to the CDN copy — pinned to the
 * exact same version/build (byte-identical to what's vendored here) so
 * behavior never differs.
 */
(function (root) {
  'use strict';

  var CDN_FALLBACK = {
    'vendor/xlsx.full.min.js': 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
    'vendor/exceljs.min.js': 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js',
  };

  function loadOne(src, done) {
    var el = document.createElement('script');
    el.src = src;
    el.onload = function () { done(true); };
    el.onerror = function () {
      var fallback = CDN_FALLBACK[src];
      if (!fallback) { console.error('Could not load script:', src); done(false); return; }
      console.warn('Local "' + src + '" not found — loading the same version from CDN instead.');
      var cdnEl = document.createElement('script');
      cdnEl.src = fallback;
      cdnEl.onload = function () { done(true); };
      cdnEl.onerror = function () { console.error('Could not load script from local path or CDN:', src, fallback); done(false); };
      document.head.appendChild(cdnEl);
    };
    document.head.appendChild(el);
  }

  // Loads `sources` strictly in order (each fully loaded before the next starts),
  // then calls `allDone`. Keeps UMD-style global scripts working without modules.
  function loadSequence(sources, allDone) {
    var i = 0;
    function next() {
      if (i >= sources.length) { allDone(); return; }
      loadOne(sources[i++], next);
    }
    next();
  }

  root.GATPLoadScripts = loadSequence;
})(typeof window !== 'undefined' ? window : this);
