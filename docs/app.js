// pptx2web viewer — vanilla JS PWA
// Loads index.json from ?src=<dir> (default ./), preloads slides via Service Worker,
// supports PowerPoint-like keyboard shortcuts and offline reload via cache + localStorage.

(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const stage = $("stage");
  const img = $("slide");
  const statusEl = $("status");
  const statusText = $("status-text");
  const hud = $("hud");
  const hudCurrent = $("hud-current");
  const hudTotal = $("hud-total");
  const jump = $("jump");
  const jumpBuf = $("jump-buf");
  const offlineBadge = $("offline");

  const params = new URLSearchParams(location.search);
  const showNumbers = params.get("numbers") === "1";

  let srcUrl;
  let STORAGE_KEY;

  function initSrc(srcParam) {
    srcUrl = new URL(srcParam.endsWith("/") ? srcParam : srcParam + "/", location.href);
    STORAGE_KEY = "pptx2web:" + srcUrl.href + ":currentSlide";
  }

  let manifest = null;       // { count, name }
  let slideUrls = [];        // string[] absolute URLs
  let current = 0;           // 0-based slide index
  let hudTimer = 0;
  let jumpBuffer = "";
  let jumpTimer = 0;

  // ---------- filename padding (mirror converter) ----------
  function padWidth(total) {
    return Math.max(3, String(total).length);
  }
  function slideFilename(prefix, idx1Based, total, ext = "png") {
    const w = padWidth(total);
    return prefix + String(idx1Based).padStart(w, "0") + "." + ext;
  }

  // ---------- status / HUD ----------
  function setStatus(text) {
    statusText.textContent = text;
    statusEl.classList.remove("hidden");
  }
  function hideStatus() {
    statusEl.classList.add("hidden");
  }
  function flashHud() {
    hudCurrent.textContent = String(current + 1);
    hudTotal.textContent = String(slideUrls.length);
    hud.classList.add("show");
    clearTimeout(hudTimer);
    hudTimer = setTimeout(() => hud.classList.remove("show"), 1200);
  }

  // ---------- slide rendering ----------
  function show(index) {
    if (!slideUrls.length) return;
    current = Math.max(0, Math.min(slideUrls.length - 1, index | 0));
    img.src = slideUrls[current];
    img.alt = `Slide ${current + 1} of ${slideUrls.length}`;
    try { localStorage.setItem(STORAGE_KEY, String(current)); } catch (_) {}
    if (showNumbers) flashHud();
    // Aggressively prefetch neighbours (cheap when SW already cached them).
    prefetch(current + 1);
    prefetch(current - 1);
  }
  function next() { show(current + 1); }
  function prev() { show(current - 1); }
  function first() { show(0); }
  function last() { show(slideUrls.length - 1); }

  function prefetch(i) {
    if (i < 0 || i >= slideUrls.length) return;
    const im = new Image();
    im.decoding = "async";
    im.src = slideUrls[i];
  }

  // ---------- jump-to-slide buffer ----------
  function showJump() {
    jumpBuf.textContent = jumpBuffer;
    jump.classList.add("show");
    clearTimeout(jumpTimer);
    jumpTimer = setTimeout(clearJump, 4000);
  }
  function clearJump() {
    jumpBuffer = "";
    jump.classList.remove("show");
  }
  function commitJump() {
    if (!jumpBuffer) return;
    const target = parseInt(jumpBuffer, 10);
    clearJump();
    if (Number.isFinite(target) && target >= 1) {
      show(target - 1);
    }
  }

  // ---------- fullscreen ----------
  function toggleFullscreen() {
    if (document.fullscreenElement) {
      document.exitFullscreen().catch(() => {});
    } else {
      document.documentElement.requestFullscreen().catch(() => {});
    }
  }

  // ---------- cache clear + reload ----------
  async function clearCacheAndReload() {
    setStatus("Clearing cache…");
    try {
      // Delete all pptx2web caches (shell + slides) directly via the Cache API.
      if ("caches" in window) {
        const names = await caches.keys();
        await Promise.all(
          names.filter((n) => n.startsWith("pptx2web-")).map((n) => caches.delete(n))
        );
      }
      // Also ask the SW to check for its own update so the new version activates.
      if ("serviceWorker" in navigator) {
        const reg = await navigator.serviceWorker.getRegistration();
        if (reg) await reg.update();
      }
    } catch (_) {}
    location.reload();
  }

  // ---------- keyboard ----------
  function onKey(e) {
    // Avoid swallowing keys when user is typing in an input (none currently).
    const t = e.target;
    if (t && (t.tagName === "INPUT" || t.tagName === "TEXTAREA" || t.isContentEditable)) return;

    const k = e.key;

    if (k >= "0" && k <= "9") {
      jumpBuffer += k;
      if (jumpBuffer.length > 6) jumpBuffer = jumpBuffer.slice(-6);
      showJump();
      e.preventDefault();
      return;
    }

    if (k === "Enter") {
      if (jumpBuffer) { commitJump(); e.preventDefault(); return; }
      next(); e.preventDefault(); return;
    }

    if (k === "Escape") {
      if (jumpBuffer) { clearJump(); e.preventDefault(); return; }
      // Browser handles Esc to exit fullscreen automatically.
      return;
    }

    if (k === "Backspace") {
      if (jumpBuffer) {
        jumpBuffer = jumpBuffer.slice(0, -1);
        if (jumpBuffer) showJump(); else clearJump();
        e.preventDefault();
        return;
      }
      clearCacheAndReload(); e.preventDefault(); return;
    }

    if (k === "Delete") {
      clearCacheAndReload(); e.preventDefault(); return;
    }

    switch (k) {
      case "ArrowRight":
      case "ArrowDown":
      case "PageDown":
      case " ":
        next(); e.preventDefault(); break;
      case "ArrowLeft":
      case "ArrowUp":
      case "PageUp":
        prev(); e.preventDefault(); break;
      case "Home":
        first(); e.preventDefault(); break;
      case "End":
        last(); e.preventDefault(); break;
      case "f":
      case "F":
        toggleFullscreen(); e.preventDefault(); break;
    }
  }

  // ---------- auto-hide cursor after 1 s of inactivity ----------
  let cursorTimer = null;
  function showCursor() {
    stage.classList.remove("cursor-hidden");
    clearTimeout(cursorTimer);
    cursorTimer = setTimeout(() => stage.classList.add("cursor-hidden"), 1000);
  }
  document.addEventListener("mousemove", showCursor);
  document.addEventListener("mousedown", showCursor);

  // ---------- click → fullscreen ----------
  // Use mouseup on stage; ignore drags.
  let downX = 0, downY = 0;
  stage.addEventListener("mousedown", (e) => { downX = e.clientX; downY = e.clientY; });
  stage.addEventListener("mouseup", (e) => {
    if (Math.hypot(e.clientX - downX, e.clientY - downY) > 4) return;
    toggleFullscreen();
  });

  // ---------- offline indicator ----------
  function updateOnline() {
    offlineBadge.hidden = navigator.onLine;
  }
  window.addEventListener("online", updateOnline);
  window.addEventListener("offline", updateOnline);
  updateOnline();

  // ---------- Service worker registration + pre-cache ----------
  async function registerSW(urlsToCache) {
    if (!("serviceWorker" in navigator)) return;
    try {
      const reg = await navigator.serviceWorker.register("sw.js");
      // Wait for an active worker before posting.
      const sw = reg.active || (await navigator.serviceWorker.ready).active;
      if (sw && urlsToCache.length) {
        sw.postMessage({ type: "PRECACHE", urls: urlsToCache });
      }
    } catch (err) {
      console.warn("SW registration failed:", err);
    }
  }

  // ---------- boot ----------
  async function boot() {
    setStatus("Loading manifest…");
    let res;
    try {
      res = await fetch(new URL("index.json", srcUrl).href, { cache: "no-cache" });
    } catch (e) {
      setStatus("Failed to load index.json (network error). Try reloading once online.");
      return;
    }
    if (!res.ok) {
      setStatus(`Failed to load index.json (HTTP ${res.status}).`);
      return;
    }
    manifest = await res.json();
    if (!manifest || typeof manifest.count !== "number" || typeof manifest.name !== "string") {
      setStatus("index.json is malformed (expected { count, name }).");
      return;
    }
    if (manifest.count <= 0) {
      setStatus("Manifest reports zero slides.");
      return;
    }

    if (manifest.title) {
      document.title = manifest.title;
    }

    slideUrls = [];
    for (let i = 1; i <= manifest.count; i++) {
      const file = slideFilename(manifest.name, i, manifest.count);
      slideUrls.push(new URL(file, srcUrl).href);
    }

    // Restore last slide for this src.
    let restored = 0;
    try {
      const v = parseInt(localStorage.getItem(STORAGE_KEY) || "0", 10);
      if (Number.isFinite(v)) restored = Math.max(0, Math.min(slideUrls.length - 1, v));
    } catch (_) {}

    // Show the first/restored slide right away — don't wait for the SW.
    show(restored);
    hideStatus();

    // Kick off pre-cache in the background.
    registerSW(slideUrls.concat([new URL("index.json", srcUrl).href]));

    // Wire keys after we have a valid deck.
    document.addEventListener("keydown", onKey);
  }

  const rawSrc = params.get("src");
  if (rawSrc) {
    initSrc(rawSrc);
    boot();
  } else {
    const dialog = $("src-dialog");
    dialog.showModal();
    $("src-form").addEventListener("submit", (e) => {
      e.preventDefault();
      const val = $("src-input").value.trim();
      if (!val) return;
      dialog.close();
      initSrc(val);
      const newParams = new URLSearchParams(location.search);
      newParams.set("src", val);
      history.replaceState(null, "", "?" + newParams.toString());
      boot();
    });
  }
})();
