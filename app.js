/* TeleCue: a browser teleprompter. Plain JavaScript, no build step.
 *
 * Other code (a phone remote, voice-following scroll, ...) can drive the
 * prompter through window.TeleCue, documented at the bottom of this file
 * and in the README.
 */
(() => {
  "use strict";

  const STORE_SCRIPT = "telecue.script";
  const STORE_SETTINGS = "telecue.settings";

  const SPEED_MIN = 1, SPEED_MAX = 20;
  const SIZE_MIN = 16, SIZE_MAX = 160;
  const WIDTH_MIN = 40, WIDTH_MAX = 100;

  const $ = (id) => document.getElementById(id);
  const el = {
    editor: $("editor"), prompter: $("prompter"),
    input: $("script-input"), fileInput: $("file-input"), clearBtn: $("clear-btn"),
    wordCount: $("word-count"), startBtn: $("start-btn"),
    viewport: $("viewport"), text: $("script-text"), progressBar: $("progress-bar"),
    backBtn: $("back-btn"), playBtn: $("play-btn"), restartBtn: $("restart-btn"),
    speed: $("speed"), speedOut: $("speed-out"),
    size: $("size"), sizeOut: $("size-out"),
    width: $("width"), widthOut: $("width-out"),
    mirrorBtn: $("mirror-btn"), flipBtn: $("flip-btn"), fsBtn: $("fs-btn"),
    helpBtn: $("help-btn"), help: $("help"), helpClose: $("help-close"),
    countdown: $("countdown"),
    fileStatus: $("file-status"), fontSelect: $("font-select"), fontInput: $("font-input"),
    countdownToggle: $("countdown-toggle"),
    customFonts: $("custom-fonts"), fontList: $("font-list"),
    dirSelect: $("dir-select"), spacingSelect: $("spacing-select"), boldToggle: $("bold-toggle"),
  };

  // Animate through the window that currently holds the prompter, so scrolling
  // keeps running if #prompter is moved into a pop-out (Picture-in-Picture) window.
  const raf = (f) => (el.viewport.ownerDocument.defaultView || window).requestAnimationFrame(f);

  const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));

  function defaultFontSize() {
    const w = window.innerWidth;
    if (w < 600) return 36;   // phone
    if (w < 1100) return 48;  // tablet, small laptop
    return 64;                // laptop, desktop
  }

  // ---------- State ----------
  const state = {
    playing: false,
    position: 0,          // px scrolled from the top of the script
    speed: 5,             // 1..20
    fontSize: defaultFontSize(),
    width: 85,            // % of screen width
    mirror: false,
    flip: false,
    font: "naskh",        // naskh | amiri | scheherazade | sans | custom:<id>
    countdown: true,
    dir: "auto",          // auto (each paragraph decides) | rtl | ltr
    lineHeight: 1.6,
    bold: true,
  };

  function loadSettings() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORE_SETTINGS) || "{}");
      for (const k of ["speed", "fontSize", "width", "mirror", "flip", "font", "countdown", "dir", "lineHeight", "bold"]) {
        if (k in saved) state[k] = saved[k];
      }
    } catch (_) { /* ignore broken storage */ }
  }
  function saveSettings() {
    const { speed, fontSize, width, mirror, flip, font, countdown, dir, lineHeight, bold } = state;
    try {
      localStorage.setItem(STORE_SETTINGS, JSON.stringify({ speed, fontSize, width, mirror, flip, font, countdown, dir, lineHeight, bold }));
    } catch (_) {}
  }

  const listeners = new Set();
  function emit() {
    const snapshot = getState();
    listeners.forEach((fn) => { try { fn(snapshot); } catch (e) { console.error(e); } });
    document.dispatchEvent(new CustomEvent("telecue:state", { detail: snapshot }));
  }

  // ---------- Editor ----------
  function updateWordCount() {
    const words = el.input.value.trim().split(/\s+/).filter(Boolean).length;
    // Rough read time at ~140 words per minute (a common speaking pace)
    const mins = Math.max(1, Math.round(words / 140));
    el.wordCount.textContent = words ? `${words} words · about ${mins} min` : "";
  }

  el.input.value = localStorage.getItem(STORE_SCRIPT) || "";
  updateWordCount();
  el.input.addEventListener("input", () => {
    try { localStorage.setItem(STORE_SCRIPT, el.input.value); } catch (_) {}
    updateWordCount();
  });

  function showStatus(msg, isError = false) {
    el.fileStatus.textContent = msg;
    el.fileStatus.classList.toggle("error", isError);
    el.fileStatus.hidden = !msg;
  }

  async function loadFile(file) {
    if (!file) return;
    const name = file.name.toLowerCase();
    try {
      let text, unreadable = 0;
      if (name.endsWith(".docx")) {
        showStatus(`Reading ${file.name}…`);
        text = await window.TeleCueImport.docx(file);
      } else if (name.endsWith(".pdf")) {
        showStatus(`Reading ${file.name}…`);
        ({ text, unreadable } = await window.TeleCueImport.pdf(file));
      } else if (name.endsWith(".doc")) {
        throw new Error("Old .doc files can't be read. Open it in Word and save it as .docx, then try again.");
      } else {
        text = await file.text();
      }
      if (!text.trim()) throw new Error(`No text found in ${file.name}. If it is a scanned PDF, it holds pictures of text, not text.`);
      el.input.value = text;
      el.input.dispatchEvent(new Event("input"));
      let note = "";
      if (name.endsWith(".pdf")) {
        note = " Please check it against the PDF: PDFs don't always keep Arabic-script text in reading order. If you have the Word file, open that instead, as it comes in exactly as written.";
        if (unreadable) note = ` ${unreadable} letter${unreadable > 1 ? "s" : ""} couldn't be read from this PDF and show as �.` + note;
      }
      showStatus(`Loaded ${file.name}.${note}`, unreadable > 0);
    } catch (err) {
      console.error(err);
      showStatus(err.message || `Couldn't read ${file.name}.`, true);
    }
  }
  el.fileInput.addEventListener("change", () => { loadFile(el.fileInput.files[0]); el.fileInput.value = ""; });
  el.input.addEventListener("dragover", (e) => { e.preventDefault(); el.input.classList.add("dragover"); });
  el.input.addEventListener("dragleave", () => el.input.classList.remove("dragover"));
  el.input.addEventListener("drop", (e) => {
    e.preventDefault();
    el.input.classList.remove("dragover");
    loadFile(e.dataTransfer.files[0]);
  });
  el.clearBtn.addEventListener("click", () => {
    showStatus("");
    el.input.value = "";
    el.input.dispatchEvent(new Event("input"));
    el.input.focus();
  });
  el.startBtn.addEventListener("click", openPrompter);

  // ---------- Rendering the script ----------
  // Each word becomes <span class="w" data-i="N">, so other code can find,
  // highlight or scroll to a word by its index.
  let words = [];

  function renderScript(raw) {
    el.text.textContent = "";
    words = [];
    const paragraphs = raw.replace(/\r\n?/g, "\n").split(/\n\s*\n/);
    for (const para of paragraphs) {
      if (!para.trim()) continue;
      const p = document.createElement("p");
      // "auto": each paragraph runs right to left when it starts with
      // Lisan ud Dawat, Arabic or Urdu, and left to right for English.
      p.dir = state.dir;
      for (const token of para.trim().split(/(\s+)/)) {
        if (!token) continue;
        if (/^\s+$/.test(token)) {
          p.appendChild(document.createTextNode(token));
        } else {
          const span = document.createElement("span");
          span.className = "w";
          span.dataset.i = String(words.length);
          span.textContent = token;
          p.appendChild(span);
          words.push(span);
        }
      }
      el.text.appendChild(p);
    }
    if (!words.length) {
      const p = document.createElement("p");
      p.className = "empty";
      p.textContent = "No script yet. Press Esc or ← Edit to add one.";
      el.text.appendChild(p);
    }
  }

  // ---------- Scrolling ----------
  // The script has top/bottom padding equal to one screen height in total,
  // so this is the scroll at which the last line sits on the reading line.
  // Measuring forces the browser to lay the page out, so it is measured only
  // when something changes (text, size, width, window) and never per frame.
  let cachedMax = 0;
  function measure() {
    cachedMax = Math.max(0, el.text.scrollHeight - el.viewport.clientHeight);
    return cachedMax;
  }
  const maxPosition = () => cachedMax;

  function setPosition(px) {
    state.position = clamp(px, 0, cachedMax);
    el.text.style.transform = `translate3d(0, ${-state.position}px, 0)`;
    el.progressBar.style.transform = `scaleX(${cachedMax ? state.position / cachedMax : 0})`;
  }

  // Re-measure and keep the same part of the script on the reading line.
  function remeasure() {
    const ratio = cachedMax ? state.position / cachedMax : 0;
    measure();
    setPosition(ratio * cachedMax);
  }

  function pixelsPerSecond() {
    // Scales with text size so a speed setting reads at a similar
    // lines-per-second pace whatever the font size.
    return state.speed * state.fontSize * 0.22;
  }

  let lastFrame = 0;
  let lastEmit = 0;
  function tick(now) {
    if (!state.playing) return;
    const dt = lastFrame ? (now - lastFrame) / 1000 : 0;
    lastFrame = now;
    setPosition(state.position + pixelsPerSecond() * Math.min(dt, 0.1));
    if (state.position >= maxPosition()) { pause(); return; }
    if (now - lastEmit > 250) { lastEmit = now; emit(); }
    raf(tick);
  }

  // ---------- Play / pause ----------
  let countdownTimer = null;

  function play({ countdown = true } = {}) {
    if (state.playing || countdownTimer) return;
    if (state.position >= maxPosition()) setPosition(0);
    if (countdown && state.countdown && state.position === 0) { runCountdown(); return; }
    start();
  }

  function start() {
    state.playing = true;
    lastFrame = 0;
    el.prompter.classList.add("playing");
    el.playBtn.textContent = "Pause";
    requestWakeLock();
    raf(tick);
    emit();
  }

  function pause() {
    cancelCountdown();
    if (!state.playing) return;
    state.playing = false;
    el.prompter.classList.remove("playing");
    el.playBtn.textContent = "Play";
    releaseWakeLock();
    emit();
  }

  function toggle() {
    if (state.playing || countdownTimer) pause(); else play();
  }

  // A 3-second countdown when starting from the top, so you can get ready.
  function runCountdown() {
    let n = 3;
    el.countdown.textContent = n;
    el.countdown.hidden = false;
    el.playBtn.textContent = "Cancel";
    countdownTimer = setInterval(() => {
      n -= 1;
      if (n > 0) { el.countdown.textContent = n; return; }
      cancelCountdown();
      start();
    }, 1000);
  }
  function cancelCountdown() {
    if (!countdownTimer) return;
    clearInterval(countdownTimer);
    countdownTimer = null;
    el.countdown.hidden = true;
    el.playBtn.textContent = state.playing ? "Pause" : "Play";
  }

  // ---------- Screen wake lock (keeps phones and laptops awake while playing) ----------
  let wakeLock = null;
  async function requestWakeLock() {
    try {
      if ("wakeLock" in navigator && !wakeLock) {
        wakeLock = await navigator.wakeLock.request("screen");
        wakeLock.addEventListener("release", () => { wakeLock = null; });
      }
    } catch (_) { /* not allowed or not supported: carry on */ }
  }
  function releaseWakeLock() {
    if (wakeLock) { wakeLock.release().catch(() => {}); wakeLock = null; }
  }
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && state.playing) requestWakeLock();
  });

  // ---------- Settings ----------
  function setSpeed(v) {
    state.speed = clamp(Math.round(v), SPEED_MIN, SPEED_MAX);
    el.speed.value = state.speed;
    el.speedOut.textContent = state.speed;
    saveSettings(); emit();
  }

  function setFontSize(v) {
    state.fontSize = clamp(Math.round(v), SIZE_MIN, SIZE_MAX);
    document.documentElement.style.setProperty("--font-size", `${state.fontSize}px`);
    el.size.value = state.fontSize;
    el.sizeOut.textContent = state.fontSize;
    if (isPrompting()) remeasure();
    saveSettings(); emit();
  }

  function setWidth(v) {
    state.width = clamp(Math.round(v), WIDTH_MIN, WIDTH_MAX);
    document.documentElement.style.setProperty("--text-width", `${state.width}%`);
    el.width.value = state.width;
    el.widthOut.textContent = `${state.width}%`;
    if (isPrompting()) remeasure();
    saveSettings(); emit();
  }

  // ---------- Fonts ----------
  // Built-in fonts ship with the app (fonts/, SIL Open Font License).
  // "custom:<id>" is a font file the person added; it is kept in this
  // browser (IndexedDB) and never uploaded anywhere.
  const FONT_STACKS = {
    naskh: '"TeleCue Naskh", serif',
    amiri: '"TeleCue Amiri", "TeleCue Naskh", serif',
    scheherazade: '"TeleCue Scheherazade", "TeleCue Naskh", serif',
    sans: 'system-ui, -apple-system, "Segoe UI", Roboto, "Noto Sans Arabic", sans-serif',
  };
  const customFonts = new Map(); // id -> { name, family }
  const fontStack = (name) => {
    if (FONT_STACKS[name]) return FONT_STACKS[name];
    const c = customFonts.get(name.slice(7));
    return name.startsWith("custom:") && c ? `"${c.family}", "TeleCue Naskh", serif` : null;
  };

  function setFont(name) {
    if (!fontStack(name)) name = "naskh";
    state.font = name;
    document.documentElement.style.setProperty("--script-font", fontStack(name));
    el.fontSelect.value = name;
    // Measure again once the font file has arrived, as line breaks can change.
    document.fonts.ready.then(() => { if (isPrompting()) remeasure(); });
    if (isPrompting()) remeasure();
    saveSettings(); emit();
  }

  function idb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open("telecue", 1);
      req.onupgradeneeded = () => req.result.createObjectStore("fonts");
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function idbFonts(mode, fn) {
    const db = await idb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("fonts", mode);
      const out = fn(tx.objectStore("fonts"));
      tx.oncomplete = () => resolve(out && out.result);
      tx.onerror = () => reject(tx.error);
    });
  }
  async function idbAllFonts() {
    const db = await idb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("fonts", "readonly");
      const store = tx.objectStore("fonts");
      const keys = store.getAllKeys(), values = store.getAll();
      tx.oncomplete = () => resolve(keys.result.map((k, i) => [String(k), values.result[i]]));
      tx.onerror = () => reject(tx.error);
    });
  }

  const prettyName = (file) => file.replace(/\.(ttf|otf|woff2?)$/i, "").replace(/[-_]+/g, " ");
  let fontCounter = 0;
  async function useCustomFont(id, name, buffer) {
    // Every added font gets its own family name, so several can be kept.
    const family = `TeleCue Custom ${++fontCounter}`;
    const face = new FontFace(family, buffer);
    await face.load();
    document.fonts.add(face);
    customFonts.set(id, { name, family, face });
    renderCustomFonts();
  }
  function removeCustomFont(id) {
    const c = customFonts.get(id);
    if (!c) return;
    document.fonts.delete(c.face);
    customFonts.delete(id);
    idbFonts("readwrite", (s) => s.delete(id)).catch(() => {});
    if (state.font === `custom:${id}`) setFont("naskh");
    renderCustomFonts();
    showStatus(`Removed ${prettyName(c.name)} from this browser.`);
  }
  function renderCustomFonts() {
    el.customFonts.textContent = "";
    el.fontList.textContent = "";
    for (const [id, c] of customFonts) {
      const opt = document.createElement("option");
      opt.value = `custom:${id}`;
      opt.textContent = prettyName(c.name);
      el.customFonts.appendChild(opt);

      const li = document.createElement("li");
      li.textContent = prettyName(c.name);
      li.style.fontFamily = `"${c.family}", system-ui`;
      const x = document.createElement("button");
      x.type = "button";
      x.textContent = "✕";
      x.title = `Remove ${prettyName(c.name)}`;
      x.setAttribute("aria-label", x.title);
      x.addEventListener("click", () => removeCustomFont(id));
      li.appendChild(x);
      el.fontList.appendChild(li);
    }
    el.customFonts.hidden = el.fontList.hidden = customFonts.size === 0;
    el.fontSelect.value = state.font;
  }

  el.fontInput.addEventListener("change", async () => {
    const files = [...el.fontInput.files];
    el.fontInput.value = "";
    const added = [], failed = [];
    let lastId = null;
    for (const file of files) {
      try {
        const buffer = await file.arrayBuffer();
        const id = `f${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
        await useCustomFont(id, file.name, buffer);
        added.push(prettyName(file.name));
        lastId = id;
        try { await idbFonts("readwrite", (s) => s.put({ name: file.name, buffer }, id)); } catch (_) {}
      } catch (err) {
        console.error(err);
        failed.push(file.name);
      }
    }
    if (lastId) setFont(`custom:${lastId}`);
    const msg = [];
    if (added.length) msg.push(`Added ${added.join(", ")}. Fonts you add are saved in this browser only.`);
    if (failed.length) msg.push(`Couldn't use ${failed.join(", ")} as a font. Try a .ttf, .otf or .woff file.`);
    showStatus(msg.join(" "), !added.length);
  });
  el.fontSelect.addEventListener("change", () => setFont(el.fontSelect.value));
  async function restoreCustomFonts() {
    try {
      for (const [id, saved] of await idbAllFonts()) {
        try { await useCustomFont(id, saved.name, saved.buffer); } catch (_) { /* skip a broken one */ }
      }
    } catch (_) { /* no IndexedDB here: the built-in fonts still work */ }
  }

  // ---------- Direction, line spacing and weight ----------
  function setDir(v) {
    state.dir = ["auto", "rtl", "ltr"].includes(v) ? v : "auto";
    el.dirSelect.value = state.dir;
    el.input.dir = state.dir;
    for (const p of el.text.querySelectorAll("p")) p.dir = state.dir;
    saveSettings(); emit();
  }
  function setLineHeight(v) {
    state.lineHeight = clamp(+v || 1.6, 1.2, 2.6);
    document.documentElement.style.setProperty("--line-height", String(state.lineHeight));
    el.spacingSelect.value = String(state.lineHeight);
    if (isPrompting()) remeasure();
    saveSettings(); emit();
  }
  function setBold(on) {
    state.bold = !!on;
    document.documentElement.style.setProperty("--script-weight", state.bold ? "700" : "400");
    el.boldToggle.checked = state.bold;
    if (isPrompting()) remeasure();
    saveSettings(); emit();
  }
  el.dirSelect.addEventListener("change", () => setDir(el.dirSelect.value));
  el.spacingSelect.addEventListener("change", () => setLineHeight(el.spacingSelect.value));
  el.boldToggle.addEventListener("change", () => setBold(el.boldToggle.checked));

  el.countdownToggle.addEventListener("change", () => {
    state.countdown = el.countdownToggle.checked;
    saveSettings();
  });

  function setMirror(on) {
    state.mirror = !!on;
    el.viewport.classList.toggle("mirror", state.mirror);
    el.mirrorBtn.classList.toggle("on", state.mirror);
    el.mirrorBtn.setAttribute("aria-pressed", state.mirror);
    saveSettings(); emit();
  }

  function setFlip(on) {
    state.flip = !!on;
    el.viewport.classList.toggle("flip", state.flip);
    el.flipBtn.classList.toggle("on", state.flip);
    el.flipBtn.setAttribute("aria-pressed", state.flip);
    saveSettings(); emit();
  }

  function lineHeightPx() { return state.fontSize * state.lineHeight; }
  function nudge(lines) { setPosition(state.position + lines * lineHeightPx()); emit(); }
  function page(dir) { setPosition(state.position + dir * el.viewport.clientHeight * 0.8); emit(); }
  function restart() { pause(); setPosition(0); emit(); }

  // ---------- Full screen ----------
  function canFullscreen() { return !!document.documentElement.requestFullscreen; }
  function toggleFullscreen() {
    if (!canFullscreen()) return;
    if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
    else document.documentElement.requestFullscreen().catch(() => {});
  }
  if (!canFullscreen()) el.fsBtn.hidden = true; // e.g. Safari on iPhone
  document.addEventListener("fullscreenchange", () => {
    el.fsBtn.classList.toggle("on", !!document.fullscreenElement);
  });

  // ---------- Switching views ----------
  function openPrompter() {
    renderScript(el.input.value);
    el.editor.hidden = true;
    el.prompter.hidden = false;
    setFontSize(state.fontSize);
    setWidth(state.width);
    measure();
    setPosition(0);
    el.playBtn.focus();
    emit();
    // Measure again once the fonts have loaded, as text height can change.
    document.fonts.ready.then(() => { if (isPrompting()) remeasure(); });
  }

  function closePrompter() {
    pause();
    el.help.hidden = true;
    el.prompter.hidden = true;
    el.editor.hidden = false;
    if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
    el.input.focus();
  }

  const isPrompting = () => !el.prompter.hidden;

  // ---------- Controls ----------
  el.backBtn.addEventListener("click", closePrompter);
  el.playBtn.addEventListener("click", toggle);
  el.restartBtn.addEventListener("click", restart);
  el.speed.addEventListener("input", () => setSpeed(+el.speed.value));
  el.size.addEventListener("input", () => setFontSize(+el.size.value));
  el.width.addEventListener("input", () => setWidth(+el.width.value));
  el.mirrorBtn.addEventListener("click", () => setMirror(!state.mirror));
  el.flipBtn.addEventListener("click", () => setFlip(!state.flip));
  el.fsBtn.addEventListener("click", toggleFullscreen);
  el.helpBtn.addEventListener("click", () => { el.help.hidden = !el.help.hidden; });
  el.helpClose.addEventListener("click", () => { el.help.hidden = true; });

  // ---------- Keyboard ----------
  document.addEventListener("keydown", (e) => {
    if (!isPrompting() || e.ctrlKey || e.metaKey || e.altKey) return;
    const k = e.key;
    let handled = true;
    switch (k) {
      case " ": case "Spacebar": toggle(); break;
      case "ArrowUp": setSpeed(state.speed + 1); break;
      case "ArrowDown": setSpeed(state.speed - 1); break;
      case "ArrowLeft": nudge(-1); break;
      case "ArrowRight": nudge(1); break;
      case "PageUp": page(-1); break;
      case "PageDown": page(1); break;
      case "Home": restart(); break;
      case "End": pause(); setPosition(maxPosition()); emit(); break;
      case "+": case "=": setFontSize(state.fontSize + 4); break;
      case "-": case "_": setFontSize(state.fontSize - 4); break;
      case "[": setWidth(state.width - 5); break;
      case "]": setWidth(state.width + 5); break;
      case "m": case "M": setMirror(!state.mirror); break;
      case "v": case "V": setFlip(!state.flip); break;
      case "f": case "F": toggleFullscreen(); break;
      case "h": case "H": el.prompter.classList.toggle("controls-hidden"); break;
      case "?": el.help.hidden = !el.help.hidden; break;
      case "Escape":
        if (!el.help.hidden) el.help.hidden = true; else closePrompter();
        break;
      default: handled = false;
    }
    if (handled) e.preventDefault();
  });

  // ---------- Mouse wheel, touch and drag ----------
  // Wheel or drag moves the script; a quick tap on the text plays or pauses.
  // Directions follow what you see, so they still feel right when flipped.
  const dirY = () => (state.flip ? -1 : 1);

  el.viewport.addEventListener("wheel", (e) => {
    e.preventDefault();
    setPosition(state.position + e.deltaY * dirY());
    emit();
  }, { passive: false });

  let drag = null;
  el.viewport.addEventListener("pointerdown", (e) => {
    if (e.button !== 0) return;
    drag = { id: e.pointerId, y: e.clientY, startY: e.clientY, t: performance.now(), moved: false };
    el.viewport.setPointerCapture(e.pointerId);
  });
  el.viewport.addEventListener("pointermove", (e) => {
    if (!drag || e.pointerId !== drag.id) return;
    const dy = e.clientY - drag.y;
    if (Math.abs(e.clientY - drag.startY) > 8) drag.moved = true;
    if (drag.moved) {
      setPosition(state.position - dy * dirY());
      drag.y = e.clientY;
    }
  });
  const endDrag = (e) => {
    if (!drag || e.pointerId !== drag.id) return;
    const wasTap = !drag.moved && performance.now() - drag.t < 400;
    drag = null;
    if (wasTap && e.type === "pointerup") toggle(); else emit();
  };
  el.viewport.addEventListener("pointerup", endDrag);
  el.viewport.addEventListener("pointercancel", endDrag);

  // Keep the reading position when the window resizes or the phone rotates.
  // A ResizeObserver also catches the prompter moving into a pop-out window.
  const resizeObserver = new ResizeObserver(() => { if (isPrompting()) remeasure(); });
  resizeObserver.observe(el.viewport);

  // ---------- Start up ----------
  loadSettings();
  el.speed.min = SPEED_MIN; el.speed.max = SPEED_MAX;
  el.size.min = SIZE_MIN; el.size.max = SIZE_MAX;
  el.width.min = WIDTH_MIN; el.width.max = WIDTH_MAX;
  setSpeed(state.speed);
  setFontSize(state.fontSize);
  setWidth(state.width);
  setMirror(state.mirror);
  setFlip(state.flip);
  el.countdownToggle.checked = state.countdown;
  setDir(state.dir);
  setLineHeight(state.lineHeight);
  setBold(state.bold);
  // Older versions kept one added font under the name "custom".
  const savedFont = state.font === "custom" ? "custom:custom" : state.font;
  setFont(savedFont.startsWith("custom:") ? "naskh" : savedFont);
  restoreCustomFonts().then(() => { if (savedFont.startsWith("custom:")) setFont(savedFont); });

  // ---------- Public API ----------
  function getState() {
    return {
      playing: state.playing,
      counting: !!countdownTimer,
      prompting: isPrompting(),
      position: state.position,
      maxPosition: maxPosition(),
      progress: maxPosition() ? state.position / maxPosition() : 0,
      speed: state.speed,
      fontSize: state.fontSize,
      width: state.width,
      mirror: state.mirror,
      flip: state.flip,
      font: state.font,
      dir: state.dir,
      lineHeight: state.lineHeight,
      bold: state.bold,
      wordCount: words.length,
    };
  }

  // Scroll so the word with this index sits on the reading line.
  function scrollToWord(index, { smooth = true } = {}) {
    const span = words[index];
    if (!span) return;
    // offsetTop is measured from the top of #script-text, including its top
    // padding, and that padding is exactly where the reading line sits.
    const target = span.offsetTop - parseFloat(getComputedStyle(el.text).paddingTop);
    if (!smooth) { setPosition(target); emit(); return; }
    const from = state.position, to = clamp(target, 0, maxPosition());
    const t0 = performance.now(), dur = 250;
    const step = (now) => {
      const k = Math.min(1, (now - t0) / dur);
      setPosition(from + (to - from) * (1 - Math.pow(1 - k, 3)));
      if (k < 1) raf(step); else emit();
    };
    raf(step);
  }

  window.TeleCue = Object.freeze({
    play: () => play({ countdown: false }),
    pause,
    toggle,
    restart,
    setSpeed,
    faster: () => setSpeed(state.speed + 1),
    slower: () => setSpeed(state.speed - 1),
    setFontSize,
    setWidth,
    setFont,
    setDir,
    setLineHeight,
    setBold,
    remeasure,
    setMirror,
    setFlip,
    nudge,
    setPosition: (px) => { setPosition(px); emit(); },
    scrollToWord,
    getWords: () => words.slice(),
    getState,
    open: openPrompter,
    close: closePrompter,
    onChange: (fn) => { listeners.add(fn); return () => listeners.delete(fn); },
  });
})();
