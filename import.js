/* TeleCue file import: Word (.docx) and PDF to plain text.
 *
 * The libraries are kept in vendor/ and loaded only when a file of that
 * kind is opened, so the app stays fast and works offline. Files are read
 * inside the browser and never uploaded.
 *   - mammoth.js (BSD-2-Clause) for .docx
 *   - PDF.js 3.11 (Apache-2.0) for .pdf
 */
(() => {
  "use strict";

  const loaded = {};
  function loadScript(src) {
    if (!loaded[src]) {
      loaded[src] = new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = src;
        s.onload = resolve;
        s.onerror = () => reject(new Error(`Couldn't load ${src}.`));
        document.head.appendChild(s);
      });
    }
    return loaded[src];
  }

  // Word: one paragraph per Word paragraph, separated by a blank line.
  // Letters come in exactly as typed, so Lisan ud Dawat text, vowel marks
  // and special letters stay correct.
  async function docx(file) {
    await loadScript("vendor/mammoth.browser.min.js");
    const result = await window.mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
    return result.value
      .replace(/\r\n?/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  // PDF: rebuild lines from the text pieces on each page, then join lines
  // into paragraphs. A bigger gap than usual between two lines starts a new
  // paragraph, and so does a new page.
  async function pdf(file) {
    // Loading the worker as a normal script makes PDF.js run on the page
    // itself, which also works when index.html is opened straight from disk.
    await loadScript("vendor/pdfjs/pdf.worker.min.js");
    await loadScript("vendor/pdfjs/pdf.min.js");
    const pdfjs = window.pdfjsLib;
    pdfjs.GlobalWorkerOptions.workerSrc = "vendor/pdfjs/pdf.worker.min.js";

    const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    const pages = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      // Keep Arabic ligatures such as lam-alef as they are; unshape() handles them.
      const content = await page.getTextContent({ disableNormalization: true });
      for (const it of content.items) it.str = cleanPiece(it.str || "");
      pages.push(pageToParagraphs(content.items));
    }
    const text = pages.filter(Boolean).join("\n\n").trim();
    // Letters the PDF draws but doesn't say which letter they are come out as
    // U+FFFD, so they can be found and fixed instead of silently vanishing.
    const unreadable = (text.match(/\uFFFD/g) || []).length;
    return { text, unreadable };
  }

  // Arabic vowel marks and other marks that sit on a letter.
  const MARK = "\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06DC\u06DF-\u06E4\u06E7\u06E8\u06EA-\u06ED\u08CA-\u08E1\u08E3-\u08FF";
  const LEADING_MARKS = new RegExp(`^([${MARK}]+)([^\\s${MARK}])`);
  function cleanPiece(str) {
    return str
      // A glyph the PDF gives no letter for.
      .replace(/\u0000/g, "\uFFFD")
      // Other control characters some PDF makers leave in.
      .replace(/[\u0001-\u0008\u000B-\u001F]/g, "")
      // A mark always comes after its letter. Some PDFs store a letter with
      // its vowel marks as one piece written backwards (kasra, then meem), so
      // put the letter first again.
      .replace(LEADING_MARKS, "$2$1");
  }

  // Arabic-script letters, including Lisan ud Dawat and Urdu additions.
  const RTL_CHAR = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;
  // Some PDF makers store Arabic "presentation forms" (the shaped letter
  // shapes) instead of the letters. Turn presentation forms back into ordinary letters, one character at a
  // time. Word ligatures such as ﷺ and ﷲ (U+FDF0 to U+FDFF) are
  // left exactly as they are.
  function unshape(str) {
    return str.replace(/[\uFB50-\uFDCF\uFE70-\uFEFC]/g, (c) => c.normalize("NFKC"));
  }

  const LTR_CHAR = /[A-Za-z0-9\u00C0-\u024F]/;
  const NEUTRAL = /^[\s.,:;!?'"()\-]*$/;

  // Put the pieces of one line in reading order. PDF.js already puts the
  // letters inside each piece in reading order, but PDF makers often store a
  // line as several pieces, or every letter as its own piece, in drawing
  // order. So we place the pieces by where they sit on the line: right to left
  // for an Arabic-script line, then put runs of English or numbers back left
  // to right. Spaces are put back wherever there is a visible gap.
  function orderLine(pieces) {
    const words = pieces.filter((p) => p.str.trim());
    if (!words.length) return "";
    const rtlCount = words.filter((p) => RTL_CHAR.test(p.str)).length;
    const ltrCount = words.filter((p) => LTR_CHAR.test(p.str)).length;
    const rtl = rtlCount > ltrCount;
    const sorted = words.slice().sort((a, b) => (rtl ? (b.x + b.w) - (a.x + a.w) : a.x - b.x));

    // Is there a gap (a space) between two neighbouring pieces?
    const gapBetween = (a, b) => (rtl ? a.x - (b.x + b.w) : b.x - (a.x + a.w)) > Math.min(a.size, b.size) * 0.2;
    const gapLtr = (a, b) => b.x - (a.x + a.w) > Math.min(a.size, b.size) * 0.2;

    const out = [];
    let i = 0;
    while (i < sorted.length) {
      const isLtr = rtl && LTR_CHAR.test(sorted[i].str) && !RTL_CHAR.test(sorted[i].str);
      let run;
      if (isLtr) {
        // A run of English or numbers inside an Arabic-script line.
        let j = i + 1, last = i;
        while (j < sorted.length && !RTL_CHAR.test(sorted[j].str)) {
          if (LTR_CHAR.test(sorted[j].str)) last = j;
          else if (!NEUTRAL.test(sorted[j].str)) break;
          j++;
        }
        const ltrPieces = sorted.slice(i, last + 1).reverse();
        run = ltrPieces.map((p, k) => (k && gapLtr(ltrPieces[k - 1], p) ? " " : "") + p.str).join("");
        if (out.length && gapBetween(sorted[i - 1], sorted[last])) out.push(" ");
        out.push(run);
        i = last + 1;
      } else {
        if (i && gapBetween(sorted[i - 1], sorted[i])) out.push(" ");
        out.push(sorted[i].str);
        i++;
      }
    }
    return out.join("");
  }

  function pageToParagraphs(items) {
    // Group the pieces into lines by their height on the page.
    const lines = [];
    for (const it of items) {
      if (typeof it.str !== "string" || !it.str) continue;
      const piece = {
        str: it.str, x: it.transform[4], y: it.transform[5], w: it.width || 0,
        size: Math.abs(it.transform[3]) || it.height || 10,
      };
      let line = lines.find((l) => Math.abs(l.y - piece.y) <= Math.max(l.size, piece.size) * 0.5);
      if (!line) { line = { y: piece.y, size: piece.size, pieces: [] }; lines.push(line); }
      line.pieces.push(piece);
    }
    lines.sort((a, b) => b.y - a.y); // top of the page first

    const real = lines
      .map((l) => {
        const ink = l.pieces.filter((p) => p.str.trim());
        const left = Math.min(...ink.map((p) => p.x)), right = Math.max(...ink.map((p) => p.x + p.w));
        return { y: l.y, extent: right - left, text: unshape(orderLine(l.pieces)).replace(/\s+/g, " ").trim() };
      })
      .filter((l) => l.text);
    if (!real.length) return "";

    // Typical line spacing and full line length on this page.
    const gaps = [];
    for (let i = 1; i < real.length; i++) gaps.push(Math.abs(real[i - 1].y - real[i].y));
    gaps.sort((a, b) => a - b);
    const typical = gaps.length ? gaps[Math.floor(gaps.length * 0.25)] : 0; // most lines are not paragraph ends
    const extents = real.map((l) => l.extent).sort((a, b) => a - b);
    const full = extents[Math.floor(extents.length * 0.9)] || 0;

    // A new paragraph starts after a bigger gap than usual, or after a line
    // that stops well short of the full line length.
    const paras = [[real[0].text]];
    for (let i = 1; i < real.length; i++) {
      const gap = Math.abs(real[i - 1].y - real[i].y);
      const shortLine = real.length > 2 && real[i - 1].extent < full * 0.75;
      if ((typical && gap > typical * 1.3) || shortLine) paras.push([]);
      paras[paras.length - 1].push(real[i].text);
    }
    return paras.map((p) => p.join(" ")).join("\n\n");
  }

  window.TeleCueImport = { docx, pdf };
})();
