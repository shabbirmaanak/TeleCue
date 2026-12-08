# TeleCue

A teleprompter that runs in your browser on a phone, tablet, laptop or desktop.
Plain HTML, CSS and JavaScript with no build step: open `index.html`, or serve the folder (for example with GitHub Pages).

## Lisan ud Dawat, Arabic and Urdu

- **Right to left:** with Direction set to *Automatic*, each paragraph runs right to left when it starts with Arabic-script letters and left to right when it starts with English, in both the script box and the prompter. *Right to left* or *Left to right* forces one direction for the whole script.
- **Built-in fonts** (all SIL Open Font License, licences in `fonts/`). Each covers the extra letters used in Lisan ud Dawat and Urdu (پ چ ژ گ ک ٹ ڈ ڑ ں ھ ہ ۂ ۃ ے ۓ), vowel marks, Quranic marks, ﷺ, and Arabic and Urdu digits. A font file is downloaded only when you pick that font.
  - Noto Naskh Arabic (default)
  - Amiri, a classical book Naskh
  - Scheherazade New, SIL's Naskh with very wide coverage of extra letters and marks
- **Your own fonts:** *Add your own font* loads one or more `.ttf`, `.otf`, `.woff` or `.woff2` files, such as Kanz-al-Lulu. They are kept in this browser (IndexedDB), never uploaded, and listed under *Your fonts*, each with a ✕ to remove it. Fonts you own are not added to this public repository.
- **Line spacing** gives vowel marks room: Tight, Normal, Roomy, or Extra for heavily vowelled text.
- **Bold** can be turned off, which suits fonts that have no bold of their own.

## Opening scripts

*Open file* (or drop a file on the script box) reads:

- **Word (.docx)** with mammoth.js. Text comes in exactly as typed, so Lisan ud Dawat letters and vowel marks are kept. Old `.doc` files need saving as `.docx` first.
- **PDF** with PDF.js. Arabic-script PDFs often store letters as shapes or out of order, so check the text afterwards. Letters a PDF gives no text for show as � so they can be fixed, and the app says how many. Use the Word file when you have it.
- **Text (.txt, .md).**

Files are read inside the browser and never uploaded. The import libraries in `vendor/` load only when a Word or PDF file is opened, so the app opens quickly and works offline.

## For developers

Other features drive the prompter through `window.TeleCue` (see the bottom of `app.js`): `play`, `pause`, `toggle`, `restart`, `setSpeed`, `faster`, `slower`, `setFontSize`, `setWidth`, `setFont`, `setDir`, `setLineHeight`, `setBold`, `remeasure`, `setMirror`, `setFlip`, `nudge`, `setPosition`, `scrollToWord`, `getWords`, `getState`, `open`, `close`, `onChange`. A `telecue:state` event fires on `document` when the state changes. Words render as `<span class="w" data-i="N">` inside `#script-text`.

## Licences

- Fonts: SIL Open Font License 1.1 (`fonts/OFL-*.txt`)
- mammoth.js: BSD-2-Clause (`vendor/mammoth-LICENSE.txt`)
- PDF.js 3.11: Apache-2.0 (`vendor/pdfjs/LICENSE.txt`)
