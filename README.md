<div align="center">

# Recto

**A word processor for the browser that lays text out on real pages.**

Type at the foot of page one and the next line lands on page two.<br>
Open a Word document, edit a sentence, save it, and everything you didn't touch comes back byte for byte.<br>
Print, and the PDF matches the screen.

![TypeScript strict](https://img.shields.io/badge/TypeScript-strict-3178C6?logo=typescript&logoColor=white)
![Vite](https://img.shields.io/badge/Vite-5-646CFF?logo=vite&logoColor=white)
![No framework](https://img.shields.io/badge/framework-none-333)
![Runtime deps](https://img.shields.io/badge/runtime%20deps-2-333)
![No backend](https://img.shields.io/badge/backend-none-333)

<img src="docs/gifs/flow.gif" alt="Typing at the foot of page one pushes a job title and its line onto page two; Undo pulls them back" width="100%">

<sub>A new bullet at the foot of page one pushes the next job title onto page two, taking its first line with it, because a heading is never left alone at the bottom of a page. Undo pulls everything back. Every animation here is captured from the running app, and the CV in them is invented.</sub>

</div>

---

## Why this is hard

The browser has no idea what a page is. HTML is one endless scroll, and
`contenteditable` gives you a text box, not a sheet of paper. Every word
processor on the web either fakes pages with a visual trick or ships a
layout engine that takes over the caret, selection and IME input from the
browser.

Recto does neither. It **measures** every paragraph, **moves the real DOM
nodes** between fixed-height page boxes, and **splits paragraphs at line
boundaries** so pages fill to the bottom margin. There is one
`contenteditable` across all the pages, so the browser still owns the caret,
selection, spell check and input methods, and a keystroke still lands inside
a frame at 200 pages.

## A tour

### Keyboard first

<img src="docs/gifs/palette.gif" alt="The command palette switching the theme, changing the margins and opening the export sheet" width="100%">

`Ctrl+K` reaches every command in the program by typing a few letters of its
name: styles, margins, themes, export formats, all 96 of them. Matching is a
scored subsequence, so `exh` puts *Export HTML* first. Open it empty and the
commands you used last are already at the top.

### The mouse, when you want it

<img src="docs/gifs/bubble.gif" alt="Dragging across a phrase brings up a small formatting bubble; clicking B bolds it" width="100%">

Drag across a phrase and a bubble appears over its first line. Select with
the keyboard and nothing appears, because your hands are already on the
keys that do the same job.

### Settings that change the paper, live

<img src="docs/gifs/inspector.gif" alt="Hiding the side panel, opening document settings, and changing margins while the page reflows" width="100%">

`Ctrl+\` puts the navigation panel away. `Ctrl+.` opens document settings:
paper size, margins as a preset or four edges, body face and size, header
and footer options. The page reflows as each value is committed, and the
layout you leave is the layout you come back to.

### Find, and twelve themes

<table>
<tr>
<td width="50%"><img src="docs/gifs/find.gif" alt="Find and replace highlighting every match and ticking each one on the document map" width="100%"></td>
<td width="50%"><img src="docs/gifs/themes.gif" alt="Clicking through themes in the Settings sheet" width="100%"></td>
</tr>
<tr>
<td><sub>Every match lit and ticked on the document map at the right edge, so you can see where the rest of them are.</sub></td>
<td><sub>Seven dark themes and five light ones. Every one passes WCAG AA contrast, and the page stays white in all of them, because it is paper.</sub></td>
</tr>
</table>

## By the numbers

| | |
|---:|---|
| **4 ms** | median keystroke in a 200-page, 2,701-paragraph document (8.3 ms at p99) |
| **15 of 15** | test documents survive an untouched .docx round trip byte-identical, every part of the package |
| **34 of 36** | real documents paginated to within one page of Word's own page count |
| **44 → 0** | text-contrast failures across 12 themes, after an accessibility pass |
| **96** | commands in one registry that the palette, menus, format bar and keyboard all read from |
| **2** | runtime dependencies: `jszip` and `docx`. No framework, no editor library, no server |

## How it's built

**Pagination without a layout engine.** Every keystroke checks only the page
the caret is on. If that page now overflows, or room has opened up for the
first paragraph of the next one, a reflow runs from that page forward. Nodes
are moved with `insertBefore` rather than re-rendered, so focus, the caret
and IME composition survive. Heights are cached by content rather than by
paragraph, so editing one paragraph never invalidates another.
[More →](docs/ENGINEERING.md#the-two-pagination-paths)

**Splitting at the line.** A paragraph that doesn't fit is split at a line
boundary found with `Range.getClientRects()` and a binary search over
character offsets, about ten measurements per split, with Word's widow and
orphan rules applied. The pieces are a render artifact only: the stored
document always has one block per paragraph, so saving, undo and export
never know a split happened.
[More →](docs/ENGINEERING.md#line-level-splitting)

**Word files that come back unchanged.** Recto keeps the original .docx
package and rewrites only the paragraphs you actually changed. Themes,
fonts, comments, footnotes, custom XML: everything it doesn't understand
goes back exactly as it arrived. A test suite asserts byte-identity on every
part of every package, so the first change that regenerates a file from
scratch fails loudly.
[More →](docs/ENGINEERING.md#the-preservation-vault)

**Checked against Word itself.** Every .docx that Word saves records its own
page count. A browser-driven harness opens real documents and compares
Recto's page breaks with that number. It is ground truth from the program
being replaced, sitting inside files people already have.
[More →](docs/ENGINEERING.md#does-our-pagination-agree-with-words)

**Built from real documents, not the spec.** Measured across a private
corpus of 63 real documents: 79% of text runs and 47% of paragraphs carry
formatting of their own, and in a 44-document sample only 11 of 1,573
paragraphs used Word's Heading 1. So Recto reads direct formatting, draws it and writes it back,
and infers headings from size, weight and rules when the document doesn't
say. The corpus never leaves the machine it lives on, and the harness
prints counts and file names, never contents.
[More →](docs/ENGINEERING.md#headings-when-the-document-does-not-say)

**Fast because the chrome got out of the way.** At 80 pages a keystroke took
14.7 ms. The cause wasn't pagination: the page-number gutter and the
document map were rebuilding themselves on every keystroke. Fixing that
brought a 200-page document down to 4 ms.
[More →](docs/ENGINEERING.md#acceptance-tests)

**One home for every control.** Navigation on the left, formatting over the
page, document settings on the right, one line of state along the bottom.
Behind all of it is a single command registry, so a shortcut is defined
once and appears in every tooltip, menu and palette row, and a clash
between two shortcuts is a test failure rather than a bug report.
[More →](docs/ENGINEERING.md#four-zones)

```mermaid
flowchart LR
  A[".docx in"] --> B["Import"]
  A -. original .-> V[("Vault")]
  B --> M[("Model")]
  M --> R["Render"] --> P["Paginate"] --> S["Pages"]
  S -- save --> M
  M --> D["Diff"]
  V --> D --> O[".docx out"]
  M --> T["Exports"]
  S --> F["PDF"]
```

<sub>The model is a flat list of paragraphs with no idea what page anything is on; pages exist only on screen. Markdown, HTML and JSON come straight from the model; on .docx export, the diff rewrites just the paragraphs that changed and drops them back into the original package from the vault.</sub>

## Keyboard

| | |
|---|---|
| `Ctrl+K` | every command |
| `Ctrl+B` `I` `U` | bold, italic, underline |
| `Ctrl+L` `E` `R` `J` | align left, centre, right, justified |
| `Ctrl+Shift+K` | link |
| `Ctrl+F` | find and replace |
| `Ctrl+Z` · `Ctrl+Shift+Z` | undo, redo (`Ctrl+Y` works too) |
| `Ctrl+N` · `Ctrl+O` · `F2` | new document, browse documents, rename |
| `Ctrl+Shift+O` | outline |
| `Ctrl+P` · `Ctrl+Shift+E` | print or save as PDF, export |
| `Ctrl+\` · `Ctrl+.` · `Ctrl+,` | navigation panel, document settings, settings |

`⌘` in place of `Ctrl` on a Mac.

## Run it

```bash
npm install
npm run dev
```

```bash
npm test
```

`npm run build` type-checks and bundles to `dist/`. The test suite runs in
plain Node against the same bundled code the browser uses, with 13 suites
covering everything from command shortcuts to byte-identical round trips.

Documents live in your browser: `localStorage` for the text, IndexedDB for
original .docx packages and version history. No account, no sync, no
server. Export goes to Word, PDF, Markdown, HTML, JSON, or the whole library
as one archive.

## Deliberately not built

Collaboration, comments you can write (comments from Word are read, shown and
preserved), tracked-change review, columns, text boxes, footnote editing,
and a backend. Each one is a reason this stays small enough to be fast and
correct. [The full list, and why →](docs/ENGINEERING.md#not-built-on-purpose)

## Read more

[**How it works**](docs/ENGINEERING.md): the long version, covering
pagination, the .docx round trip, tables, sections, the fidelity harness and
every decision that turned out to be load-bearing.

The screenshots and animations are re-recorded from the running app by
[`docs/screenshots.mjs`](docs/screenshots.mjs) and
[`docs/gifs.mjs`](docs/gifs.mjs), so they can't drift from what the program
actually does.

---

<div align="center">
<sub>Built by <a href="https://github.com/AngusFisher1">Angus Fisher</a>.</sub>
</div>
