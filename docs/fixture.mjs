/**
 * The invented document every capture in docs/ is taken against, and the
 * plumbing to open the real app on it.
 *
 * Nothing here reads a real document. The CV belongs to nobody; the library
 * entries around it exist so the FILES tab looks like a library.
 *
 * Shared by screenshots.mjs (stills) and gifs.mjs (animations), so the two
 * can never show different documents or different panel states.
 */
import { chromium } from 'playwright-core';

export { chromium };

export const BASE = process.env.RECTO_URL ?? 'http://localhost:5178';

export const CHROME =
  process.env.CHROME_PATH ??
  (process.platform === 'darwin'
    ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'
    : process.platform === 'win32'
      ? 'C:/Program Files/Google/Chrome/Application/chrome.exe'
      : '/usr/bin/google-chrome');

/* ------------------------------------------------------------------ *
 * The document
 * ------------------------------------------------------------------ */

let n = 0;
const id = () => 'b' + ++n;
const p = (styleId, html, extra = {}) => ({ id: id(), styleId, html, ...extra });

export const CV = [
  p('Name', 'Miriam Okonkwo'),
  p('Contact', 'Brooklyn, New York · miriam@okonkwo.studio · okonkwo.studio'),

  p('SectionHeading', 'Summary'),
  p(
    'Body',
    'Product designer of fifteen years, most of them spent on tools that people ' +
      'are obliged to use rather than choose. I work close to the engineering, ' +
      'write the interface guidelines myself, and measure the result in the field ' +
      'rather than in a review.'
  ),

  p('SectionHeading', 'Experience'),
  p('JobTitle', 'Northline Instruments — Director of Product Design'),
  p('Body', '<i>Field-service console and hardware companion apps for 40,000 technicians across eleven countries.</i>'),
  p('Bullet', 'Led the ground-up redesign of the Northline console, reducing median task completion from 4.2 minutes to 1.6 and cutting first-week training time in half.'),
  p('Bullet', 'Built and now manage a team of nine designers and two researchers split between New York and Lisbon, with a written critique practice and no standing meetings.'),
  p('Bullet', 'Established the company&rsquo;s first type system, replacing four inherited typefaces with a single commissioned family and a documented scale.'),
  p('Bullet', 'Shipped offline-first editing to the entire technician fleet, which reduced support tickets attributed to data loss by 91% in the first two quarters.'),
  p('Bullet', 'Wrote the product&rsquo;s interface guidelines, now maintained by engineering as a versioned dependency rather than a slide deck.'),

  p('JobTitle', 'Kestrel &amp; Moss — Senior Product Designer'),
  p('Body', '<i>Manuscript and print-production tooling for independent publishers.</i>'),
  p('Bullet', 'Designed the manuscript editor behind Kestrel&rsquo;s publishing platform, in daily use at roughly 1,200 independent presses.'),
  p('Bullet', 'Owned pagination, footnote handling and print export from first prototype through general availability.'),
  p('Bullet', 'Rebuilt the footnote engine so that a note stays on the page that references it, even when the paragraph above it reflows.'),
  p('Bullet', 'Wrote the internal documentation standard still in use across the company&rsquo;s four product teams.'),

  p('JobTitle', 'Ashby Type Foundry — Interface Designer'),
  p('Body', '<i>Specimen tools, licensing flows and the foundry&rsquo;s first web proofing environment.</i>'),
  p('Bullet', 'Designed a proofing environment that let customers set real copy in a trial licence without downloading a file.'),
  p('Bullet', 'Rebuilt the specimen system around variable axes, which shortened release preparation from three weeks to four days.'),
  p('Bullet', 'Drew and shipped two retail families as a secondary responsibility.'),

  p('SectionHeading', 'Education'),
  p('Body', '<b>Rhode Island School of Design</b> — BFA Graphic Design, 2014'),
  p('Body', '<b>Cooper Union</b> — Type@Cooper, Extended Program, 2016'),

  p('SectionHeading', 'Selected Writing'),
  p('Body', '&ldquo;The Widow and the Orphan&rdquo; — <i>Works That Work</i>, 2024'),
  p('Body', '&ldquo;Against the Ribbon&rdquo; — <i>Brand New</i>, 2023'),
  p('Body', '&ldquo;Typesetting for people who are in a hurry&rdquo; — <i>Fonts in Use</i>, 2022'),

  p('SectionHeading', 'Skills &amp; Tools'),
  p('Body', 'Interface design, typography, design systems, research operations, print production, pagination, accessibility auditing.'),
  p('Body', 'Figma, Sketch, Glyphs, InDesign, HTML and CSS, TypeScript to the point of being useful in a code review.'),
];

export const PAGE = {
  width: 816,
  height: 1056,
  margins: { top: 96, right: 96, bottom: 96, left: 96 },
};

export const MAIN = {
  id: 'doc-cv',
  title: 'Okonkwo — Curriculum Vitae',
  page: PAGE,
  blocks: CV,
  headers: {
    default: [{ id: 'hdr1', styleId: 'Contact', html: 'OKONKWO — CURRICULUM VITAE' }],
  },
  footers: {
    default: [
      {
        id: 'ftr1',
        styleId: 'Contact',
        html:
          'Updated 14 March 2026 · page <span data-field="PAGE"></span> of ' +
          '<span data-field="NUMPAGES"></span>',
      },
    ],
  },
};

export const EMPTY = { id: 'doc-empty', title: 'Untitled', page: PAGE, blocks: [p('Body', '')] };

/** A few more entries so the library looks like a library. */
const OTHERS = [
  ['doc-cover', 'Okonkwo — Cover letter, Fieldwork', 312, 1, 26],
  ['doc-refs', 'Okonkwo — References', 148, 1, 60 * 24 * 8],
  ['doc-reflow', 'Notes on Reflow — draft 4', 4118, 9, 60 * 24 * 11],
  ['doc-guides', 'Northline — Interface guidelines v6', 12904, 31, 60 * 24 * 18],
  ['doc-ribbon', 'Against the Ribbon — final', 2740, 6, 60 * 24 * 32],
];

export function seed(palette, openId, ui = {}) {
  const now = Date.now();
  const store = {};
  const index = [];

  const put = (docObj, words, pages, minutesAgo) => {
    store['wp:doc:' + docObj.id] = JSON.stringify(docObj);
    index.push({
      id: docObj.id,
      title: docObj.title,
      updatedAt: now - minutesAgo * 60000,
      words,
      pages,
    });
  };

  put(MAIN, 641, 2, 4);
  for (const [oid, title, words, pages, minutesAgo] of OTHERS) {
    put(
      { id: oid, title, page: PAGE, blocks: [{ id: oid + '-b', styleId: 'Body', html: title }] },
      words,
      pages,
      minutesAgo
    );
  }
  put(EMPTY, 0, 1, 60 * 24 * 40);
  // Newest first, the way the app writes it.
  index.sort((a, b) => b.updatedAt - a.updatedAt);

  store['wp:docs'] = JSON.stringify(index);
  store['wp:last'] = openId;
  store['wp:palette'] = palette;
  // The panels open the way a first visit opens them unless a capture says
  // otherwise, so a stray persisted state can never leak into the docs.
  store['wp:ui'] = JSON.stringify({
    navCollapsed: false,
    inspectorOpen: false,
    inspectorSection: 'page',
    navTab: 'outline',
    recent: [],
    ...ui,
  });
  return store;
}

/* ------------------------------------------------------------------ *
 * Driving
 * ------------------------------------------------------------------ */

/**
 * A fresh browser context on the seeded library.
 *
 * `overlay` draws a pointer and a keystroke caption into the page. A headless
 * screenshot has no cursor, and an animation of a selection appearing out of
 * nowhere explains nothing; the caption is there because this is a keyboard
 * program and most of what it does has no visible gesture.
 */
export async function fresh(
  browser,
  {
    palette = 'night',
    open = 'doc-cv',
    ui = {},
    viewport = { width: 1560, height: 940 },
    scale = 2,
    overlay = false,
  } = {}
) {
  const context = await browser.newContext({
    viewport,
    deviceScaleFactor: scale,
    colorScheme: 'dark',
  });
  const store = seed(palette, open, ui);
  await context.addInitScript((s) => {
    for (const [k, v] of Object.entries(s)) window.localStorage.setItem(k, v);
  }, store);
  if (overlay) await context.addInitScript(OVERLAY);
  const page = await context.newPage();
  await page.goto(BASE, { waitUntil: 'networkidle' });
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(700);
  return { context, page };
}

/** Put the caret in a block, by its index among the rendered blocks. */
export async function caretIn(page, blockIndex, offset = 0) {
  await page.evaluate(
    ({ blockIndex, offset }) => {
      const blk = document.querySelectorAll('#doc .page-content .blk')[blockIndex];
      const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT);
      let node = walker.nextNode() ?? blk;
      let left = offset;
      // Walk text nodes so an offset past the first <b> still lands.
      while (node.nodeType === 3 && left > node.length) {
        const next = walker.nextNode();
        if (!next) break;
        left -= node.length;
        node = next;
      }
      const r = document.createRange();
      r.setStart(node, Math.min(left, node.length ?? 0));
      r.collapse(true);
      const s = getSelection();
      s.removeAllRanges();
      s.addRange(r);
      document.getElementById('doc').focus();
    },
    { blockIndex, offset }
  );
}

/* ------------------------------------------------------------------ *
 * The overlay: a pointer and a keystroke caption
 * ------------------------------------------------------------------ */

function OVERLAY() {
  const install = () => {
    if (document.getElementById('__cap-cursor')) return;
    const css = document.createElement('style');
    css.textContent = `
      #__cap-cursor { position: fixed; left: 0; top: 0; width: 22px; height: 22px;
        pointer-events: none; z-index: 2147483647; transform: translate(-100px, -100px);
        filter: drop-shadow(0 1px 1.5px rgba(0,0,0,.45)); }
      #__cap-keys { position: fixed; left: 50%; bottom: 44px; transform: translateX(-50%);
        pointer-events: none; z-index: 2147483647; display: none; gap: 6px;
        font: 600 15px/1 ui-monospace, "Cascadia Mono", Consolas, monospace; }
      #__cap-keys.on { display: flex; }
      #__cap-keys kbd { background: rgba(20,20,20,.86); color: #f4f4f0; padding: 9px 12px;
        border-radius: 7px; border: 1px solid rgba(255,255,255,.18);
        box-shadow: 0 6px 18px rgba(0,0,0,.35); font: inherit; }
      #__cap-keys span { color: rgba(255,255,255,.9); align-self: center;
        background: rgba(20,20,20,.86); padding: 9px 12px; border-radius: 7px;
        font: 500 14px/1 system-ui, sans-serif; }
    `;
    document.head.appendChild(css);
    const cur = document.createElement('div');
    cur.id = '__cap-cursor';
    cur.innerHTML =
      '<svg viewBox="0 0 22 22" width="22" height="22"><path d="M3 2 L3 18 L7.5 14 L10.5 20.5 ' +
      'L13.2 19.3 L10.3 12.9 L16.2 12.9 Z" fill="#fff" stroke="#111" stroke-width="1.3" ' +
      'stroke-linejoin="round"/></svg>';
    document.body.appendChild(cur);
    const keys = document.createElement('div');
    keys.id = '__cap-keys';
    document.body.appendChild(keys);
    window.addEventListener(
      'mousemove',
      (e) => (cur.style.transform = `translate(${e.clientX - 3}px, ${e.clientY - 2}px)`),
      true
    );
    window.__capKeys = (chord, note) => {
      keys.textContent = '';
      if (!chord) {
        keys.classList.remove('on');
        return;
      }
      for (const k of chord.split('+')) {
        const kb = document.createElement('kbd');
        kb.textContent = k;
        keys.appendChild(kb);
      }
      if (note) {
        const n = document.createElement('span');
        n.textContent = note;
        keys.appendChild(n);
      }
      keys.classList.add('on');
    };
    window.__capCursor = (show) => (cur.style.display = show ? '' : 'none');
  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', install);
  else install();
}
