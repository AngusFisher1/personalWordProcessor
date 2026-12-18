/**
 * The README's animations, recorded from the running application.
 *
 * Each scene drives the real app in a real browser and takes a screenshot
 * after every step, with how long that frame should stay on screen. Nothing
 * is recorded in real time, so a slow machine makes a slow capture and
 * never a jerky animation. docs/gif.py turns each scene's frames into a GIF.
 *
 * The document is invented (docs/fixture.mjs). The pointer and the keystroke
 * caption are drawn by the capture, not by the app: a headless screenshot
 * has no cursor, and a keyboard program does most of its work with no
 * visible gesture at all.
 *
 *   npm run dev                          # in another terminal
 *   npm i --no-save playwright-core      # not a project dependency
 *   node docs/gifs.mjs [scene ...]       # then: python docs/gif.py
 */
import { mkdir, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium, CHROME, fresh, caretIn } from './fixture.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const FRAMES = process.env.RECTO_FRAMES ?? join(HERE, '.frames');
const VIEW = { width: 1280, height: 800 };
const IS_MAC = process.platform === 'darwin';
const MOD = IS_MAC ? 'Meta' : 'Control';
const MOD_LABEL = IS_MAC ? '⌘' : 'Ctrl';

/* ------------------------------------------------------------------ *
 * A reel: frames plus how long each one holds
 * ------------------------------------------------------------------ */

class Reel {
  constructor(page, name, clip = null) {
    this.page = page;
    this.name = name;
    this.clip = clip;
    this.frames = [];
    this.mouse = { x: VIEW.width + 40, y: VIEW.height * 0.6 };
    this.dir = join(FRAMES, name);
  }

  async open() {
    await rm(this.dir, { recursive: true, force: true });
    await mkdir(this.dir, { recursive: true });
  }

  async snap(ms) {
    const file = String(this.frames.length).padStart(4, '0') + '.png';
    await this.page.screenshot({ path: join(this.dir, file), ...(this.clip ? { clip: this.clip } : {}) });
    this.frames.push({ file, ms: Math.round(ms) });
  }

  /** Let the app settle, then hold on the result. */
  async hold(ms, settle = 120) {
    await this.page.waitForTimeout(settle);
    await this.snap(ms);
  }

  async type(text, { chunk = 2, ms = 45 } = {}) {
    for (let i = 0; i < text.length; i += chunk) {
      await this.page.keyboard.type(text.slice(i, i + chunk));
      await this.snap(ms);
    }
  }

  /** Show the chord, press it, leave the caption up a moment, take it down. */
  async chord(keys, note = '', { after = 900 } = {}) {
    const label = keys.replace(/Mod/g, MOD_LABEL).replace(/Control/g, 'Ctrl');
    await this.page.evaluate(([l, n]) => window.__capKeys?.(l, n), [label, note]);
    await this.snap(380);
    await this.page.keyboard.press(keys.replace(/Mod/g, MOD));
    await this.hold(after, 180);
    await this.page.evaluate(() => window.__capKeys?.(null));
  }

  async caption(text) {
    await this.page.evaluate((t) => window.__capKeys?.(t ? '' : null, t), text);
  }

  /** Glide the pointer, eased, a frame per step. */
  async moveTo(x, y, { steps = 14, ms = 18 } = {}) {
    const from = { ...this.mouse };
    for (let i = 1; i <= steps; i++) {
      const t = i / steps;
      const e = t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2;
      await this.page.mouse.move(from.x + (x - from.x) * e, from.y + (y - from.y) * e);
      await this.snap(ms);
    }
    this.mouse = { x, y };
  }

  async click(x, y, { hold = 500 } = {}) {
    await this.moveTo(x, y);
    await this.page.mouse.down();
    await this.page.mouse.up();
    await this.hold(hold, 160);
  }

  async drag(from, to, { steps = 18 } = {}) {
    await this.moveTo(from.x, from.y);
    await this.page.mouse.down();
    await this.snap(120);
    await this.moveTo(to.x, to.y, { steps, ms: 26 });
    await this.page.mouse.up();
    await this.hold(700, 260);
  }

  async done() {
    await writeFile(join(this.dir, 'reel.json'), JSON.stringify({ name: this.name, frames: this.frames }, null, 1));
    const total = this.frames.reduce((a, f) => a + f.ms, 0);
    console.log(`  ${this.name}: ${this.frames.length} frames, ${(total / 1000).toFixed(1)}s`);
  }
}

/* ------------------------------------------------------------------ *
 * Measuring the page
 * ------------------------------------------------------------------ */

/** Viewport rectangle of a phrase inside a block, for aiming the pointer. */
async function phrase(page, blockIndex, text) {
  return page.evaluate(
    ({ blockIndex, text }) => {
      const blk = document.querySelectorAll('#doc .page-content .blk')[blockIndex];
      const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT);
      let node;
      while ((node = walker.nextNode())) {
        const at = node.data.indexOf(text);
        if (at < 0) continue;
        const r = document.createRange();
        r.setStart(node, at);
        r.setEnd(node, at + text.length);
        const rects = r.getClientRects();
        const a = rects[0];
        const b = rects[rects.length - 1];
        return { x0: a.left, y0: a.top + a.height / 2, x1: b.right, y1: b.top + b.height / 2 };
      }
      return null;
    },
    { blockIndex, text }
  );
}

async function rect(page, selector) {
  return page.evaluate((s) => {
    const el = typeof s === 'string' ? document.querySelector(s) : null;
    if (!el) return null;
    const r = el.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, left: r.left, top: r.top, width: r.width, height: r.height };
  }, selector);
}

/** Centre of the first element matching `selector` whose text is `text`. */
async function byText(page, selector, text) {
  return page.evaluate(
    ({ selector, text }) => {
      const el = [...document.querySelectorAll(selector)].find((e) => e.textContent.trim() === text);
      if (!el) return null;
      const r = el.getBoundingClientRect();
      return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    },
    { selector, text }
  );
}

/** Scroll the document so the first page break sits at `frac` of the view. */
async function frameBreak(page, frac = 0.55) {
  await page.evaluate((frac) => {
    const doc = document.getElementById('doc');
    const first = document.querySelector('#doc .page');
    const gap = first.getBoundingClientRect().bottom - doc.getBoundingClientRect().top;
    doc.scrollTop += gap - doc.clientHeight * frac;
  }, frac);
  await page.waitForTimeout(150);
}

/* ------------------------------------------------------------------ *
 * The scenes
 * ------------------------------------------------------------------ */

const SCENES = {
  /** The thesis: text flows between real pages, both ways. */
  async flow(browser) {
    const { context, page } = await fresh(browser, { viewport: VIEW, scale: 1, overlay: true });
    await frameBreak(page, 0.5);
    // The end of the last Kestrel & Moss bullet, near the foot of page one.
    await caretIn(page, 17, 9999);
    const blocks = () =>
      page.evaluate(() => document.querySelectorAll('#doc .page-content .blk:not([data-continues-from])').length);
    const before = await blocks();
    const reel = new Reel(page, 'flow');
    await reel.open();
    await reel.hold(1100);
    await page.keyboard.press('Enter');
    await reel.snap(160);
    await reel.type(
      'Introduced a written design review that replaced the weekly critique meeting and cut time to sign-off from nine days to three.',
      { chunk: 2, ms: 34 }
    );
    await reel.hold(500);
    await page.keyboard.press('Enter');
    await reel.snap(160);
    await reel.type('Taught the editorial team to set their own proofs, ending the queue for production.', {
      chunk: 2,
      ms: 34,
    });
    await reel.hold(1400);
    // And back: the pages pull up as the words go away.
    for (let i = 0; i < 8 && (await blocks()) > before; i++) {
      await reel.chord('Mod+Z', i === 0 ? 'Undo' : '', { after: 520 });
    }
    await reel.hold(1600);
    await reel.done();
    await context.close();
  },

  /** Mouse selection, the bubble, one click. */
  async bubble(browser) {
    const { context, page } = await fresh(browser, { viewport: VIEW, scale: 1, overlay: true });
    const pageBox = await rect(page, '#doc .page');
    const clip = { x: Math.round(pageBox.left - 40), y: 150, width: Math.round(pageBox.width + 80), height: 430 };
    const reel = new Reel(page, 'bubble', clip);
    await reel.open();
    reel.mouse = { x: clip.x + clip.width - 30, y: clip.y + clip.height - 20 };
    await page.mouse.move(reel.mouse.x, reel.mouse.y);
    await reel.hold(700);

    const a = await phrase(page, 3, 'fifteen years');
    await reel.drag({ x: a.x0 + 1, y: a.y0 }, { x: a.x1 - 1, y: a.y1 });
    const b = await rect(page, '.bubble .fb-b, .bubble button');
    await reel.click(b.x, b.y, { hold: 900 });

    const c = await phrase(page, 3, 'measure the result in the field');
    await reel.drag({ x: c.x0 + 1, y: c.y0 }, { x: c.x1 - 1, y: c.y1 });
    const i = await byText(page, '.bubble button', 'I');
    await reel.click(i.x, i.y, { hold: 700 });

    // Click away: the bubble goes, the formatting stays.
    await reel.click(clip.x + clip.width - 120, clip.y + clip.height - 40, { hold: 1600 });
    await reel.done();
    await context.close();
  },

  /** Everything is a command, and every command is a few letters away. */
  async palette(browser) {
    const { context, page } = await fresh(browser, { viewport: VIEW, scale: 1, overlay: true });
    await caretIn(page, 3, 0);
    const reel = new Reel(page, 'palette');
    await reel.open();
    await reel.hold(900);
    await reel.chord('Mod+K', 'Commands', { after: 500 });
    await reel.type('moss chalk', { chunk: 1, ms: 75 });
    await reel.hold(800);
    await page.keyboard.press('Enter');
    await reel.hold(1500, 300);

    await reel.chord('Mod+K', '', { after: 400 });
    await reel.type('narrow', { chunk: 1, ms: 70 });
    await reel.hold(700);
    await page.keyboard.press('Enter');
    await reel.hold(1500, 400);

    await reel.chord('Mod+K', '', { after: 400 });
    await reel.type('export', { chunk: 1, ms: 70 });
    await reel.hold(700);
    await page.keyboard.press('Enter');
    await reel.hold(2200, 400);
    await page.keyboard.press('Escape');
    await reel.hold(900, 200);
    await reel.done();
    await context.close();
  },

  /** Panels get out of the way; document settings change the paper live. */
  async inspector(browser) {
    const { context, page } = await fresh(browser, {
      viewport: VIEW,
      scale: 1,
      overlay: true,
      palette: 'mossChalk',
    });
    await caretIn(page, 3, 0);
    const reel = new Reel(page, 'inspector');
    await reel.open();
    await reel.hold(900);
    await reel.chord('Mod+\\', 'Hide the side panel', { after: 800 });
    await reel.chord('Mod+.', 'Document settings', { after: 900 });

    const narrow = await byText(page, '#inspector .insp-seg-btn', 'Narrow');
    await reel.click(narrow.x, narrow.y, { hold: 1300 });
    const top = await rect(page, '.insp-edges input');
    await reel.click(top.x, top.y, { hold: 200 });
    await page.keyboard.press('Control+A');
    await reel.type('2', { chunk: 1, ms: 200 });
    await page.keyboard.press('Enter');
    await reel.hold(1300, 400);
    const normal = await byText(page, '#inspector .insp-seg-btn', 'Normal');
    await reel.click(normal.x, normal.y, { hold: 1300 });

    await reel.chord('Mod+.', '', { after: 600 });
    await reel.chord('Mod+\\', 'Show the side panel', { after: 1500 });
    await reel.done();
    await context.close();
  },

  /** Twelve palettes, chosen in Settings. The page stays paper in all of them. */
  async themes(browser) {
    const { context, page } = await fresh(browser, { viewport: VIEW, scale: 1, overlay: true });
    await caretIn(page, 3, 0);
    const reel = new Reel(page, 'themes');
    await reel.open();
    await reel.hold(700);
    await reel.chord('Mod+,', 'Settings', { after: 700 });
    for (const name of ['Oxide', 'Cobalt', 'Moss', 'Bone', 'Moss on chalk', 'Night']) {
      const at = await byText(page, '.set-theme .set-theme-name', name);
      if (!at) continue;
      await reel.click(at.x, at.y, { hold: 900 });
    }
    await page.keyboard.press('Escape');
    await reel.hold(1300, 250);
    await reel.done();
    await context.close();
  },

  /** Find and replace: every match lit, and ticked on the document map. */
  async find(browser) {
    const { context, page } = await fresh(browser, { viewport: VIEW, scale: 1, overlay: true });
    await caretIn(page, 3, 0);
    const reel = new Reel(page, 'find');
    await reel.open();
    await reel.hold(700);
    await reel.chord('Mod+F', 'Find and replace', { after: 500 });
    await reel.type('design', { chunk: 1, ms: 110 });
    await reel.hold(1000, 400);
    for (let i = 0; i < 4; i++) {
      await page.keyboard.press('Enter');
      await reel.hold(520, 200);
    }
    await reel.hold(1200);
    await reel.done();
    await context.close();
  },
};

async function main() {
  const want = process.argv.slice(2);
  const names = want.length ? want : Object.keys(SCENES);
  const browser = await chromium.launch({ executablePath: CHROME });
  for (const n of names) {
    if (!SCENES[n]) throw new Error('no scene called ' + n);
    await SCENES[n](browser);
  }
  await browser.close();
}

await main();
