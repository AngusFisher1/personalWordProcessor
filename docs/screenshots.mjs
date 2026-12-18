/**
 * The still screenshots, captured from the running application.
 *
 * They were mockups once, and mockups drift: the first set showed a library
 * with folders and a preview pane that this program has never had. These are
 * driven through the real app in a real browser, so a screenshot that stops
 * being true is a screenshot that stops matching the next run of this file.
 *
 * The document in them is invented (docs/fixture.mjs). For the animations,
 * see docs/gifs.mjs.
 *
 *   npm run dev                          # in another terminal
 *   npm i --no-save playwright-core      # not a project dependency
 *   node docs/screenshots.mjs [outDir]
 *
 * Uses the Chrome already installed on the machine rather than downloading
 * one; set CHROME_PATH if it is somewhere unusual.
 */
import { mkdir } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium, CHROME, fresh, caretIn } from './fixture.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const OUT = process.argv[2] ?? join(HERE, 'screenshots');
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control';

async function shot(page, name) {
  await page.waitForTimeout(350);
  await page.screenshot({ path: `${OUT}/${name}.png` });
  console.log('  wrote ' + name + '.png');
}

/** Run a registered command by typing it into the palette, as a person would. */
async function command(page, text) {
  await page.keyboard.press(`${MOD}+k`);
  await page.waitForTimeout(200);
  await page.keyboard.type(text, { delay: 25 });
  await page.waitForTimeout(150);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(400);
}

async function frameBreak(page, frac) {
  await page.evaluate((frac) => {
    const pages = document.querySelectorAll('#doc .page');
    const doc = document.getElementById('doc');
    const gap = pages[0].getBoundingClientRect().bottom - doc.getBoundingClientRect().top;
    doc.scrollTop += gap - doc.clientHeight * frac;
  }, frac);
}

const SHOTS = {
  /* The editing view, with a page break in frame: pagination is the thesis. */
  async '01-editing'(browser) {
    const { context, page } = await fresh(browser);
    await caretIn(page, 15, 40);
    await frameBreak(page, 0.62);
    await shot(page, '01-editing');
    await context.close();
  },

  /* A mouse selection, with the bubble over its first line. */
  async '02-selection'(browser) {
    const { context, page } = await fresh(browser);
    const r = await page.evaluate(() => {
      const blk = document.querySelectorAll('#doc .page-content .blk')[7];
      const t = blk.firstChild;
      const range = document.createRange();
      range.setStart(t, 0);
      range.setEnd(t, 0);
      const a = range.getClientRects()[0] ?? blk.getBoundingClientRect();
      return { x: a.left + 1, y: a.top + a.height / 2, w: blk.getBoundingClientRect().width };
    });
    await page.mouse.move(r.x, r.y);
    await page.mouse.down();
    await page.mouse.move(r.x + r.w * 0.62, r.y, { steps: 8 });
    await page.mouse.up();
    await shot(page, '02-selection');
    await context.close();
  },

  async '03-command-palette'(browser) {
    const { context, page } = await fresh(browser);
    await caretIn(page, 6, 0);
    await page.keyboard.press(`${MOD}+k`);
    await page.waitForTimeout(250);
    await page.keyboard.type('ex', { delay: 40 });
    await shot(page, '03-command-palette');
    await context.close();
  },

  async '04-library'(browser) {
    const { context, page } = await fresh(browser, { ui: { navTab: 'files' } });
    await shot(page, '04-library');
    await context.close();
  },

  async '05-find-replace'(browser) {
    const { context, page } = await fresh(browser);
    await caretIn(page, 3, 0);
    await page.keyboard.press(`${MOD}+f`);
    await page.waitForTimeout(250);
    await page.keyboard.type('design', { delay: 45 });
    await page.waitForTimeout(600);
    await shot(page, '05-find-replace');
    await context.close();
  },

  async '06-header-footer'(browser) {
    const { context, page } = await fresh(browser);
    await caretIn(page, 3, 0);
    await command(page, 'edit header');
    await page.evaluate(() => (document.getElementById('doc').scrollTop = 0));
    await shot(page, '06-header-footer');
    await context.close();
  },

  async '07-export'(browser) {
    const { context, page } = await fresh(browser);
    await caretIn(page, 4, 0);
    await page.keyboard.press(`${MOD}+Shift+E`);
    await shot(page, '07-export');
    await context.close();
  },

  async '08-empty'(browser) {
    const { context, page } = await fresh(browser, { open: 'doc-empty' });
    await caretIn(page, 0, 0);
    await shot(page, '08-empty');
    await context.close();
  },

  async '09-light'(browser) {
    const { context, page } = await fresh(browser, { palette: 'mossStone' });
    await caretIn(page, 5, 0);
    await shot(page, '09-light');
    await context.close();
  },

  /* Document settings on the right, the nav panel put away. */
  async '10-inspector'(browser) {
    const { context, page } = await fresh(browser, {
      palette: 'mossChalk',
      ui: { navCollapsed: true, inspectorOpen: true },
    });
    await caretIn(page, 3, 0);
    await shot(page, '10-inspector');
    await context.close();
  },

  async '11-settings'(browser) {
    const { context, page } = await fresh(browser, { palette: 'bone' });
    await caretIn(page, 3, 0);
    await page.keyboard.press(`${MOD}+Comma`);
    await shot(page, '11-settings');
    await context.close();
  },
};

async function main() {
  await mkdir(OUT, { recursive: true });
  const browser = await chromium.launch({ executablePath: CHROME });
  for (const [, run] of Object.entries(SHOTS)) await run(browser);
  await browser.close();
  console.log('done');
}

await main();
