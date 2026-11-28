const assert = require('node:assert/strict');
const { execFile } = require('node:child_process');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { test } = require('node:test');
const { promisify } = require('node:util');
const { DOMParser } = require('@xmldom/xmldom');
const JSZip = require('jszip');
const PptxGenJS = require('pptxgenjs');
const { align } = require('./align');

async function fixture(t) {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'pptx-align-'));
  const files = {
    input: path.join(folder, 'before.pptx'), output: path.join(folder, 'after.pptx'),
    all: path.join(folder, 'all.pptx'), named: path.join(folder, 'PptxGenJS Presentation.pptx'),
  };
  t.after(async () => {
    await Promise.all(Object.values(files).map(file => fs.rm(file, { force: true })));
    await fs.rmdir(folder);
  });
  return files;
}

const part = number => `ppt/slides/slide${number}.xml`;
const read = async file => JSZip.loadAsync(await fs.readFile(file));

async function position(zip, slide, text) {
  const doc = new DOMParser().parseFromString(await zip.file(part(slide)).async('string'), 'application/xml');
  const shapes = Array.from(doc.getElementsByTagNameNS('*', 'sp'));
  const shape = shapes.find(s => s.getElementsByTagNameNS('*', 't')[0]?.textContent === text);
  const off = shape.getElementsByTagNameNS('*', 'off')[0];
  return ['x', 'y'].map(key => Number(off.getAttribute(key)) / 914400);
}

test('aligns both axes without hard-coded text, and can restrict changes to one slide', async t => {
  const { input, output, all } = await fixture(t);
  const deck = new PptxGenJS();
  const row = deck.addSlide();
  const col = deck.addSlide();
  const dims = { w: 1.5, h: 0.5, fontSize: 18 };
  ['Mercury', 'Venus', 'Earth'].forEach((label, i) => row.addText(label, { ...dims, x: 1 + 2 * i, y: i === 1 ? 1.25 : 1 }));
  ['Spring', 'Summer', 'Fall'].forEach((label, i) => col.addText(label, { ...dims, x: i === 1 ? 1.25 : 1, y: 1 + i }));
  await deck.writeFile({ fileName: input });

  assert.deepEqual((await align(input, { dryRun: true })).map(s => s.slide), [1, 2]);
  await assert.rejects(fs.access(output), { code: 'ENOENT' });
  await align(input, { output, slide: 1 });
  const [before, after] = await Promise.all([read(input), read(output)]);
  assert.deepEqual(await position(before, 1, 'Venus'), [3, 1.25]);
  assert.deepEqual(await position(after, 1, 'Venus'), [3, 1]);
  assert.equal(await before.file(part(2)).async('string'), await after.file(part(2)).async('string'));
  assert.deepEqual((await align(output, { dryRun: true })).map(s => s.slide), [2]);
  await align(input, { output: all });
  assert.deepEqual(await position(await read(all), 2, 'Summer'), [1, 2]);
  await assert.rejects(align(input, { output }), { code: 'EEXIST' });
});

test('skips a move that would newly overlap another object', async t => {
  const { input, output } = await fixture(t);
  const deck = new PptxGenJS();
  const slide = deck.addSlide();
  for (const [i, y] of [1, 1.15, 1].entries()) slide.addText(`Label ${i}`, { x: 1 + 2 * i, y, w: 1.5, h: 0.5 });
  slide.addShape(deck.ShapeType.rect, { x: 3, y: 0.8, w: 1, h: 0.25 });
  await deck.writeFile({ fileName: input });
  assert.deepEqual(await align(input, { output }), []);
  assert.deepEqual(await fs.readFile(output), await fs.readFile(input));
});

test('CLI uses the requested default filename beside the input and never overwrites it', async t => {
  const { input, named } = await fixture(t);
  const deck = new PptxGenJS();
  deck.addSlide().addText('Notes', { x: 1, y: 1, w: 2, h: 0.5 });
  await deck.writeFile({ fileName: input });
  const original = await fs.readFile(input);
  const run = (...args) => promisify(execFile)(process.execPath, [path.join(__dirname, 'align.js'), input, ...args]);

  await run('--dry-run');
  await assert.rejects(fs.access(named), { code: 'ENOENT' });
  const { stdout } = await run();
  assert.ok(stdout.includes(`Saved ${named}`));
  assert.deepEqual(await fs.readFile(named), original);
  assert.deepEqual(await fs.readFile(input), original);
  await assert.rejects(run(), { code: 1, stderr: /Output already exists/ });
});
