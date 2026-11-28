const assert = require('node:assert/strict');
const { execFile } = require('node:child_process');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { test } = require('node:test');
const { promisify } = require('node:util');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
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
const readXml = async (zip, part) => new DOMParser().parseFromString(await zip.file(part).async('string'), 'application/xml');
const coreValue = (doc, name) => doc.getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', name)[0]?.textContent;

async function position(zip, slide, text) {
  const doc = await readXml(zip, part(slide));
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
  const [before, after] = await Promise.all([read(input), read(output)]);
  assert.equal(await after.file(part(1)).async('string'), await before.file(part(1)).async('string'));
});

test('CLI sets the filename and Subject, preserving the original and its Title', async t => {
  const { input, named } = await fixture(t);
  const deck = new PptxGenJS();
  deck.subject = 'Old subject';
  deck.title = 'Keep this title';
  deck.addSlide().addText('Notes', { x: 1, y: 1, w: 2, h: 0.5 });
  await deck.writeFile({ fileName: input });
  const original = await fs.readFile(input);
  const run = (...args) => promisify(execFile)(process.execPath, [path.join(__dirname, 'align.js'), input, ...args]);

  await run('--dry-run');
  await assert.rejects(fs.access(named), { code: 'ENOENT' });
  const { stdout } = await run();
  assert.ok(stdout.includes(`Saved ${named}`));
  const props = await readXml(await read(named), 'docProps/core.xml');
  assert.equal(coreValue(props, 'subject'), 'PptxGenJS Presentation');
  assert.equal(coreValue(props, 'title'), 'Keep this title');
  assert.deepEqual(await fs.readFile(input), original);
  await assert.rejects(run(), { code: 1, stderr: /Output already exists/ });
});

test('adds the Subject when the deck has no core properties part', async t => {
  const { input, output } = await fixture(t);
  const deck = new PptxGenJS();
  deck.addSlide();
  await deck.writeFile({ fileName: input });
  const zip = await read(input);
  const serializer = new XMLSerializer();
  zip.remove('docProps/core.xml');
  for (const [part, name, attribute, value] of [
    ['_rels/.rels', 'Relationship', 'Target', 'docProps/core.xml'],
    ['[Content_Types].xml', 'Override', 'PartName', '/docProps/core.xml'],
  ]) {
    const doc = await readXml(zip, part);
    const entry = Array.from(doc.getElementsByTagNameNS('*', name)).find(node => node.getAttribute(attribute) === value);
    entry.parentNode.removeChild(entry);
    zip.file(part, serializer.serializeToString(doc));
  }
  await fs.writeFile(input, await zip.generateAsync({ type: 'nodebuffer' }));

  await align(input, { output });
  const saved = await read(output);
  assert.equal(coreValue(await readXml(saved, 'docProps/core.xml'), 'subject'), 'PptxGenJS Presentation');
  assert.match(await saved.file('_rels/.rels').async('string'), /metadata\/core-properties" Target="docProps\/core.xml"/);
  assert.match(await saved.file('[Content_Types].xml').async('string'), /PartName="\/docProps\/core.xml" ContentType="application\/vnd.openxmlformats-package.core-properties\+xml"/);
});
