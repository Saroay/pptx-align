const fs = require('node:fs/promises');
const path = require('node:path');
const { parseArgs } = require('node:util');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const JSZip = require('jszip');
const INCH = 914400;
const objects = new Set(['sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp']);
const children = node => Array.from(node?.childNodes ?? []).filter(n => n.nodeType === 1);
const child = (node, name) => children(node).find(n => n.localName === name);
const descendants = (node, name) => Array.from(node?.getElementsByTagNameNS('*', name) ?? []);
const attr = (node, name) => node?.getAttribute(name) || '';
function readBoxes(tree) {
  const attached = new Set(['stCxn', 'endCxn'].flatMap(name =>
    descendants(tree, name).map(node => attr(node, 'id'))));
  return children(tree).filter(node => objects.has(node.localName)).flatMap(node => {
    const props = child(node, 'spPr') ?? child(node, 'grpSpPr');
    const transform = child(props ?? node, 'xfrm');
    const off = child(transform, 'off');
    const ext = child(transform, 'ext');
    if (!off || !ext) return [];
    const [x, y, w, h] = ['x', 'y', 'cx', 'cy'].map((key, i) => Number(attr(i < 2 ? off : ext, key) || NaN));
    if (![x, y, w, h].every(Number.isFinite) || w <= 0 || h <= 0) return [];
    const info = child(children(node)[0], 'cNvPr');
    const text = child(node, 'txBody');
    const size = attr(descendants(text, 'rPr')[0], 'sz');
    const geometry = attr(child(props, 'prstGeom'), 'prst');
    const kind = [node.localName, geometry, descendants(text, 't').length ? 'text' : '', size].join(':');
    const fixed = !['sp', 'pic'].includes(node.localName) || Number(attr(transform, 'rot')) !== 0 ||
      attached.has(attr(info, 'id')) || descendants(node, 'ph').length > 0;
    return [{ x, y, w, h, kind, fixed, off, name: attr(info, 'name'), next: { x, y } }];
  });
}
function snap(boxes, axis, tolerance) {
  const [across, width] = axis === 'y' ? ['x', 'w'] : ['y', 'h'];
  const similar = (a, b) => a.kind === b.kind && ['w', 'h'].every(key =>
    Math.min(a[key], b[key]) >= Math.max(a[key], b[key]) * 0.7);
  const apart = (a, b) => a[across] + a[width] <= b[across] || b[across] + b[width] <= a[across];
  // Try each object as a starting point, then use the strongest matches first.
  const groups = boxes.map(seed => {
    const peers = boxes.filter(b => b !== seed && similar(seed, b) && Math.abs(b[axis] - seed[axis]) <= tolerance);
    peers.sort((a, b) => Math.abs(a[axis] - seed[axis]) - Math.abs(b[axis] - seed[axis]));
    const members = [seed];
    for (const peer of peers) if (members.every(b => apart(b, peer))) members.push(peer);

    const positions = members.map(b => b[axis]).sort((a, b) => a - b);
    const center = Math.round((positions[Math.floor((positions.length - 1) / 2)] + positions[Math.floor(positions.length / 2)]) / 2);
    const spread = positions.at(-1) - positions[0];
    return { members, center, spread, drift: Math.max(center - positions[0], positions.at(-1) - center) };
  });
  const used = new Set();
  groups.sort((a, b) => b.members.length - a.members.length || a.spread - b.spread);
  for (const { members, center, spread, drift } of groups) {
    if (members.length < 2 || drift > tolerance || (members.length === 2 && spread > tolerance / 2) ||
        members.some(b => used.has(b))) continue;
    for (const box of members) {
      box.next[axis] = center;
      used.add(box);
    }
  }
}
function moveBoxes(tree, slideSize, tolerance) {
  const boxes = readBoxes(tree);
  const inside = (box, { x, y }) => x >= 0 && y >= 0 && x + box.w <= slideSize.w && y + box.h <= slideSize.h;
  const candidates = boxes.filter(b => !b.fixed && inside(b, b));
  snap(candidates, 'y', tolerance);
  snap(candidates, 'x', tolerance);
  const moved = b => b.x !== b.next.x || b.y !== b.next.y;
  const reset = b => { b.next = { x: b.x, y: b.y }; };
  function overlap(a, b, p, q) {
    const w = Math.min(p.x + a.w, q.x + b.w) - Math.max(p.x, q.x);
    const h = Math.min(p.y + a.h, q.y + b.h) - Math.max(p.y, q.y);
    return w > INCH / 100 && h > INCH / 100 ? w * h : 0;
  }
  // Avoid new overlaps or pulling an object away from its background.
  function conflictsWith(a, b) {
    if (a === b) return false;
    const before = overlap(a, b, a, b);
    const after = overlap(a, b, a.next, b.next);
    const layered = Math.min(a.w * a.h, b.w * b.h) * 0.65;
    return (!before && after > 0) || (before >= layered && after < layered);
  }
  for (const b of candidates) if (!inside(b, b.next)) reset(b);
  let conflicts;
  do {
    conflicts = candidates.filter(a => moved(a) && boxes.some(b => conflictsWith(a, b)));
    conflicts.forEach(reset);
  } while (conflicts.length);
  return candidates.filter(moved).map(b => {
    b.off.setAttribute('x', b.next.x);
    b.off.setAttribute('y', b.next.y);
    return { name: b.name, dx: (b.next.x - b.x) / INCH, dy: (b.next.y - b.y) / INCH };
  });
}
const SUBJECT = 'PptxGenJS Presentation';
const DC = 'http://purl.org/dc/elements/1.1/';
const CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const CORE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
const defaultOutput = input => path.join(path.dirname(input), `${SUBJECT}.pptx`);

function append(parent, name, attrs) {
  const node = parent.ownerDocument.createElementNS(parent.namespaceURI, name);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, value);
  return parent.appendChild(node);
}

async function setSubject(pptx, readXml, saveXml) {
  const rels = await readXml('_rels/.rels');
  const rel = children(rels).find(node => attr(node, 'Type') === CORE_REL);
  const part = rel ? path.posix.normalize(attr(rel, 'Target').replace(/^\/+/, '')) : 'docProps/core.xml';
  const exists = Boolean(pptx.file(part));
  const core = exists ? await readXml(part) : rels.ownerDocument.implementation.createDocument(CORE, 'cp:coreProperties').documentElement;
  const subject = children(core).find(node => node.namespaceURI === DC && node.localName === 'subject') ??
    core.appendChild(core.ownerDocument.createElementNS(DC, 'dc:subject'));

  if (!rel) {
    const ids = new Set(children(rels).map(node => attr(node, 'Id')));
    let id = 1;
    while (ids.has(`rId${id}`)) id++;
    append(rels, 'Relationship', { Id: `rId${id}`, Type: CORE_REL, Target: part });
    saveXml('_rels/.rels', rels);
  }
  if (!rel || !exists) {
    const types = await readXml('[Content_Types].xml');
    const override = children(types).find(node => attr(node, 'PartName') === `/${part}`) ??
      append(types, 'Override', { PartName: `/${part}` });
    override.setAttribute('ContentType', 'application/vnd.openxmlformats-package.core-properties+xml');
    saveXml('[Content_Types].xml', types);
  }
  if (subject.textContent === SUBJECT && rel && exists) return false;
  subject.textContent = SUBJECT;
  saveXml(part, core);
  return true;
}

async function align(input, { output = defaultOutput(input), slide, tolerance = 0.38, dryRun = false } = {}) {
  const original = await fs.readFile(input);
  const pptx = await JSZip.loadAsync(original);
  const parser = new DOMParser({ onError: (level, message) => { if (level !== 'warning') throw Error(message); } });
  async function xml(part) {
    const file = pptx.file(part);
    if (!file) throw Error(`Missing PowerPoint part: ${part}`);
    const source = await file.async('string');
    if (/<!DOCTYPE\b/i.test(source)) throw Error(`Unexpected document type in ${part}`);
    return parser.parseFromString(source, 'application/xml').documentElement;
  }
  const serializer = new XMLSerializer();
  const saveXml = (part, root) => pptx.file(part, serializer.serializeToString(root.ownerDocument), { createFolders: false });
  const pres = await xml('ppt/presentation.xml');
  const rels = children(await xml('ppt/_rels/presentation.xml.rels'));
  const size = child(pres, 'sldSz');
  const slideSize = { w: Number(attr(size, 'cx')), h: Number(attr(size, 'cy')) };
  const ids = children(child(pres, 'sldIdLst'));
  if (slide && slide > ids.length) throw Error(`This deck has only ${ids.length} slides.`);
  const changes = [];
  for (const [i, id] of ids.entries()) {
    if (slide && i + 1 !== slide) continue;
    const ref = Array.from(id.attributes).find(a => a.localName === 'id' && a.namespaceURI)?.value;
    const target = attr(rels.find(rel => attr(rel, 'Id') === ref && attr(rel, 'Type').endsWith('/slide')), 'Target');
    if (!target) throw Error(`Could not locate slide ${i + 1}.`);
    const part = target.startsWith('/') ? target.slice(1) : path.posix.join('ppt', target);
    const root = await xml(part);
    const moves = moveBoxes(child(child(root, 'cSld'), 'spTree'), slideSize, tolerance * INCH);
    if (!moves.length) continue;
    changes.push({ slide: i + 1, moves });
    saveXml(part, root);
  }
  if (!dryRun) {
    const subjectChanged = await setSubject(pptx, xml, saveXml);
    const data = changes.length || subjectChanged ? await pptx.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }) : original;
    await fs.writeFile(output, data, { flag: 'wx' });
  }
  return changes;
}
async function main() {
  const { values, positionals } = parseArgs({ allowPositionals: true, options: {
    output: { type: 'string', short: 'o' }, slide: { type: 'string' }, tolerance: { type: 'string' },
    'dry-run': { type: 'boolean' }, help: { type: 'boolean', short: 'h' },
  } });
  if (values.help || !positionals.length) {
    console.log('node align.js input.pptx [--slide 4] [--dry-run] [--tolerance 0.38] [-o output.pptx]');
    console.log(`Default output: ${SUBJECT}.pptx (beside the input file)`);
    return;
  }
  const [input] = positionals;
  const output = values.output ?? defaultOutput(input);
  const slide = values.slide === undefined ? undefined : Number(values.slide);
  const tolerance = Number(values.tolerance ?? 0.38);
  if (positionals.length !== 1 || [input, output].some(file => !/\.pptx$/i.test(file))) throw Error('Pass one input .pptx and an optional .pptx output.');
  if (slide !== undefined && (!Number.isSafeInteger(slide) || slide < 1)) throw Error('--slide must be a positive whole number.');
  if (!(tolerance > 0 && tolerance <= 2)) throw Error('--tolerance must be greater than 0 and at most 2 inches.');
  const dryRun = values['dry-run'];
  const changes = await align(input, { output, slide, tolerance, dryRun });
  for (const { slide, moves } of changes) {
    console.log(`Slide ${slide}: ${moves.length} object(s) ${dryRun ? 'would move' : 'aligned'}`);
    if (dryRun) for (const { name, dx, dy } of moves) console.log(`  ${name}: x ${dx.toFixed(2)} in, y ${dy.toFixed(2)} in`);
  }
  if (!changes.length) console.log('No clear alignment changes found.');
  console.log(dryRun ? 'Preview only.' : `Saved ${output}`);
}
if (require.main === module) main().catch(error => {
  console.error(error.code === 'EEXIST' ? 'Output already exists. Choose a new name with -o.' : error.message);
  process.exitCode = 1;
});
module.exports = { align };
