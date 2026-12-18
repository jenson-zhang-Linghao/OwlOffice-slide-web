// Reproducible local fixtures for the desktop compatibility matrix. No network or user documents.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { createServer } from 'vite';

const out = await mkdtemp(join(tmpdir(), 'owloffice-ppt-'));
const desktop = process.argv.includes('--libreoffice');
const office = process.env.SOFFICE || (process.platform === 'darwin'
  ? '/Applications/LibreOffice.app/Contents/MacOS/soffice' : 'soffice');
const file = name => join(out, name);
const read = async name => Uint8Array.from(await readFile(name)).buffer;
const results = [];
console.log('PPT artifacts', out);

function convert(format, ...names) {
  execFileSync(office, [`-env:UserInstallation=${pathToFileURL(file('profile')).href}`,
    '--headless', '--convert-to', format, '--outdir', out, ...names.map(file)], { timeout: 90000, stdio: 'inherit' });
}

async function makeLinks() {
  const zip = await JSZip.loadAsync(await readFile('public/forma.pptx'));
  const xml = 'ppt/slides/slide1.xml', rels = 'ppt/slides/_rels/slide1.xml.rels';
  const link = '<a:hlinkClick r:id="testPage" action="ppaction://hlinksldjump"/>';
  const web = '<a:hlinkClick r:id="testWeb"/>';
  const run = (text, action = '') => `<a:r><a:rPr sz="2200">${action}</a:rPr><a:t>${text}</a:t></a:r>`;
  const shape = (id, content, action = '') => `<p:sp><p:nvSpPr>
    <p:cNvPr id="${id}" name="Shape ${id}">${action}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="200000" y="${300000 + 1500000 * (id - 2)}"/><a:ext cx="8800000" cy="1100000"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/><a:p>${content}</a:p></p:txBody></p:sp>`;
  const effects = [2, 4].map((id, i) => {
    const n = 3 + i * 4;
    return `<p:par><p:cTn id="${n}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
      <p:childTnLst><p:par><p:cTn id="${n+1}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">
      <p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
      <p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${n+2}" dur="500"/>
      <p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cBhvr></p:animEffect>
      </p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
  }).join('');
  const prefix = (await zip.file(xml).async('string')).split('<p:cSld')[0];
  zip.file(xml, prefix + `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>
    <p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
    ${shape(2, run('Jump to target'), link)}
    ${shape(3, run('Read ') + run('website', web) + run(' and ') + run('target', link))}
    ${shape(4, run('More'), web)}</p:spTree></p:cSld>
    <p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
    <p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">
    <p:childTnLst>${effects}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>
    <p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="4" grpId="0"/></p:bldLst></p:timing></p:sld>`);
  const base = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  zip.file(rels, (await zip.file(rels).async('string')).replace('</Relationships>', `
    <Relationship Id="testPage" Type="${base}/slide" Target="slide3.xml"/>
    <Relationship Id="testWeb" Type="${base}/hyperlink" Target="https://example.test/report" TargetMode="External"/>
    </Relationships>`));
  await writeFile(file('source.pptx'), await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

async function verifyDesktop(name, page, target) {
  const zip = await JSZip.loadAsync(await readFile(file(name + '.pptx')));
  const xml = await zip.file(`ppt/slides/slide${page}.xml`).async('string');
  const rels = await zip.file(`ppt/slides/_rels/slide${page}.xml.rels`).async('string');
  const elements = tag => [...xml.matchAll(new RegExp('<p:' + tag + ' [^>]+>', 'g'))].map(m => m[0]);
  const shapes = elements('cNvPr').slice(1).map(v => v.match(/\bid="(\d+)"/)?.[1]);
  const animation = elements('spTgt').map(v => v.match(/spid="(\d+)"/)?.[1]);
  assert.deepEqual(animation, [shapes[0], shapes[2]]);
  const relationships = [...rels.matchAll(/<Relationship [^>]+>/g)].map(m => m[0]);
  const destinations = [...xml.matchAll(/<a:hlinkClick [^>]*r:id="([^"]+)"/g)].map(([, id]) =>
    relationships.find(r => r.includes(`Id="${id}"`))?.match(/Target="([^"]+)"/)?.[1]);
  const local = `slide${target}.xml`, site = 'https://example.test/report';
  assert.deepEqual(destinations, [local, site, local, site]);
  assert.match(xml, /<a:t>website<\/a:t>/);
  assert.match(xml, /<a:t>target<\/a:t>/);
  results.push({ name, page, animation, destinations });
}

const server = await createServer({ configFile: false, server: { middlewareMode: true, hmr: false, ws: false, watch: null },
  optimizeDeps: { noDiscovery: true } });
try {
  const load = name => server.ssrLoadModule('/src/' + name + '.ts');
  const { EditSession, createTextBox, editObjectText, objectText } = await load('edit-session');
  const { readPptDocument } = await load('legacy/ppt');
  const { writePresentation, pptMime } = await load('save');
  const { createTable } = await load('table-edit');
  const { changeTable, cellRange } = await load('table-grid');
  // Node does not decode images. This pass tests the file structure, not the rendered pixels.
  globalThis.Image = class { async decode() {} };
  async function open(bytes) {
    const { presentation, source } = await readPptDocument(bytes);
    return new EditSession(presentation, source);
  }
  async function save(session, slides, name) {
    session.apply(0, slides);
    const start = performance.now();
    const blob = await writePresentation(session.document, session.source);
    const bytes = await blob.arrayBuffer();
    assert.equal(blob.type, pptMime);
    const elapsed = Math.round(performance.now() - start);
    const next = await open(bytes);
    assert.equal(next.document.slides.length, slides.length);
    await writeFile(file(name + '.ppt'), new Uint8Array(bytes));
    results.push({ name, bytes: bytes.byteLength, saveMs: elapsed, pages: slides.length });
    return next;
  }
  const input = await read('public/forma.ppt');
  const start = performance.now();
  let session = await open(input);
  const openMs = Math.round(performance.now() - start);
  assert.deepEqual(await (await writePresentation(session.document, session.source)).arrayBuffer(), input);
  const deck = session.document, first = deck.slides[0];
  const text = editObjectText(createTextBox(deck, first), { start: 0, end: 0, text: '中文 Abc' });
  const vertical = editObjectText(text, { start: 0, end: 6,
    body: { direction: 'eaVert', columns: 2, columnGap: 8 }, run: { size: 18.25, caps: 'small' } });
  const table = createTable(deck, 3, 3, '#3479A5');
  const merged = changeTable(table, cellRange(table, 0, 1), 'merge');
  const title = { ...vertical, frame: { ...vertical.frame, x: 10, y: 8, width: 84, height: 200 } };
  const sample = { ...first, notes: 'Round 1', objects: [title, merged] };
  session = await save(session, [sample, ...deck.slides.slice(1)], 'layout-1');
  for (let i = 2; i <= 3; i++) {
    const [slide, ...rest] = session.document.slides;
    session = await save(session, [{ ...slide, notes: 'Round ' + i }, ...rest], 'layout-' + i);
    const [box, grid] = session.document.slides[0].objects;
    assert.equal(objectText(box), '中文 Abc');
    assert.equal(box.text.columns, 2);
    assert.equal(box.text.paragraphs[0].runs[0].style.size, 18.25);
    assert.equal(grid.cells[0].colSpan, 2);
    assert.equal(session.document.slides[0].notes, 'Round ' + i);
  }
  await makeLinks();
  if (desktop) {
    convert('ppt:MS PowerPoint 97', 'source.pptx');
    const original = await open(await read(file('source.ppt')));
    const [slide, ...rest] = original.document.slides;
    const edited = editObjectText(slide.objects[1], { start: 0, end: 0, text: '前言📈 ' });
    const changed = { ...slide, objects: [slide.objects[0], edited, slide.objects[2]] };
    const once = await save(original, [changed, { ...changed, duplicate: true }, ...rest], 'links-1');
    const [a, b, c, d, ...end] = once.document.slides;
    await save(once, [a, { ...b, notes: 'Second edit' }, d, c, ...end], 'links-2');
    convert('pptx', 'links-1.ppt', 'links-2.ppt', 'layout-3.ppt');
    for (const page of [1, 2]) {
      await verifyDesktop('links-1', page, 4);
      await verifyDesktop('links-2', page, 3);
    }
    const layout = await JSZip.loadAsync(await readFile(file('layout-3.pptx')));
    const xml = await layout.file('ppt/slides/slide1.xml').async('string');
    assert.match(xml, /vert="eaVert"/);
    assert.match(xml, /gridSpan="2"/);
  }
  const verify = process.argv.indexOf('--desktop');
  if (verify !== -1) {
    const files = process.argv.slice(verify + 1, verify + 3);
    assert.equal(files.length, 2, 'Expected --desktop <edited links.ppt> <edited layout.ppt>');
    for (const [i, name] of files.entries()) {
      const imported = await open(await read(name));
      const [page, ...rest] = imported.document.slides;
      assert.equal(rest.length, i ? 4 : 5);
      assert.equal(objectText(page.objects[0]), 'PPT roundtrip');
      if (i) {
        assert.equal(page.objects[0].text.direction, 'eaVert');
        assert.equal(page.objects[1].cells[0].colSpan, 2);
        assert.equal(page.objects[1].cells.length, 8);
        assert.equal(page.notes, 'Round 3');
      } else {
        assert.equal(objectText(page.objects[1]), '前言📈 Read website and target');
      }
      const box = editObjectText(page.objects[0], { start: 0, end: 0, text: '再次编辑 ' });
      const changed = { ...page, objects: [box, ...page.objects.slice(1)] };
      const reopened = await save(imported, [changed, ...rest], i ? 'desktop-layout' : 'desktop-links');
      assert.equal(objectText(reopened.document.slides[0].objects[0]), '再次编辑 PPT roundtrip');
    }
  }
  const report = { node: process.version, openMs, libreOffice: desktop ? execFileSync(office, ['--version'], { encoding: 'utf8' }).trim() : null,
    results, peakRssKiB: process.resourceUsage().maxRSS };
  await writeFile(file('report.json'), JSON.stringify(report, null, 2));
  console.log(report);
} finally {
  await server.close();
}
