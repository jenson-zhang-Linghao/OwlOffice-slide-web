import { readPptDocument } from '../src/legacy/ppt';
import { CompoundFile } from '../src/legacy/compound-file';
import { liveDocument, records, RecordType as R } from '../src/legacy/ppt-records';
import { EditSession } from '../src/edit-session';
import { readPictureFile } from '../src/image';
import { createChart, pasteChartData, changeChartType } from '../src/chart-edit';
import { writePresentation } from '../src/save';

const btn = document.querySelector('#start');
const result = document.querySelector('#result');
const files = document.querySelector('#files');
const check = (ok, message) => { if (!ok) throw Error(message); };

function link(blob, name) {
  const a = document.createElement('a');
  a.download = a.textContent = name;
  a.href = URL.createObjectURL(blob);
  files.append(a);
}

function imageCount(buffer) {
  const f = new CompoundFile(buffer);
  const { document } = liveDocument(f.read('PowerPoint Document'), f.read('Current User'));
  const find = (r, type) => records(r).find(c => c.type === type);
  return records(find(find(find(document, R.DrawingGroup), R.DrawingGroupContainer), R.BlipStore)).length;
}

async function open(bytes) {
  const { presentation, source } = await readPptDocument(bytes);
  return new EditSession(presentation, source);
}

async function save(editor, slides) {
  editor.apply(0, slides);
  return writePresentation(editor.document, editor.source);
}

// Create distinct JPEGs without external images or font dependencies.
async function photos(deck) {
  const canvas = document.createElement('canvas');
  canvas.width = 960;
  canvas.height = 540;
  const ctx = canvas.getContext('2d');
  const pixels = ctx.createImageData(canvas.width, canvas.height);
  const images = [];
  let state = 17;
  for (let i = 0; i < 24; i++) {
    for (let p = 0; p < pixels.data.length; p += 4) {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      pixels.data[p] = state >>> 24;
      pixels.data[p + 1] = state >>> 16 & 255;
      pixels.data[p + 2] = state >>> 8 & 255;
      pixels.data[p + 3] = 255;
    }
    ctx.putImageData(pixels, 0, 0);
    const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg', .9));
    const { image, embedded } = await readPictureFile(blob);
    const w = deck.width / 2, h = deck.height / 2;
    images.push({ kind: 'picture', embedded, geometry: i % 4 ? 'rect' : 'ellipse',
      frame: { x: (i % 2) * w + 8, y: (i >> 1 & 1) * h + 8, width: w - 24, height: h - 24,
        rotation: 0, flipX: false, flipY: false },
      fill: { kind: 'image', image, crop: [.125, .125, .125, .125], inset: [0, 0, 0, 0] } });
  }
  return images;
}

async function charts(input) {
  const editor = await open(input);
  const { slides, width, height } = editor.document;
  const original = createChart(editor.document);
  const chart = pasteChartData(original, 0, 1, 'North\tSouth\n12\t34\n-20\t45\n0\t18\n91\t72');
  const items = ['bar', 'line', 'doughnut'].map((type, i) => {
    const item = changeChartType(type === 'doughnut' ? original : chart, type);
    return { ...slides[i], objects: [{ ...item, title: type, frame: { ...item.frame, x: 60, y: 60,
      width: width - 120, height: height - 120 } }] };
  });
  const once = await save(editor, items);
  const next = await open(await once.arrayBuffer());
  const [first, line, ring] = next.document.slides;
  check(first.objects[0].series?.[1]?.values[1] === 45, 'Missing chart series');
  const updated = pasteChartData(first.objects[0], 2, 2, '67.5');
  const twice = await save(next, [first, { ...first, duplicate: true, objects: [updated] }, line, ring]);
  const checkDoc = await open(await twice.arrayBuffer());
  checkCharts(checkDoc.document.slides, 45);
  link(twice, 'charts.ppt');
}

function checkCharts(slides, expected) {
  const charts = slides.map(s => s.objects[0]);
  check(charts.every(c => c?.kind === 'chart'), 'Could not recover editable chart data');
  check(charts[0].series[1].values[1] === expected && charts[1].series[1].values[1] === 67.5, 'Chart copy overwrote source');
  check(charts.map(c => c.type).join() === 'bar,bar,line,doughnut', 'Chart type changed');
  for (const chart of charts.slice(0, 3)) {
    check(chart.series[0].values.join() === '12,-20,0,91', 'Changed negative or zero data');
  }
}

async function run() {
  const input = await (await fetch('/forma.ppt')).arrayBuffer();
  await charts(input);
  const setup = await open(input);
  const original = setup.document.slides[0];
  const images = await photos(setup.document);
  const initial = await save(setup, Array.from({ length: 6 }, (_, i) => ({
    ...original, duplicate: i > 0, objects: images.slice(i * 4, i * 4 + 4),
  })));
  let bytes = await initial.arrayBuffer();
  const report = [];
  for (let round = 0; round <= 3; round++) {
    const start = performance.now();
    const session = await open(bytes);
    const openMs = Math.round(performance.now() - start);
    const pages = session.document.slides;
    check(pages.length === 6 && pages.every(p => p.objects.length === 4), 'Lost pictures');
    check(pages.every(p => p.objects[0].geometry === 'ellipse' &&
      p.objects[0].fill.crop[0] === .125 + round / 64), 'Wrong crop');
    const count = imageCount(bytes);
    const row = { round, openMs, bytes: bytes.byteLength, images: count,
      heapMiB: performance.memory ? Math.round(performance.memory.usedJSHeapSize / 1048576) : null };
    report.push(row);
    result.textContent = JSON.stringify(report, null, 2);
    if (round === 3) break;
    const edited = pages.map(page => {
      const [masked, ...rest] = page.objects;
      const crop = [...masked.fill.crop];
      crop[0] += 1 / 64;
      crop[2] -= 1 / 64;
      const moved = { ...masked, fill: { ...masked.fill, crop }, frame: { ...masked.frame, x: masked.frame.x + 1 } };
      return { ...page, objects: [moved, ...rest] };
    });
    const beforeSave = performance.now();
    const saved = await save(session, edited);
    row.saveMs = Math.round(performance.now() - beforeSave);
    bytes = await saved.arrayBuffer();
    if (round === 2) link(saved, 'pictures.ppt');
  }
  check(report.every(row => row.images === report[0].images), 'Accumulating cropped previews');
  return report;
}

btn.onclick = async () => {
  btn.disabled = true;
  for (const a of files.querySelectorAll('a')) URL.revokeObjectURL(a.href);
  files.replaceChildren();
  result.textContent = 'Preparing sample…';
  try {
    const report = await run();
    result.textContent = 'PASS ' + JSON.stringify(report, null, 2);
  } catch (e) {
    result.textContent = 'FAIL ' + e.stack + '\n' + (e.cause?.stack ?? '');
  } finally {
    btn.disabled = false;
  }
};

async function verifyDesktop(file) {
  const editor = await open(await file.arrayBuffer());
  const slides = editor.document.slides;
  const [page, ...remaining] = slides;
  const [first, ...rest] = page.objects;
  const charts = slides.length === 4;
  const checkPhotos = pages => {
    check(pages.length === 6 && pages.every(p => p.objects.length === 4 &&
      p.objects[0].geometry === 'ellipse' && p.objects.every(o => o.fill?.kind === 'image')), 'Missing image fill');
  };
  if (charts) checkCharts(slides, 45);
  else checkPhotos(slides);
  const next = charts ? pasteChartData(first, 2, 2, '52.5') :
    { ...first, frame: { ...first.frame, x: first.frame.x + 8 } };
  const saved = await save(editor, [{ ...page, objects: [next, ...rest] }, ...remaining]);
  const reopened = (await open(await saved.arrayBuffer())).document.slides;
  if (charts) {
    checkCharts(reopened, 52.5);
    return 'PASS — 4 editable charts, independent copy';
  }
  checkPhotos(reopened);
  check(Math.abs(reopened[0].objects[0].frame.x - next.frame.x) < .1, 'Object did not move');
  const retained = reopened.filter(p => p.objects[0].kind === 'picture' &&
    p.objects[0].fill.crop[0] === .125 + 3 / 64).length;
  return `${retained === 6 ? 'PASS' : 'PARTIAL'} — 24 image fills, ${retained}/6 editable crops`;
}

document.querySelector('#copies').onchange = async event => {
  const output = document.querySelector('#desktop');
  const input = event.target;
  input.disabled = true;
  output.textContent = '';
  for (const file of input.files) {
    try {
      output.textContent += file.name + ' ' + await verifyDesktop(file) + '\n';
    } catch (e) {
      output.textContent += file.name + ' FAIL ' + e.message + '\n';
    }
  }
  input.value = '';
  input.disabled = false;
};
