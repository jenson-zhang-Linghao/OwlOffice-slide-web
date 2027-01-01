import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';
import JSZip from 'jszip';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, ws: false, watch: null }, optimizeDeps: { noDiscovery: true },
});
after(() => server.close());
const { editObjectText, createTextBox, objectText } = await server.ssrLoadModule('/src/edit-session.ts');
const { alignFrames } = await server.ssrLoadModule('/src/align.ts');
const { destination } = await server.ssrLoadModule('/src/thumbnail-order.ts');
const { textAxes, layoutCarets, closestLine, paintText } = await server.ssrLoadModule('/src/text-layout.ts');
const { applyLayout, createLayoutPlaceholder, pasteLayoutPlaceholder, syncLayoutPlaceholders, slideFromLayout, withBackground, centeredCrop, backgroundPlacement, masterBackgroundScope } = await server.ssrLoadModule('/src/slide-design.ts');
const { dragCrop, resetCrop, fillCrop, canCrop } = await server.ssrLoadModule('/src/picture-edit.ts');
const { flipFrames, setDimension, snapMove, unitsPerCm } = await server.ssrLoadModule('/src/object-format.ts');
const { resizeHandles, selectionFrame, objectWithFrame } = await server.ssrLoadModule('/src/object-resize.ts');
const { shapeNames } = await server.ssrLoadModule('/src/home-drawing.ts');
const { diagramPreview } = await server.ssrLoadModule('/src/diagram.ts');
const { readLegacyGeometry } = await server.ssrLoadModule('/src/legacy/ppt-geometry.ts');
const { drawLegacyPage } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
const { RecordType } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
const { traceShape, supportedGeometry } = await server.ssrLoadModule('/src/shape-path.ts');
const { findText, replaceMatches } = await server.ssrLoadModule('/src/slide-search.ts');
const { changeSection, selectSlides, stepSlides, dropSlides, insertCopies, deleteSlides } =
  await server.ssrLoadModule('/src/slide-batch.ts');
const { cellRange, boundsOf, ownersOf, changeTable, availableTableActions, fillCells, borderCells, sizeBands } =
  await server.ssrLoadModule('/src/table-grid.ts');
const { createChart, chartRows, changeChartType, pasteChartData, transposeChart, withChartRows, recolorChart, palettes } =
  await server.ssrLoadModule('/src/chart-edit.ts');
const { chartWorkbook, chartXml } = await server.ssrLoadModule('/src/chart-package.ts');
const { commentPage, reviseComments } = await server.ssrLoadModule('/src/review-data.ts');
const { paintChart } = await server.ssrLoadModule('/src/chart-render.ts');
const { createTable, cellAt, cellShape, updateCell } = await server.ssrLoadModule('/src/table-edit.ts');
const { createConnector, endpoints, ports, dragEndpoint, followConnections, withKeys, relinkCopies } =
  await server.ssrLoadModule('/src/connectors.ts');
const { EditSession } = await server.ssrLoadModule('/src/edit-session.ts');
const { DraftSession, draftInfo } = await server.ssrLoadModule('/src/drafts.ts');
const { readText } = await server.ssrLoadModule('/src/pptx-text.ts');
const { paintFill } = await server.ssrLoadModule('/src/paint-fill.ts');
const { paintSlide } = await server.ssrLoadModule('/src/render.ts');
const { exportName, exportPages, imagePdf } = await server.ssrLoadModule('/src/slide-export.ts');
const slide = { width: 1000, height: 600, objects: [] };
const box = () => createTextBox(slide, slide);
const numbers = { kind: 'number', type: 'arabicPeriod' };
const labels = shape => shape.text.paragraphs.map(p => p.bullet?.text);

test('nested numbering continues outside the nested list and follows inserted paragraphs', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: '甲\n乙\n丙' });
  shape = editObjectText(shape, { start: 0, end: 5, paragraph: { list: numbers } });
  shape = editObjectText(shape, { start: 2, end: 2, paragraph: { indentStep: 1 } });
  assert.deepEqual(labels(shape), ['1.', '1.', '2.']);
  shape = editObjectText(shape, { start: 3, end: 3, text: '\n丁' });
  assert.deepEqual(labels(shape), ['1.', '1.', '2.', '2.']);
  shape = editObjectText(shape, { start: 2, end: 5, paragraph: { indentStep: -1 } });
  assert.deepEqual(labels(shape), ['1.', '2.', '3.', '4.']);
  shape = editObjectText(shape, { start: 1, end: 3, text: '' });
  assert.deepEqual(labels(shape), ['1.', '2.', '3.']);
  assert.equal(objectText(shape), '甲\n丁\n丙');
});

test('a split keeps the imported starting number only on the original paragraph', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'AB' });
  shape = editObjectText(shape, { start: 0, end: 0, paragraph: { list: { ...numbers, start: 7, restart: true } } });
  shape = editObjectText(shape, { start: 1, end: 1, text: '\n' });
  assert.deepEqual(labels(shape), ['7.', '8.']);
  shape = editObjectText(shape, { start: 2, end: 2, paragraph: { list: null } });
  assert.deepEqual(labels(shape), ['7.', undefined]);
  assert.equal(shape.text.paragraphs[1].indent, 0);
});

test('highlight only changes selected runs and survives list edits', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'A🙂B' });
  shape = editObjectText(shape, { start: 1, end: 3, run: { highlight: '#FFFF00' } });
  shape = editObjectText(shape, { start: 2, end: 2, paragraph: { list: { kind: 'bullet', char: '•' } } });
  assert.deepEqual(shape.text.paragraphs[0].runs.map(run => run.style.highlight), [undefined, '#FFFF00', undefined]);
  assert.equal(objectText(shape), 'A🙂B');
});

const frame = (x, width, rotation = 0) => ({ x, y: 50, width, height: 20, rotation, flipX: false, flipY: false });
test('rotated edges align to the slide without changing the rotation', () => {
  const frames = new Map([[1, frame(500, 60, Math.PI / 2)]]);
  const left = alignFrames(frames, slide, 'left', true).get(1);
  assert.ok(Math.abs(left.x + 20) < 1e-7);
  assert.equal(left.rotation, Math.PI / 2);
  assert.equal(alignFrames(frames, slide, 'horizontal', true).size, 0);
});

test('distribution respects unequal widths and the selected reference', () => {
  const frames = new Map([[1, frame(600, 100)], [2, frame(100, 100)], [3, frame(300, 200)]]);
  const selection = alignFrames(frames, slide, 'horizontal', false);
  assert.equal(selection.size, 0);
  frames.set(3, frame(280, 200));
  assert.equal(alignFrames(frames, slide, 'horizontal', false).get(3).x, 300);
  const all = alignFrames(frames, slide, 'horizontal', true);
  assert.deepEqual([all.get(2).x, all.get(3).x, all.get(1).x], [150, 400, 750]);
});

test('dropping next to the source is a no-op, moving past it accounts for removal', () => {
  assert.deepEqual([0, 1, 2, 3, 4].map(gap => destination(1, gap)), [0, 1, 1, 2, 3]);
});

const metrics = {
  measureText: text => ({ width: text.length * 8, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2 }),
};

test('clear formatting restores each paragraph default and leaves neighbouring runs and lists intact', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'abc\ndef' });
  shape.text.paragraphs[1].style = { ...shape.text.paragraphs[1].style, size: 16 };
  shape = editObjectText(shape, { start: 0, end: 7, paragraph: { before: 12, list: numbers },
    run: { size: 50, highlight: '#FFFF00', bold: true, baseline: 0.3 } });
  shape = editObjectText(shape, { start: 1, end: 6, run: { reset: true } });
  const [a, b] = shape.text.paragraphs;
  assert.deepEqual(a.runs.map(run => run.style.size), [50, 32]);
  assert.deepEqual(b.runs.map(run => run.style.size), [16, 50]);
  assert.equal(a.runs[1].style.highlight, undefined);
  assert.equal(b.runs[0].style.bold, false);
  assert.equal(b.runs[1].style.baseline, 0.3);
  assert.deepEqual(labels(shape), ['1.', '2.']);
  assert.equal(b.before, 12);
  assert.equal(objectText(shape), 'abc\ndef');
});

test('paragraph spacing applies at the caret while vertical alignment applies to the entire box', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'a\nb' });
  shape = editObjectText(shape, { start: 2, end: 2, paragraph: { before: 10, after: 5 } });
  assert.deepEqual(shape.text.paragraphs.map(p => [p.before, p.after]), [[0, 0], [10, 5]]);
  const prior = shape.text.paragraphs;
  shape = editObjectText(shape, { start: 0, end: 1, body: { anchor: 'b' } });
  assert.equal(shape.text.paragraphs, prior);
  const lines = layoutCarets(metrics, { ...shape.text, padding: [0, 0, 0, 0] }, { width: 100, height: 75 });
  assert.deepEqual(lines.map(line => line.y), [40, 60]);
});

test('painting, caret hit testing and bullets use the same column geometry', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'a\nb\nc' });
  shape = editObjectText(shape, { start: 0, end: 5, paragraph: { list: numbers } });
  shape = editObjectText(shape, { start: 1, end: 1, body: { columns: 2, columnGap: 12, anchor: 'ctr' } });
  const body = { ...shape.text, padding: [0, 0, 0, 0] };
  const bounds = { width: 212, height: 24 };
  const lines = layoutCarets(metrics, body, bounds);
  assert.deepEqual(lines.map(l => l.columnX), [0, 0, 112]);
  assert.deepEqual(lines.map(l => l.y), [2, 12, 2]);
  assert.equal(closestLine(lines, 120, 18), 2);
  assert.equal(closestLine(lines, 80, 18), 1);
  const calls = [];
  paintText({ ...metrics, fillText: (text, x, y) => calls.push([text, x, y]) }, body, bounds);
  assert.deepEqual(calls.slice(-2), [['3.', 112, 10], ['c', lines[2].stops[0].x, 10]]);
  const rtl = layoutCarets(metrics, { ...body, rtlColumns: true }, bounds);
  assert.deepEqual(rtl.map(l => l.columnX), [112, 112, 0]);
});

test('column wrapping preserves text offsets and flows into the final column', () => {
  const shape = editObjectText(box(), { start: 0, end: 0, text: 'abcdefg' });
  const body = { ...shape.text, padding: [0, 0, 0, 0], columns: 2, columnGap: 4 };
  const lines = layoutCarets(metrics, body, { width: 52, height: 10 });
  assert.deepEqual(lines.map(l => [l.columnX, l.y, l.stops[0].offset, l.stops.at(-1).offset]),
    [[0, 0, 0, 3], [28, 0, 3, 6], [28, 10, 6, 7]]);
});

test('a new multi-column layout enables wrapping and preserves original run data', () => {
  const shape = editObjectText(box(), { start: 0, end: 0, text: 'wrap' });
  shape.text.wrap = false;
  const updated = editObjectText(shape, { start: 0, end: 2, body: { columns: 2, columnGap: 8 } });
  assert.equal(updated.text.wrap, true);
  assert.equal(shape.text.wrap, false);
  assert.equal(updated.text.paragraphs, shape.text.paragraphs);
});

test('clear at the insertion point resets the new text only and accepts later formatting', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'ab' });
  shape = editObjectText(shape, { start: 0, end: 2, run: { bold: true, italic: true } });
  shape = editObjectText(shape, { start: 1, end: 1, text: '甲', typingStyle: { reset: true, underline: true } });
  assert.equal(objectText(shape), 'a甲b');
  const runs = shape.text.paragraphs[0].runs;
  assert.deepEqual(runs.map(r => r.style.bold), [true, false, true]);
  assert.deepEqual(runs.map(r => r.style.underline), [false, true, false]);
});

const slot = (role, index, x = 0) => ({ ...box(), frame: frame(x, 250), placeholder: { role, index } });
const layout = (part, objects) => ({ part, objects, name: part, omitted: 0 });

test('layout switch retains filled placeholders, standalone objects and master artwork separately', () => {
  const template = layout('two', [slot('title', 0), slot('obj', 1), slot('obj', 2)]);
  const initial = slideFromLayout(template);
  const free = box();
  initial.objects = [...initial.objects.map((item, i) => editObjectText(item, { start: 0, end: 0, text: String(i) })), free];
  const target = { ...layout('new', [slot('obj', 2, 10), slot('ctrTitle', 0, 20)]), masterObjects: [box()] };
  const result = applyLayout(initial, target);
  assert.deepEqual(result.objects.map(objectText), ['0', '1', '2', '']);
  assert.equal(result.objects[0].frame.x, 20);
  assert.equal(result.objects[1].placeholder, undefined);
  assert.equal(result.objects[2].frame.x, 10);
  assert.equal(result.objects[3], free);
  assert.equal(result.masterObjects, target.masterObjects);
  assert.equal(initial.objects[0].frame.x, 0);
  assert.equal(objectText(template.objects[0]), '');
});

test('reset restores missing placeholders and keeps text in remaining slots', () => {
  const template = layout('title', [slot('title', 0), slot('subTitle', 1, 60)]);
  const original = slideFromLayout(template);
  const subtitle = editObjectText(original.objects[1], { start: 0, end: 0, text: '副标题内容' });
  const reset = applyLayout({ ...original, objects: [{ ...subtitle, frame: frame(80, 90) }] }, template);
  assert.equal(reset.objects.length, 2);
  assert.equal(reset.objects[0].placeholder.role, 'title');
  assert.equal(reset.objects[1].frame.x, 60);
  assert.equal(objectText(reset.objects[1]), '副标题内容');
});

test('theme background resolves per slide and can be restored to the inherited fill', () => {
  const inherited = { kind: 'solid', color: '#FFFFFF' };
  const theme = { color: '#548023', colorScheme: { slot: 'accent1' } };
  const template = { ...layout('blank', []), background: inherited, fontPalette: { theme: [theme] } };
  const colored = withBackground(slideFromLayout(template), { ...theme, color: '#112233' }, template);
  assert.equal(colored.background.color, theme.color);
  assert.equal(colored.backgroundOverride.colorScheme.slot, 'accent1');
  const restored = withBackground(colored, null, template);
  assert.equal(restored.background, inherited);
  assert.equal(restored.customBackground, false);
});

test('picture placeholders crop at the center without stretching or changing the frame', () => {
  const square = frame(0, 20);
  assert.deepEqual(centeredCrop(square, 200, 100), [0.25, 0, 0.25, 0]);
  assert.deepEqual(centeredCrop(square, 100, 200), [0, 0.25, 0, 0.25]);
  assert.deepEqual(centeredCrop(square, 100, 100), [0, 0, 0, 0]);
});

const photo = () => ({ kind: 'picture', frame: { ...frame(20, 200), height: 100 },
  fill: { image: { naturalWidth: 400, naturalHeight: 100 }, crop: [0, 0, 0, 0], inset: [0, 0, 0, 0] } });
const closeTo = (value, target) => assert.ok(Math.abs(value - target) < 1e-7, value + ' != ' + target);

test('crop boundaries keep the bitmap fixed, panning keeps the frame fixed, and reset reveals the bitmap', () => {
  const source = photo();
  const cut = dragCrop(source, [50, 20], resizeHandles[0]);
  assert.deepEqual(cut.fill.crop, [0.25, 0.2, 0, 0]);
  assert.deepEqual(cut.frame, { ...source.frame, x: 70, y: 70, width: 150, height: 80 });
  const moved = dragCrop(cut, [15, 40]);
  assert.equal(moved.frame, cut.frame);
  closeTo(moved.fill.crop[0], 0.175);
  closeTo(moved.fill.crop[3], 0.2);
  const full = resetCrop(moved);
  closeTo(full.frame.x, 35);
  closeTo(full.frame.y, 70);
  closeTo(full.frame.width, 200);
  assert.deepEqual(source.fill.crop, [0, 0, 0, 0]);
  assert.equal(moved.fill.image, source.fill.image);
});

test('a flipped quarter-turn maps the top edge of the display to the right of the source', () => {
  const source = photo();
  source.frame.rotation = Math.PI / 2;
  source.frame.flipX = true;
  const cut = dragCrop(source, [10, 50], resizeHandles[3]);
  assert.deepEqual(cut.fill.crop, [0, 0, 0.25, 0]);
  closeTo(cut.frame.y, source.frame.y + 25);
  closeTo(cut.frame.width, 150);
  const restored = resetCrop(cut);
  closeTo(restored.frame.x, source.frame.x);
  closeTo(restored.frame.y, source.frame.y);
});

test('crop clamps at a positive size and rejects unsupported fills', () => {
  const source = photo();
  const tiny = dragCrop(source, [-999, -999], resizeHandles[7]);
  closeTo(tiny.frame.width, 1);
  closeTo(tiny.frame.height, 1);
  assert.deepEqual(fillCrop(source).fill.crop, [0.25, 0, 0.25, 0]);
  assert.equal(canCrop(source), true);
  assert.equal(canCrop({ ...source, fill: { ...source.fill, tile: {} } }), false);
  assert.equal(canCrop({ ...source, fill: { ...source.fill, inset: [0, 0.1, 0, 0] } }), false);
});

test('absolute size and position preserve a rotated frame and scale a selection from the top left', () => {
  const width = 2.54 * unitsPerCm;
  closeTo(width, 96);
  const single = setDimension(new Map([[0, frame(12, 60, Math.PI / 6)]]), 'width', width, true).get(0);
  closeTo(single.height, 32);
  closeTo(single.x, 12);
  closeTo(single.rotation, Math.PI / 6);
  const group = new Map([[0, frame(10, 60)], [1, frame(90, 40)]]);
  const resized = setDimension(group, 'width', 240, true);
  closeTo(resized.get(1).x, 170);
  closeTo(resized.get(0).height, 40);
  const shifted = setDimension(resized, 'x', -10, false);
  closeTo(shifted.get(1).x, 150);
  assert.equal(setDimension(group, 'width', NaN, false), group);
});

test('a horizontal reflection mirrors centers and angles, two flips recover the selection', () => {
  const pair = new Map([[0, frame(10, 60, Math.PI / 6)], [1, frame(90, 40)]]);
  const flipped = flipFrames(pair, true);
  const target = selectionFrame(pair.values());
  closeTo(flipped.get(0).x + 10 + 60, 2 * target.x + target.width);
  closeTo(flipped.get(0).rotation, Math.PI * 11 / 6);
  assert.equal(flipped.get(1).flipX, true);
  assert.equal(flipped.get(1).flipY, false);
  const restored = flipFrames(flipped, true);
  for (const [index, original] of pair) {
    closeTo(restored.get(index).x, original.x);
    closeTo(restored.get(index).rotation, original.rotation);
    assert.equal(restored.get(index).flipX, false);
  }
});

test('guides snap rotated bounds to the nearest edge without shifting a locked axis', () => {
  const target = frame(0, 60, Math.PI / 2);
  const snap = snapMove(target, [frame(100, 50)], slide, [57, 0], [5, 0]);
  assert.deepEqual(snap.guides, { x: 100 });
  closeTo(snap.offset[0], 60);
  assert.equal(snap.offset[1], 0);
  const centered = snapMove(target, [], slide, [473, 241], [4, 4]);
  assert.deepEqual(centered.guides, { x: 500, y: 300 });
  assert.deepEqual(centered.offset, [470, 240]);
  assert.deepEqual(snapMove(target, [], slide, [473, 241], [2, 0]).guides, {});
});

test('every gallery preset has a native DrawingML renderer', () => {
  for (const preset of Object.keys(shapeNames)) assert.ok(supportedGeometry.has(preset), preset);
});

test('layer drops preserve relative order and exclude locked, hidden and readonly objects', async () => {
  const { dropLayers, moveLayers } = await server.ssrLoadModule('/src/arrange.ts');
  const { selectableIndices } = await server.ssrLoadModule('/src/object-selection.ts');
  const objects = ['A','B','C','D','E','F'].map(name => ({ ...box(), name }));
  objects[1].locked = true;
  objects[2].hidden = true;
  objects[4].origin = { path: '4', readOnly: true };
  const page = { ...slide, objects };
  assert.deepEqual(selectableIndices(page), [0, 3, 5]);
  const above = dropLayers(page, new Set([3, 2, 1, 0]), 5, true);
  assert.equal(orderOf(above.objects), 'BCEFAD');
  assert.deepEqual([...above.selection], [4, 5]);
  assert.equal(orderOf(dropLayers(page, new Set([5]), 0, false).objects), 'FABCDE');
  assert.equal(orderOf(moveLayers(page, new Set([0]), 'front').objects), 'BCDEFA');
  assert.equal(dropLayers(page, new Set([0]), 0, true), undefined);
  assert.equal(orderOf(page.objects), 'ABCDEF');
});

test('nested text edits preserve the parent transforms and unrelated children', async () => {
  const { replaceNested } = await server.ssrLoadModule('/src/group-target.ts');
  const wrap = obj => ({ kind: 'group', frame: frame(30, 120, .45), childFrame: frame(0, 90),
    children: [textShape('keep'), obj] });
  const root = wrap(wrap(textShape('before')));
  const updated = replaceNested(root, [1, 1], textShape('after'));
  assert.equal(updated.children[0], root.children[0]);
  assert.equal(updated.children[1].frame, root.children[1].frame);
  assert.equal(objectText(updated.children[1].children[1]), 'after');
  assert.equal(objectText(root.children[1].children[1]), 'before');
});

test('nested transforms preserve sibling geometry and parent coordinate systems', async () => {
  const { replaceNested } = await server.ssrLoadModule('/src/group-target.ts');
  const { rotateFrames, frameCenter } = await server.ssrLoadModule('/src/object-rotation.ts');
  const { resizeFrames } = await server.ssrLoadModule('/src/object-resize.ts');
  const wrap = child => ({ kind: 'group', frame: { ...frame(23, 120, .6), flipX: true },
    childFrame: frame(5, 60), children: [textShape('keep'), child] });
  const original = textShape('move');
  const root = wrap(wrap(original));
  const moved = { ...original.frame, x: original.frame.x + 30, y: original.frame.y - 20 };
  const resized = resizeFrames(new Map([[0, moved]]), moved, resizeHandles[7], [40, 10], false);
  const rotated = rotateFrames(resized, frameCenter(resized.get(0)), Math.PI / 2).get(0);
  const updated = replaceNested(root, [1, 1], objectWithFrame(original, rotated));
  assert.equal(updated.children[1].children[0], root.children[1].children[0]);
  assert.equal(updated.children[1].childFrame, root.children[1].childFrame);
  assert.equal(updated.frame, root.frame);
  const result = updated.children[1].children[1].frame;
  assert.equal(result.x, moved.x);
  assert.equal(result.width, moved.width + 40);
  assert.equal(result.rotation, Math.PI / 2);
  assert.equal(replaceNested(root, [5], original), root);
});

test('PPT layer names, visibility and locks survive reopening and can be cleared', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  let doc = await readPptDocument(Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer);
  async function roundtrip(obj) {
    const session = new EditSession(doc.presentation, doc.source);
    session.replaceSlide(0, { ...session.document.slides[0], objects: [obj] });
    const blob = await writePresentation(session.document, doc.source);
    doc = await readPptDocument(await blob.arrayBuffer());
    return doc.presentation.slides[0].objects[0];
  }
  const first = await roundtrip({ ...textShape('Header'), layerName: '标题 A', hidden: true, locked: true });
  assert.ok(first.hidden && first.locked);
  assert.equal(first.layerName, '标题 A');
  const next = await roundtrip({ ...first, hidden: false, locked: false, layerName: 'Title' });
  assert.ok(!next.hidden && !next.locked);
  assert.equal(next.layerName, 'Title');
  assert.equal(objectText(next), 'Header');
});

const pages = () => Array.from('ABCDE', name => ({ ...slide, name }));
const orderOf = slides => slides.map(slide => slide.name).join('');
const textShape = text => editObjectText(box(), { start: 0, end: 0, text });

test('range selection works backwards and toggling keeps one active slide', () => {
  assert.deepEqual(selectSlides([3], 3, 1, true, false), [1, 2, 3]);
  assert.deepEqual(selectSlides([0, 3], 3, 2, true, true), [0, 2, 3]);
  assert.deepEqual(selectSlides([0, 2], 2, 0, false, true), [2]);
  assert.deepEqual(selectSlides([2], 2, 2, false, true), [2]);
});

test('batch drop uses the original gap, while keyboard moves preserve disjoint selections', () => {
  const input = pages();
  const moved = dropSlides(input, [1, 3], 5);
  assert.equal(orderOf(moved.slides), 'ACEBD');
  assert.deepEqual(moved.selected, [3, 4]);
  assert.equal(orderOf(stepSlides(input, [1, 3], 1).slides), 'ACBED');
  assert.equal(orderOf(stepSlides(input, [1, 2], -1).slides), 'BCADE');
  assert.equal(stepSlides(input, [0, 2], -1), undefined);
  assert.equal(dropSlides(input, [1, 2], 3), undefined);
  assert.equal(orderOf(input), 'ABCDE');
});

test('copies preserve source parts without sharing slide identity and deletion cannot empty the deck', () => {
  const input = pages();
  input[0].source = { part: 'ppt/slides/slide1.xml' };
  const result = insertCopies(input, 2, [input[0], input[2]]);
  assert.equal(orderOf(result.slides), 'ABCACDE');
  assert.equal(result.slides[3].duplicate, true);
  assert.equal(result.slides[3].source, input[0].source);
  assert.notEqual(result.slides[4], input[2]);
  assert.equal(orderOf(deleteSlides(result.slides, result.selected).slides), 'ABCDE');
  assert.equal(deleteSlides(input, [0, 1, 2, 3, 4]), undefined);
});

test('sections split at the current slide, retain IDs on rename and merge without deleting content', () => {
  const split = changeSection(pages(), 2, 'add-section', '正文');
  const tail = changeSection(split, 4, 'add-section', '尾页');
  const renamed = changeSection(tail, 3, 'rename-section', '方案');
  assert.deepEqual(renamed.map(slide => slide.section.name), ['默认节', '默认节', '方案', '方案', '尾页']);
  assert.equal(renamed[2].section.id, split[2].section.id);
  assert.equal(split[2].section.name, '正文');
  const merged = changeSection(renamed, 2, 'remove-section');
  assert.equal(merged[3].section.id, merged[0].section.id);
  assert.equal(merged[4].section.name, '尾页');
  const plain = changeSection(merged, 0, 'remove-sections');
  assert.equal(orderOf(plain), 'ABCDE');
  assert.ok(plain.every(page => !page.section));
});

test('pasting and moving slides across a boundary joins the destination section', () => {
  const split = changeSection(pages(), 2, 'add-section', '正文');
  const pasted = insertCopies(split, 3, [split[0], split[1]]);
  assert.deepEqual(pasted.slides.map(slide => slide.section.name), ['默认节', '默认节', '正文', '正文', '正文', '正文', '正文']);
  const moved = dropSlides(split, [0, 1], 5);
  assert.ok(moved.slides.every(slide => slide.section.name === '正文'));
  assert.equal(orderOf(moved.slides), 'CDEAB');
});

test('literal search crosses styled runs and replaces in reverse order without losing the first run style', () => {
  const object = editObjectText(textShape('🙂Ab.c Ab.C'), { start: 2, end: 4, run: { bold: true } });
  const deck = { slides: [{ ...slide, objects: [object] }] };
  const hits = findText(deck, 'Ab.c', false, true);
  assert.deepEqual(hits.map(hit => hit.start), [2, 7]);
  assert.equal(findText(deck, 'Ab.c', true, true).length, 1);
  assert.equal(findText(deck, '.', false, true).length, 2);
  assert.equal(findText(deck, '[', false, true).length, 0);
  const result = replaceMatches(deck.slides, hits, '甲');
  const shape = result.slides[0].objects[0];
  assert.equal(objectText(shape), '🙂甲 甲');
  assert.equal(shape.text.paragraphs[0].runs.find(r => r.text === '甲').style.bold, true);
  assert.equal(objectText(object), '🙂Ab.c Ab.C');
});

test('replace targets individual grouped shapes even when copies share text, skipping locked table cells and fields', () => {
  const original = textShape('正文');
  const objects = [
    { kind: 'group', children: [original, { ...original }] },
    { ...original, editableText: false },
    { kind: 'table', cells: [{ text: original.text }] },
    { ...original, origin: { path: '4', readOnly: true } },
  ];
  const deck = { slides: [{ ...slide, objects }] };
  const hits = findText(deck, '正文', false, true);
  assert.deepEqual(hits.map(hit => hit.writable), [true, true, false, false, false]);
  const one = replaceMatches(deck.slides, [hits[1]], '第二处');
  assert.deepEqual(one.slides[0].objects[0].children.map(objectText), ['正文', '第二处']);
  const result = replaceMatches(deck.slides, hits, '摘要');
  assert.equal(result.count, 2);
  assert.deepEqual(result.slides[0].objects[0].children.map(objectText), ['摘要', '摘要']);
  assert.equal(result.slides[0].objects[1], objects[1]);
  assert.ok(findText(deck, '正文', true, false).every(hit => !hit.writable));
});

test('hidden pages participate in search, and a full-document replacement is one undoable edit', () => {
  const source = { slides: [false, true].map(hidden => ({ original: { ...slide, hidden, objects: [{ ...textShape('A A'), origin: { path: '2' } }] } })) };
  const session = new EditSession(slide, source);
  const hits = findText(session.document, 'A', true, true);
  const result = replaceMatches(session.document.slides, hits, '');
  assert.equal(result.count, 4);
  session.apply(1, result.slides);
  assert.ok(session.document.slides.every(s => objectText(s.objects[0]) === ' '));
  assert.equal(session.undo(0), 1);
  assert.equal(session.canUndo, false);
  assert.ok(session.document.slides.every(s => objectText(s.objects[0]) === 'A A'));
  session.redo(1);
  assert.equal(session.document.slides[1].hidden, true);
  assert.equal(replaceMatches(session.document.slides, hits, 'stale').count, 0);
});

test('vertical text uses logical padding, extent and upright CJK advances for painting and selection', () => {
  const shape = editObjectText(box(), { start: 0, end: 0, text: '甲乙A' });
  const body = { ...shape.text, direction: 'eaVert', padding: [5, 10, 15, 20] };
  const bounds = { width: 120, height: 250 };
  const axes = textAxes(body, bounds);
  assert.deepEqual(axes.frame, { width: 250, height: 120 });
  assert.deepEqual(axes.body.padding, [10, 15, 20, 5]);
  assert.deepEqual(axes.transform, [0, 1, -1, 0, 120, 0]);
  const [line] = layoutCarets(metrics, axes.body, axes.frame);
  assert.deepEqual(line.stops.map(s => s.x), [5, 37, 69, 77]);
  const rotations = [];
  paintText({ ...metrics, save() {}, restore() {}, translate() {}, fillText() {},
    transform: (...args) => assert.deepEqual(args, axes.transform), rotate: angle => rotations.push(angle) }, body, bounds);
  assert.deepEqual(rotations, [-Math.PI / 2, -Math.PI / 2]);
  const reverse = textAxes({ ...body, direction: 'vert270' }, bounds);
  assert.deepEqual(reverse.body.padding, [20, 5, 10, 15]);
  assert.deepEqual(reverse.transform, [0, -1, 1, 0, 0, 250]);
  assert.deepEqual(body.padding, [5, 10, 15, 20]);
});

test('switching to and from a vertical layout preserves text in a matching slot', () => {
  const horizontal = layout('normal', [slot('title', 0)]);
  const vertical = layout('vertical', [editObjectText(slot('title', 0), { start: 0, end: 0, body: { direction: 'eaVert' } })]);
  const original = slideFromLayout(horizontal);
  original.objects[0] = editObjectText(original.objects[0], { start: 0, end: 0, text: '标题' });
  const switched = applyLayout(original, vertical);
  assert.equal(switched.objects[0].text.direction, 'eaVert');
  const restored = applyLayout(switched, horizontal);
  assert.equal(restored.objects[0].text.direction, undefined);
  assert.equal(objectText(restored.objects[0]), '标题');
});

test('linear background survives a layout change and can be reset to the new default', () => {
  const gradient = { kind: 'linear', angle: Math.PI / 4, scaled: false,
    stops: [{ offset: 0, color: '#F0F0F0' }, { offset: 0.5, color: 'rgba(20,30,40,0.3)' }, { offset: 1, color: '#FFFFFF' }] };
  const bg = { kind: 'solid', color: '#DDDDEE' };
  const next = { ...layout('second', []), background: bg };
  const changed = withBackground(slideFromLayout(layout('first', [])), gradient);
  const switched = applyLayout(changed, next);
  assert.equal(switched.background, gradient);
  assert.equal(switched.backgroundOverride, gradient);
  assert.equal(withBackground(switched, null, next).background, bg);
});

test('picture backgrounds store crop and destination margins separately, without adding a slide object', () => {
  const deck = { width: 1600, height: 900 };
  const image = { naturalWidth: 800, naturalHeight: 800 };
  const zero = [0, 0, 0, 0];
  const cover = backgroundPlacement(deck, image, 'cover');
  assert.deepEqual(cover, { crop: [0, 0.21875, 0, 0.21875], inset: zero });
  assert.deepEqual(backgroundPlacement(deck, image, 'contain'), { crop: zero, inset: [0.21875, 0, 0.21875, 0] });
  assert.deepEqual(backgroundPlacement(deck, image, 'stretch'), { crop: zero, inset: zero });
  const bg = { kind: 'image', image, ...cover, opacity: 0.65, embedded: { extension: 'png', data: new ArrayBuffer(10) } };
  const original = slideFromLayout(layout('first', []));
  const next = { ...layout('other', []), background: { kind: 'solid', color: '#333333' } };
  const switched = applyLayout(withBackground(original, bg), next);
  assert.equal(switched.background, bg);
  assert.equal(switched.backgroundOverride.embedded, bg.embedded);
  assert.equal(switched.objects.length, 0);
  assert.equal(withBackground(switched, null, next).background, next.background);
});

test('image transparency affects just the picture and respects the existing canvas alpha', async () => {
  const { paintImage } = await server.ssrLoadModule('/src/paint-fill.ts');
  const image = { naturalWidth: 800, naturalHeight: 800 };
  const calls = [], stack = [];
  const ctx = {
    globalAlpha: 0.5,
    save() { stack.push(this.globalAlpha); },
    restore() { this.globalAlpha = stack.pop(); },
    drawImage(...args) { calls.push([this.globalAlpha, ...args]); },
  };
  const fill = { kind: 'image', image, ...backgroundPlacement({ width: 1600, height: 900 }, image, 'contain') };
  paintImage(ctx, { ...fill, opacity: 0.75 }, 1600, 900);
  paintImage(ctx, { ...fill, opacity: 0 }, 1600, 900);
  assert.deepEqual(calls, [[0.375, image, 0, 0, 800, 800, 350, 0, 900, 900]]);
  assert.equal(ctx.globalAlpha, 0.5);
});

test('picture upload rejects non-images even if the extension is PNG', async () => {
  const { readPictureFile } = await server.ssrLoadModule('/src/image.ts');
  await assert.rejects(readPictureFile(new File(['text'], 'background.png', { type: 'image/png' })), /PNG.*JPEG/);
});

test('a design operation restores the corresponding package on undo and redo', () => {
  const source = name => ({ slides: [{ original: { name, objects: [] } }] });
  const a = source('before'), b = source('after');
  const session = new EditSession(slide, a);
  session.objectClipboard = [box()];
  session.slideClipboard = session.document.slides;
  session.rebase(0, b);
  assert.equal(session.objectClipboard, undefined);
  assert.equal(session.slideClipboard, undefined);
  assert.equal(session.dirty, true);
  session.undo(0);
  assert.equal(session.source, a);
  assert.equal(session.dirty, false);
  session.redo(0);
  assert.equal(session.source, b);
  assert.equal(session.document.slides[0].source, b.slides[0]);
  assert.equal(session.document.slides[0].name, 'after');
});

test('changing the typeface only removes theme references from the edited run', () => {
  let shape = editObjectText(box(), { start: 0, end: 0, text: 'AB' });
  shape = editObjectText(shape, { start: 0, end: 2, run: { fontRef: '+mn-lt', eastAsianRef: '+mn-ea' } });
  shape = editObjectText(shape, { start: 1, end: 2, run: { font: 'Verdana', eastAsianFont: 'SimSun' } });
  const [a, b] = shape.text.paragraphs[0].runs;
  assert.equal(a.style.fontRef, '+mn-lt');
  assert.equal(a.style.eastAsianRef, '+mn-ea');
  assert.equal(b.style.fontRef, undefined);
  assert.equal(b.style.eastAsianRef, undefined);
});

test('table cell hit testing follows a rotated and flipped table, including after resizing', () => {
  const original = createTable(slide, 3, 4, '#3465B2');
  const table = objectWithFrame(original, { ...original.frame, width: 625, height: 150, rotation: Math.PI / 3, flipX: true, flipY: true });
  assert.equal(table.cells[0].width, 625 / 4);
  assert.equal(table.cells.length, 12);
  for (const i of [0, 3, 4, 9, 11]) {
    const f = cellShape(table, i).frame;
    assert.equal(cellAt(table, [f.x + f.width / 2, f.y + f.height / 2]), i);
  }
  assert.equal(cellAt(table, [-500, -500]), -1);
  const edited = updateCell(table, 4, editObjectText(cellShape(table, 4), { start: 0, end: 0, text: '季度收入' }));
  assert.equal(objectText(cellShape(edited, 4)), '季度收入');
  assert.equal(objectText(cellShape(table, 4)), '');
  assert.equal(edited.cells[5], table.cells[5]);
});

test('table replacement is scoped by cell, leaves field cells untouched and retains XML indices', () => {
  let table = { ...createTable(slide, 1, 3, '#3465B2'), origin: { path: '3' } };
  for (const i of [0, 1, 2]) table = updateCell(table, i,
    editObjectText(cellShape(table, i), { start: 0, end: 0, text: '项目' }));
  table.cells[1].editableText = false;
  const deck = { slides: [{ objects: [table] }] };
  const hits = findText(deck, '项目', false, true);
  assert.deepEqual(hits.map(hit => hit.writable), [true, false, true]);
  const result = replaceMatches(deck.slides, hits.slice(1), '销售额');
  assert.equal(result.count, 1);
  const updated = result.slides[0].objects[0];
  assert.deepEqual([0, 1, 2].map(i => objectText(cellShape(updated, i))), ['项目', '项目', '销售额']);
  assert.equal(updated.cells[2].column, 2);
  assert.equal(updated.cells[2].textEdits.length, 2);
});

test('a picture mask survives frame cropping, reset and fill without replacing the bitmap', () => {
  const source = { ...photo(), geometry: 'ellipse' };
  const cut = dragCrop(source, [40, 10], resizeHandles[0]);
  for (const picture of [cut, resetCrop(cut), fillCrop(cut)]) {
    assert.equal(picture.geometry, 'ellipse');
    assert.equal(picture.fill.image, source.fill.image);
  }
});

test('attached connectors follow moving and rotated targets and detach only the deleted endpoint', () => {
  const [a, b] = withKeys([{ ...box(), frame: frame(0, 100) }, { ...box(), geometry: 'ellipse', frame: frame(300, 100) }]);
  const line = createConnector(slide, [a, b], 'bentConnector3', true);
  assert.deepEqual(endpoints(line), [[100, 60], [300, 60]]);
  assert.equal(line.connector.end.site, 2);
  const original = [a, b, line];
  const moved = { ...a, frame: frame(30, 100, Math.PI / 2) };
  const updated = followConnections(original, [moved, b, line]);
  assert.deepEqual(endpoints(updated[2]), [[80, 110], [300, 60]]);
  const after = followConnections(updated, [moved, updated[2]]);
  assert.equal(after[1].connector.end, undefined);
  assert.equal(after[1].connector.start.target, a.linkKey);
  assert.equal(line.stroke.end.type, 'triangle');
});

test('dragging an endpoint can cross the other side, snap or bypass snapping', () => {
  const [target] = withKeys([{ ...box(), frame: frame(0, 50) }]);
  const line = createConnector(slide, [], 'curvedConnector3', false);
  const snap = dragEndpoint(line, 1, [51, 60], [target], 4);
  assert.deepEqual(endpoints(snap)[1], ports(target)[3].point);
  assert.equal(snap.frame.flipX, true);
  assert.equal(snap.frame.flipY, true);
  const free = dragEndpoint(snap, 1, [51, 60], [target], 0);
  assert.equal(free.connector.end, undefined);
  assert.deepEqual(endpoints(free)[1], [51, 60]);
});

test('copies of connected objects receive independent targets and partial copies drop external links', () => {
  const pair = withKeys([{ ...box(), frame: frame(0, 50) }, { ...box(), frame: frame(110, 100) }]);
  const line = createConnector(slide, pair, 'straightConnector1', true);
  const [a, b, copy] = relinkCopies([...pair, line]);
  assert.notEqual(a.linkKey, pair[0].linkKey);
  assert.equal(copy.connector.start.target, a.linkKey);
  assert.equal(copy.connector.end.target, b.linkKey);
  assert.equal(relinkCopies([pair[0], line])[1].connector.end, undefined);
});

const sampleGrid = () => createTable(slide, 3, 3, '#2B579A');

test('merge preserves paragraphs in reading order and split leaves them in the top-left cell', () => {
  let table = sampleGrid();
  for (const [i, text] of [[0, '甲'], [1, '乙'], [3, '丙'], [4, '丁']]) {
    table = updateCell(table, i, editObjectText(cellShape(table, i), { start: 0, end: 0, text }));
  }
  const merged = changeTable(table, cellRange(table, 4, 0), 'merge');
  assert.equal(merged.cells.length, 6);
  assert.equal(objectText(cellShape(merged, 0)), '甲\n乙\n丙\n丁');
  assert.deepEqual(boundsOf(merged.cells[0]), { top: 0, left: 0, bottom: 1, right: 1 });
  assert.equal(ownersOf(merged)[1][1], merged.cells[0]);
  assert.equal(merged.edges.length, 20);
  const split = changeTable(merged, cellRange(merged, 0, 0), 'split');
  assert.equal(split.cells.length, 9);
  assert.equal(objectText(cellShape(split, 0)), '甲\n乙\n丙\n丁');
  for (const i of [1, 3, 4]) assert.equal(objectText(cellShape(split, i)), '');
  assert.equal(split.edges.length, 24);
  assert.equal(objectText(cellShape(table, 1)), '乙');
});

test('a rectangular selection includes merged cells reached by successive expansions', () => {
  let table = sampleGrid();
  table = changeTable(table, cellRange(table, 0, 1), 'merge');
  table = changeTable(table, cellRange(table, 2, 5), 'merge');
  // Starting in the middle, selecting up to the top right reaches the horizontal merge, then the vertical one.
  assert.deepEqual(cellRange(table, 3, 1), { top: 0, left: 0, bottom: 2, right: 2 });
});

test('inserting through a merge and removing its first column preserves the owner and source address', () => {
  let table = sampleGrid();
  table.cells[0].source = { row: 0, column: 0 };
  const merged = changeTable(table, cellRange(table, 0, 1), 'merge');
  const wider = changeTable(merged, cellRange(merged, 2, 2), 'column-after');
  assert.equal(wider.grid.columns.length, 4);
  assert.equal(wider.cells[0].colSpan, 3);
  const smaller = changeTable(wider, cellRange(wider, 2, 2), 'delete-column');
  assert.equal(smaller.cells[0].colSpan, 2);
  assert.equal(smaller.cells[0].source, table.cells[0].source);
  assert.equal(smaller.grid.columns.length, 3);
  assert.deepEqual(smaller.frame, table.frame);
  closeTo(smaller.cells[0].width, merged.cells[0].width);
  assert.equal(merged.grid.columns.length, 3);
});

test('row changes keep a complete grid and never delete the last row or column', () => {
  const table = sampleGrid();
  const extended = changeTable(table, cellRange(table, 0, 0), 'row-before');
  assert.equal(extended.grid.rows.length, 4);
  assert.equal(extended.grid.horizontal.length, 5);
  const trimmed = changeTable(extended, cellRange(extended, 0, 8), 'delete-row');
  assert.equal(trimmed.cells.length, 3);
  closeTo(trimmed.cells[0].height, table.frame.height);
  const all = cellRange(trimmed, 0, 2);
  assert.equal(changeTable(trimmed, all, 'delete-row'), trimmed);
  assert.equal(changeTable(trimmed, all, 'delete-column'), trimmed);
  assert.equal(trimmed.grid.vertical[0].length, 4);
});

test('fields block merging and incomplete imports cannot undergo structural changes', () => {
  const table = sampleGrid();
  table.cells[1].editableText = false;
  const range = cellRange(table, 0, 1);
  assert.equal(changeTable(table, range, 'merge'), table);
  assert.equal(availableTableActions(table, range).split, false);
  table.grid.incomplete = true;
  assert.ok(Object.values(availableTableActions(table, range)).every(flag => !flag));
  assert.equal(sizeBands(table, range, 'columns', 52), table);
});

test('inside and outside borders use shared segments and skip the interior of merged cells', () => {
  const table = sampleGrid();
  const full = cellRange(table, 0, 8);
  const stroke = { color: '#0066FF', width: 2, cap: 'butt', dash: [] };
  const blank = borderCells(table, full, 'none', stroke);
  assert.equal(blank.edges.length, 0);
  const range = cellRange(blank, 0, 4);
  assert.equal(borderCells(blank, range, 'outside', stroke).edges.length, 8);
  assert.equal(borderCells(blank, range, 'inside', stroke).edges.length, 4);
  const merged = changeTable(blank, range, 'merge');
  assert.equal(borderCells(merged, range, 'all', stroke).edges.length, 8);
  assert.equal(borderCells(merged, full, 'all', stroke).edges.length, 20);
  assert.ok(table.grid.vertical[0][0].stroke);
  assert.equal(blank.grid.vertical[0][0].stroke, undefined);
});

test('fills affect only selected cells and can be explicitly cleared', () => {
  const table = sampleGrid();
  const range = cellRange(table, 1, 4);
  const painted = fillCells(table, range, '#FF8800');
  const clear = fillCells(painted, range);
  for (const i of [1, 4]) {
    assert.equal(painted.cells[i].fill.color, '#FF8800');
    assert.equal(clear.cells[i].fill, undefined);
    assert.equal(clear.cells[i].fillChanged, true);
  }
  assert.equal(clear.cells[0], table.cells[0]);
  assert.equal(table.cells[1].fill.color, '#2B579A');
});

test('band sizing anchors rotated, flipped tables and distribution preserves the total extent', () => {
  const base = sampleGrid();
  const table = objectWithFrame(base, { ...base.frame, rotation: Math.PI / 2, flipX: true, width: 600 });
  const resized = sizeBands(table, cellRange(table, 0, 0), 'columns', 260);
  closeTo(resized.frame.x, table.frame.x - 30);
  closeTo(resized.frame.y, table.frame.y - 30);
  closeTo(resized.frame.width, 660);
  const even = sizeBands(resized, cellRange(resized, 0, 1), 'columns');
  closeTo(even.frame.width, 660);
  closeTo(even.cells[0].width, 230);
  closeTo(even.cells[1].width, 230);
  closeTo(even.cells[2].width, 200);
  assert.equal(sizeBands(even, cellRange(even, 0, 1), 'columns', -12), even);
});

const chartNs = { a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' };

test('chart range paste handles CRLF, gaps and negative values in one immutable edit', () => {
  const original = createChart(slide);
  const next = pasteChartData(original, 1, 0, '广州\t-5.2\t0\r\n杭州\t\t2.5e2\r\n');
  assert.deepEqual(next.series[0].values, [-5.2, null, 53, 86]);
  assert.deepEqual(next.series[1].values, [0, 250, null, null]);
  assert.equal(next.categories[1], '杭州');
  assert.deepEqual(original.series[0].values, [42, 65, 53, 86]);
  assert.deepEqual(chartRows(transposeChart(transposeChart(next))), chartRows(next));
});

test('invalid data, an empty chart or overlarge paste cannot replace the current chart', () => {
  const chart = createChart(slide);
  for (const text of ['=SUM(A1:A5)', 'NaN', '0x16', 'Infinity', '2e640', '5\n6\n7\n无']) {
    assert.throws(() => pasteChartData(chart, 1, 1, text), /数字/);
  }
  assert.throws(() => pasteChartData(chart, 1, 1, '\n\n\n\n'), /数值/);
  assert.throws(() => pasteChartData(chart, 1, 33, '1'), /范围/);
  assert.throws(() => pasteChartData(chart, 501, 1, '1'), /范围/);
  assert.equal(chart.series.length, 1);
});

test('converting a chart restores axes and protects additional series', () => {
  const pie = changeChartType(createChart(slide), 'pie');
  assert.equal(pie.varyColors, true);
  assert.throws(() => pasteChartData(pie, 0, 2, '新系列'), /一个系列/);
  const ring = changeChartType(pie, 'doughnut');
  const line = changeChartType(ring, 'line');
  assert.ok(line.series[0].markers && line.valueAxis.visible && line.valueAxis.grid);
  const horizontal = changeChartType(line, 'bar', true);
  assert.ok(horizontal.horizontal && !horizontal.varyColors);
  const multiple = pasteChartData(horizontal, 1, 2, '45');
  assert.throws(() => changeChartType(multiple, 'pie'), /一个系列/);
  assert.throws(() => changeChartType(multiple, 'doughnut'), /一个系列/);
});

test('style edits preserve workbook bindings, data edits detach them and deletion keeps series colors', () => {
  const original = pasteChartData(createChart(slide), 1, 2, '44');
  original.sourceData = { workbook: 'original.xlsx', series: [] };
  const styled = changeChartType(recolorChart(original, palettes[2]), 'line');
  assert.equal(styled.sourceData, original.sourceData);
  assert.equal(styled.series[1].color, palettes[2][1]);
  const rows = chartRows(styled);
  rows.forEach(row => row.splice(1, 1));
  const remaining = withChartRows(styled, rows, { col: 1 });
  assert.equal(remaining.sourceData, undefined);
  assert.equal(remaining.series[0].color, palettes[2][1]);
  assert.equal(remaining.series[0].values[0], 44);
});

test('native charts and XLSX use matching cell addresses and preserve literal labels and missing values', async () => {
  const chart = pasteChartData(createChart(slide), 1, 0, '=X&<Y>\t-7.25\n第二项\t');
  chart.title = '项目 <A> & B';
  const xml = chartXml(chart, chartNs);
  assert.ok(xml.includes('项目 &lt;A&gt; &amp; B'));
  assert.ok(xml.includes('Sheet1!$B$2:$B$5'));
  assert.ok(xml.includes('<c:externalData r:id="rId1">'));
  assert.ok(xml.includes('<c:pt idx="0"><c:v>-7.25</c:v></c:pt>'));
  assert.ok(!xml.split('<c:numCache>')[1].split('</c:numCache>')[0].includes('idx="1"'));
  const book = await JSZip.loadAsync(await chartWorkbook(chart));
  const sheet = await book.file('xl/worksheets/sheet1.xml').async('string');
  assert.ok(sheet.includes('=X&amp;&lt;Y&gt;') && !sheet.includes('<f>'));
  assert.ok(sheet.includes('<c r="B2"><v>-7.25</v></c>'));
  assert.ok(!sheet.includes('r="B3"'));
  assert.ok((await book.file('xl/workbook.xml').async('string')).includes('name="Sheet1"'));
});

test('series references extend past column Z and use native plot types', async () => {
  const chart = pasteChartData(createChart(slide), 1, 26, '99');
  assert.ok(chartXml(chart, chartNs).includes('Sheet1!$AA$2:$AA$5'));
  const book = await JSZip.loadAsync(await chartWorkbook(chart));
  assert.ok((await book.file('xl/worksheets/sheet1.xml').async('string')).includes('r="AA2"'));
  for (const kind of ['line', 'pie', 'bar', 'doughnut']) {
    const xml = chartXml(changeChartType(createChart(slide), kind), chartNs);
    assert.ok(xml.includes('<c:' + kind + 'Chart>'));
    assert.equal(xml.includes('<c:valAx>'), ['line', 'bar'].includes(kind));
  }
});

function reviewSession() {
  const original = { ...slide, name: '第 1 页', omitted: 0 };
  const source = { slides: [{ original }] };
  return new EditSession({ slides: [original] }, source);
}

test('continuous note entry is one undo step and does not mutate the source', () => {
  const editor = reviewSession();
  const before = editor.document;
  const first = editor.editNotes(0, '甲');
  const last = editor.editNotes(0, '甲\n乙', first);
  assert.equal(first.slides[0].notes, '甲');
  assert.equal(last.slides[0].notes, '甲\n乙');
  assert.equal(before.slides[0].notes, undefined);
  editor.undo(0);
  assert.equal(editor.document, before);
  assert.equal(editor.canUndo, false);
  editor.redo(0);
  assert.equal(editor.document, last);
});

test('a download boundary or intervening edit ends a notes undo group', () => {
  const editor = reviewSession();
  const saved = editor.editNotes(0, '原稿');
  editor.saved = saved;
  const revised = editor.editNotes(0, '下一版', saved);
  editor.replaceSlide(0, { ...revised.slides[0], hidden: true });
  editor.editNotes(0, '终稿', revised);
  editor.undo(0);
  assert.equal(editor.document.slides[0].notes, '下一版');
  assert.ok(editor.document.slides[0].hidden);
  editor.undo(0);
  editor.undo(0);
  assert.equal(editor.dirty, false);
});

test('editing a copied comment keeps the source address, date and author independent', () => {
  const items = [{ text: '原文', author: '甲', date: '2026-01-01', sourceIndex: 4 }];
  const next = reviseComments(items, 0, ' 编辑\n第二行 ', '乙', '2026-02-01');
  assert.deepEqual(next[0], { ...items[0], text: '编辑\n第二行' });
  assert.equal(items[0].text, '原文');
  assert.equal(reviseComments(next, -1, '  ', '乙', '2026-02-01'), next);
  const added = reviseComments(next, -1, '新增', '乙', '2026-02-01');
  assert.equal(added[1].sourceIndex, undefined);
  assert.equal(added[1].author, '乙');
});

test('review navigation skips empty pages and wraps without selecting the same page again', () => {
  const annotated = { comments: [{ text: '批注' }] };
  const pages = [annotated, {}, { comments: [] }, annotated, {}];
  assert.equal(commentPage(pages, 0, 1), 3);
  assert.equal(commentPage(pages, 0, -1), 3);
  assert.equal(commentPage(pages, 3, 1), 0);
  assert.equal(commentPage(pages, 4, -1), 3);
  assert.equal(commentPage([annotated, {}], 0, 1), undefined);
});

test('percentage data labels are serialized for circular charts and convert to values on a line chart', () => {
  const pie = { ...changeChartType(createChart(slide), 'pie'), dataLabels: 'percent' };
  assert.ok(chartXml(pie, chartNs).includes('<c:showPercent val="1"/>'));
  assert.ok(chartXml(changeChartType(pie, 'doughnut'), chartNs).includes('<c:showPercent val="1"/>'));
  assert.ok(chartXml(changeChartType(pie, 'line'), chartNs).includes('<c:showVal val="1"/>'));
  assert.ok(chartXml({ ...pie, dataLabels: 'category' }, chartNs).includes('<c:showCatName val="1"/>'));
  assert.ok(!chartXml(createChart(slide), chartNs).includes('dLbls'));
});

test('canvas pie labels use absolute shares and exclude gaps and zero slices', () => {
  const chart = changeChartType(createChart(slide), 'pie');
  chart.dataLabels = 'percent';
  chart.series[0].values = [-10, 30, null, 0];
  chart.legend = undefined;
  chart.title = undefined;
  const texts = [];
  const ctx = new Proxy({ measureText: text => ({ width: text.length * 8 }), fillText: text => texts.push(text) },
    { get: (target, name) => target[name] ?? (() => {}) });
  paintChart(ctx, chart);
  assert.deepEqual(texts, ['25%', '75%']);
});

const draftDetails = { name: '项目.pptx', count: 1, size: 42, page: 0 };

test('a draft is only updated if it still matches the last saved revision', () => {
  const first = draftInfo(undefined, undefined, draftDetails);
  const second = draftInfo(first, first, draftDetails);
  assert.equal(first.id, second.id);
  assert.notEqual(first.revision, second.revision);
  assert.notEqual(draftInfo(first, second, draftDetails).id, first.id);
  assert.notEqual(draftInfo(first, undefined, draftDetails).id, first.id);
  assert.notEqual(draftInfo(undefined, undefined, draftDetails).id, first.id);
});

test('autosave coalesces edits, ignores navigation and keeps download history independent', async () => {
  const editor = reviewSession();
  const saved = [];
  const draft = new DraftSession(editor, draftDetails.name, undefined, true, () => {}, async (info, name, page, doc) => {
    saved.push(doc);
    return draftInfo(info, info, draftDetails);
  });
  draft.sync(0);
  await draft.flush();
  assert.equal(saved.length, 0);
  editor.editNotes(0, '一');
  draft.sync(0);
  const last = editor.editNotes(0, '二');
  draft.sync(0);
  await draft.flush();
  assert.deepEqual(saved, [last]);
  assert.equal(editor.dirty, true);
  editor.undo(0);
  draft.sync(0);
  assert.equal(draft.upToDate, false);
  await draft.flush();
  assert.equal(saved[1].slides[0].notes, '一');
  assert.equal(draft.upToDate, true);
});

test('saving changes during an in-flight write waits for the previous revision', async () => {
  const editor = reviewSession();
  const writes = [];
  let release;
  const waiting = new Promise(resolve => { release = resolve; });
  const draft = new DraftSession(editor, draftDetails.name, undefined, true, () => {}, async (info, name, page, doc) => {
    writes.push([info, doc]);
    await waiting;
    return draftInfo(info, info, draftDetails);
  });
  editor.editNotes(0, '开始');
  draft.sync(0);
  const first = draft.flush();
  const latest = editor.editNotes(0, '继续');
  draft.sync(0);
  const second = draft.flush();
  assert.equal(writes.length, 1);
  release();
  await Promise.all([first, second]);
  assert.equal(writes.length, 2);
  assert.equal(writes[1][0].id, draft.info.id);
  assert.equal(writes[1][1], latest);
  assert.equal(draft.state, 'saved');
});

test('manual save works with autosave disabled and a failed write preserves the previous draft', async () => {
  const editor = reviewSession();
  const original = draftInfo(undefined, undefined, draftDetails);
  let attempts = 0;
  const draft = new DraftSession(editor, draftDetails.name, original, false, () => {}, async info => {
    if (++attempts === 1) throw new DOMException('quota', 'QuotaExceededError');
    return draftInfo(info, info, draftDetails);
  });
  editor.editNotes(0, '更新');
  draft.sync(0);
  await draft.flush();
  assert.equal(attempts, 0);
  await draft.flush(true);
  assert.equal(draft.state, 'failed');
  assert.match(draft.error, /空间不足/);
  assert.equal(draft.info, original);
  assert.equal(draft.upToDate, false);
  await draft.flush(true);
  assert.equal(draft.upToDate, true);
  assert.equal(draft.error, '');
  draft.forget();
  assert.equal(draft.info, undefined);
  assert.equal(draft.upToDate, false);
});

test('batch exports skip hidden slides by default while PNG targets the exact page', () => {
  const deck = { slides: [{}, { hidden: true }, {}] };
  assert.deepEqual(exportPages(deck, 1, 'png', false), [1]);
  assert.deepEqual(exportPages(deck, 1, 'pdf', false), [0, 2]);
  assert.deepEqual(exportPages(deck, 1, 'zip', true), [0, 1, 2]);
  assert.deepEqual(exportPages({ slides: [{ hidden: true }] }, 0, 'pdf', false), []);
  assert.equal(exportName('计划/一.PPTX'), '计划_一');
  assert.equal(exportName(' .pptx'), '演示文稿');
  assert.equal(exportName('计划.PPT.pptx  '), '计划');
  assert.equal(exportName('report.v2.ppt'), 'report.v2');
});

test('image PDF has valid byte offsets across binary streams and respects slide dimensions', async () => {
  const jpeg = new Blob([new Uint8Array([255, 216, 10, 255, 217])]);
  const pdf = imagePdf([jpeg, jpeg], { width: 1920, height: 1080 }, { width: 1280, height: 720 });
  const data = Buffer.from(await pdf.arrayBuffer()).toString('latin1');
  assert.match(data, /\/MediaBox \[0 0 960.000 540.000\]/);
  assert.match(data, /\/Count 2 \/Kids \[3 0 R 6 0 R\]/);
  const xref = Number(data.match(/startxref\n(\d+)/)[1]);
  assert.equal(data.slice(xref, xref + 4), 'xref');
  const entries = [...data.matchAll(/(\d{10}) 00000 n /g)];
  assert.equal(entries.length, 8);
  entries.forEach((entry, i) => assert.ok(data.startsWith((i + 1) + ' 0 obj', Number(entry[1]))));
});

test('a failed older write does not discard a newer pending edit', async () => {
  const editor = reviewSession();
  let fail;
  const firstWrite = new Promise((_, reject) => { fail = reject; });
  let attempts = 0;
  const draft = new DraftSession(editor, draftDetails.name, undefined, true, () => {}, async () => {
    if (++attempts === 1) return firstWrite;
    return draftInfo(undefined, undefined, draftDetails);
  });
  editor.editNotes(0, '第一稿');
  draft.sync(0);
  const first = draft.flush();
  editor.editNotes(0, '第二稿');
  draft.sync(0);
  const second = draft.flush();
  fail(new Error('failed'));
  await Promise.all([first, second]);
  assert.equal(attempts, 2);
  assert.equal(draft.state, 'saved');
  assert.equal(draft.upToDate, true);
});

function textBody(text, style = {}, align = 'left') {
  const shape = editObjectText(box(), { start: 0, end: 0, text });
  const { text: body } = editObjectText(shape, { start: 0, end: text.length, run: style, paragraph: { align } });
  return { ...body, padding: [0, 0, 0, 0], anchor: 't', wrap: true };
}

test('PPTX run spacing, capitalization and kerning inherit, scale and accept explicit resets', () => {
  const node = (localName, attrs = {}, ...children) => ({ localName, children, getAttribute: key => attrs[key] ?? null });
  const run = attrs => node('r', {}, node('rPr', attrs), { ...node('t'), textContent: 'Abc' });
  const tx = node('txBody', {}, node('bodyPr', {}, node('normAutofit', { fontScale: '75000' })),
    node('p', {}, node('pPr', { algn: 'dist' }, node('defRPr', { sz: '2400', kern: '1200', spc: '300', cap: 'small' })),
      run({}), run({ cap: 'none', kern: '0', spc: '0' }), run({ cap: 'all', spc: '-100' })));
  const [paragraph] = readText(tx, [], [], { colors: new Map(), map: new Map(), fonts: [] }).paragraphs;
  assert.equal(paragraph.align, 'distributed');
  assert.deepEqual(paragraph.runs.map(({ style: s }) => [s.size, s.kerning, s.spacing, s.caps]),
    [[24, 12, 3, 'small'], [24, 0, 0, 'none'], [24, 12, -1, 'all']]);
});

test('uppercase expansion changes measured width but never creates extra cursor positions', () => {
  const body = textBody('aßb', { caps: 'all' });
  const frame = { width: 100, height: 30 };
  const [line] = layoutCarets(metrics, body, frame);
  assert.deepEqual(line.stops.map(s => [s.offset, s.x]), [[0, 0], [1, 8], [2, 24], [3, 32]]);
  const labels = [];
  paintText({ ...metrics, fillText: label => labels.push(label) }, body, frame);
  assert.deepEqual(labels, ['ASSB']);
  assert.equal(body.paragraphs[0].runs[0].text, 'aßb');
});

test('small caps use reduced lowercase glyphs and kerning respects the font size threshold', () => {
  const calls = [];
  const ctx = { ...metrics, fontKerning: 'auto', fillText(text) { calls.push([text, this.font, this.fontKerning]); } };
  for (const kerning of [20, 21]) {
    paintText(ctx, textBody('Book', { size: 20, caps: 'small', kerning }), { width: 100, height: 30 });
  }
  assert.deepEqual(calls.map(([text, font, kern]) => [text, font.split(' ')[1], kern]), [
    ['B', '20px', 'normal'], ['OOK', '16px', 'normal'], ['B', '20px', 'none'], ['OOK', '16px', 'none'],
  ]);
});

test('character spacing affects wrapping, selection and painting with and without native letterSpacing', () => {
  const body = textBody('ABCD', { spacing: 2 });
  const bounds = { width: 29, height: 70 };
  const native = { letterSpacing: '0px', measureText(text) {
    return { ...metrics.measureText(text), width: text.length * (8 + parseFloat(this.letterSpacing)) };
  } };
  for (const ctx of [metrics, native]) {
    const lines = layoutCarets(ctx, body, bounds);
    assert.deepEqual(lines.map(l => l.stops.map(s => s.x)), [[0, 10, 20], [0, 10, 20]]);
    const painted = [];
    paintText({ ...ctx, fillText: (label, x) => painted.push([label, x]) }, body, bounds);
    assert.deepEqual(painted, [['A', 0], ['B', 10], ['C', 0], ['D', 10]]);
  }
});

test('CJK justification respects punctuation and leaves the final line unstretched', () => {
  const body = textBody('甲乙，丙丁戊', {}, 'justify');
  const bounds = { width: 36, height: 80 };
  const lines = layoutCarets(metrics, body, bounds);
  assert.deepEqual(lines.map(line => line.stops.map(stop => stop.x)), [[0, 10, 18, 28, 36], [0, 8, 16]]);
  const painted = [];
  paintText({ ...metrics, fillText: (text, x) => painted.push(x) }, body, bounds);
  assert.deepEqual(painted, [0, 10, 18, 28, 0, 8]);
});

test('distributed paragraphs spread graphemes on the final line, including combined characters', () => {
  const body = textBody('Ae\u0301B', {}, 'distributed');
  const [line] = layoutCarets(metrics, body, { width: 62, height: 30 });
  assert.deepEqual(line.stops.map(s => [s.offset, s.x]), [[0, 0], [1, 23], [3, 54], [4, 62]]);
});

test('non-rotating gradient spans the transformed bounds of a rotated rectangle', () => {
  const calls = [];
  const ctx = {
    getTransform: () => ({ a: 0, b: 2, c: -2, d: 0, e: 200, f: 30 }),
    save() {}, restore() {}, fill() {}, setTransform(...args) { calls.push(args); },
    createLinearGradient(...args) { calls.push(args); return { addColorStop() {} }; },
  };
  paintFill(ctx, { kind: 'linear', angle: 0, fixed: true, scaled: false, stops: [] }, 100, 40);
  assert.deepEqual(calls, [[1, 0, 0, 1, 120, 30], [0, 100, 80, 100]]);
});

test('plain nested rectangles inheriting a group fill use one path to avoid antialias seams', () => {
  const frame = { x: 0, y: 0, width: 100, height: 50, rotation: 0, flipX: false, flipY: false };
  const rect = { kind: 'shape', frame, geometry: 'rect', inheritFill: true };
  const nested = { kind: 'group', frame, childFrame: frame, inheritFill: true, children: [rect] };
  const group = { ...nested, fill: { kind: 'solid', color: '#0b4' }, inheritFill: false,
    children: [rect, { ...nested, frame: { ...frame, x: 100 } }], childFrame: { ...frame, width: 200 } };
  let paths = 0, fills = 0;
  const ctx = { save() {}, restore() {}, translate() {}, scale() {}, rotate() {}, setTransform() {},
    getTransform() { return {}; }, fillRect() {}, beginPath() {}, rect() { paths++; }, fill() { fills++; } };
  paintSlide({ getContext: () => ctx }, slide, { ...slide, objects: [group] }, 800, 480, undefined, 1);
  assert.equal(paths, 2);
  assert.equal(fills, 1);
});

function diagramModel(labels, edges, kind = '') {
  const node = (localName, attrs, ...children) => ({ localName, children, getAttribute: key => attrs[key] ?? null });
  const pts = labels.map((textContent, i) => node('pt', { modelId: String(i + 1) },
    node('t', {}, node('p', {}, node('r', {}, { ...node('t', {}), textContent })))));
  const root = node('pt', { type: 'doc', modelId: '0' }, node('prSet', { loTypeId: kind }));
  const cxns = edges.map(([src, dst, order = 0]) =>
    node('cxn', { srcId: String(src), destId: String(dst), srcOrd: String(order) }));
  return node('dataModel', {}, node('ptLst', {}, root, ...pts), node('cxnLst', {}, ...cxns));
}

const preview = model => diagramPreview(model, undefined, 'ppt/diagrams/data1.xml',
  { ...frame(0, 720), height: 360 }, { fonts: [], colors: new Map(), map: new Map() });
const cards = diagram => diagram.children.filter(c => c.text);

test('SmartArt previews follow sibling order and skip blank intermediate nodes', () => {
  const model = diagramModel(['团队', '乙组', '甲组', ''], [[0, 1], [1, 2, 1], [1, 4, 0], [4, 3]]);
  const diagram = preview(model);
  assert.equal(diagram.diagramFallback, true);
  assert.equal(diagram.children.length, 5);
  const nodes = cards(diagram);
  assert.deepEqual(nodes.map(objectText), ['团队', '甲组', '乙组']);
  assert.ok(nodes[0].frame.y < nodes[1].frame.y && nodes[1].frame.x < nodes[2].frame.x);
  const deck = { slides: [{ ...slide, objects: [diagram] }] };
  const hits = findText(deck, '组', true, true);
  assert.equal(hits.length, 2);
  assert.ok(hits.every(hit => !hit.writable));
});

test('SmartArt data cycles, duplicate edges, disconnected points and empty models terminate safely', () => {
  const model = diagramModel(['第一项', '第二项', '单独节点'], [[1, 2], [1, 2], [2, 1], [1, 8]]);
  assert.deepEqual(cards(preview(model)).map(objectText).sort(), ['第一项', '第二项', '单独节点'].sort());
  assert.equal(preview(diagramModel(['', '  '], [])), undefined);
});

test('process and cycle previews use the document layout identifier and stay inside the frame', () => {
  for (const kind of ['basicProcess', 'basicCycle']) {
    const diagram = preview(diagramModel(['甲', '乙', '丙'], [[0, 1], [0, 2], [0, 3]], kind));
    assert.equal(diagram.children.length, kind === 'basicCycle' ? 6 : 5);
    for (const { frame: f } of cards(diagram)) {
      assert.ok(f.x >= 0 && f.y >= 0 && f.x + f.width <= 720 && f.y + f.height <= 360);
    }
  }
});

function presetCommands(geometry, adj) {
  const calls = [];
  const ctx = new Proxy({}, { get: (_, key) => (...args) => calls.push([key, ...args]) });
  traceShape(ctx, { geometry, frame: { width: 200, height: 100 }, adjustments: { adj } });
  return calls;
}

test('gallery paths are finite with default and extreme adjustment values', () => {
  for (const geometry of Object.keys(shapeNames)) {
    for (const adj of [undefined, -100000, 200000]) {
      const commands = presetCommands(geometry, adj);
      assert.ok(commands.length > 1, geometry);
      for (const [, ...args] of commands) assert.ok(args.every(v => typeof v === 'boolean' || Number.isFinite(v)), geometry);
    }
  }
});

test('radial presets retain tip counts and frame and ring paths have reversed holes', () => {
  for (const n of [4, 5, 6, 8, 10, 12, 16, 24, 32]) {
    const path = presetCommands('star' + n);
    assert.equal(path.filter(([cmd]) => cmd === 'lineTo').length, n * 2 - 1);
  }
  const ring = presetCommands('donut').filter(([cmd]) => cmd === 'ellipse');
  assert.equal(ring.length, 2);
  assert.equal(ring[1].at(-1), true);
  const rects = presetCommands('frame').filter(([cmd]) => cmd === 'rect');
  assert.ok(rects[0][4] > 0 && rects[1][4] < 0);
  assert.deepEqual(presetCommands('trapezoid', 30000)[1], ['moveTo', 30, 0]);
});

test('legacy PPT shape records resolve to the same renderers as DrawingML', async () => {
  const atom = (type, instance, data) => {
    const bytes = Buffer.alloc(8);
    bytes.writeUInt16LE(instance << 4, 0);
    bytes.writeUInt16LE(type, 2);
    bytes.writeUInt32LE(data.length, 4);
    return Buffer.concat([bytes, data]);
  };
  const anchor = Buffer.alloc(8);
  anchor.writeInt16LE(720, 4);
  anchor.writeInt16LE(600, 6);
  const entries = [6, 7, 8, 9, 10, 11, 12, 23, 56, 74, 114, 183, 187].map(id => ({
    type: RecordType.ShapeContainer, bytes: Buffer.concat([
      atom(RecordType.Shape, id, Buffer.alloc(8)), atom(RecordType.ClientAnchor, 0, anchor),
    ]),
  }));
  const { objects } = await drawLegacyPage(entries, { images: { defaults: new Map() }, colors: ['#fff', '#222', '', '', '#036'],
    onUnsupported: () => assert.fail('skipped legacy shape') });
  assert.deepEqual(objects.map(s => s.geometry), ['rtTriangle', 'parallelogram', 'trapezoid', 'hexagon', 'octagon', 'plus',
    'star5', 'donut', 'pentagon', 'heart', 'flowChartDocument', 'sun', 'star4']);
});

test('only malformed guided legacy stars with matching sites use a replacement outline', () => {
  const array = (n, stride) => {
    const buf = Buffer.alloc(6 + n * stride);
    buf.writeUInt16LE(n, 0);
    buf.writeUInt16LE(n, 2);
    buf.writeUInt16LE(stride, 4);
    return buf;
  };
  const vertices = array(12, 8), segments = array(4, 2), sites = array(6, 8), guides = array(1, 8);
  [0x4000, 11, 0x6001, 0x8000].forEach((v, i) => segments.writeUInt16LE(v, 6 + i * 2));
  guides.writeUInt16LE(32767, 8);
  const properties = [vertices, segments, sites, guides];
  const header = Buffer.alloc(24);
  [0x145, 0x146, 0x151, 0x156].forEach((id, i) => {
    header.writeUInt16LE(id | 0x8000, i * 6);
    header.writeUInt32LE(properties[i].length, i * 6 + 2);
  });
  const read = type => readLegacyGeometry({ instance: 4, bytes: Buffer.concat([header, ...properties]) },
    frame(0, 120), id => id === 0x147 ? 28868 : 0, type);
  assert.equal(read(0xfff).recovered, 'star6');
  assert.equal(read(0).recovered, undefined);
  for (let i = 0; i < 12; i++) vertices.writeUInt32LE(i + 1, 6 + i * 8);
  assert.equal(read(0xfff).recovered, undefined);
});

test('master background reset is scoped to the linked slides and only their active layouts', () => {
  const layouts = [
    { part: 'a', masterPart: 'one', customBackground: true },
    { part: 'b', masterPart: 'one' },
    { part: 'unused', masterPart: 'one', customBackground: true },
    { part: 'other', masterPart: 'two', customBackground: true },
  ];
  const slides = [
    { ...slide, layoutPart: 'a', customBackground: true },
    { ...slide, layoutPart: 'a' },
    { ...slide, layoutPart: 'b' },
    { ...slide, layoutPart: 'b', customBackground: true },
    { ...slide, layoutPart: 'other', customBackground: true },
  ];
  const scope = masterBackgroundScope(slides, { layouts }, 'one');
  assert.equal(scope.total, 4);
  assert.equal(scope.overridden, 3);
  assert.deepEqual([...scope.layoutOverrides], ['a']);
  assert.deepEqual([...scope.slideOverrides], [slides[0], slides[3]]);
  assert.equal(slides[0].customBackground, true);
});

test('new slides use the default master while existing slides without a known layout stay untouched', () => {
  const source = { masterPart: 'default', layouts: [] };
  const fresh = { ...slide, customBackground: true };
  const unresolved = { ...fresh, source: { original: slide } };
  const scope = masterBackgroundScope([fresh, unresolved], source, 'default');
  assert.equal(scope.total, 1);
  assert.deepEqual([...scope.slideOverrides], [fresh]);
  assert.equal(masterBackgroundScope([fresh], source, 'other').total, 0);
});

test('undoing an applied master restores both the source and the original slide background', () => {
  const page = { ...slide, customBackground: true, background: { kind: 'solid', color: '#123456' } };
  const original = { slides: [{ original: slide }, { original: page }] };
  const editor = new EditSession({ slides: [slide, page] }, original);
  const updated = { slides: [{ original: slide }, { original: withBackground(page, null, { background: { kind: 'solid', color: '#abcdef' } }) }] };
  editor.rebase(1, updated);
  assert.equal(editor.document.slides[1].customBackground, false);
  assert.equal(editor.undo(1), 1);
  assert.equal(editor.source, original);
  assert.equal(editor.document.slides[1].background.color, '#123456');
  assert.equal(editor.redo(1), 1);
  assert.equal(editor.source, updated);
  assert.equal(editor.document.slides[1].background.color, '#abcdef');
});

test('language selection respects URL overrides, saved preferences and browser locale', async () => {
  const { chooseLanguage } = await server.ssrLoadModule('/src/i18n.ts');
  assert.equal(chooseLanguage('en', 'zh-CN', 'zh'), 'en');
  assert.equal(chooseLanguage('zh-CN', 'en', 'en-US'), 'zh-CN');
  assert.equal(chooseLanguage('invalid', 'en', 'zh-CN'), 'en');
  assert.equal(chooseLanguage(null, null, 'en-GB'), 'en');
  assert.equal(chooseLanguage(null, null, 'zh-Hans'), 'zh-CN');
  assert.equal(chooseLanguage(null, null, 'fr'), 'zh-CN');
});

test('translated messages keep placeholders and treat user input as literal text', async () => {
  const { formatMessage } = await server.ssrLoadModule('/src/i18n.ts');
  const { english } = await server.ssrLoadModule('/src/en.ts');
  const tokens = text => Array.from(text.matchAll(/\{\d+\}/g), m => m[0]).sort();
  for (const [key, translation] of Object.entries(english)) {
    assert.ok(translation.trim(), key);
    assert.deepEqual(tokens(translation), tokens(key), key);
  }
  assert.equal(formatMessage('en', '第 {0} 张，共 {1} 张', 3, 7), 'Slide 3 of 7');
  assert.equal(formatMessage('zh-CN', '第 {0} 张，共 {1} 张', 3, 7), '第 3 张，共 7 张');
  assert.equal(formatMessage('en', '选择 {0}', '开始 $& {0}'), 'Select 开始 $& {0}');
});

test('the English catalog covers the HTML shell and accessible labels', async () => {
  const { readFile } = await import('node:fs/promises');
  const { english } = await server.ssrLoadModule('/src/en.ts');
  const html = await readFile(new URL('../index.html', import.meta.url), 'utf8');
  const labels = html.matchAll(/>([^<>]+)<|(?:aria-label|placeholder|title|alt)="([^"]+)"/g);
  for (const [, text, attribute] of labels) {
    const label = (text ?? attribute).trim();
    if (/\p{Script=Han}/u.test(label)) assert.ok(Object.hasOwn(english, label), label);
  }
});

test('browse links distinguish temporary browsing from read-only startup', async () => {
  const { initialMode } = await server.ssrLoadModule('/src/browse.ts');
  const mode = query => initialMode(new URLSearchParams(query));
  assert.deepEqual(mode('lang=en'), { readOnly: false, browseMode: false });
  assert.deepEqual(mode('mode=browse&lang=zh-CN'), { readOnly: false, browseMode: true });
  assert.deepEqual(mode('mode=readonly'), { readOnly: true, browseMode: true });
  assert.deepEqual(mode('mode=browse&readonly=true'), mode('mode=readonly'));
  assert.deepEqual(mode('readonly=0'), mode(''));
});

test('editing requires a writable deck in normal mode, outside loading and presentation', async () => {
  const { allowsEditing } = await server.ssrLoadModule('/src/browse.ts');
  assert.equal(allowsEditing(true, false, false, false), true);
  assert.equal(allowsEditing(false, false, false, false), false);
  assert.equal(allowsEditing(true, true, false, false), false);
  assert.equal(allowsEditing(true, false, true, false), false);
  assert.equal(allowsEditing(true, false, false, true), false);
});

test('the editor and viewer can be imported without a DOM and reject detached hosts', async () => {
  const { createSlideEditor, createSlideViewer } = await server.ssrLoadModule('/src/library.ts');
  for (const mount of [createSlideEditor, createSlideViewer]) {
    assert.throws(() => mount({ isConnected: false }), /connected element/);
  }
});

test('saving reuses the chosen file only within this presentation and checks external changes', async () => {
  const { PptxDestination, pptxMime } = await server.ssrLoadModule('/src/save.ts');
  let picks = 0, writes = 0, modified = 1;
  const handle = {
    name: 'slides.pptx',
    async getFile() { return { size: 123, lastModified: modified }; },
    async createWritable() {
      return {
        async write(file) { assert.equal(file.type, pptxMime); writes++; },
        async close() { modified++; },
      };
    },
  };
  const picker = async options => {
    picks++;
    assert.equal(options.suggestedName, handle.name);
    assert.deepEqual(options.types[0].accept[pptxMime], ['.pptx']);
    return handle;
  };
  const file = async () => new File(['test'], handle.name, { type: pptxMime });
  const destination = new PptxDestination();
  const save = () => destination.write(handle.name, file, picker);
  assert.equal(await save(), true);
  assert.equal(await save(), true);
  assert.equal(picks, 1);
  assert.equal(writes, 2);
  modified++;
  await assert.rejects(save(), /磁盘上的文件已更改/);
  assert.equal(writes, 2);
  assert.equal(destination.name, undefined);
  await save();
  assert.equal(picks, 2);
  await new PptxDestination().write(handle.name, file, picker);
  assert.equal(picks, 3);
});

test('Save As switches the active file only after a successful write', async () => {
  const { PptxDestination } = await server.ssrLoadModule('/src/save.ts');
  const destination = new PptxDestination();
  const writes = [];
  const make = async () => new File(['content'], 'test.pptx');
  const handle = name => ({
    name, async getFile() { return { size: 20, lastModified: 1 }; },
    async createWritable() {
      return { async write() {}, async abort() {}, async close() {
        if (name === 'full.pptx') throw Error('disk full');
        writes.push(name);
      } };
    },
  });
  const save = () => destination.write('test.pptx', make, async () => assert.fail('unexpected picker'));
  await destination.write('test.pptx', make, async () => handle('first.pptx'));
  assert.equal(await destination.writeAs('test.pptx', make, async () => {
    throw new DOMException('cancel', 'AbortError');
  }), false);
  await save();
  await assert.rejects(destination.writeAs('test.pptx', make, async () => handle('full.pptx')), /disk full/);
  await save();
  await destination.writeAs('test.pptx', make, async () => handle('other.pptx'));
  await save();
  assert.deepEqual(writes, ['first.pptx', 'first.pptx', 'first.pptx', 'other.pptx', 'other.pptx']);
});

test('cancelling the picker skips serialization and failed writes abort without binding a file', async () => {
  const { PptxDestination } = await server.ssrLoadModule('/src/save.ts');
  const destination = new PptxDestination();
  const cancel = async () => { throw new DOMException('Cancelled', 'AbortError'); };
  assert.equal(await destination.write('file.pptx', () => assert.fail(), cancel), false);
  await assert.rejects(destination.write('file.pptx', () => assert.fail(), async () => ({ name: 'file.pdf' })), /pptx/);
  let aborted = false;
  const handle = {
    name: 'file.pptx',
    async getFile() { return { size: 0, lastModified: 0 }; },
    async createWritable() {
      return {
        async write() {},
        async close() { throw new Error('Disk full'); },
        async abort() { aborted = true; },
      };
    },
  };
  await assert.rejects(destination.write(handle.name, async () => new File([], handle.name), async () => handle), /Disk full/);
  assert.equal(aborted, true);
  assert.equal(destination.name, undefined);
});

test('opening presentations uses their bytes, including offset views and unnamed blobs', async () => {
  const { inputBytes, presentationFormat, presentationName } = await server.ssrLoadModule('/src/slide-input.ts');
  const bytes = new Uint8Array([11, 12, 0x50, 0x4b, 3, 4, 13]);
  const data = await inputBytes(bytes.subarray(2, 6));
  assert.equal(data.byteLength, 4);
  assert.equal(presentationFormat(data), 'pptx');
  assert.equal(presentationName('报告.PPT', 'pptx'), '报告.pptx');
  assert.equal(presentationName('报告.pptx', 'ppt'), '报告.ppt');
  assert.equal(presentationName('报告.PPT', 'ppt'), '报告.PPT');
  assert.match(presentationName('', 'ppt'), /\.ppt$/);
  assert.throws(() => presentationFormat(bytes.buffer), /\.ppt/);
  assert.deepEqual(await inputBytes(new Blob([data])), data);
  assert.deepEqual(await inputBytes(data), data);
});

test('a binary PowerPoint 97–2003 file opens with slides, images and per-slide speaker notes', async t => {
  const { readFile } = await import('node:fs/promises');
  const { inputBytes, presentationFormat } = await server.ssrLoadModule('/src/slide-input.ts');
  const { readPpt } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const data = await inputBytes(await readFile(new URL('../public/forma.ppt', import.meta.url)));
  assert.equal(presentationFormat(data), 'ppt');
  await assert.rejects(readPpt(data.slice(0, 128)), /OLE/);
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  const { width, height, slides } = await readPpt(data);
  assert.deepEqual([width, height, slides.length], [1280, 720, 5]);
  assert.ok(slides[0].objects.some(o => o.kind === 'picture'));
  assert.match(slides[0].objects.map(objectText).join(' '), /Spaces with\npurpose/);
  assert.deepEqual(slides.map(s => s.notes), ['空间设计 · FORMA\nSpaces with purpose.', undefined,
    'Material and light', undefined, undefined]);
  assert.ok(slides.every(s => !s.hidden && !s.omitted));
});

const { changeLayoutTree, inheritMasterDesign, layoutActions, toggleMasterFollow, clearLinkedBackgrounds,
  masterActions, changeMasterTree, correspondingLayout } =
  await server.ssrLoadModule('/src/master-design.ts');

function designNode(owner, part, uses = 0, overrides = 0) {
  const original = { name: part, objects: [], omitted: 0,
    design: { kind: owner === part ? 'master' : 'layout', owner, uses, overrides } };
  return { ...original, source: { part, original } };
}

test('the layout tree inserts into the correct family and protects used and last layouts', () => {
  const a = designNode('m', 'm'), b = designNode('n', 'n');
  const slides = [a, designNode('m', 'title', 2), designNode('m', 'content'), b, designNode('n', 'blank')];
  for (const i of [0, 1, 3, 4]) assert.equal(changeLayoutTree(slides, i, 'delete'), undefined);
  assert.equal(layoutActions(slides, 2).delete, true);
  const fresh = changeLayoutTree(slides, 0, 'add');
  assert.equal(fresh.index, 3);
  assert.equal(fresh.slides[3].design.owner, 'm');
  assert.equal(fresh.slides[4], b);
  assert.equal(changeLayoutTree(fresh.slides, 3, 'rename', ' title '), undefined);
  const renamed = changeLayoutTree(fresh.slides, 3, 'rename', ' Cover ');
  assert.equal(renamed.slides[3].name, 'Cover');
  assert.deepEqual(changeLayoutTree(renamed.slides, 3, 'delete').slides, slides);
});

test('layout duplication preserves artwork and reserved field indices while keeping the original source for export', () => {
  const layout = designNode('m', 'content', 2, 1);
  layout.design.reservedIndices = [10, 11, 12];
  layout.objects = [textShape('mark')];
  const slides = [designNode('m', 'm'), layout];
  const duplicate = changeLayoutTree(slides, 1, 'duplicate').slides[2];
  assert.equal(duplicate.source, layout.source);
  assert.equal(duplicate.duplicate, true);
  assert.equal(duplicate.design.uses, 0);
  assert.equal(duplicate.design.overrides, 0);
  assert.equal(duplicate.design.reservedIndices, layout.design.reservedIndices);
  assert.equal(duplicate.objects, layout.objects);
  assert.equal(layout.design.uses, 2);
  assert.equal(slides.length, 2);
});

test('master changes flow to child previews, except for local backgrounds, and can be undone', () => {
  const root = designNode('m', 'm', 2), child = designNode('m', 'a', 1);
  const own = withBackground(designNode('m', 'b', 1), { color: '#ff0000' });
  const other = designNode('n', 'n');
  const source = { slides: [root, child, own, other].map(original => ({ part: original.name, original })) };
  const draft = new EditSession({ width: 1600, height: 900 }, source);
  const updated = { ...withBackground(root, { color: '#003366' }), objects: [textShape('master')] };
  draft.replaceSlide(0, updated);
  let [, a, b, n] = draft.document.slides;
  assert.equal(a.background, updated.background);
  assert.equal(a.masterObjects, updated.objects);
  assert.equal(a.objects.length, 0);
  assert.equal(b.background, own.background);
  assert.equal(n.background, undefined);
  draft.apply(0, toggleMasterFollow(draft.document.slides, 0, true));
  assert.equal(draft.document.slides[2].background, updated.background);
  assert.equal(draft.document.slides[2].backgroundOverride, null);
  draft.apply(0, toggleMasterFollow(draft.document.slides, 0, false));
  assert.equal(draft.document.slides[2].background, own.background);
  draft.undo(0);
  assert.equal(draft.document.slides[2].background, updated.background);
  draft.redo(0);
  assert.equal(draft.document.slides[2].background, own.background);
});

test('clearing linked page backgrounds distinguishes the chosen layout from sibling layouts and other masters', () => {
  const source = { layouts: ['a', 'b', 'c'].map(part => ({ part, masterPart: part === 'c' ? 'n' : 'm' })) };
  const pages = source.layouts.map(item => ({ layoutPart: item.part, customBackground: true, objects: [] }));
  const drafts = [designNode('m', 'm', 2), designNode('m', 'a', 1), designNode('m', 'b', 1), designNode('n', 'n', 1)];
  const scoped = clearLinkedBackgrounds(pages, source, toggleMasterFollow(drafts, 1, true));
  assert.deepEqual(scoped.map(s => s.customBackground), [false, true, true]);
  const family = clearLinkedBackgrounds(pages, source, toggleMasterFollow(drafts, 0, true));
  assert.deepEqual(family.map(s => s.customBackground), [false, false, true]);
  assert.equal(family[2], pages[2]);
  assert.ok(pages.every(p => p.customBackground));
  assert.equal(inheritMasterDesign(drafts)[1].masterObjects, drafts[0].objects);
});

test('layout slots reserve hidden field and slide indices and allow only one title', () => {
  const layout = designNode('m', 'layout');
  layout.design.reservedIndices = [1, 3, 4];
  const size = { width: 960, height: 540 };
  assert.equal(createLayoutPlaceholder(designNode('m', 'm'), 'body', size), undefined);
  for (const role of ['title', 'subTitle', 'body', 'pic', 'body']) {
    const object = createLayoutPlaceholder(layout, role, size);
    assert.equal(object.editableText, true);
    const { x, y, width, height } = object.frame;
    assert.ok(x >= 0 && y >= 0 && x + width <= size.width && y + height <= size.height);
    layout.objects.push(object);
  }
  assert.deepEqual(layout.objects.map(o => o.placeholder.index), [0, 2, 5, 6, 7]);
  assert.equal(createLayoutPlaceholder(layout, 'title', size), undefined);
  layout.objects = [slot('ctrTitle', 9)];
  assert.equal(createLayoutPlaceholder(layout, 'title', size), undefined);
});

test('apply master only follows unmodified frames and new slots on linked pages', () => {
  const draft = designNode('m', 'used');
  const title = slot('title', 0, 30), absent = slot('body', 1, 60);
  draft.source.original.objects = [title, absent];
  draft.objects = [slot('title', 0, 55), absent, slot('pic', 2), slot('body', 3)];
  const free = textShape('caption');
  const page = { layoutPart: 'used', objects: [title, free] };
  const other = { ...page, layoutPart: 'other' };
  const local = slot('title', 0, 121);
  const pages = [page, { ...page, objects: [local] }, other, { objects: [] }];
  const copy = { ...draft, duplicate: true, objects: [] };
  const [updated, custom, untouched, blank] = syncLayoutPlaceholders(pages, [draft, copy], 'used');
  assert.deepEqual(updated.objects.map(o => o.placeholder?.index), [2, 3, 0, undefined]);
  assert.equal(updated.objects[0].editableText, false);
  assert.equal(updated.objects[1].editableText, true);
  assert.equal(updated.objects[2].frame.x, 55);
  assert.equal(updated.objects[3], free);
  assert.equal(title.frame.x, 30);
  assert.equal(custom.objects[2], local);
  assert.equal(untouched, other);
  assert.equal(blank.objects.length, 2);
  assert.equal(syncLayoutPlaceholders([page], [copy])[0], page);
});

test('removing slots keeps filled content as free objects and protects fields', () => {
  const draft = designNode('m', 'layout');
  draft.source.original.objects = [slot('title', 0), slot('body', 1), slot('pic', 2), slot('body', 3)];
  const filled = { ...textShape('keep'), placeholder: { role: 'body', index: 1 } };
  const photo = { kind: 'picture', placeholder: { role: 'pic', index: 2 }, frame: frame(15, 20) };
  const field = { ...slot('body', 3), editableText: false };
  const page = { layoutPart: 'layout', objects: [slot('title', 0), filled, photo, field] };
  const [updated] = syncLayoutPlaceholders([page], [draft]);
  assert.deepEqual(updated.objects, [{ ...filled, placeholder: undefined }, { ...photo, placeholder: undefined }, field]);
  assert.equal(objectText(updated.objects[0]), 'keep');
  assert.equal(page.objects.length, 4);
});

test('a slide created from a layout never reuses layout XML paths or shape IDs', () => {
  const native = { ...slot('title', 0), origin: { path: '5' }, linkKey: '22' };
  const [copy] = slideFromLayout(layout('title', [native])).objects;
  assert.equal(copy.origin, undefined);
  assert.equal(copy.linkKey, undefined);
  assert.deepEqual(copy.placeholder, native.placeholder);
  assert.equal(native.origin.path, '5');
});

test('cut restores a native slot, duplicate gets a fresh index and preserves its role', () => {
  const draft = designNode('m', 'layout');
  const item = { ...slot('obj', 1), origin: { path: '2', noGroup: true } };
  draft.source.original.objects = [item];
  draft.design.reservedIndices = [1];
  const size = { width: 800, height: 500 };
  assert.equal(pasteLayoutPlaceholder(draft, item, size), item);
  draft.objects = [item];
  const copy = pasteLayoutPlaceholder(draft, item, size);
  assert.deepEqual(copy.placeholder, { role: 'obj', index: 2 });
  assert.equal(copy.origin, undefined);
  assert.equal(pasteLayoutPlaceholder(designNode('m', 'm'), item, size), undefined);
});

test('picture slot resize recomputes automatic center crop and retains manual crop', () => {
  const draft = designNode('m', 'layout');
  const original = { ...slot('pic', 2), frame: frame(0, 40) };
  draft.source.original.objects = [original];
  draft.objects = [{ ...original, frame: frame(0, 20) }];
  const page = crop => ({ layoutPart: 'layout', objects: [{ ...photo(), frame: original.frame,
    placeholder: original.placeholder, fill: { ...photo().fill, crop } }] });
  const manual = [0.05, 0, 0.45, 0];
  const [auto, edited] = syncLayoutPlaceholders([page([0.25, 0, 0.25, 0]), page(manual)], [draft]);
  assert.deepEqual(auto.objects[0].fill.crop, [0.375, 0, 0.375, 0]);
  assert.deepEqual(edited.objects[0].fill.crop, manual);
});

test('layout prompts are isolated from slide text, search and clipboard copies', () => {
  const draft = designNode('m', 'layout');
  const slot = createLayoutPlaceholder(draft, 'body', slide);
  const custom = editObjectText(slot, { start: 0, end: 0, text: 'Product name\nOne sentence' });
  draft.objects = [custom];
  const pasted = pasteLayoutPlaceholder(draft, custom, slide);
  assert.equal(objectText(pasted), objectText(custom));
  assert.notEqual(pasted.placeholder.index, custom.placeholder.index);
  const [page] = syncLayoutPlaceholders([{ layoutPart: 'layout', objects: [] }], [draft]);
  const [empty] = page.objects;
  assert.equal(empty.prompt, custom.text);
  assert.equal(objectText(empty), '');
  assert.equal(empty.textEdits, undefined);
  assert.deepEqual(findText({ slides: [page] }, 'Product name', false, true), []);
  const filled = editObjectText(empty, { start: 0, end: 0, text: 'Actual content' });
  assert.equal(objectText(filled), 'Actual content');
  assert.equal(objectText(custom), 'Product name\nOne sentence');
});

test('switching and resetting layouts changes prompts without touching slide content', () => {
  const initial = { ...slot('title', 0), prompt: textShape('Old prompt').text };
  const next = { ...slot('title', 0), prompt: textShape('New prompt').text };
  const original = slideFromLayout(layout('first', [initial]));
  const filled = editObjectText(original.objects[0], { start: 0, end: 0, text: 'Title' });
  const updated = applyLayout({ ...original, objects: [filled] }, layout('second', [next]));
  assert.equal(updated.objects[0].prompt, next.prompt);
  assert.equal(objectText(updated.objects[0]), 'Title');
  const reset = applyLayout(updated, layout('second', [slot('title', 0)]));
  assert.equal(reset.objects[0].prompt, undefined);
  assert.equal(objectText(reset.objects[0]), 'Title');
  const detached = applyLayout(updated, layout('blank', []));
  assert.equal(detached.objects[0].prompt, undefined);
  assert.equal(objectText(detached.objects[0]), 'Title');
});

test('custom hints only paint on empty editable placeholders outside text entry', () => {
  const empty = { ...box(), placeholder: { role: 'body', index: 1 }, prompt: textShape('Hint').text };
  const paint = (object, mode) => {
    const labels = [];
    const ctx = { ...metrics, save() {}, restore() {}, translate() {}, scale() {}, rotate() {}, setTransform() {},
      getTransform: () => ({ a: 1 }), fillRect() {}, beginPath() {}, rect() {}, setLineDash() {}, strokeRect() {},
      clip() {}, fillText: label => labels.push(label) };
    paintSlide({ getContext: () => ctx }, slide, { ...slide, objects: [object] }, 800, 480, mode, 1);
    return labels.join('');
  };
  assert.equal(paint(empty, {}), 'Hint');
  assert.equal(paint({ ...empty, editableText: false, placeholder: { role: 'pic', index: 1 } }, {}), 'Hint');
  for (const mode of [undefined, 'gallery', { readOnly: true }, { editing: 0 }]) assert.equal(paint(empty, mode), '');
  const filled = editObjectText(empty, { start: 0, end: 0, text: 'Actual' });
  assert.equal(paint(filled, {}), 'Actual');
  assert.equal(paint(filled, undefined), 'Actual');
});

const { changeBodyLevel, runOverrides } = await server.ssrLoadModule('/src/body-levels.ts');

function inheritedBody() {
  const node = (localName, attrs = {}, ...children) => ({ localName, children, getAttribute: key => attrs[key] ?? null });
  const run = (text, attrs = {}) => node('r', {}, node('rPr', attrs), { ...node('t'), textContent: text });
  const master = node('bodyStyle', {},
    node('lvl1pPr', { marL: '342900', indent: '-342900' }, node('buChar', { char: '•' }), node('defRPr', { sz: '3200' })),
    node('lvl2pPr', { marL: '609600', indent: '-152400' }, node('buChar', { char: '▪' }), node('defRPr', { sz: '2400', b: '1' })),
    node('lvl9pPr', {}, node('defRPr', { sz: '1100' })));
  const tx = node('txBody', {}, node('bodyPr'), node('p', {}, node('pPr', { lvl: '0' }),
    run('First'), run('fixed', { sz: '1200', i: '1' })), node('p', {}, node('pPr', { lvl: '1' }), run('Next')));
  const theme = { colors: new Map(), map: new Map(), fonts: [] };
  return { master, tx, theme, node, body: readText(tx, [], [master], theme, { resolveLevels: true }) };
}

test('nine native body levels resolve per master with layout and direct overrides first', () => {
  const { master, theme, tx, node } = inheritedBody();
  const base = readText(undefined, [], [master], theme, { includeEmpty: true, resolveLevels: true });
  assert.equal(base.levels.length, 9);
  assert.equal(base.levels[8].style.size * 0.75, 11);
  assert.equal(base.levels[1].style.bold, true);
  const layout = node('sp', {}, node('txBody', {}, node('lstStyle', {},
    node('lvl2pPr', {}, node('defRPr', { sz: '1800' })))));
  const body = readText(tx, [layout], [master], theme, { resolveLevels: true });
  assert.equal(body.paragraphs[1].runs[0].style.size * 0.75, 18);
  assert.equal(body.paragraphs[1].runs[0].style.bold, true);
  assert.equal(body.paragraphs[0].runs[1].style.size * 0.75, 12);
  assert.equal(base.levels[1].style.size * 0.75, 24);
});

test('indent and outdent inherit the matching body level while keeping run overrides', () => {
  const { body } = inheritedBody();
  const object = { ...slot('body', 1), text: body };
  const demoted = editObjectText(object, { start: 0, end: 0, paragraph: { indentStep: 1 } });
  const [line, untouched] = demoted.text.paragraphs;
  assert.equal(line.level, 1);
  assert.deepEqual([line.indent, line.firstLineIndent, line.bullet.text], [64, -16, '▪']);
  assert.equal(line.runs[0].style.size, 32);
  assert.equal(line.runs[0].style.bold, true);
  assert.equal(line.runs[1].style.size, 16);
  assert.equal(line.runs[1].style.italic, true);
  assert.deepEqual(untouched, body.paragraphs[1]);
  const restored = editObjectText(demoted, { start: 0, end: 0, paragraph: { indentStep: -1 } });
  assert.equal(restored.text.paragraphs[0].bullet.text, '•');
  assert.equal(restored.text.paragraphs[0].runs[0].style.size, 32 / 0.75);
  assert.equal(objectText(restored), 'Firstfixed\nNext');
  assert.equal(object.text.paragraphs[0].level, 0);
});

test('changing one body level respects master ownership, undo and redo', () => {
  const levels = inheritedBody().body.levels;
  const a = designNode('a', 'a'), b = designNode('b', 'b'), layout = designNode('a', 'layout');
  a.source.original.bodyLevels = b.source.original.bodyLevels = levels;
  const session = new EditSession(slide, { slides: [a.source, layout.source, b.source] });
  const [first, child, other] = session.document.slides;
  const changed = { ...levels[1], style: { ...levels[1].style, size: 50 } };
  assert.equal(changeBodyLevel(child, 1, changed), child);
  assert.equal(changeBodyLevel(first, 9, changed), first);
  session.replaceSlide(0, changeBodyLevel(first, 1, changed));
  assert.equal(session.document.slides[0].bodyLevels[1], changed);
  assert.equal(session.document.slides[0].bodyLevels[0], levels[0]);
  assert.equal(session.document.slides[2], other);
  assert.equal(other.bodyLevels[1].style.size, 32);
  session.undo(0);
  assert.equal(session.document.slides[0].bodyLevels, levels);
  session.redo(0);
  assert.equal(session.document.slides[0].bodyLevels[1], changed);
});

test('new body text stores local differences without freezing theme colors or typefaces', () => {
  const base = inheritedBody().body.levels[0].style;
  assert.deepEqual(runOverrides(base, { ...base }), {});
  assert.deepEqual(runOverrides(base, { ...base, size: 28, bold: true }), { size: 28, bold: true });
  const font = runOverrides(base, { ...base, font: 'Arial', fontRef: undefined });
  assert.equal(font.font, 'Arial');
  assert.equal(font.fontRef, undefined);
  assert.equal(Object.hasOwn(font, 'color'), false);
});

const { readTheme, themeFont } = await server.ssrLoadModule('/src/drawing.ts');
const { slots: themeSlots, previewBodyLevels, readMasterTheme, writeMasterTheme, themeChanged } = await server.ssrLoadModule('/src/themes.ts');

function themeFixture() {
  const doc = { createElementNS: (_, tag) => node(tag.split(':').at(-1)) };
  function node(localName, attrs = {}, ...children) {
    return { localName, ownerDocument: doc, children,
      get firstElementChild() { return this.children[0]; },
      getAttribute: key => attrs[key] ?? null,
      setAttribute(key, value) { attrs[key] = value; },
      replaceChildren(...nodes) { this.children = nodes; },
      insertBefore(item, before) {
        this.children.splice(before ? this.children.indexOf(before) : this.children.length, 0, item);
        return item;
      } };
  }
  const group = name => node(name, {}, node('latin', { typeface: 'Calibri' }), node('ea', { typeface: 'EA fallback' }),
    node('cs', { typeface: 'Arabic' }), node('font', { script: 'Jpan', typeface: 'Yu Gothic' }),
    node('font', { script: 'Hant', typeface: 'MingLiU' }), node('extLst'));
  const fonts = node('fontScheme', {}, group('majorFont'), group('minorFont'));
  const colors = node('clrScheme', {}, ...themeSlots.map(name => node(name, {},
    name === 'dk1' ? node('sysClr', { val: 'windowText', lastClr: '101010' }) : node('srgbClr', { val: 'ABCDEF' }))));
  const root = node('theme', { name: 'Original' }, node('themeElements', {}, colors, fonts));
  const part = 'ppt/theme/theme1.xml';
  const resolve = () => readTheme([{ root, part }]);
  const read = () => readMasterTheme(part, root, resolve());
  return { root, colors, fonts, node, resolve, read };
}

test('theme edits change only the requested slots, keeping system colors and non-Chinese mappings', () => {
  const { root, colors, fonts, read, resolve } = themeFixture();
  const original = read(), system = colors.children[0].firstElementChild;
  const next = { ...original, colors: { ...original.colors, accent1: '#123ABC', folHlink: '#654321' },
    fonts: { ...original.fonts, titleLatin: 'Georgia', bodyChinese: '楷体' } };
  assert.equal(themeChanged(original, read()), false);
  assert.equal(themeChanged(original, next), true);
  writeMasterTheme(root, original, next);
  assert.deepEqual(read(), next);
  assert.equal(root.getAttribute('name'), 'Original');
  assert.equal(colors.children[0].firstElementChild, system);
  const body = fonts.children[1];
  assert.equal(body.children.at(-1).localName, 'extLst');
  assert.equal(body.children[2].getAttribute('typeface'), 'Arabic');
  assert.equal(themeFont(resolve(), 'minorFont', 'ea', 'ja-JP'), 'Yu Gothic');
  assert.equal(themeFont(resolve(), 'minorFont', 'ea', 'zh-Hant'), 'MingLiU');
  const changed = { ...next, fonts: { ...next.fonts, bodyChinese: '黑体' } };
  writeMasterTheme(root, next, changed);
  assert.equal(body.children.filter(n => n.getAttribute('script') === 'Hans').length, 1);
  assert.deepEqual(read(), changed);
});

test('theme references resolve bilingual heading and body faces while explicit formatting wins', () => {
  const { node, root, read, resolve } = themeFixture();
  const before = read();
  writeMasterTheme(root, before, { ...before, fonts: { titleLatin: 'Georgia', titleChinese: '黑体',
    bodyLatin: 'Arial', bodyChinese: '楷体' }, colors: { ...before.colors, dk1: '#123456' } });
  const run = (text, options, ...properties) => node('r', {}, node('rPr', options, ...properties),
    { ...node('t'), textContent: text });
  const paragraph = kind => node('p', {}, node('pPr', {}, node('defRPr', {},
    node('latin', { typeface: '+' + kind + '-lt' }), node('ea', { typeface: '+' + kind + '-ea' }))),
    run('中英混排 Test', { lang: 'en-US' }), run('日本語', { lang: 'ja-JP' }), run('自定义', {},
      node('latin', { typeface: 'Verdana' }), node('ea', { typeface: '仿宋' }),
      node('solidFill', {}, node('srgbClr', { val: 'AA3344' }))));
  const [title, body] = readText(node('txBody', {}, paragraph('mj'), paragraph('mn')), [], [], resolve()).paragraphs;
  const styles = p => p.runs.map(r => [r.style.font, r.style.eastAsianFont, r.style.color]);
  assert.deepEqual(styles(title)[0], ['Georgia', '黑体', 'rgba(18,52,86,1)']);
  assert.deepEqual(styles(body), [['Arial', '楷体', 'rgba(18,52,86,1)'], ['Arial', 'Yu Gothic', 'rgba(18,52,86,1)'],
    ['Verdana', '仿宋', 'rgba(170,51,68,1)']]);
});

test('theme changes stay on the owning master and can be undone as a draft', () => {
  const { read } = themeFixture();
  const a = designNode('a', 'a'), b = designNode('b', 'b');
  a.source.original.masterTheme = b.source.original.masterTheme = read();
  const session = new EditSession(slide, { slides: [a.source, b.source] });
  const [first, second] = session.document.slides;
  const next = { ...first.masterTheme, colors: { ...first.masterTheme.colors, accent2: '#ABC123' } };
  session.replaceSlide(0, { ...first, masterTheme: next });
  assert.equal(session.document.slides[1].masterTheme.colors.accent2, '#ABCDEF');
  assert.equal(session.document.slides[1], second);
  session.undo(0);
  assert.equal(session.document.slides[0].masterTheme, first.masterTheme);
  session.redo(0);
  assert.equal(session.document.slides[0].masterTheme, next);
});

test('body level previews follow pending theme changes without rewriting direct styles', () => {
  const before = themeFixture().read();
  const after = { ...before, colors: { ...before.colors, dk1: '#2356AA' },
    fonts: { ...before.fonts, bodyLatin: 'Arial', bodyChinese: '楷体' } };
  const [first, second] = inheritedBody().body.levels;
  const linked = { ...first, style: { ...first.style, fontRef: '+mn-lt', eastAsianRef: '+mn-ea',
    colorScheme: { slot: 'tx1' } } };
  const fixed = { ...second, style: { font: 'Verdana', eastAsianFont: '仿宋', color: 'rgba(187,34,34,1)' } };
  const levels = [linked, fixed];
  const [preview, manual] = previewBodyLevels(levels, before, after);
  assert.deepEqual([preview.style.font, preview.style.eastAsianFont, preview.style.color],
    ['Arial', '楷体', '#2356AA']);
  assert.deepEqual(manual.style, fixed.style);
  assert.notEqual(linked.style.eastAsianFont, '楷体');
  assert.equal(previewBodyLevels(levels, before, before), levels);
});

const { emptyFooters, footerPatch, footerBox, effectiveFooters, footerDate, readFooters, refreshFields } =
  await server.ssrLoadModule('/src/footers.ts');

test('footer changes cascade by field and the title exception follows layout type, not page number', () => {
  const root = designNode('A', 'A'), title = designNode('A', 'title'), item = designNode('A', 'content');
  root.design.footers = { ...emptyFooters, ftr: 'Organization', dt: {} };
  title.design.titleLayout = true;
  item.design.footers = { ...emptyFooters, ftr: 'Section', dt: { fixed: '2026 Q4' } };
  root.footerEdit = { sldNum: true, hideTitle: true };
  assert.deepEqual(effectiveFooters(title, root), emptyFooters);
  assert.deepEqual(effectiveFooters(item, root), { ...item.design.footers, sldNum: true, hideTitle: true });
  assert.equal('ftr' in footerPatch(item, root), false);
  root.footerEdit = { sldNum: true, hideTitle: false };
  assert.equal(effectiveFooters(title, root).ftr, 'Organization');
  item.footerEdit = { sldNum: false };
  assert.equal(effectiveFooters(item, root).sldNum, false);
  assert.equal(effectiveFooters(root).sldNum, true);
  const fresh = changeLayoutTree([root, item], 0, 'add').slides.at(-1);
  assert.deepEqual(effectiveFooters(fresh, root), effectiveFooters(root));
});

test('footer positions resolve independently for master, layout and pending moves', () => {
  const root = designNode('A', 'A'), item = designNode('A', 'layout');
  root.design.footerBoxes = { ftr: { x: 50, y: 400, width: 200, height: 30 } };
  root.footerMoves = { ftr: { ...root.design.footerBoxes.ftr, y: 380 } };
  assert.equal(footerBox(item, root, 'ftr', slide).y, 380);
  item.design.footerBoxes = { ftr: { ...root.footerMoves.ftr, y: 375 } };
  assert.equal(footerBox(item, root, 'ftr', slide).y, 375);
  item.footerMoves = { ftr: { ...root.footerMoves.ftr, y: 360 } };
  assert.equal(footerBox(item, root, 'ftr', slide).y, 360);
  assert.equal(footerBox(root, undefined, 'ftr', slide).y, 380);
});

test('template dates stay hidden until enabled and fixed dates do not become dynamic fields', () => {
  const node = (localName, attrs = {}, ...children) => ({ localName, children, getAttribute: k => attrs[k] ?? null });
  const date = { ...node('sp', {}, node('nvSpPr', {}, node('nvPr', {}, node('ph', { type: 'dt' })))),
    getElementsByTagNameNS: (_, name) => name === 't' ? [{ textContent: '2026 Q4' }] : [] };
  const content = node('cSld', {}, node('spTree', {}, date));
  const root = node('sldLayout', {}, content);
  assert.deepEqual(readFooters(root, []).values, emptyFooters);
  root.children.push(node('hf', { dt: '1', ftr: '0' }));
  assert.deepEqual(readFooters(root, []).values.dt, { fixed: '2026 Q4' });
  assert.equal(footerDate(new Date(2026, 11, 16)), '2026/12/16');
});

test('slide fields retain formatting and update on duplicate, undo, redo and layout switches', () => {
  const number = { kind: 'shape', placeholder: { role: 'sldNum', index: 12 }, frame: { x: 10 },
    text: { paragraphs: [{ runs: [{ text: 'Page ' }, { text: '7', field: 'slidenum' }, { text: '/12' }] }] } };
  const withNumber = { ...layout('regular', []), footerSlots: [number] };
  const title = { ...layout('title', []), disabledFooters: ['sldNum'] };
  const page = slideFromLayout(withNumber);
  assert.equal(refreshFields(page, 7), page);
  const session = new EditSession(slide, { firstNumber: 7, slides: [{ original: page }] });
  const [initial] = session.document.slides;
  session.apply(0, [initial, { ...initial, duplicate: true }]);
  const runs = s => s.objects[0].text.paragraphs[0].runs;
  assert.equal(runs(session.document.slides[1])[1].text, '8');
  assert.equal(runs(initial)[1].text, '7');
  assert.equal(runs(initial)[0], runs(session.document.slides[1])[0]);
  session.undo(1);
  assert.equal(session.document.slides.length, 1);
  session.redo(0);
  assert.equal(runs(session.document.slides[1])[1].field, 'slidenum');
  const hidden = applyLayout(initial, title);
  assert.equal(hidden.objects.length, 0);
  assert.equal(applyLayout(hidden, withNumber).objects.length, 1);
});

function masterTreeFixture() {
  const a = 'ppt/slideMasters/slideMaster1.xml', b = 'ppt/slideMasters/slideMaster2.xml';
  const nodes = [designNode(a, a, 2), designNode(a, 'cover', 1), designNode(a, 'content', 1),
    designNode(b, b), designNode(b, 'other')];
  const source = { mainPart: 'ppt/presentation.xml', slides: nodes.map(n => n.source) };
  const change = (items, index, action, name) => changeMasterTree(items, index, action, source, slide, name);
  return { nodes, source, change };
}

test('new masters start clean with three sized layouts, separate names and reserved part paths', () => {
  const { nodes, change } = masterTreeFixture();
  nodes[0].objects = [textShape('private')];
  nodes[0].background = { kind: 'solid', color: '#115588' };
  nodes[0].bodyLevels = inheritedBody().body.levels;
  const reduced = change(nodes, 3, 'delete');
  const added = change(reduced.slides, 1, 'add');
  assert.equal(added.index, 3);
  const [root, title, body, blank] = added.slides.slice(3);
  assert.equal(root.design.owner, 'ppt/slideMasters/slideMaster3.xml');
  assert.equal(root.background, undefined);
  assert.deepEqual(root.objects, []);
  assert.equal(root.bodyLevels, nodes[0].bodyLevels);
  assert.equal(root.design.freshMaster, true);
  assert.deepEqual([title, body, blank].map(l => l.design.layoutType), ['title', 'obj', 'blank']);
  assert.deepEqual(title.objects.map(o => o.placeholder.role), ['title', 'subTitle']);
  assert.deepEqual(body.objects.map(o => o.placeholder.role), ['title', 'body']);
  assert.equal(body.objects[1].frame.width, 880);
  assert.equal(blank.objects.length, 0);
  assert.equal(change(added.slides, 3, 'rename', nodes[0].name), undefined);
  const next = change(added.slides, 3, 'add');
  assert.notEqual(next.slides[next.index].name, root.name);
});

test('duplicating a master includes draft layouts, local artwork and pending theme changes without page bindings', () => {
  const { nodes, change } = masterTreeFixture();
  const expanded = changeLayoutTree(nodes, 0, 'add').slides;
  expanded[0].objects = [textShape('Brand')];
  expanded[0].masterTheme = themeFixture().read();
  expanded[0].footerEdit = { sldNum: true };
  expanded[1].design.follow = true;
  const copy = change(expanded, 0, 'duplicate');
  const family = copy.slides.slice(copy.index, copy.index + 4);
  assert.equal(copy.index, 4);
  assert.equal(family[0].objects, expanded[0].objects);
  assert.equal(family[0].masterTheme, expanded[0].masterTheme);
  assert.equal(family[0].footerEdit.sldNum, true);
  assert.equal(family[1].source, expanded[1].source);
  assert.equal(family[3].source, undefined);
  assert.ok(family.every(n => n.duplicate && n.design.owner === family[0].design.owner && !n.design.uses && !n.design.follow));
  assert.notEqual(family[0].design.owner, expanded[0].design.owner);
  const renamed = change(copy.slides, copy.index, 'rename', '  Regional  ');
  assert.equal(renamed.slides[copy.index].name, 'Regional');
  assert.deepEqual(change(renamed.slides, copy.index, 'delete').slides, expanded);
});

test('protect used and last master families and undo a whole family in one step', () => {
  const { nodes, source, change } = masterTreeFixture();
  assert.equal(change(nodes, 0, 'delete'), undefined);
  assert.equal(masterActions(nodes, 1).duplicate, false);
  assert.equal(masterActions(nodes.slice(3), 0).delete, false);
  const reduced = change(nodes, 3, 'delete');
  assert.equal(reduced.index, 0);
  const session = new EditSession(slide, source);
  session.apply(3, reduced.slides);
  assert.equal(session.document.slides.length, 3);
  assert.equal(session.undo(0), 3);
  assert.equal(session.document.slides.length, 5);
  session.redo(3);
  assert.equal(session.document.slides.length, 3);
});

test('switching masters prefers equivalent layouts and falls back to a blank slide without dropping text', () => {
  const make = (part, type, name) => ({ ...layout(part, []), type, name, masterPart: 'B' });
  const target = [make('cover', 'title', 'Cover'), make('blank', 'blank', 'Blank'),
    make('chart', 'cust', 'Chart'), make('team', 'cust', 'Team')];
  const current = { type: 'cust', name: 'Team', masterPart: 'A' };
  assert.equal(correspondingLayout(target, 'B', current).part, 'team');
  assert.equal(correspondingLayout(target, 'B', { type: 'title' }).part, 'cover');
  assert.equal(correspondingLayout(target, 'missing', current), undefined);
  const fallback = correspondingLayout(target, 'B', { type: 'obj' });
  assert.equal(fallback.part, 'blank');
  const original = { ...textShape('Keep this text'), placeholder: { role: 'body', index: 1 }, editableText: true };
  const next = applyLayout({ objects: [original], layoutPart: 'old' }, fallback);
  assert.equal(objectText(next.objects[0]), 'Keep this text');
  assert.equal(next.objects[0].placeholder, undefined);
});

test('PowerPoint 97–2003 saves preserve the file type, the original on no-op, and editable content on repeated saves', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation, pptMime } = await server.ssrLoadModule('/src/save.ts');
  const { presentationFormat } = await server.ssrLoadModule('/src/slide-input.ts');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { groupObjects, ungroupObjects } = await server.ssrLoadModule('/src/arrange.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { source, presentation } = await readPptDocument(data);
  const session = new EditSession(presentation, source);
  const original = await writePresentation(session.document, source);
  assert.equal(original.type, pptMime);
  assert.deepEqual(await original.arrayBuffer(), data);

  const [first, second, third] = session.document.slides;
  const index = first.objects.findIndex(obj => obj.text && objectText(obj).includes('Spaces'));
  const obj = first.objects[index];
  const title = '中文与 PPT 🎨\nSecond paragraph';
  const edited = editObjectText(obj, { start: 0, end: objectText(obj).length, text: title });
  const formatted = editObjectText(edited, { start: 0, end: 2, run: { bold: true, size: 32, font: 'Test Font', color: '#DD2255' } });
  const moved = { ...formatted, frame: { ...obj.frame, x: 14, y: 22, rotation: Math.PI / 4, flipX: true } };
  const box = editObjectText(createTextBox(presentation, first), { start: 0, end: 0, text: '新文本框' });
  const changed = { ...first, notes: '一\n二', hidden: true,
    background: { kind: 'solid', color: '#123456' }, objects: first.objects.map(o => o === obj ? moved : o) };
  const grouped = groupObjects(changed, new Set([0, 1]));
  const copy = { ...changed, duplicate: true, notes: '副本', objects: grouped.objects };
  session.apply(0, [changed, { ...second, notes: 'Added notes' }, copy, { name: 'Blank', objects: [box], omitted: 0 }, third]);
  const saved = await writePresentation(session.document, source);
  const bytes = await saved.arrayBuffer();
  assert.equal(saved.type, 'application/vnd.ms-powerpoint');
  assert.equal(presentationFormat(bytes), 'ppt');
  assert.deepEqual(new CompoundFile(bytes).read('Pictures'), new CompoundFile(data).read('Pictures'));
  const reopened = await readPptDocument(bytes);
  assert.equal(new Set(reopened.source.slides.map(s => s.part)).size, 5);
  const slides = reopened.presentation.slides;
  assert.deepEqual(slides.map(s => s.notes), ['一\n二', 'Added notes', '副本', undefined, third.notes]);
  assert.equal(slides[0].hidden, true);
  assert.equal(slides[0].background.color, 'rgba(18,52,86,1)');
  const shape = slides[0].objects[index];
  assert.equal(objectText(shape), title);
  assert.equal(shape.editableText, true);
  assert.equal(shape.frame.x, 14);
  assert.equal(shape.frame.y, 22);
  assert.equal(shape.frame.flipX, true);
  assert.equal(shape.frame.rotation, Math.PI / 4);
  const style = shape.text.paragraphs[0].runs[0].style;
  assert.deepEqual([style.size, style.font, style.bold, style.color], [32, 'Test Font', true, 'rgb(221,34,85)']);
  assert.equal(slides[2].objects[0].kind, 'group');
  assert.equal(slides[2].objects[0].children.length, 2);
  assert.ok(ungroupObjects(slides[2], new Set([0])));
  assert.equal(objectText(slides[3].objects[0]), '新文本框');

  const next = new EditSession(reopened.presentation, reopened.source);
  next.editNotes(0, '');
  const final = await writePresentation(next.document, next.source);
  const again = await readPptDocument(await final.arrayBuffer());
  assert.equal(again.presentation.slides[0].notes, undefined);
  assert.equal(objectText(again.presentation.slides[0].objects[index]), title);
  assert.equal(again.presentation.slides[2].notes, '副本');
});

test('PPT file picker suggests only the binary extension and rejects .pptx before serialization', async () => {
  const { PptxDestination, pptMime } = await server.ssrLoadModule('/src/save.ts');
  const destination = new PptxDestination();
  await assert.rejects(destination.write('example.PPT', () => assert.fail(), async options => {
    assert.deepEqual(options.types[0].accept, { [pptMime]: ['.ppt'] });
    return { name: 'example.pptx' };
  }), /\.ppt /);
  assert.equal(destination.name, undefined);
});

test('CFB rewrites mini streams, regular streams, and a multi-sector DIFAT without touching sibling data', async () => {
  const { readFile } = await import('node:fs/promises');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const original = new CompoundFile(data);
  let file = original;
  for (const size of [1, 4095, 4096, 16 * 1024 * 1024, 0]) {
    const payload = new Uint8Array(size).fill(42);
    file = new CompoundFile(file.replaceStreams(new Map([['Pictures', payload]])));
    assert.deepEqual(file.read('Pictures'), payload);
    assert.deepEqual(file.read('Current User'), original.read('Current User'));
    assert.deepEqual(file.read('PowerPoint Document'), original.read('PowerPoint Document'));
  }
});

test('binary PPT tables retain editable cells, spans, sizes, formatting and borders across saves', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { originalTables } = await server.ssrLoadModule('/src/legacy/ppt-table.ts');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  const source = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  let doc = await readPptDocument(source);
  const save = async table => {
    const session = new EditSession(doc.presentation, doc.source);
    session.apply(0, [{ ...session.document.slides[0], objects: [table] }]);
    const blob = await writePresentation(session.document, session.source);
    assert.equal(blob.type, 'application/vnd.ms-powerpoint');
    doc = await readPptDocument(await blob.arrayBuffer());
    const [saved] = doc.presentation.slides[0].objects;
    assert.equal(saved.kind, 'table');
    assert.ok(saved.cells.every(c => c.editableText));
    return saved;
  };
  const put = (table, i, text) => {
    const shape = cellShape(table, i);
    return updateCell(table, i, editObjectText(shape, { start: 0, end: objectText(shape).length, text }));
  };
  function originalCell(table, index) {
    const { positions } = originalTables.get(table.grid);
    const shape = [...positions.keys()].find(s => positions.get(s) === index);
    const stream = new CompoundFile(doc.source.data).read('PowerPoint Document');
    return recordAt(stream, Number(shape.origin.path) - 8).bytes;
  }
  const line = { width: 2, color: '#338855', cap: 'butt', dash: [] };
  let table = createTable(doc.presentation, 3, 3, '#2468AB');
  table = put(put(table, 0, '项目'), 1, '阶段');
  table = changeTable(table, cellRange(table, 0, 1), 'merge');
  table = changeTable(table, cellRange(table, 4, 7), 'merge');
  table = fillCells(table, boundsOf(table.cells[2]), '#E12F34');
  table = sizeBands(table, boundsOf(table.cells[2]), 'rows', 84);
  table = borderCells(table, cellRange(table, 0, 6), 'outside', line);
  table = await save(table);
  assert.deepEqual([table.cells.length, table.grid.rows.length, table.grid.columns.length], [7, 3, 3]);
  assert.equal(objectText(table.cells[0]), '项目\n阶段');
  assert.equal(table.cells[0].colSpan, 2);
  assert.equal(table.cells[4].rowSpan, 2);
  assert.equal(table.cells[2].fill.color, 'rgba(225,47,52,1)');
  assert.equal(table.cells[1].text.paragraphs[0].style.bold, true);
  assert.ok(Math.abs(table.grid.rows[1].size - 84) < .2);
  assert.equal(table.edges.length, 22);
  assert.equal(table.grid.horizontal[0][0].stroke.color, 'rgba(51,136,85,1)');
  assert.equal(table.grid.horizontal[0][0].stroke.width, 2);
  const untouched = originalCell(table, 0);
  const { records, field } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const nativeCell = (table, index) => {
    const fields = records({ bytes: originalCell(table, index) });
    return { id: field(fields.find(f => f.type === RecordType.Shape), 0),
      text: fields.find(f => f.type === RecordType.ClientTextbox)?.bytes };
  };
  const originalId = nativeCell(table, 1).id;
  const changed = put(table, 1, '再次编辑');
  const formatted = editObjectText(cellShape(changed, 1), { start: 0, end: 4,
    body: { direction: 'eaVert', columns: 2, columnGap: 4 } });
  table = await save(updateCell(changed, 1, formatted));
  assert.equal(objectText(table.cells[1]), '再次编辑');
  assert.deepEqual(originalCell(table, 0), untouched);
  const editedCell = nativeCell(table, 1);
  assert.equal(editedCell.id, originalId);

  table = changeTable(table, boundsOf(table.cells[0]), 'split');
  table = changeTable(table, boundsOf(table.cells[0]), 'column-after');
  table = changeTable(table, boundsOf(table.cells[0]), 'row-after');
  table = await save(table);
  assert.deepEqual([table.cells.length, table.grid.rows.length, table.grid.columns.length], [15, 4, 4]);
  const shifted = table.cells.findIndex(c => objectText(c) === '再次编辑');
  assert.equal(shifted, 3);
  assert.deepEqual(nativeCell(table, shifted), editedCell);
  assert.equal(table.cells[shifted].text.direction, 'eaVert');
  assert.equal(table.cells[shifted].text.columns, 2);
  const ids = table.cells.map((_, index) => nativeCell(table, index).id);
  assert.equal(new Set(ids).size, table.cells.length);
  const corner = ownersOf(table).at(-1).at(-1);
  const all = cellRange(table, 0, table.cells.indexOf(corner));
  table = borderCells(table, all, 'none', line);
  table = await save(changeTable(table, all, 'merge'));
  assert.deepEqual([table.cells.length, table.cells[0].rowSpan, table.cells[0].colSpan, table.edges.length], [1, 4, 4, 0]);
  const split = changeTable(table, boundsOf(table.cells[0]), 'split');
  assert.equal(split.cells.length, 16);
});

test('PPT table detection requires a native marker and complete non-overlapping cells', async () => {
  const { readTableGroup } = await server.ssrLoadModule('/src/legacy/ppt-table.ts');
  const cell = x => ({ kind: 'shape', geometry: 'rect', editableText: true,
    frame: { x, y: 20, width: 30, height: 20, rotation: 0 } });
  const group = { kind: 'group', frame: { width: 180, height: 80 },
    childFrame: { x: 10, y: 20, width: 60, height: 20 }, children: [cell(40), cell(10)] };
  const marker = { instance: 1, bytes: Uint8Array.of(0x9f, 3, 1, 0, 0, 0) };
  const table = readTableGroup(group, marker);
  assert.deepEqual(table.cells.map(c => [c.x, c.width, c.height]), [[0, 90, 80], [90, 90, 80]]);
  assert.equal(readTableGroup(group, { ...marker, bytes: new Uint8Array(6) }), undefined);
  assert.equal(readTableGroup(group, { ...marker, instance: 2 }), undefined);
  assert.equal(readTableGroup({ ...group, children: [cell(10), cell(10), cell(40)] }, marker), undefined);
  assert.equal(readTableGroup({ ...group, children: [cell(10)] }, marker), undefined);
});

test('binary PPT embeds OpenDocument chart data with escaped text, true blanks and independent series', async () => {
  const { chartStorage } = await server.ssrLoadModule('/src/legacy/ppt-chart-write.ts');
  const { readStorage } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const chart = changeChartType(pasteChartData(createChart(slide), 0, 0,
    '\t=2+2\t目标\r\n北京 & 上海\t-1.25\t0\r\n华南\t\t3.5'), 'line');
  const data = await chartStorage({ ...chart, title: 'A < B', grouping: 'stacked', dataLabels: 'value' });
  const record = recordAt(data, 0);
  assert.equal(record.type, RecordType.OleStorage);
  const cfb = await readStorage(record);
  assert.ok(cfb.has('\x01CompObj'));
  const zip = await JSZip.loadAsync(cfb.read('package_stream'), { checkCRC32: true });
  assert.equal(await zip.file('mimetype').async('string'), 'application/vnd.oasis.opendocument.chart');
  const xml = await zip.file('content.xml').async('string');
  for (const fragment of ['A &lt; B', '北京 &amp; 上海', '<text:p>=2+2</text:p>', 'chart:class="chart:line"',
    'chart:stacked="true"', 'chart:data-label-number="value"', 'local-table.$C$2:.$C$5', 'office:value="-1.25"',
    'office:value="NaN"', 'office:value="0"', 'office:value="3.5"']) assert.ok(xml.includes(fragment), fragment);
  assert.ok(!xml.includes('table:formula'));
  const invalid = { ...record, instance: 1, bytes: Uint8Array.of(255, 255, 255, 255) };
  assert.equal(await readStorage(invalid), undefined);
});

test('PPT charts link to distinct embedded records, and readers without ODF support preserve the previews', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { liveDocument, records, recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { embeddedObject, externalId } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { drawingRecords } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
  const ctx = new Proxy({ measureText: text => ({ width: text.length * 8 }) },
    { get: (target, key) => target[key] ?? (() => {}) });
  globalThis.document = { createElement: () => ({ getContext: () => ctx, toDataURL: () => 'data:image/png;base64,iVBORw0KGgo=' }) };
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; delete globalThis.document; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { presentation, source } = await readPptDocument(data);
  const session = new EditSession(presentation, source);
  const chart = createChart(presentation);
  const first = { ...session.document.slides[0], objects: [chart] };
  session.apply(0, [first, { ...first, duplicate: true, objects: [changeChartType(chart, 'doughnut')] }]);
  const file = await writePresentation(session.document, session.source);
  const bytes = await file.arrayBuffer();
  const inspect = buffer => {
    const cfb = new CompoundFile(buffer);
    return liveDocument(cfb.read('PowerPoint Document'), cfb.read('Current User'));
  };
  const snapshot = inspect(bytes);
  const external = records(snapshot.document).find(r => r.type === RecordType.ExternalList);
  const links = records(external).map(embeddedObject).filter(Boolean);
  assert.equal(new Set(links.map(link => link.id)).size, 2);
  assert.equal(new Set(links.map(link => link.persist)).size, 2);
  const fallback = await readPptDocument(bytes);
  fallback.source.slides.forEach(({ original, part }, index) => {
    assert.equal(original.objects[0].kind, 'picture');
    assert.equal(original.objects[0].origin.readOnly, true);
    const page = snapshot.lookup(Number(part));
    const group = drawingRecords(records(page)).find(r => r.type === RecordType.ShapeGroup);
    const id = externalId(records(records(group)[1]));
    assert.equal(id, links[index].id);
    assert.equal(snapshot.lookup(links[index].persist).type, RecordType.OleStorage);
  });
  const editing = new EditSession(fallback.presentation, fallback.source);
  editing.editNotes(0, 'Only change the notes');
  const after = inspect(await (await writePresentation(editing.document, editing.source)).arrayBuffer());
  for (const { persist } of links) assert.deepEqual(after.lookup(persist).bytes, snapshot.lookup(persist).bytes);
  assert.equal(recordAt(new CompoundFile(bytes).read('Current User'), 0).type, RecordType.CurrentUser);
});

test('updating a chart preview reuses its image index and preserves the neighbouring image', async () => {
  const { ArtStore } = await server.ssrLoadModule('/src/legacy/ppt-art.ts');
  const { recordAt, records, field } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { concat } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const image = (...values) => ({ extension: 'png', data: Uint8Array.of(...values).buffer });
  const original = new ArtStore(undefined, new Uint8Array());
  assert.equal(original.picture(image(1, 2, 3)), 1);
  assert.equal(original.picture(image(7, 8, 9)), 2);
  const initial = concat(original.pictures);
  const art = new ArtStore(recordAt(original.encode(), 0), initial);
  assert.equal(art.picture(image(4, 5), undefined, 1), 1);
  const group = records(recordAt(art.encode(), 0))[0];
  const store = records(group).find(r => r.type === RecordType.BlipStore);
  const entries = records(store);
  const output = concat(art.pictures);
  assert.equal(entries.length, 2);
  assert.equal(output.length, initial.length - 1);
  assert.deepEqual(recordAt(output, field(entries[0], 28)).bytes.slice(17), Uint8Array.of(4, 5));
  assert.deepEqual(recordAt(output, field(entries[1], 28)).bytes.slice(17), Uint8Array.of(7, 8, 9));
});

// A small MS-OGRAPH Workbook with two visible categories and a hidden column.
// The same data can be stored across rows or columns.
function graphWorkbook({ byRow = true, kind = 4119, flags = 0, hole = 0, version = 0x680, linked = false } = {}) {
  const word = (...values) => Buffer.from(values.flatMap(v => [v & 255, v >> 8]));
  const block = (type, ...parts) => {
    const data = Buffer.concat(parts);
    return Buffer.concat([word(type, data.length), data]);
  };
  const bof = type => block(2057, word(version, type, 0, 1997, 9, 0, 6, 0));
  const str = value => Buffer.concat([Buffer.of(value.length, 0), Buffer.from(value, 'latin1')]);
  const cell = (s, c, value) => {
    const header = Buffer.concat([byRow ? word(s, c) : word(c, s), Buffer.of(0), word(2)]);
    if (value === null) return block(1, header);
    if (typeof value === 'string') return block(516, header, str(value));
    const num = Buffer.alloc(8);
    num.writeDoubleLE(value);
    return block(3, header, num);
  };
  const ref = (id, index) => block(4177, Buffer.of(id, 1), word(2, 0, index));
  const series = (i, name) => Buffer.concat([block(4099, word(3, 1, 2, 2, 1, 0)), block(4147),
    ref(0, i), block(4109, word(0), str(name)), ref(1, i), ref(2, 0), ref(3, 0), block(4148)]);
  const count = kind === 4121 ? 1 : 2;
  return new Uint8Array(Buffer.concat([bof(5), block(10), bof(0x8000), block(4178, word(0, 0)), block(4147),
    block(byRow ? 4179 : 4180, word(1, count + 1)),
    block(byRow ? 4180 : 4179, word(1, 2, 3, 4)), block(4181, Buffer.of(+byRow, 0, 0, 0, 0, 1)),
    cell(0, 1, 'Q1'), cell(0, 2, 'Hidden'), cell(0, 3, 'Q3'),
    cell(1, 0, 'East'), cell(1, 1, 12), cell(1, 2, 987), cell(1, 3, null),
    cell(2, 0, 'West'), cell(2, 1, 0), cell(2, 3, -1.5),
    ...(linked ? [block(4190, word(1, 1, 2, 2))] : []), block(4148), block(4098, Buffer.alloc(16)), block(4147),
    series(1, 'East'), ...(count === 2 ? [series(2, 'West')] : []),
    block(kind, kind === 4119 ? word(0, 150, flags) : kind === 4121 ? word(60, hole, 0) : word(flags)),
    block(4117, Buffer.alloc(20)), block(4148), block(10)]));
}

test('Graph maps both data orientations, gaps, excluded columns and chart groups', async () => {
  const { readGraph } = await server.ssrLoadModule('/src/legacy/chart-graph.ts');
  const read = options => readGraph(graphWorkbook(options), createChart(slide).frame);
  for (const byRow of [true, false]) {
    const chart = read({ byRow, flags: 3 });
    assert.equal(chart.horizontal, true);
    assert.equal(chart.grouping, 'stacked');
    assert.deepEqual(chart.categories, ['Q1', 'Q3']);
    assert.deepEqual(chart.series.map(s => [s.name, ...s.values]), [['East', 12, null], ['West', 0, -1.5]]);
  }
  assert.equal(read({ kind: 4120, flags: 3 }).grouping, 'percentStacked');
  assert.equal(read({ kind: 4121 }).type, 'pie');
  assert.equal(read({ kind: 4121, hole: 40 }).holeSize, .4);
});

test('Graph rejects Excel BOFs, linked selections, unknown charts, invalid ranges and truncated streams', async () => {
  const { readGraph } = await server.ssrLoadModule('/src/legacy/chart-graph.ts');
  const frame = createChart(slide).frame;
  for (const options of [{ version: 0x600 }, { linked: true }, { kind: 4123 }])
    assert.equal(readGraph(graphWorkbook(options), frame), undefined);
  const bytes = graphWorkbook();
  for (let i = 0; i < bytes.length; i++) assert.equal(readGraph(bytes.subarray(0, i), frame), undefined);
  const pos = Buffer.from(bytes).indexOf(Buffer.of(0x54, 0x10, 8, 0));
  assert.ok(pos > 0);
  bytes[pos + 7] = 0xff;
  assert.equal(readGraph(bytes, frame), undefined);
});

test('Graph writes Unicode headers and series caches, blanks and numbers without altering excluded records', async () => {
  const { readGraph, updateGraph } = await server.ssrLoadModule('/src/legacy/chart-graph.ts');
  const frame = createChart(slide).frame;
  const bytes = graphWorkbook({ byRow: false });
  const graph = { ...readGraph(bytes, frame), graphSource: {} };
  assert.equal(updateGraph(bytes, graph), bytes);
  assert.throws(() => pasteChartData(graph, 3, 1, '2'), /Graph/);
  assert.throws(() => pasteChartData(graph, 0, 1, 'a'.repeat(256)), /255/);
  const changed = pasteChartData(graph, 0, 0, '\t华东📊\tWest\n一月\t\t-9.5\n三月\t4.2\t0');
  const result = updateGraph(bytes, changed);
  const restored = readGraph(result, frame);
  assert.deepEqual(restored.series, changed.series);
  assert.deepEqual(restored.categories, ['一月', '三月']);
  const saved = Buffer.from(result);
  assert.ok(saved.includes(Buffer.from('Hidden')));
  assert.equal(saved.indexOf('East'), -1);
  const hidden = Buffer.alloc(8);
  hidden.writeDoubleLE(987);
  assert.ok(saved.includes(hidden));
  assert.equal(updateGraph(bytes, { ...changed, series: [] }), undefined);
});

test('Graph embeds remain independent after a slide copy, edits and repeated binary PPT saves', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readGraph } = await server.ssrLoadModule('/src/legacy/chart-graph.ts');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { createStorage } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { readStorage } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { container, atom, longs } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const ctx = new Proxy({ measureText: text => ({ width: text.length * 8 }) },
    { get: (target, key) => target[key] ?? (() => {}) });
  globalThis.document = { createElement: () => ({ getContext: () => ctx, toDataURL: () => 'data:image/png;base64,iVBORw0KGgo=' }) };
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; delete globalThis.document; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { presentation, source } = await readPptDocument(data);
  const session = new EditSession(presentation, source);
  const workbook = graphWorkbook();
  const classId = Buffer.from('0309020000000000c000000000000046', 'hex');
  const storage = atom(RecordType.OleStorage, createStorage(classId, new Map([
    ['Workbook', workbook], ['sentinel', Uint8Array.of(4, 5, 6)],
  ])));
  const embed = container(RecordType.OleEmbed, [
    atom(RecordType.OleEmbedAtom, longs(0, 1)),
    atom(RecordType.OleObject, longs(1, 0, 7, 0, 9, 0), 1),
    atom(4026, Buffer.from('MSGraph.Chart.8', 'utf16le'), 0, 1),
  ]);
  const chart = { ...readGraph(workbook, createChart(presentation).frame), graphSource: { storage, embed } };
  session.apply(0, [{ ...session.document.slides[0], objects: [chart] }]);
  const reopen = async edit => {
    const file = await writePresentation(edit.document, edit.source);
    const loaded = await readPptDocument(await file.arrayBuffer());
    return new EditSession(loaded.presentation, loaded.source);
  };
  const next = await reopen(session);
  const first = next.document.slides[0];
  const original = first.objects[0];
  assert.deepEqual(original.graphSource.storage, storage);
  const changed = { ...pasteChartData(original, 0, 1, '目标\n42.5\n-7'), edited: true };
  next.apply(0, [first, { ...first, duplicate: true, objects: [changed] }]);
  const saved = await reopen(next);
  const [a, b] = saved.document.slides.map(page => page.objects[0]);
  assert.deepEqual(a.graphSource.storage, storage);
  assert.deepEqual(b.series, changed.series);
  assert.ok(Buffer.from(b.graphSource.embed).includes(Buffer.from('MSGraph.Chart.8', 'utf16le')));
  const cfb = await readStorage(recordAt(b.graphSource.storage, 0));
  assert.deepEqual([...cfb.read('sentinel')], [4, 5, 6]);
  assert.equal(cfb.has('package_stream'), false);
  const updated = { ...pasteChartData(b, 2, 1, '105'), edited: true };
  saved.apply(1, [saved.document.slides[0], { ...saved.document.slides[1], objects: [updated] }]);
  const again = await reopen(saved);
  assert.deepEqual(again.document.slides.map(s => s.objects[0].series[0].values), [[12, null], [42.5, 105]]);
});

test('embedded Excel chart ranges handle escaped sheet names, columns beyond Z and both orientations', async () => {
  const { excelRange } = await server.ssrLoadModule('/src/legacy/chart-excel.ts');
  assert.deepEqual(excelRange("'O''Brien 区域'!$Z$5:$AB$5", 3),
    { sheet: "O'Brien 区域", addresses: ['Z5', 'AA5', 'AB5'] });
  assert.deepEqual(excelRange('Sheet1!b2:b4', 3), { sheet: 'Sheet1', addresses: ['B2', 'B3', 'B4'] });
  assert.deepEqual(excelRange('=Data!$XFD$1048576', 1), { sheet: 'Data', addresses: ['XFD1048576'] });
  for (const ref of ['[Other.xlsx]Sheet1!A1', "'[Other.xlsx]Data'!A1", 'Table[Revenue]', 'A:B!A1',
    'Data!XFE1', 'Data!A1048577', 'Data!A0', 'Data!B2:A1', 'Data!A1:B2', 'Data!A1,Data!A2',
    'Data!A1:A2', 'SUM(Data!A1)', 'Data!R1C1', 'Data!A1+3']) assert.equal(excelRange(ref, 1), undefined, ref);
  assert.equal(excelRange('Data!A1:A501', 501), undefined);
});

test('Excel chart paste refuses formula changes and out-of-range writes atomically', () => {
  const base = createChart(slide);
  const locked = chartRows(base).map(row => row.map(() => false));
  locked[2][1] = true;
  const chart = { ...base, excelSource: { locked } };
  const before = chartRows(chart);
  assert.throws(() => pasteChartData(chart, 1, 1, '70\n80'), /只读/);
  assert.throws(() => pasteChartData(chart, 1, 2, '13'), /Excel/);
  assert.throws(() => pasteChartData(chart, 4, 1, '13\n14'), /Excel/);
  assert.throws(() => pasteChartData(chart, 1, 0, 'x\u0001y'), /Excel/);
  assert.deepEqual(chartRows(chart), before);
  const edited = pasteChartData(chart, 0, 0, '\t=A1\n第一季\t-17.5\n第二季\t65\n第三季\t');
  assert.equal(edited.series[0].name, '=A1');
  assert.deepEqual(edited.series[0].values, [-17.5, 65, null, 86]);
  assert.equal(edited.excelSource, chart.excelSource);
  assert.throws(() => pasteChartData(edited, 2, 1, ''), /只读/);
});

test('only chart ProgIDs identify a chart without an active Excel chart sheet', async () => {
  const { isExcelChart } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { atom, container } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const check = (name, instance = 1) => isExcelChart(recordAt(container(RecordType.OleEmbed,
    [atom(4026, Buffer.from(name, 'utf16le'), 0, instance)]), 0));
  assert.ok(check('Excel.Chart.12\0'));
  assert.ok(check('Excel.Chart'));
  assert.equal(check('Excel.Sheet.12'), false);
  assert.equal(check('Excel.Chart.12', 0), false);
  assert.equal(check('Excel.Chart.12.Linked'), false);
});

test('ambiguous, linked, signed and macro-enabled embedded workbooks fall back before XML parsing', async () => {
  const { readExcelChart } = await server.ssrLoadModule('/src/legacy/chart-excel.ts');
  const { member } = await server.ssrLoadModule('/src/legacy/zip-member.ts');
  for (const path of ['xl/charts/chart2.xml', 'xl/externalLinks/externalLink1.xml', '_xmlsignatures/sig1.xml',
    'xl/vbaProject.bin', 'xl/charts/chartEx1.xml']) {
    const zip = new JSZip();
    zip.file('xl/workbook.xml', '<workbook/>');
    zip.file('xl/charts/chart1.xml', '<chartSpace/>');
    zip.file(path, 'other');
    assert.equal(await readExcelChart(await zip.generateAsync({ type: 'uint8array' }), createChart(slide).frame, true), undefined);
  }
  const bounded = new JSZip().file('part.xml', '甲'.repeat(10000));
  assert.equal((await member(bounded, 'part.xml', 30000)).length, 10000);
  await assert.rejects(member(bounded, 'part.xml', 29999), RangeError);
});

test('PPT saves a 20-item list, rich runs, three gradient stops and a second edit without flattening text', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { presentation, source } = await readPptDocument(data);
  const edit = new EditSession(presentation, source);
  const first = edit.document.slides[0];
  const text = Array.from({ length: 20 }, (_, i) => '区域📈 ' + i).join('\n');
  const box = editObjectText(createTextBox(presentation, first), { start: 0, end: 0, text });
  const numbered = editObjectText(box, { start: 0, end: text.length, paragraph: { list: { kind: 'number', type: 'arabicPeriod' } } });
  const rich = editObjectText(numbered, { start: 0, end: 2, run: { strike: true, highlight: '#FFAA00', spacing: -1.25 } });
  const fill = { kind: 'linear', scaled: true, angle: Math.PI / 3, stops: [
    { offset: 0, color: '#FF0000' }, { offset: .31, color: '#00FF00' }, { offset: 1, color: '#0000FF' }] };
  edit.apply(0, [{ ...first, objects: [{ ...rich, fill }] }]);
  const reopen = async session => {
    const file = await writePresentation(session.document, session.source);
    const next = await readPptDocument(await file.arrayBuffer());
    return new EditSession(next.presentation, next.source);
  };
  const saved = await reopen(edit);
  const page = saved.document.slides[0], shape = page.objects[0];
  assert.equal(objectText(shape), text);
  assert.deepEqual(shape.text.paragraphs.map(p => p.bullet.text), Array.from({ length: 20 }, (_, i) => (i + 1) + '.'));
  const [a, b] = shape.text.paragraphs[0].runs;
  assert.deepEqual([a.style.strike, a.style.highlight, a.style.spacing], [true, '#FFAA00', -1.25]);
  assert.equal(b.style.strike, false);
  assert.equal(b.style.highlight, undefined);
  assert.equal(shape.fill.stops.length, 3);
  assert.ok(Math.abs(shape.fill.stops[1].offset - .31) < 1 / 65536);
  assert.equal(shape.fill.stops[1].color, 'rgba(0,255,0,1)');
  assert.ok(Math.abs(shape.fill.angle - fill.angle) < .00001);
  const plain = editObjectText(shape, { start: 0, end: text.length, paragraph: { list: null },
    run: { strike: false, spacing: 0, highlight: null } });
  saved.apply(0, [page, { ...page, duplicate: true, objects: [{ ...plain, fill: { ...fill, stops: [fill.stops[0], fill.stops[2]] } }] }]);
  const [original, copy] = (await reopen(saved)).document.slides.map(s => s.objects[0]);
  assert.equal(original.text.paragraphs[19].bullet.text, '20.');
  assert.equal(original.fill.stops.length, 3);
  assert.equal(copy.text.paragraphs[0].bullet, undefined);
  assert.equal(copy.text.paragraphs[0].runs[0].style.highlight, undefined);
  assert.equal(copy.text.paragraphs[0].runs[0].style.strike, false);
  assert.equal(copy.fill.stops.length, 2);
});

test('PPT keeps mixed list levels, restarts and outline references across slide copies', async () => {
  const { TextWriter, atom, longs } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { recordAt, records } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { legacyText, paragraphsOf } = await server.ssrLoadModule('/src/legacy/ppt-text.ts');
  const { numberStyles, OutlineStyles, writeTextTags, shapeTextTags } = await server.ssrLoadModule('/src/legacy/ppt-text-tags.ts');
  const { numberParagraphs } = await server.ssrLoadModule('/src/lists.ts');
  const base = editObjectText(createTextBox(slide, slide), { start: 0, end: 0, text: 'Test' }).text;
  const list = { kind: 'number', type: 'arabicParenR' };
  const body = { ...base, paragraphs: numberParagraphs([list, { kind: 'number', type: 'alphaLcPeriod' },
    list, { ...list, restart: true, start: 12 }, list, { kind: 'bullet', char: '•' }, list]
    .map((item, index) => ({ ...base.paragraphs[0], list: item, level: index === 1 ? 1 : 0 }))) };
  const text = new TextWriter(new Map()).encode(body, 1);
  const styles = new OutlineStyles([]);
  styles.append(256, 256, [text], new Map([[0, numberStyles(body)]]));
  const copied = new OutlineStyles([recordAt(styles.finish(), 0)]);
  copied.append(256, 256, [text], new Map());
  copied.append(257, 256, [text], new Map());
  const read = new OutlineStyles([recordAt(copied.finish(), 0)]);
  assert.deepEqual(read.get(256, 0), read.get(257, 0));
  const extra = shapeTextTags(recordAt(writeTextTags(undefined, body, text, undefined), 0)).extra;
  const raw = legacyText(records(recordAt(atom(RecordType.ClientTextbox, text, 15), 0)));
  const ctx = { fonts: new Map(), styles: new Map(), colors: [], onUnsupported: () => assert.fail() };
  const restored = paragraphsOf({ ...raw, extra, style9: read.get(257, 0) }, ctx);
  assert.deepEqual(restored.map(p => p.bullet.text), ['1)', 'a.', '2)', '12)', '13)', '•', '1)']);
  assert.equal(restored[1].level, 1);
  const stale = paragraphsOf({ ...raw, value: raw.value.replace('Test', 'Edit'), extra, style9: read.get(257, 0) }, ctx);
  assert.equal(stale[3].list.restart, undefined);
  assert.doesNotThrow(() => paragraphsOf({ ...raw, extra, style9: longs(0x3000000) }, ctx));
});

test('PPT gradient changes preserve neighboring complex properties and array header length conventions', async () => {
  const { Properties } = await server.ssrLoadModule('/src/legacy/ppt-art.ts');
  const { atom, concat, longs, words } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { complexProperties } = await server.ssrLoadModule('/src/legacy/ppt-geometry.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const points = words(1, 1, 4, 12, 18), name = words(65, 66, 0);
  const original = atom(RecordType.ShapeProperties, concat([
    words(0x8145), longs(4), words(0x8380), longs(name.length), points, name]), 3, 2);
  const props = new Properties(recordAt(original, 0));
  props.fill({ kind: 'linear', angle: 0, stops: [
    { offset: 0, color: '#FF0000' }, { offset: .25, color: '#00FF00' }, { offset: 1, color: '#0000FF' }] });
  const gradient = recordAt(props.encode(), 0);
  const parts = complexProperties(gradient);
  assert.deepEqual(parts.get(0x145), points);
  assert.deepEqual(parts.get(0x380), name);
  assert.deepEqual(parts.get(0x197), concat([words(3, 3, 8), longs(255, 0, 0xff00, 16384, 0xff0000, 65536)]));
  const after = new Properties(gradient);
  after.fill({ kind: 'solid', color: '#771122' });
  const cleared = complexProperties(recordAt(after.encode(), 0));
  assert.deepEqual(cleared.get(0x145), points);
  assert.deepEqual(cleared.get(0x380), name);
  assert.equal(cleared.has(0x197), false);
});

test('PPT save verification detects damaged files, incorrect page order and text loss before disk writes', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { validatePpt } = await server.ssrLoadModule('/src/legacy/ppt-validate.ts');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { shapeData } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { PptxDestination, writePresentation } = await server.ssrLoadModule('/src/save.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { source, presentation } = await readPptDocument(data);
  const checks = source.slides.map(s => ({ persist: Number(s.part), hidden: !!s.original.hidden }));
  validatePpt(data, checks);
  assert.throws(() => validatePpt(data.slice(0, 1024), checks), /校验/);
  assert.throws(() => validatePpt(data, [...checks].reverse()), /校验/);
  const stream = new CompoundFile(data).read('PowerPoint Document');
  const first = source.slides[0].original;
  const obj = first.objects.find(s => s.text && objectText(s).includes('Spaces'));
  const id = shapeData(recordAt(stream, Number(obj.origin.path) - 8)).id;
  const replacement = editObjectText(obj, { start: 0, end: 1, text: 'Changed' });
  checks[0].shapes = new Map([[id, { text: replacement.text }]]);
  assert.throws(() => validatePpt(data, checks), /第 1 张/);
  const session = new EditSession(presentation, source);
  const invalid = editObjectText(obj, { start: 0, end: 1, text: 'A\u0001B' });
  session.apply(0, [{ ...first, objects: [invalid] }]);
  const dest = new PptxDestination();
  let writes = 0;
  const handle = { name: 'test.ppt', getFile: async () => ({ size: 100, lastModified: 1 }),
    createWritable: async () => { writes++; } };
  await assert.rejects(dest.write('test.ppt', () => writePresentation(session.document, source), async () => handle), /校验/);
  assert.equal(writes, 0);
});

test('PPT round trip retargets links, animation targets and builds on copied and deleted slides', async t => {
  const R = RecordType;
  const { createStorage, CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { liveDocument, records, field, utf16 } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { atom, container, concat, longs, utf16le } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { copySlideObject } = await server.ssrLoadModule('/src/edit-session.ts');
  const click = key => container(R.Interactive, [atom(R.InteractiveAtom, longs(0, key, 4, 7))]);
  const link = (key, target, instance) => container(R.Hyperlink, [
    atom(R.HyperlinkAtom, longs(key)), atom(R.CString, utf16le(target), 0, instance)]);
  const persist = id => atom(R.SlidePersist, longs(id, 4, 0, 254 + id, 0));
  const doc = container(R.Document, [
    atom(R.DocumentAtom, longs(5760, 4320)),
    container(R.DrawingGroup, [container(R.DrawingGroupContainer, [atom(0xf006, longs(1027, 2, 3, 1, 1, 3))])]),
    container(R.ExternalList, [atom(R.ExternalSeed, longs(3)), link(1, '257,2,Title', 3),
      link(2, 'https://example.test/', 1)]),
    container(R.SlideList, [persist(2), atom(R.TextHeader, longs(4)), atom(R.TextChars, utf16le('See web and page')),
      click(2), atom(R.TextRange, longs(4, 7)), click(1), atom(R.TextRange, longs(12, 17)), persist(3)]),
  ]);
  const shape = (id, text) => container(R.ShapeContainer, [atom(R.Shape, longs(id, 0xa00), 2, 202),
    atom(R.ClientAnchor, longs(0, 0, 1500, 500)), container(R.ClientData, [click(1)]), container(R.ClientTextbox, text)]);
  const ids = [1025, 1026];
  const timing = concat([
    atom(R.AnimationHash, longs(0)),
    container(R.BuildList, ids.map(id => container(R.ParaBuild, [atom(R.Build, longs(0, 0, id, 0))]))),
    container(R.TimeNode, ids.map(id => container(R.TimeNode, [container(0xf13c, [
      atom(R.VisualShape, longs(0, 1, id, -1, -1))])]))),
  ]);
  const definition = atom(R.SlideAtom, longs(16, 0, 0, 0, 0, 7), 2);
  const page = container(R.Slide, [definition, container(R.Drawing, [container(R.DrawingContainer, [
    atom(0xf008, longs(3, 1026), 0, 1), container(R.ShapeGroup, [
      container(R.ShapeContainer, [atom(R.Shape, longs(1024, 5), 2)]),
      shape(1025, [atom(R.OutlineTextRef, longs(0))]),
      shape(1026, [atom(R.TextHeader, longs(4)), atom(R.TextChars, utf16le('More'))]),
    ])])]), container(R.ProgTags, [container(R.BinaryTag, [atom(R.CString, utf16le('___PPT10')), atom(R.TagData, timing)])])]);
  const body = concat([doc, page, container(R.Slide, [definition])]);
  const directory = atom(R.PersistDirectory, longs(0x300001, 0, doc.length, doc.length + page.length));
  const edit = atom(R.UserEdit, longs(256, 0, 0, body.length, 1, 4, 0));
  const data = createStorage(new Uint8Array(16), new Map([
    ['PowerPoint Document', concat([body, directory, edit])],
    ['Current User', atom(R.CurrentUser, longs(20, 0xe391c05f, body.length + directory.length))],
  ]));
  const { presentation, source } = await readPptDocument(data.buffer);
  const session = new EditSession(presentation, source);
  const [first, second] = session.document.slides;
  const [label, more] = first.objects;
  const changed = editObjectText(label, { start: 0, end: 0, text: '前言📈 ' });
  const save = async slides => {
    session.apply(0, slides);
    const file = new CompoundFile(await (await writePresentation(session.document, source)).arrayBuffer());
    return liveDocument(file.read('PowerPoint Document'), file.read('Current User'));
  };
  const child = (r, type) => records(r).find(item => item.type === type);
  const all = (r, type) => records(r).filter(item => item.type === type);
  const ranges = r => all(r, R.TextRange).map(a => [field(a, 0), field(a, 4)]);
  const shapes = r => records(child(child(child(r, R.Drawing), R.DrawingContainer), R.ShapeGroup)).slice(1);
  function verifyTiming(r, expected) {
    const data = child(child(child(r, R.ProgTags), R.BinaryTag), R.TagData);
    const builds = records(child(data, R.BuildList)).map(b => field(child(b, R.Build), 8));
    const targets = records(child(data, R.TimeNode)).map(n => field(child(records(n)[0], R.VisualShape), 8));
    assert.deepEqual(builds, expected);
    assert.deepEqual(targets, expected);
  }
  const saved = await save([first, { ...first, duplicate: true, objects: [more, changed] }, second]);
  const links = all(child(saved.document, R.ExternalList), R.Hyperlink);
  assert.equal(utf16.decode(child(links[0], R.CString).bytes), '257,3,Title');
  const list = child(saved.document, R.SlideList);
  assert.deepEqual(ranges(list), [[4, 7], [12, 17], [9, 12], [17, 22]]);
  const copy = saved.lookup(field(all(list, R.SlidePersist)[1], 0));
  const copied = shapes(copy).map(s => field(child(s, R.Shape), 0));
  assert.ok(copied.every(id => id > 1026));
  verifyTiming(saved.lookup(2), ids);
  verifyTiming(copy, copied.reverse());

  // A different *valid* ID must still be rejected when it belongs to the wrong target.
  const original = CompoundFile.prototype.replaceStreams;
  let damage;
  t.mock.method(CompoundFile.prototype, 'replaceStreams', function (changes) {
    if (damage) {
      const stream = changes.get('PowerPoint Document');
      const out = liveDocument(stream, changes.get('Current User'));
      if (damage === '动画') {
        const pid = field(all(child(out.document, R.SlideList), R.SlidePersist)[1], 0);
        const page = out.lookup(pid);
        const data = child(child(child(page, R.ProgTags), R.BinaryTag), R.TagData);
        const node = records(child(data, R.TimeNode))[0];
        const other = field(child(shapes(page)[0], R.Shape), 0);
        child(records(node)[0], R.VisualShape).bytes.set(longs(other), 8);
      } else {
        const link = child(child(out.document, R.ExternalList), R.Hyperlink);
        if (damage === '缺少超链接') child(link, R.HyperlinkAtom).bytes.set(longs(999));
        else child(link, R.CString).bytes.set(utf16le('256,1,Title'));
      }
    }
    return original.call(this, changes);
  });
  for (damage of ['动画', '超链接', '缺少超链接']) {
    const copy = { ...first, duplicate: true, objects: [more, changed] };
    await assert.rejects(save([{ ...first, objects: [label] }, copy, second]), new RegExp(damage.replace('缺少', '')));
  }
  damage = undefined;
  const pasted = await save([first, { ...second, objects: [copySlideObject(changed, first.source.part)] }]);
  const [clone] = shapes(pasted.lookup(3));
  assert.deepEqual(ranges(child(clone, R.ClientTextbox)), [[9, 12], [17, 22]]);
  assert.equal(field(child(child(child(clone, R.ClientData), R.Interactive), R.InteractiveAtom), 4), 1);
  const deleted = await save([{ ...first, objects: [changed] }]);
  verifyTiming(deleted.lookup(2), [1025]);
  assert.deepEqual(ranges(child(deleted.document, R.SlideList)), [[9, 12]]);
  assert.equal(child(child(shapes(deleted.lookup(2))[0], R.ClientData), R.Interactive), undefined);
});

test('PPT text actions follow successive UTF-16 edits and drop links on removed phrases', async () => {
  const R = RecordType;
  const { textActions, copyActions } = await server.ssrLoadModule('/src/legacy/ppt-links.ts');
  const { records, recordAt, field } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { atom, container, longs, concat, utf16le } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const action = (kind, instance) => container(R.Interactive, [atom(R.InteractiveAtom, longs(0, 4, kind, 8))], instance);
  const text = value => concat([atom(R.TextHeader, longs(4)), atom(R.TextChars, utf16le(value))]);
  const source = records(recordAt(container(R.ClientTextbox, [
    text('A正文B'), action(4, 1), atom(R.TextRange, longs(1, 3), 0, 1),
  ]), 0));
  const range = (value, changes) => {
    const result = textActions(source, text(value), changes);
    const [, , hover, span] = records(recordAt(container(R.ClientTextbox, [result]), 0));
    return span && [hover.instance, span.instance, field(span, 0), field(span, 4)];
  };
  assert.deepEqual(range('A正文B', [{ start: 0, end: 3, run: { bold: true } }]), [1, 1, 1, 3]);
  assert.deepEqual(range('📌A正中文B!', [
    { start: 0, end: 0, text: '📌' }, { start: 4, end: 4, text: '中' }, { start: 7, end: 7, text: '!' },
  ]), [1, 1, 3, 6]);
  assert.deepEqual(range('A内容页B'), [1, 1, 1, 4]);
  assert.equal(range('AB'), undefined);
  assert.equal(range('其他内容'), undefined);
  const copied = copyActions(recordAt(container(R.ClientData, [action(2, 0), action(3, 1)]), 0));
  assert.deepEqual(records(copied).map(item => item.instance), [1]);
});

test('PPT slide reordering leaves external subaddresses and name-only links intact', async () => {
  const R = RecordType;
  const { updateSlideLinks } = await server.ssrLoadModule('/src/legacy/ppt-links.ts');
  const { records, recordAt, utf16 } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { atom, container, longs, raw, utf16le } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const link = (id, location, target) => container(R.Hyperlink, [atom(R.HyperlinkAtom, longs(id)),
    ...(target ? [atom(R.CString, utf16le(target), 0, 1)] : []), atom(R.CString, utf16le(location), 0, 3)]);
  const external = link(1, '257,2,Title', 'other.ppt'), name = link(2, 'Summary');
  const list = container(R.ExternalList, [external, name, link(3, '0,2,Slide 2')]);
  const objects = new Map([[1, container(R.Document, [list])]]);
  updateSlideLinks(objects, 1, [256, 257], [257, 256]);
  const links = records(records(recordAt(objects.get(1), 0))[0]);
  assert.deepEqual(raw(links[0]), external);
  assert.deepEqual(raw(links[1]), name);
  assert.equal(utf16.decode(records(links[2])[1].bytes), '257,1,Slide 1');
});

test('PPT picture masks, signed crop values and image fills survive duplication and resetting', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { imageIndices } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { resetCrop } = await server.ssrLoadModule('/src/picture-edit.ts');
  const { copySlideObject } = await server.ssrLoadModule('/src/edit-session.ts');
  globalThis.Image = class { naturalWidth = 400; naturalHeight = 200; async decode() {} };
  let previews = 0;
  globalThis.document = { createElement: () => ({
    getContext: () => ({ drawImage() { previews++; } }),
    toDataURL: () => 'data:image/png;base64,iVBORw0KGgo=',
  }) };
  t.after(() => { delete globalThis.Image; delete globalThis.document; });
  const data = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  let doc = await readPptDocument(data);
  const save = async objects => {
    const session = new EditSession(doc.presentation, doc.source);
    session.apply(0, [{ ...session.document.slides[0], objects }]);
    const blob = await writePresentation(session.document, doc.source);
    doc = await readPptDocument(await blob.arrayBuffer());
    return doc.presentation.slides[0].objects;
  };
  const embedded = { data: Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10).buffer, extension: 'png' };
  const crop = [.25, .125, -.0625, .25];
  const fill = { kind: 'image', image: new Image(), crop, inset: [0, 0, 0, 0] };
  const frame = { width: 240, height: 120, x: 100, y: 90, rotation: Math.PI / 6, flipX: true, flipY: false };
  const picture = { kind: 'picture', geometry: 'ellipse', fill, frame, embedded };
  const shape = { kind: 'shape', geometry: 'rect', frame, fill: { ...fill, embedded } };
  const [photo, box, duplicate] = await save([picture, shape, { ...picture, geometry: 'diamond' }]);
  assert.equal(duplicate.geometry, 'diamond');
  assert.equal(previews, 1);
  assert.equal(photo.geometry, 'ellipse');
  assert.equal(photo.frame.flipX, true);
  assert.ok(Math.abs(photo.frame.rotation - frame.rotation) < 1e-5);
  assert.deepEqual(photo.fill.crop, crop);
  assert.equal(box.kind, 'shape');
  assert.deepEqual(box.fill.crop, crop);
  assert.equal(box.fill.image, photo.fill.image);
  const index = imageIndices.get(photo.fill.image);
  const masks = ['roundRect', 'ellipse', 'triangle', 'diamond', 'hexagon', 'chevron', 'rightArrow', 'flowChartTerminator'];
  const copied = await save(masks.map(geometry => ({ ...copySlideObject(photo, doc.source.slides[0].part), geometry })));
  assert.deepEqual(copied.map(o => o.geometry), masks);
  assert.ok(copied.every(o => o.kind === 'picture' && imageIndices.get(o.fill.image) === index));
  assert.equal(previews, 1);
  const [rect, changed, untouched] = await save([{ ...resetCrop(copied[0]), geometry: 'rect' },
    { ...copied[1], fill: { ...copied[1].fill, crop: [.125, 0, 0, 0] } }, copied[2]]);
  assert.equal(rect.kind, 'picture');
  assert.equal(rect.geometry, undefined);
  assert.deepEqual(rect.fill.crop, [0, 0, 0, 0]);
  assert.deepEqual(changed.fill.crop, [.125, 0, 0, 0]);
  assert.deepEqual(untouched.fill.crop, crop);
  assert.equal(imageIndices.get(rect.fill.image), index);
  assert.equal(previews, 2);
});

test('PPT retains vertical text, columns, fractional font sizes and mixed caps through a second edit', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; });
  let doc = await readPptDocument(Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer);
  const save = async objects => {
    const session = new EditSession(doc.presentation, doc.source);
    session.apply(0, [{ ...session.document.slides[0], objects }]);
    const file = await writePresentation(session.document, session.source);
    doc = await readPptDocument(await file.arrayBuffer());
    return doc.presentation.slides[0].objects;
  };
  let box = createTextBox(doc.presentation, doc.presentation.slides[0]);
  box = editObjectText(box, { start: 0, end: 0, text: 'Abc中文\n第三行' });
  box = editObjectText(box, { start: 0, end: 3, run: { size: 21.125, kerning: 0, caps: 'small', spacing: 1.25 } });
  box = editObjectText(box, { start: 3, end: 5, run: { size: 19.625, kerning: 8.5, caps: 'all' } });
  const directions = ['eaVert', 'vert270', 'vert'];
  const saved = await save(directions.map(direction => editObjectText(box, { start: 0, end: 0,
    body: { direction, columns: 3, columnGap: 9.75 } })));
  assert.deepEqual(saved.map(s => s.text.direction), directions);
  assert.deepEqual(saved.map(s => s.text.columns), [3, 3, 3]);
  const [changed, horizontal] = await save([editObjectText(saved[0], { start: 6, end: 9, text: '新文字' }),
    editObjectText(saved[1], { start: 0, end: 0, body: { columns: 1, columnGap: 0, direction: 'horz' } })]);
  const [a, b] = changed.text.paragraphs[0].runs;
  assert.equal(objectText(changed), 'Abc中文\n新文字');
  assert.deepEqual([changed.text.direction, changed.text.columns, changed.text.columnGap], ['eaVert', 3, 9.75]);
  assert.deepEqual([a.style.size, a.style.kerning, a.style.caps, a.style.spacing], [21.125, 0, 'small', 1.25]);
  assert.deepEqual([b.style.size, b.style.kerning, b.style.caps], [19.625, 8.5, 'all']);
  assert.equal(horizontal.text.direction ?? 'horz', 'horz');
  assert.equal(horizontal.text.columns, 1);
  assert.equal(horizontal.text.columnGap ?? 0, 0);
});

test('PPT ignores stale layout metadata after external text edits', async () => {
  const { TextWriter, atom } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { recordAt, records } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { legacyText } = await server.ssrLoadModule('/src/legacy/ppt-text.ts');
  const { readLayout, writeTextTags, shapeTextTags } = await server.ssrLoadModule('/src/legacy/ppt-text-tags.ts');
  const box = editObjectText(createTextBox(slide, slide), { start: 0, end: 0, text: 'Test' });
  const body = { ...box.text, columns: 2, columnGap: 10 };
  const text = new TextWriter(new Map()).encode(body, 4);
  const source = legacyText(records(recordAt(atom(RecordType.ClientTextbox, text, 15), 0)));
  const { layoutData } = shapeTextTags(recordAt(writeTextTags(undefined, body, text, undefined), 0));
  assert.equal(readLayout(layoutData, source.value, source.style).body.columns, 2);
  assert.equal(readLayout(layoutData, 'Edit', source.style), undefined);
  assert.equal(readLayout(layoutData.subarray(1), source.value, source.style), undefined);
  const invalid = layoutData.slice();
  new DataView(invalid.buffer).setUint32(4, 0xffffffff, true);
  assert.equal(readLayout(invalid, source.value, source.style), undefined);
});

test('PPT validation blocks misbound pictures, table cells and chart storage before overwriting a file or draft', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { PptxDestination, writePresentation, PptValidationError } = await server.ssrLoadModule('/src/save.ts');
  const { DraftSession } = await server.ssrLoadModule('/src/drafts.ts');
  const { CompoundFile, binaryView } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { liveDocument, records, field } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { embeddedObject } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { Property, drawingRecords, shapeData } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
  const R = RecordType;
  const ctx = new Proxy({ measureText: s => ({ width: s.length * 8 }) }, { get: (obj, key) => obj[key] ?? (() => {}) });
  globalThis.document = { createElement: () => ({ getContext: () => ctx, toDataURL: () => 'data:image/png;base64,iVBORw0KGgo=' }) };
  globalThis.Image = class { async decode() {} };
  t.after(() => { delete globalThis.Image; delete globalThis.document; });
  const bytes = Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer;
  const { presentation, source } = await readPptDocument(bytes);
  const session = new EditSession(presentation, source);
  const first = session.document.slides[0];
  const image = { kind: 'picture', frame: first.objects[0].frame, fill: { kind: 'image', image: new Image(),
    crop: [0, .25, 0, 0], inset: [0, 0, 0, 0] },
    embedded: { data: Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10).buffer, extension: 'png' } };
  const objects = [image, createTable(presentation, 2, 2, '#234567'), createChart(presentation)];
  const lastDraft = { id: 'keep', revision: 'previous' };
  let stored = lastDraft;
  const draft = new DraftSession(session, 'sample.ppt', lastDraft, false, () => {}, async () => {
    await writePresentation(session.document, source);
    return stored = { ...lastDraft, revision: 'current' };
  });
  session.apply(0, [{ ...first, objects }]);
  const original = CompoundFile.prototype.replaceStreams;
  let fault;
  // Corrupt the outgoing stream only. The writer still has the original model and IDs.
  t.mock.method(CompoundFile.prototype, 'replaceStreams', function (changes) {
    if (fault && changes.has('PowerPoint Document')) {
      const { document, lookup } = liveDocument(changes.get('PowerPoint Document'), changes.get('Current User'));
      const child = (r, type) => records(r).find(c => c.type === type);
      const group = drawingRecords(records(lookup(+first.source.part))).find(c => c.type === R.ShapeGroup);
      const [, photo, table, chart] = records(group);
      if (fault === '图片') {
        const props = shapeData(photo).propertyTable;
        const view = binaryView(props.bytes);
        const other = shapeData(chart).properties.get(Property.image);
        for (let i = 0; i < props.instance * 6; i += 6) if ((view.getUint16(i, true) & 0x3fff) === Property.image)
          view.setUint32(i + 2, other, true);
      } else if (fault === '表格') {
        const [, a, b] = records(table);
        child(b, R.ChildAnchor).bytes.set(child(a, R.ChildAnchor).bytes);
      } else if (fault === '图表' || fault === '缺少图表') {
        const embed = child(child(document, R.ExternalList), R.OleEmbed);
        if (fault === '缺少图表') child(embed, R.OleObject).bytes.set(new Uint8Array(4), 16);
        else lookup(embeddedObject(embed).persist).bytes[5] ^= 1;
      }
    }
    return original.call(this, changes);
  });
  let writes = 0;
  const handle = { name: 'sample.ppt', getFile: async () => ({ size: 500, lastModified: 2 }),
    createWritable: async () => { writes++; } };
  const dest = new PptxDestination();
  for (fault of ['图片', '表格', '图表', '缺少图表']) {
    const kind = fault.replace('缺少', '');
    await assert.rejects(dest.write('sample.ppt', () => writePresentation(session.document, source), async () => handle),
      e => e instanceof PptValidationError && e.message.includes('第 1 张') && e.message.includes(kind));
    assert.equal(writes, 0);
    await draft.flush(true);
    assert.equal(draft.state, 'failed');
    assert.ok(draft.error.includes(kind));
    assert.equal(stored, lastDraft);
    assert.equal(draft.info, lastDraft);
  }
  fault = undefined;
  await draft.flush(true);
  assert.equal(draft.state, 'saved');
  assert.equal(stored.revision, 'current');
  assert.equal(draft.error, '');
});

test('CFB picture views borrow contiguous bytes and validate fragmented chains', async () => {
  const { CompoundFile, createStorage } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const pixels = Uint8Array.from({ length: 8601 }, (_, i) => i % 243);
  const bytes = createStorage(new Uint8Array(16), new Map([['Pictures', pixels], ['Small', pixels.slice(0, 30)]]));
  const file = new CompoundFile(bytes.buffer);
  const view = file.readView('Pictures');
  assert.equal(view.buffer, bytes.buffer);
  assert.equal(view.byteOffset, 512);
  file.read('Pictures').fill(0);
  assert.deepEqual(view, pixels);
  assert.deepEqual(file.readView('Small'), pixels.slice(0, 30));
  const out = file.replaceStreams(new Map([['Small', new Uint8Array(5000)]]));
  assert.deepEqual(new CompoundFile(out).readView('Pictures'), pixels);
  assert.deepEqual(view, pixels);

  // Swap sectors 1 and 2, preserving the logical stream order.
  const fat = new DataView(bytes.buffer, (new DataView(bytes.buffer).getUint32(76, true) + 1) * 512);
  const second = bytes.slice(1024, 1536);
  bytes.copyWithin(1024, 1536, 2048);
  bytes.set(second, 1536);
  fat.setUint32(0, 2, true);
  fat.setUint32(8, 1, true);
  fat.setUint32(4, 3, true);
  const fragmented = new CompoundFile(bytes.buffer).readView('Pictures');
  assert.notEqual(fragmented.buffer, bytes.buffer);
  assert.deepEqual(fragmented, pixels);
  fat.setUint32(4, 2, true);
  assert.throws(() => new CompoundFile(bytes.buffer).readView('Pictures'));
  fat.setUint32(4, 0xfffffffe, true);
  assert.throws(() => new CompoundFile(bytes.buffer).readView('Pictures'));
});

test('PPT recropping recycles private previews without overwriting sources or shared copies', async t => {
  const { readFile } = await import('node:fs/promises');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { imageIndices, shapeData, LegacyImages, Property } = await server.ssrLoadModule('/src/legacy/ppt-drawing.ts');
  const { liveDocument, recordAt, records } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const { copySlideObject } = await server.ssrLoadModule('/src/edit-session.ts');
  globalThis.Image = class { naturalWidth = 400; naturalHeight = 200; async decode() {} };
  let preview = 0;
  globalThis.document = { createElement: () => ({
    getContext: () => ({ drawImage() {} }),
    toDataURL: () => 'data:image/png;base64,' + Buffer.alloc(8192, ++preview).toString('base64'),
  }) };
  t.after(() => { delete globalThis.Image; delete globalThis.document; });
  let doc = await readPptDocument(Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer);
  const picture = { kind: 'picture', geometry: 'ellipse',
    frame: { width: 240, height: 120, x: 10, y: 10, rotation: 0, flipX: false, flipY: false },
    embedded: { data: Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10).buffer, extension: 'png' },
    fill: { kind: 'image', image: new Image(), crop: [0, 0, 0, 0], inset: [0, 0, 0, 0] } };
  const crop = (photo, left) => ({ ...photo, fill: { ...photo.fill, crop: [left, 0, 0, 0] } });
  let sourceId;
  async function save(pages, expected, duplicate = false) {
    const session = new EditSession(doc.presentation, doc.source);
    session.apply(0, pages.map((objects, i) => ({ ...session.document.slides[duplicate ? 0 : i], objects, duplicate: duplicate && i > 0 })));
    const blob = await writePresentation(session.document, doc.source);
    const data = await blob.arrayBuffer();
    doc = await readPptDocument(data);
    const file = new CompoundFile(data);
    const stream = file.read('PowerPoint Document');
    const live = liveDocument(stream, file.read('Current User'));
    const images = new LegacyImages(records(live.document), file.readView('Pictures'));
    const objects = doc.presentation.slides.flatMap(s => s.objects);
    assert.deepEqual(objects.map(object => {
      const id = imageIndices.get(object.fill.image);
      sourceId ??= id;
      assert.equal(id, sourceId);
      assert.deepEqual(images.blip(id).bytes.slice(-8), new Uint8Array(picture.embedded.data));
      const shape = shapeData(recordAt(stream, Number(object.origin.path) - 8));
      return images.blip(shape.properties.get(Property.fillImage)).bytes.at(-1);
    }), expected);
    return objects;
  }
  let [photo] = await save([[picture]], [10]);
  [photo] = await save([[crop(photo, .125)]], [1]);
  const size = doc.source.data.byteLength;
  for (let i = 2; i <= 6; i++) {
    [photo] = await save([[crop(photo, i / 16 + .125)]], [i]);
    assert.equal(doc.source.data.byteLength, size);
  }
  const duplicate = copySlideObject(photo, doc.source.slides[0].part);
  const [changed, copy] = await save([[crop(photo, .25), duplicate]], [7, 6]);
  const [updated, other, ...second] = await save([[crop(changed, .125), copy], [changed, copy]], [8, 6, 7, 6], true);
  await save([[updated, crop(other, .125)], second], [8, 9, 7, 6]);
});


test('PPT accepts the short anonymous Mac Current User atom and writes the actual size on edit', async () => {
  const { readFile } = await import('node:fs/promises');
  const { CompoundFile } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { readPptDocument } = await server.ssrLoadModule('/src/legacy/ppt.ts');
  const { recordAt, liveDocument } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const { writePresentation } = await server.ssrLoadModule('/src/save.ts');
  const file = new CompoundFile(Uint8Array.from(await readFile(new URL('../public/forma.ppt', import.meta.url))).buffer);
  const user = Uint8Array.from(Buffer.from('0000f60f1c000000140000005fc091e3000000000000f4030300000108000000', 'hex'));
  user.set(file.read('Current User').subarray(16, 20), 16);
  const input = file.replaceStreams(new Map([['Current User', user]]));
  const { presentation, source } = await readPptDocument(input);
  const session = new EditSession(presentation, source);
  const original = await writePresentation(session.document, source);
  assert.deepEqual(await original.arrayBuffer(), input);
  const [first, ...rest] = session.document.slides;
  session.apply(0, [{ ...first, notes: 'Updated' }, ...rest]);
  const data = await (await writePresentation(session.document, source)).arrayBuffer();
  assert.equal(recordAt(new CompoundFile(data).read('Current User'), 0).bytes.length, 24);
  assert.equal((await readPptDocument(data)).presentation.slides[0].notes, 'Updated');
  const stream = file.read('PowerPoint Document');
  assert.throws(() => liveDocument(stream, user.slice(0, 31)));
  user[20] = 1;
  assert.throws(() => liveDocument(stream, user));
});

test('Mac PPT sync-flushed OLE streams keep embedded data and reject bad lengths or checksums', async () => {
  const { deflateSync, constants } = await import('node:zlib');
  const { createStorage } = await server.ssrLoadModule('/src/legacy/compound-file.ts');
  const { readStorage } = await server.ssrLoadModule('/src/legacy/ppt-chart.ts');
  const { atom, longs, concat } = await server.ssrLoadModule('/src/legacy/ppt-binary.ts');
  const { recordAt } = await server.ssrLoadModule('/src/legacy/ppt-records.ts');
  const bytes = Uint8Array.from({ length: 1920 }, (_, i) => (i * 17) % 253);
  const storage = createStorage(new Uint8Array(16), new Map([['package_stream', bytes]]));
  const read = (payload, size = storage.length) => readStorage(recordAt(atom(RecordType.OleStorage,
    concat([longs(size), payload]), 0, 1), 0));
  const mac = deflateSync(storage, { level: 1, finishFlush: constants.Z_SYNC_FLUSH });
  const normal = deflateSync(storage, { level: 1 });
  for (const data of [mac, normal]) assert.deepEqual((await read(data)).read('package_stream'), bytes);
  assert.equal(await read(mac, storage.length + 1), undefined);
  assert.equal(await read(mac, storage.length - 1), undefined);
  await assert.rejects(read(mac.subarray(0, -1)));
  normal[normal.length - 1] ^= 1;
  await assert.rejects(read(normal));
});

test('restored drafts stay unsaved through edit and undo until a file write succeeds', () => {
  const original = reviewSession();
  const editor = new EditSession(original.document, original.source, true);
  const draft = new DraftSession(editor, draftDetails.name, draftInfo(undefined, undefined, draftDetails), false, () => {});
  assert.ok(editor.dirty && draft.upToDate);
  editor.editNotes(0, 'more');
  assert.ok(editor.dirty && !draft.upToDate);
  editor.undo(0);
  assert.ok(editor.dirty && draft.upToDate);
  editor.saved = editor.document;
  assert.equal(editor.dirty, false);
  editor.redo(0);
  assert.equal(editor.dirty, true);
});

test('revoked file access keeps edits and requires choosing a target again', async () => {
  const { PptxDestination } = await server.ssrLoadModule('/src/save.ts');
  const dest = new PptxDestination();
  let picks = 0, denied = false, writes = 0;
  const pick = async () => ({
    name: ++picks + '.pptx',
    async getFile() {
      if (denied) throw new DOMException('Access revoked', 'NotAllowedError');
      return { size: 0, lastModified: 1 };
    },
    async createWritable() { return { async write() { writes++; }, async close() {} }; },
  });
  const save = () => dest.write('file.pptx', async () => new File([], 'file.pptx'), pick);
  await save();
  denied = true;
  await assert.rejects(save(), { name: 'NotAllowedError' });
  assert.equal(dest.name, undefined);
  assert.equal(writes, 1);
  denied = false;
  await save();
  assert.equal(dest.name, '2.pptx');
  assert.equal(writes, 2);
});

test('another window changing a draft invalidates its saved state without dropping pending edits', async () => {
  const editor = reviewSession();
  const original = draftInfo(undefined, undefined, draftDetails);
  const draft = new DraftSession(editor, draftDetails.name, original, true, () => {}, async (previous, name, page, doc) => {
    assert.equal(previous, undefined);
    assert.equal(doc.slides[0].notes, 'pending');
    return draftInfo(previous, undefined, draftDetails);
  });
  editor.editNotes(0, 'pending');
  draft.sync(0);
  draft.detach();
  assert.equal(draft.state, 'pending');
  await draft.flush();
  assert.notEqual(draft.info.id, original.id);
  assert.ok(draft.upToDate);
  draft.detach();
  assert.equal(draft.state, 'idle');
  assert.equal(draft.upToDate, false);
});

test('solid background color and transparency round-trip including legacy fixed point alpha', async () => {
  const { solidColor, transparency } = await server.ssrLoadModule('/src/background-fill.ts');
  assert.equal(solidColor('#aabbcc', 0), '#AABBCC');
  assert.equal(solidColor('#aabbcc', 30), 'rgba(170,187,204,0.7)');
  for (const percent of [0, 1, 30, 99, 100]) {
    assert.equal(transparency(solidColor('#123456', percent)), percent);
  }
  assert.equal(transparency('rgba(170,187,204,0.6999969482421875)'), 30);
});

test('pattern background is independent of slide objects and reset uses the linked legacy master', () => {
  const inheritedBackground = { kind: 'solid', color: '#f0f0f0' };
  const original = { ...slide, inheritedBackground };
  const pattern = { kind: 'pattern', preset: 'diagCross', foreground: '#334455', background: '#ffffff' };
  const edited = withBackground(original, pattern);
  assert.equal(edited.background, pattern);
  assert.equal(edited.backgroundOverride, pattern);
  assert.equal(edited.objects, original.objects);
  const restored = withBackground(edited, null);
  assert.equal(restored.background, inheritedBackground);
  assert.equal(restored.backgroundOverride, null);
  assert.equal(restored.customBackground, false);
});
