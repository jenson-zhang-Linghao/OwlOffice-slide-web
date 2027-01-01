import { BackgroundPane } from './background-pane';
import { browserPicker, PptxDestination, writePresentation } from './save';
import { exportName } from './slide-export';
import type { SlideHost } from './library';
import { allowsEditing, initialMode } from './browse';
import { initializeLanguage, onLanguageChange, t } from './i18n';
import './style.css';
import './ribbon.css';
import { downloadBlob, FileMenu } from './file-menu';
import type { DraftInfo } from './drafts';
import { createConnector, followConnections, relinkCopies, withKeys, type ConnectorType } from './connectors';
import { createChart } from './chart-edit';
import { bindSlideShow } from './slide-show';
import { ReviewTools } from './review-tools';
import type { EditablePresentation } from './edit-session';
import { ChartTools } from './chart-tools';
import { TableTools } from './table-tools';
import { cellAt, createTable } from './table-edit';
import { CropEditor } from './crop-editor';
import { FormatTools } from './format-tools';
import { flipFrames } from './object-format';
import { canCrop, fillCrop, resetCrop, type Photo } from './picture-edit';
import { drawIcons } from './icons';
import { inputBytes, presentationFormat, presentationName } from './slide-input';
import type { Frame, Point, Presentation, Shape, SlideObject } from './model';
import { DesignTools } from './design-tools';
import { changeLayoutTree, changeMasterTree, clearLinkedBackgrounds, correspondingLayout, layoutActions,
  masterActions, toggleMasterFollow, type LayoutAction } from './master-design';
import { applyLayout, backgroundPlacement, canAddPlaceholder, centeredCrop, createLayoutPlaceholder,
  pasteLayoutPlaceholder, slideFromLayout, syncLayoutPlaceholders, withBackground, type LayoutRole } from './slide-design';
import type { ThemePreset } from './themes';
import { readMasterSource, readPptxDocument, type SlideLayout } from './pptx';
import { paintSlide } from './render';
import { copySlideObject, createTextBox, editableObject, editObjectText, EditSession, emptyTextBody, objectText, stylesInRange, type SlideBackground, type EditableSlide } from './edit-session';
import { HomeDrawingTools, bindRibbonPopover, compactShape, shapeNames, verticalArrow, type ShapePaint, type ShapePreset } from './home-drawing';
import { TextPainter } from './text-painter';
import { HomeTextTools, type TextFormatting } from './home-text';
import { readPictureFile } from './image';
import { nestedShape, replaceNested } from './group-target';
import { InlineTextEditor } from './inline-text';
import { displaceObject, ObjectSelector } from './object-selection';
import { ObjectContextMenu, type ObjectAction } from './object-menu';
import { FooterPane } from './footer-pane';
import { MasterThemePane } from './master-theme-pane';
import { BodyLevelPane } from './body-level-pane';
import { SelectionPane } from './selection-pane';
import { objectWithFrame, selectionFrame } from './object-resize';
import { rotationStep } from './object-rotation';
import { SearchPane } from './search-pane';
import { replaceMatches } from './slide-search';
import { SlideRail } from './slide-rail';
import { changeSection, deleteSlides, dropSlides, insertCopies, newGuid, range, stepSlides, type SectionAction, type SlideChange } from './slide-batch';
import { bindThumbnailOrder } from './thumbnail-order';
import { alignFrames, canAlign, type Alignment } from './align';
import { availableLayerMoves, dropLayers, canGroup, canUngroup, groupObjects, moveLayers, ungroupObjects, type LayerMove } from './arrange';

function byId<T extends HTMLElement = HTMLElement>(id: string): T {
  return document.getElementById(id) as T;
}

const host = (window as Window & { __owlSlide?: SlideHost }).__owlSlide;
const options = host?.options ?? initialMode(new URLSearchParams(location.search));
let readOnly = !!options.readOnly;
let requestedBrowse = readOnly || !!options.browseMode;
let browsing = requestedBrowse;
let format: 'ppt' | 'pptx' | undefined;
const app = byId('app');
app.toggleAttribute('data-embedded', !!host);
const file = byId<HTMLInputElement>('file');
const pictureFile = byId<HTMLInputElement>('picture-file');
const replacementFile = byId<HTMLInputElement>('replacement-file');
const thumbnails = byId('thumbnails');
const slideMenu = byId('slide-menu');
const layoutMenu = byId('layout-menu');
const placeholderMenu = byId('placeholder-menu');
const placeholderButtons = placeholderMenu.querySelectorAll<HTMLButtonElement>('[data-placeholder]');
const masterButtons = document.querySelectorAll<HTMLButtonElement>('[data-master-action]');
const masterPicker = byId<HTMLSelectElement>('switch-master');
const layoutButtons = document.querySelectorAll<HTMLButtonElement>('[data-layout-action]');
const sectionForm = byId<HTMLFormElement>('section-form');
const sectionInput = byId<HTMLInputElement>('section-name');
const sectionMenu = byId('section-menu');
const sectionButtons = sectionMenu.querySelectorAll<HTMLButtonElement>('[data-section-action]');
type SlideAction = SectionAction | 'background' | 'cut' | 'copy' | 'paste' | 'add' | 'duplicate' | 'delete' | 'up' | 'down' | 'hide' | 'present';
const slideMenuButtons = Array.from(slideMenu.querySelectorAll<HTMLButtonElement>('button[data-slide-action]'));
const viewport = byId('viewport');
const stage = byId('stage');
const canvas = byId<HTMLCanvasElement>('slide');
const paper = byId('paper');
const pane = byId('selection-pane');
const arrangeToggle = byId<HTMLButtonElement>('arrange-toggle');
const arrangeMenu = byId('arrange-menu');
type ArrangeAction = LayerMove | 'group' | 'ungroup';
const arrangeButtons = Array.from(arrangeMenu.querySelectorAll<HTMLButtonElement>('button[data-arrange]'));
const alignmentToggle = byId<HTMLButtonElement>('alignment-toggle');
const alignmentMenu = byId('alignment-menu');
const alignmentButtons = alignmentMenu.querySelectorAll<HTMLButtonElement>('[data-alignment]');
const referenceButtons = alignmentMenu.querySelectorAll<HTMLButtonElement>('[data-reference]');
let alignToSlide = false;
const previous = byId<HTMLButtonElement>('previous');
const next = byId<HTMLButtonElement>('next');
const zoom = byId<HTMLInputElement>('zoom');
const minZoom = Number(zoom.min);
const maxZoom = Number(zoom.max);
const thumbButtons: HTMLButtonElement[] = [];
const rail = new SlideRail(thumbnails, thumbButtons, selectPage, openSlideMenu);
const clearThumbnailDrag = bindThumbnailOrder(thumbnails, thumbButtons, canEdit, (from, gap) => {
  if (editor) applySlides(dropSlides(editor.document.slides, rail.targets(from), gap));
});
let deck: Presentation | undefined;
let editor: EditSession | undefined;
let masterMode: {
  parent: EditSession;
  page: number;
  tab: HTMLButtonElement;
  thumbnailsVisible: boolean;
} | undefined;
let updatingDesign = false;
let saving: EditSession | undefined;
let destination = new PptxDestination();
let loading = false;
let page = 0;
let scale: number | undefined;
let displayPercent = 100;
let loadVersion = 0;
let dragDepth = 0;
let frame = 0;
let thumbnailObserver: IntersectionObserver | undefined;
let slideMenuIndex: number | undefined;
let objectPastePoint: Point | undefined;
const objectMenu = new ObjectContextMenu(byId('object-menu'), runObjectAction);
const selector = new ObjectSelector({
  canvas, workspace: byId('stage-inner'), outlines: byId('object-selection'), marquee: byId('selection-marquee'),
  handles: byId('selection-resize'),
  lockRatio: byId<HTMLInputElement>('lock-ratio'),
  guideX: byId('guide-x'), guideY: byId('guide-y'), snap: byId<HTMLInputElement>('snap-guides'),
  rotationHandle: byId<HTMLButtonElement>('rotation-handle'), angleLabel: byId('rotation-angle'),
}, {
  slide: editableSlide, size: () => deck, changed: syncEditorControls, repaint: schedulePaint,
  move: moveObjects, transform: transformObjects, edit: beginText,
  commitObjects: objects => {
    const slide = editableSlide();
    if (slide) replaceCurrentSlide({ ...slide, objects });
  },
});
const selectionPane = new SelectionPane(pane, byId<HTMLUListElement>('selection-list'), byId('selection-empty'),
  (index, extend) => selector.select(index, extend), openPaneObjectMenu,
  (index, patch) => {
    inlineText.finish();
    const slide = editableSlide();
    if (!slide || !slide.objects[index]) return;
    const objects = slide.objects.slice();
    objects[index] = { ...objects[index], ...patch };
    replaceCurrentSlide({ ...slide, objects }, new Set(selector.indices));
  },
  (from, to, above) => {
    inlineText.finish();
    const slide = editableSlide();
    if (!slide) return;
    const indices = selector.indices.has(from) ? selector.indices : new Set([from]);
    const result = dropLayers(slide, indices, to, above);
    if (result) replaceCurrentSlide({ ...slide, objects: result.objects }, result.selection);
  },
  (index, path, selectOnly) => {
    inlineText.finish();
    const object = editableSlide()?.objects[index];
    if (object?.kind !== 'group') return;
    if (!selector.selectChild(index, path)) return;
    if (selectOnly) canvas.focus({ preventScroll: true });
    else inlineText.beginGroup(index, object, path);
  });
const inlineText = new InlineTextEditor(paper, canvas, byId<HTMLCanvasElement>('text-overlay'),
  byId<HTMLTextAreaElement>('text-input'), {
    size: () => deck, commit: commitText, repaint: schedulePaint, history: changeHistory,
    selectionChanged: () => {
      tableTools.editing(inlineText.cellPosition);
      syncHomeText();
    }, clipboardError: showError,
  });
const chartTools = new ChartTools((chart, next) => {
  const slide = editableSlide();
  const index = selector.single;
  if (!slide || index === undefined || slide.objects[index] !== chart) return;
  const objects = slide.objects.slice();
  objects[index] = next;
  replaceCurrentSlide({ ...slide, objects });
}, () => {
  review.closeComments();
  selectionPane.open = false;
  selectionPane.sync(editableSlide(), selector.indices);
  search.close();
  byId('toggle-selection-pane').setAttribute('aria-expanded', 'false');
});
const tableTools = new TableTools({
  selector, text: inlineText, size: () => deck, object: index => editableSlide()?.objects[index],
  commit: (index, table) => {
    const slide = editableSlide();
    if (!slide) return;
    const objects = slide.objects.slice();
    objects[index] = table;
    replaceCurrentSlide({ ...slide, objects });
  },
});
const textPainter = new TextPainter(byId('format-painter'), canvas, byId('painter-hint'), run => formatSelectedText({ run }));
const homeText = new HomeTextTools(byId('panel-home'), {
  format: formatSelectedText, clipboard: (action) => {
    if (inlineText.active) void inlineText.clipboard(action);
    else if (editingSlides()) changeSlides(action);
    else if (action === 'paste') void pasteSystem();
    else objectClipboard(action);
  },
  refocus: () => inlineText.refocus(),
});
const search = new SearchPane(index => selectPage(index, true), schedulePaint, (hits, value) => {
  if (!editor || !canEdit()) return 0;
  const result = replaceMatches(editor.document.slides, hits, value);
  if (result.count) {
    editor.apply(page, result.slides);
    refreshDocument(page);
  }
  return result.count;
});
const design = new DesignTools({ layout: chooseLayout, theme: preset => void updateDesign(preset) });
const backgrounds = new BackgroundPane(changeBackground, schedulePaint, picture => void uploadBackground(picture));
function closeMasterPanes() {
  backgrounds.close();
  levelPane.close();
  masterThemePane.close();
  footerPane.close();
}

function prepareMasterPane() {
  closeMasterPanes();
  inlineText.finish();
  selector.clear();
  selectionPane.open = false;
  selectionPane.sync(editableSlide(), selector.indices);
  search.close();
  chartTools.close();
  syncEditorControls();
}
const levelPane = new BodyLevelPane(prepareMasterPane, replaceCurrentSlide);
const masterThemePane = new MasterThemePane(prepareMasterPane, replaceCurrentSlide);
const footerPane = new FooterPane(prepareMasterPane, replaceCurrentSlide);
let notesSession: EditablePresentation | undefined;
const review = new ReviewTools({
  prepare: () => {
    backgrounds.close();
    inlineText.finish();
    selectionPane.open = false;
    selectionPane.sync(editableSlide(), selector.indices);
    byId('toggle-selection-pane').setAttribute('aria-expanded', 'false');
    search.close();
    chartTools.close();
  },
  notes: (text, continuing) => {
    if (!editor || !canEdit() || masterMode) return;
    notesSession = editor.editNotes(page, text, continuing ? notesSession : undefined);
    deck = notesSession;
    syncEditorControls();
  },
  comments: comments => {
    const slide = editableSlide();
    if (slide && !masterMode) replaceCurrentSlide({ ...slide, comments });
  },
  navigate: index => selectPage(index, true),
});
const files = new FileMenu({
  embedded: !!host, browsing: () => browsing,
  saveTarget: () => host?.options.onSave ? { kind: 'app' } :
    browserPicker() ? { kind: 'file', name: destination.name } : { kind: 'download' },
  saveAs: () => saveFromUI(true),
  deck: () => deck, page: () => page, error: showError, download,
  prepare: () => {
    inlineText.finish();
    crop.finish(true);
    selector.cancelGesture();
  },
  restore: draft => {
    if (confirmReplace()) void load(draft.blob.arrayBuffer(), draft.info.name, draft.info);
  },
});
const crop = new CropEditor(canvas, schedulePaint, commitPhoto);
const formatTools = new FormatTools(selectedFrames, transformObjects, geometry => {
  const index = selector.single;
  if (index === undefined) return;
  const photo = editableSlide()?.objects[index];
  if (photo?.kind === 'picture' && (photo.geometry ?? 'rect') !== geometry) {
    commitPhoto(index, photo, { ...photo, geometry, adjustments: undefined });
    canvas.focus({ preventScroll: true });
  }
});
const homeDrawing = new HomeDrawingTools({ insert: insertPresetShape, style: styleSelectedShapes });

function clampZoom(value: number) {
  return Math.max(minZoom, Math.min(maxZoom, value));
}

function schedulePaint() {
  if (!frame) frame = requestAnimationFrame(paint);
}

function paint() {
  frame = 0;
  if (!deck) return;
  const style = getComputedStyle(byId('stage-inner'));
  const horizontal = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight);
  const vertical = parseFloat(style.paddingTop) + parseFloat(style.paddingBottom);
  const fitScale = Math.min((viewport.clientWidth - horizontal) / deck.width, (viewport.clientHeight - vertical) / deck.height);
  const actual = Math.max(0.01, scale ?? fitScale);
  const width = Math.max(1, Math.round(deck.width * actual));
  const height = Math.max(1, Math.round(deck.height * actual));
  paper.style.setProperty('--slide-scale', String(actual));
  canvas.style.width = `${width}px`;
  canvas.style.height = `${height}px`;
  const slide = deck.slides[page];
  const objects = crop.preview(inlineText.preview(selector.preview(slide.objects)), deck);
  const match = search.match;
  const hit = match?.page === page && !inlineText.active && document.fullscreenElement !== stage ? match : undefined;
  const background = backgrounds.preview ?? slide.background;
  paintSlide(canvas, deck, objects === slide.objects && background === slide.background ? slide : { ...slide, objects, background }, width, height,
    canEdit() ? { editing: inlineText.index, cropping: crop.index, match: hit } : hit ? { match: hit, readOnly: true } : undefined);
  inlineText.paint();
  tableTools.draw(selector.single !== undefined ? objects[selector.single] : undefined);
  selector.draw();
  displayPercent = Math.round(actual * 100);
  byId('zoom-label').textContent = `${displayPercent}%`;
  zoom.value = String(clampZoom(displayPercent));
  zoom.style.setProperty('--progress', `${(Number(zoom.value) - minZoom) / (maxZoom - minZoom) * 100}%`);
  zoom.setAttribute('aria-valuetext', `${displayPercent}%`);
  byId('fit').setAttribute('aria-pressed', String(scale === undefined));
  byId('zoom-reset').setAttribute('aria-pressed', String(scale === 1));
  byId<HTMLButtonElement>('zoom-out').disabled = displayPercent <= minZoom;
  byId<HTMLButtonElement>('zoom-in').disabled = displayPercent >= maxZoom;
}

function adjacentPage(from: number, step: -1 | 1) {
  const slides = deck?.slides ?? [];
  for (let index = from + step; index >= 0 && index < slides.length; index += step) {
    if (document.fullscreenElement !== stage || !slides[index].hidden) return index;
  }
}

const syncShow = bindSlideShow({ deck: () => deck, page: () => page, adjacent: adjacentPage,
  go: index => selectPage(index, true), present });

function syncPageControls() {
  syncShow();
  previous.disabled = adjacentPage(page, -1) === undefined;
  next.disabled = adjacentPage(page, 1) === undefined;
}

function selectPage(index: number, scrollThumbnail = false, preserveSelection = false, selection?: number[]) {
  if (!deck) return;
  if (!preserveSelection) objectMenu.close();
  if (slideMenu.matches(':popover-open') && index !== page) slideMenu.hidePopover();
  if (!preserveSelection) inlineText.finish();
  const old = page;
  page = Math.max(0, Math.min(deck.slides.length - 1, index));
  sectionForm.hidden = true;
  if (!preserveSelection) selector.clear();
  if (!preserveSelection || selection) rail.sync(page, selection);
  thumbButtons[old]?.removeAttribute('aria-current');
  const button = thumbButtons[page];
  button?.setAttribute('aria-current', 'true');
  if (scrollThumbnail) button?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  const slide = deck.slides[page];
  byId('page-status').textContent = slide.design
    ? (slide.design.kind === 'layout' ? t('版式') : t('母版')) + ' · ' + slide.name
    : t("第 {0} 张，共 {1} 张", page + 1, deck.slides.length);
  canvas.setAttribute('aria-label', slide.name);
  const simplified = slide.objects.filter(o => o.kind === 'group' && o.diagramFallback).length;
  const warnings = [
    simplified && t("{0} 项 SmartArt 使用简化布局", simplified),
    slide.approximated && t("{0} 个形状使用近似轮廓", slide.approximated),
    slide.omitted && t("有 {0} 项内容未完整显示", slide.omitted),
  ].filter(Boolean);
  byId('omitted').hidden = !warnings.length;
  byId('omitted').textContent = warnings.join(document.documentElement.lang === 'en' ? ' · ' : '，');
  syncPageControls();
  syncEditorControls();
  schedulePaint();
}

function populateThumbnails(doc: Presentation) {
  if (slideMenu.matches(':popover-open')) slideMenu.hidePopover();
  clearThumbnailDrag();
  thumbnailObserver?.disconnect();
  thumbnailObserver = new IntersectionObserver((entries, observer) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const preview = entry.target as HTMLCanvasElement;
      const index = Number(preview.dataset.index);
      paintSlide(preview, doc, deck?.slides[index] ?? doc.slides[index], preview.clientWidth, preview.clientHeight);
      observer.unobserve(preview);
    }
  }, { root: thumbnails, rootMargin: '80px' });
  if (layoutMenu.matches(':popover-open')) layoutMenu.hidePopover();
  thumbnails.toggleAttribute('data-masters', !!masterMode);
  byId('rail-title').textContent = masterMode ? t('母版与版式') : t('幻灯片');
  byId('rail').setAttribute('aria-label', masterMode ? t('母版与版式') : t('幻灯片缩略图'));
  byId('total').setAttribute('aria-label', masterMode ? t('母版与版式') : t('幻灯片总数'));
  thumbnails.replaceChildren();
  thumbButtons.length = 0;
  doc.slides.forEach((slide, index) => {
    const button = document.createElement('button');
    button.className = 'thumbnail';
    button.draggable = Boolean(editor && !browsing && !masterMode && doc.slides.length > 1);
    if (button.draggable) button.setAttribute('aria-keyshortcuts', 'Alt+ArrowUp Alt+ArrowDown');
    button.type = 'button';
    const label = slide.hidden ? t("{0}（已隐藏）", slide.name) : slide.name;
    button.setAttribute('aria-label', t("第 {0} 张，{1}", index + 1, label));
    if (!browsing) {
      button.setAttribute('aria-haspopup', 'menu');
      button.setAttribute('aria-controls', 'slide-menu');
    }
    button.toggleAttribute('data-slide-hidden', Boolean(slide.hidden));
    button.title = button.draggable ? label + t(' · 拖动排序，或按 Alt + ↑ / ↓ 移动') : label;
    const count = document.createElement('span');
    count.className = 'thumbnail-index';
    count.textContent = String(index + 1).padStart(2, '0');
    const preview = document.createElement('canvas');
    preview.className = 'thumbnail-canvas';
    preview.style.aspectRatio = `${doc.width} / ${doc.height}`;
    preview.dataset.index = String(index);
    preview.setAttribute('aria-hidden', 'true');
    button.append(count, preview);
    if (slide.design) {
      const node = slide.design;
      const root = node.kind === 'master';
      const usage = node.uses ? t('关联 {0} 页', node.uses) : t('未使用');
      const title = (root ? t('母版') : t('版式')) + ' · ' + slide.name;
      button.dataset.design = node.kind;
      button.title = title + ' · ' + usage;
      button.setAttribute('aria-label', button.title);
      button.setAttribute('aria-controls', 'layout-menu');
      const caption = document.createElement('strong');
      caption.textContent = root ? title : slide.name;
      const badge = document.createElement('small');
      badge.textContent = usage;
      button.replaceChildren(preview, caption, badge);
      button.onclick = () => selectPage(index);
      button.ondblclick = () => runLayoutAction('rename', root);
      thumbnails.append(button);
      thumbButtons.push(button);
    } else rail.add(button, doc.slides, index);
    thumbnailObserver!.observe(preview);
  });
}

function formatRatio(width: number, height: number): string {
  const known = [[16, 9], [4, 3], [16, 10], [1, 1], [9, 16]];
  const match = known.find(([a, b]) => Math.abs(width / height - a / b) < 0.004);
  return match ? `${match[0]}∶${match[1]}` : `${Math.round(width)} × ${Math.round(height)}`;
}

function showError(message: string) {
  byId('notice-text').textContent = message;
  byId('notice').hidden = false;
}

function syncControls() {
  for (const id of ['fit', 'fit-footer', 'zoom-reset', 'zoom-in', 'zoom-out']) {
    byId<HTMLButtonElement>(id).disabled = !deck;
  }
  syncPageControls();
  zoom.disabled = !deck;
  syncEditorControls();
}

async function load(source: Promise<ArrayBuffer>, filename: string, draft?: DraftInfo, fromHost = false) {
  backgrounds.close();
  const version = ++loadVersion;
  loading = true;
  objectMenu.close();
  if (slideMenu.matches(':popover-open')) slideMenu.hidePopover();
  selector.cancelGesture();
  selector.draw();
  syncEditorControls();
  byId('notice').hidden = true;
  byId('empty').hidden = true;
  byId('loading').hidden = false;
  stage.setAttribute('aria-busy', 'true');
  try {
    const [data] = await Promise.all([source, files.flush()]);
    if (version !== loadVersion) return;
    const detected = presentationFormat(data);
    const editable = detected === 'pptx' ? await readPptxDocument(data)
      : await (await import('./legacy/ppt')).readPptDocument(data);
    const result = editable.presentation;
    if (version !== loadVersion) return;
    filename = presentationName(filename, detected);
    format = detected;
    const presets = editable.source.legacy?.presets;
    for (const button of document.querySelectorAll<HTMLButtonElement>('[data-insert-shape]')) {
      button.disabled = !!presets && !presets.has(button.dataset.insertShape!);
    }
    browsing = requestedBrowse;
    syncBrowseBar();
    if (browsing) {
      selectionPane.open = false;
      sectionForm.hidden = true;
      chartTools.close();
    }
    review.sync(undefined, -1, false);
    notesSession = undefined;
    editor = new EditSession(result, editable.source, !!draft);
    deck = editor.document;
    destination = new PptxDestination();
    files.opened(editor, filename, draft);
    search.close();
    rail.reset();
    homeText.resetDocumentFonts();
    page = Math.max(0, Math.min((draft?.page ?? 0), deck.slides.length - 1));
    scale = undefined;
    paper.hidden = false;
    byId('filename').textContent = filename;
    byId('filename').title = filename;
    byId('total').textContent = String(deck.slides.length);
    byId('aspect').textContent = formatRatio(deck.width, deck.height);
    syncControls();
    populateThumbnails(deck);
    selectPage(page, !!draft);
    if (!host && !browsing && version === 1) void files.suggestRecovery();
  } catch (error) {
    if (version !== loadVersion) return;
    showError(error instanceof Error ? error.message : t('无法打开演示文稿。'));
    byId('empty').hidden = Boolean(deck);
    if (fromHost) throw error;
  } finally {
    if (version === loadVersion) {
      loading = false;
      byId('loading').hidden = true;
      stage.setAttribute('aria-busy', 'false');
      syncControls();
      selector.draw();
    }
  }
}

function openBundled(name: string, filename: string) {
  if (!confirmReplace()) return;
  if (host) {
    if (name === 'blank.pptx') void load(Promise.resolve(new Uint8Array(host.blank()).slice().buffer), filename);
    return;
  }
  const example = fetch(import.meta.env.BASE_URL + name).then((response) => {
    if (!response.ok) throw new Error(t('演示文稿暂时无法读取。'));
    return response.arrayBuffer();
  });
  void load(example, filename);
}

function openFile(documentFile: File) {
  if (confirmReplace()) void load(documentFile.arrayBuffer(), documentFile.name);
}

function confirmReplace() {
  if (masterMode || updatingDesign || saving) return false;
  inlineText.finish();
  return !editor?.dirty || files.currentSaved || window.confirm(t('当前文稿有尚未保存的更改，仍要切换文稿吗？'));
}

function changeZoom(percent: number) {
  if (!deck) return;
  scale = clampZoom(percent) / 100;
  schedulePaint();
}

function fitSlide() {
  scale = undefined;
  viewport.scrollTo(0, 0);
  schedulePaint();
}

function canEdit() {
  return allowsEditing(!!editor, browsing, loading, document.fullscreenElement === stage);
}

function editableSlide() {
  return canEdit() ? editor?.document.slides[page] : undefined;
}

function canInsertSlide() {
  return Boolean(editor?.source.legacy || editor?.source.masterPart || editor?.source.blankLayout);
}

function selectedTextShapes(slide: EditableSlide) {
  const child = selector.member;
  if (child) {
    const object = nestedShape(slide.objects[child.index], child.path);
    return object?.editableText ? [{ index: child.index, object }] : [];
  }
  return [...selector.indices].flatMap((index) => {
    const object = slide.objects[index];
    return object?.kind === 'shape' && object.editableText && editableObject(slide, object) ? [{ index, object }] : [];
  });
}

function textShapeStyles(object: SlideObject & Shape) {
  return stylesInRange(object, 0, objectText(object).length);
}

function editingSlides() {
  return Boolean(!masterMode && canEdit() && !selector.indices.size && !selector.member && !inlineText.active &&
    (rail.selected.length > 1 || thumbnails.contains(document.activeElement)));
}

function syncHomeText() {
  const slide = editableSlide();
  const active = Boolean(slide && inlineText.active);
  const selected = slide && !active ? selectedTextShapes(slide).map(({ object }) => textShapeStyles(object)) : [];
  const styles = active ? inlineText.formatState() : {
    runs: selected.flatMap((style) => style.runs), paragraphs: selected.flatMap((style) => style.paragraphs),
    boxes: selected.flatMap((style) => style.boxes),
  };
  const selectedContent = active ? inlineText.hasSelection : Boolean(slide && selector.indices.size);
  textPainter.sync(styles?.runs[0]);
  homeText.sync(styles, editingSlides()
    ? { cut: slideActions(page).delete, copy: true, paste: Boolean(editor?.slideClipboard?.length) }
    : { cut: selectedContent, copy: selectedContent, paste: active || Boolean(slide && (editor?.objectClipboard?.length || typeof navigator.clipboard?.read === 'function')) }, slide?.fontPalette);
}

function formatSelectedText(style: TextFormatting) {
  const slide = editableSlide();
  if (!slide) return;
  if (inlineText.active) {
    inlineText.format(style);
    return;
  }
  const selected = selectedTextShapes(slide);
  if (!selected.length) return;
  const objects = slide.objects.slice();
  const child = selector.member;
  for (const { index, object } of selected) {
    const edited = editObjectText(object, { ...style, start: 0, end: objectText(object).length });
    objects[index] = child ? replaceNested(objects[index], child.path, edited) : edited;
  }
  replaceCurrentSlide({ ...slide, objects }, child ? undefined : selector.indices);
}

function syncEditorControls() {
  const enabled = canEdit();
  if (!enabled) textPainter.cancel();
  const slide = editableSlide();
  const single = selector.single;
  const selected = single !== undefined ? slide?.objects[single] : undefined;
  const count = slide ? selector.indices.size : 0;
  const anyShape = Boolean(slide && [...selector.indices].some((index) => slide.objects[index]?.kind === 'shape'));
  const canPresent = !!deck && !masterMode && !loading;
  const promptSlot = enabled && slide?.design?.kind === 'layout' && selected?.kind === 'shape' && selected.placeholder
    ? selected : undefined;
  const commandState: Record<string, boolean> = {
    save: enabled && !masterMode && saving !== editor,
    download: enabled && !masterMode && saving !== editor,
    'apply-master': enabled && !!masterMode,
    'edit-prompt': !!promptSlot,
    'reset-prompt': !!promptSlot && !!objectText(promptSlot),
    'cancel-master': enabled && !!masterMode,
    'browse-mode': !!deck && !masterMode && !loading,
    'browse-find': !!deck && !loading,
    'browse-present': canPresent,
    'new-deck': !browsing && !masterMode && !updatingDesign && !saving,
    'open-example': !masterMode && !updatingDesign && !saving,
    open: !masterMode && !updatingDesign && !saving,
    present: canPresent,
    'present-start': canPresent,
    'present-footer': canPresent,
    'add-slide': enabled && canInsertSlide(),
    'duplicate-current-slide': enabled && !masterMode,
    'delete-slide': enabled && !masterMode && (deck?.slides.length ?? 0) > rail.selected.length,
    sections: enabled && !masterMode && format !== 'ppt',
    'insert-connector': enabled,
    'insert-table': enabled,
    'insert-chart': enabled,
    'insert-text': enabled,
    'home-insert-text': enabled,
    'home-insert-picture': enabled,
    'insert-picture': enabled,
    'insert-shape': enabled,
    'edit-text': enabled && (selector.member ? !!slide && !!selectedTextShapes(slide).length : selected?.kind === 'table' ? cellAt(selected) >= 0 : selected?.kind === 'shape' && Boolean(selected.editableText)),
    'delete-object': count > 0,
    'rotate-left': count > 0 || !!selector.member,
    'rotate-right': count > 0 || !!selector.member,
    'arrange-toggle': enabled,
    'toggle-selection-pane': enabled,
    'select-all-objects': Boolean(slide?.objects.some((item) => editableObject(slide, item))),
    undo: enabled && Boolean(editor?.canUndo),
    redo: enabled && Boolean(editor?.canRedo),
  };
  for (const [id, available] of Object.entries(commandState)) byId<HTMLButtonElement>(id).disabled = !available;
  if (crop.index !== undefined && (!enabled || single !== crop.index)) crop.finish(false);
  formatTools.sync(selected, count);
  tableTools.sync(single, selected);
  chartTools.sync(selected, format === 'ppt');
  review.sync(!masterMode ? deck?.slides : undefined, page, enabled && !masterMode, browsing && !loading);
  syncAlignment(count);
  search.sync(deck, enabled);
  if (count || inlineText.active) closeMasterPanes();
  levelPane.sync(slide);
  masterThemePane.sync(slide);
  footerPane.sync(slide, editor?.document);
  byId('placeholder-tools').hidden = !masterMode || slide?.design?.kind !== 'layout';
  byId<HTMLButtonElement>('insert-placeholder').disabled = !enabled;
  if (masterMode && editor) {
    for (const button of placeholderButtons) {
      const available = slide && canAddPlaceholder(slide, button.dataset.placeholder!);
      button.disabled = !enabled || !available;
      button.title = !available && button.dataset.placeholder === 'title' ? t('此版式已有标题占位符。') : '';
    }
    const root = slide?.design?.kind === 'master';
    const master = masterActions(editor.document.slides, page);
    for (const button of masterButtons) {
      const action = button.dataset.masterAction as LayoutAction;
      button.hidden = !root && action !== 'add';
      button.disabled = !enabled || !master[action];
      button.title = action === 'delete' && !master.delete ? t('无法删除正在使用或仅剩的母版。') : '';
    }
    const actions = layoutActions(editor.document.slides, page);
    for (const button of layoutButtons) {
      const action = button.dataset.layoutAction as LayoutAction;
      button.hidden = root && action !== 'add';
      button.disabled = !enabled || !actions[action];
      button.title = action === 'delete' && !actions.delete ? t('无法删除正在使用或仅剩的版式。') : '';
    }
  }
  const slideCommands = slideActions(page);
  for (const button of sectionButtons) button.disabled = !slideCommands[button.dataset.sectionAction as SectionAction];
  const actions = objectArrangements(slide);
  for (const button of arrangeButtons) button.disabled = !actions[button.dataset.arrange as ArrangeAction];
  if (!enabled && arrangeMenu.matches(':popover-open')) arrangeMenu.hidePopover();
  selectionPane.sync(slide, selector.indices, selector.member);
  byId('toggle-selection-pane').setAttribute('aria-expanded', String(!pane.hidden));
  const status = byId('selection-status');
  const label = count ? t("已选 {0} 项", count) : rail.selected.length > 1 ? t("已选 {0} 张幻灯片", rail.selected.length) : '';
  byId('duplicate-current-slide').title = t("复制所选 {0} 张幻灯片", rail.selected.length);
  byId('delete-slide').title = t("删除所选 {0} 张幻灯片", rail.selected.length);
  if (status.textContent !== label) status.textContent = label;
  paper.toggleAttribute('data-editable', enabled);
  files.sync(loading || !!masterMode || updatingDesign, !!editor && saving === editor);
  if (masterMode) byId('edit-status').textContent = t('母版编辑中');
  syncHomeText();
  homeDrawing.sync(enabled, anyShape, slide?.fontPalette);
  for (const trigger of document.querySelectorAll<HTMLButtonElement>('[data-edit-master]')) {
    trigger.disabled = !enabled || saving === editor || (!masterMode && !currentMaster());
  }
  if (browsing || document.fullscreenElement === stage) backgrounds.close();
  const targets = masterMode ? [page] : rail.targets(page);
  backgrounds.sync(deck, slide, slide && editor ? targets.map(i => editor!.document.slides[i]) : [], page, format === 'ppt');
  design.sync(deck, slide, editor?.source.layouts, enabled && saving !== editor && !!editor?.source.themeParts.length);
  syncMasterPicker();
}

function syncAlignment(count: number) {
  alignmentToggle.disabled = !count;
  if (!count && alignmentMenu.matches(':popover-open')) alignmentMenu.hidePopover();
  const toSlide = count === 1 || alignToSlide;
  for (const button of referenceButtons) {
    const slide = button.dataset.reference === 'slide';
    button.disabled = !slide && count < 2;
    button.setAttribute('aria-pressed', String(toSlide === slide));
  }
  for (const button of alignmentButtons) button.disabled = !canAlign(button.dataset.alignment as Alignment, count, toSlide);
}

function objectArrangements(slide: EditableSlide | undefined): Record<ArrangeAction, boolean> {
  const indices = selector.indices;
  const available = slide && indices.size ? availableLayerMoves(slide, indices) : { forward: false, backward: false };
  return {
    ...available, front: available.forward, back: available.backward,
    group: Boolean(slide && canGroup(slide, indices)), ungroup: Boolean(slide && canUngroup(slide, indices)),
  };
}

function replaceCurrentSlide(slide: EditableSlide, selection?: ReadonlySet<number>) {
  if (!editor || !canEdit()) return;
  const objects = followConnections(editor.document.slides[page].objects, slide.objects);
  if (objects !== slide.objects) slide = { ...slide, objects };
  editor.replaceSlide(page, slide);
  deck = editor.document;
  if (selection) selector.selectIndices(selection);
  if (slide.design?.kind === 'master') {
    thumbButtons.forEach((button, i) => {
      if (i !== page && deck?.slides[i].design?.owner === slide.design?.owner) {
        const child = button.querySelector('canvas');
        if (child) thumbnailObserver?.observe(child);
      }
    });
  }
  const preview = thumbButtons[page]?.querySelector('canvas');
  if (preview?.clientWidth && preview.clientHeight) paintSlide(preview, deck, slide, preview.clientWidth, preview.clientHeight);
  else if (preview) thumbnailObserver?.observe(preview);
  selectPage(page, false, true);
}

function insertObject(slide: EditableSlide, object: SlideObject) {
  replaceCurrentSlide({ ...slide, objects: [...slide.objects, object] }, new Set([slide.objects.length]));
  canvas.focus({ preventScroll: true });
}

function insertPresetShape(preset: ShapePreset) {
  if (!canEdit()) return;
  inlineText.finish();
  const slide = editableSlide();
  if (!slide || !deck) return;
  const length = Math.min(deck.width * 0.25, deck.height * 0.45);
  const breadth = Math.min(deck.height * 0.26, length);
  const width = verticalArrow(preset) || compactShape(preset) ? breadth : length;
  const height = verticalArrow(preset) ? length : breadth;
  const shift = (slide.objects.filter((object) => !object.origin && object.kind === 'shape').length % 5) * 10;
  const color = slide.fontPalette?.theme[4]?.color ?? '#2B579A';
  insertObject(slide, {
    kind: 'shape', name: t(shapeNames[preset]), geometry: preset, editableText: true,
    frame: { x: (deck.width - width) / 2 + shift, y: (deck.height - height) / 2 + shift, width, height, rotation: 0, flipX: false, flipY: false },
    fill: { kind: 'solid', color: '#DCE9F7' }, stroke: { color, width: 2, cap: 'butt', dash: [] },
    text: { ...emptyTextBody, anchor: 'ctr',
      paragraphs: emptyTextBody.paragraphs.map(paragraph => ({ ...paragraph, align: 'center' })) },
  });
}

function selectedFrames() {
  const slide = editableSlide();
  const frames = new Map<number, Frame>();
  for (const index of selector.indices) {
    const object = slide?.objects[index];
    if (object) frames.set(index, object.frame);
  }
  return frames;
}

function commitPhoto(index: number, original: Photo, photo: Photo) {
  const slide = editableSlide();
  if (!slide || slide.objects[index] !== original || photo === original) return;
  const objects = slide.objects.slice();
  objects[index] = photo;
  replaceCurrentSlide({ ...slide, objects }, new Set([index]));
}

function editPhoto(action: 'crop' | 'fill' | 'reset') {
  const index = selector.single;
  if (index === undefined) return;
  const photo = editableSlide()?.objects[index];
  if (!canCrop(photo)) return;
  selector.cancelGesture();
  if (action === 'crop') {
    selectTab(byId<HTMLButtonElement>('tab-format'));
    crop.start(index, photo);
  } else commitPhoto(index, photo, action === 'reset' ? resetCrop(photo) : fillCrop(photo));
}

async function insertPicture(file: File, replace = false) {
  if (!editableSlide() || !deck) return;
  inlineText.finish();
  const session = editor;
  const index = page;
  const target = selector.single;
  const slot = target === undefined ? undefined : editableSlide()?.objects[target];
  try {
    const { image, embedded } = await readPictureFile(file);
    const slide = editableSlide();
    if (session !== editor || page !== index || !slide || !deck) return;
    if (replace) {
      if (target === undefined || slot?.kind !== 'picture' || selector.single !== target) return;
      commitPhoto(target, slot, { ...slot, embedded, fill: { kind: 'image', image,
        inset: [0, 0, 0, 0], crop: centeredCrop(slot.frame, image.naturalWidth, image.naturalHeight) } });
      canvas.focus({ preventScroll: true });
      return;
    }
    if (!slide.design && target !== undefined && slot?.kind === 'shape' && slot.placeholder?.role === 'pic') {
      if (slide.objects[target] !== slot) return;
      const objects = slide.objects.slice();
      objects[target] = { kind: 'picture', linkKey: slot.linkKey, name: file.name, frame: slot.frame, placeholder: slot.placeholder,
        embedded, fill: { kind: 'image', image, inset: [0, 0, 0, 0],
          crop: centeredCrop(slot.frame, image.naturalWidth, image.naturalHeight) } };
      replaceCurrentSlide({ ...slide, objects }, new Set([target]));
      canvas.focus({ preventScroll: true });
      return;
    }
    const scale = Math.min(deck.width * 0.62 / image.naturalWidth, deck.height * 0.66 / image.naturalHeight, 1);
    const width = image.naturalWidth * scale, height = image.naturalHeight * scale;
    insertObject(slide, { kind: 'picture', name: file.name, embedded,
      frame: { x: (deck.width - width) / 2, y: (deck.height - height) / 2, width, height, rotation: 0, flipX: false, flipY: false },
      fill: { kind: 'image', image, crop: [0, 0, 0, 0], inset: [0, 0, 0, 0] },
    });
  } catch (error) {
    if (session === editor && page === index) showError(error instanceof Error ? error.message : t('无法插入图片。'));
  }
}

function styleSelectedShapes(paint: ShapePaint) {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide) return;
  const objects = slide.objects.map((object, index): SlideObject => {
    if (!selector.indices.has(index) || object.kind !== 'shape' || !editableObject(slide, object)) return object;
    const fill = paint.fill === undefined ? object.fill : paint.fill ? { kind: 'solid' as const, color: paint.fill } : undefined;
    const stroke = paint.outline === undefined ? object.stroke : paint.outline ? {
      width: 2, cap: 'butt' as const, dash: [], ...object.stroke, color: paint.outline,
    } : undefined;
    return fill === object.fill && stroke === object.stroke ? object : { ...object, fill, stroke };
  });
  if (objects.some((object, index) => object !== slide.objects[index])) replaceCurrentSlide({ ...slide, objects });
  canvas.focus({ preventScroll: true });
}

function commitText(index: number, object: SlideObject, draft: boolean) {
  const slide = editableSlide();
  if (!slide) return;
  if (draft) {
    if (index === slide.objects.length) {
      replaceCurrentSlide({ ...slide, objects: [...slide.objects, object] }, new Set([index]));
    }
    return;
  }
  const current = slide.objects[index];
  if (!current || current.kind !== object.kind || !editableObject(slide, current)) return;
  const objects = slide.objects.slice();
  objects[index] = object;
  replaceCurrentSlide({ ...slide, objects });
}

function moveObjects(indices: ReadonlySet<number>, offset: Point) {
  const slide = editableSlide();
  if (!slide || !indices.size || (!offset[0] && !offset[1])) return;
  const objects = slide.objects.map((object, index) => indices.has(index) ? displaceObject(object, offset) : object);
  replaceCurrentSlide({ ...slide, objects });
}

function transformObjects(frames: ReadonlyMap<number, Frame>) {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide) return;
  const objects = slide.objects.map((object, index) => frames.has(index) ? objectWithFrame(object, frames.get(index)!) : object);
  if (objects.some((object, index) => object !== slide.objects[index])) replaceCurrentSlide({ ...slide, objects });
}

function arrangeObjects(action: ArrangeAction) {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide) return;
  selector.cancelGesture();
  const indices = selector.indices;
  const result = action === 'group' ? groupObjects(slide, indices)
    : action === 'ungroup' ? ungroupObjects(slide, indices) : moveLayers(slide, indices, action);
  if (!result) return;
  replaceCurrentSlide({ ...slide, objects: result.objects }, result.selection);
  canvas.focus({ preventScroll: true });
}

function deleteObjects() {
  inlineText.finish();
  const slide = editableSlide();
  const indices = selector.indices;
  if (!slide || !indices.size) return;
  selector.clear();
  replaceCurrentSlide({ ...slide, objects: slide.objects.filter((_, index) => !indices.has(index)) });
  canvas.focus({ preventScroll: true });
}

function selectedObjectCopies(slide: EditableSlide) {
  return slide.objects.flatMap((object, index) => selector.indices.has(index) && editableObject(slide, object)
    ? [slide.design && object.placeholder ? object : copySlideObject(object, slide.source?.part)] : []);
}

function pasteObjects(copies: SlideObject[], offset: number, point?: Point) {
  const slide = editableSlide();
  if (!slide || !deck || !copies.length) return;
  const bounds = selectionFrame(copies.map((object) => object.frame));
  const delta: Point = point && bounds ? [
    Math.max(0, Math.min(point[0], deck.width - bounds.width)) - bounds.x,
    Math.max(0, Math.min(point[1], deck.height - bounds.height)) - bounds.y,
  ] : [offset, offset];
  const items: SlideObject[] = [];
  for (const object of copies) {
    if (!object.placeholder) items.push(displaceObject(copySlideObject(object), delta));
    else {
      const slot = pasteLayoutPlaceholder({ ...slide, objects: [...slide.objects, ...items] }, object, deck);
      if (slot) items.push(displaceObject(slot, delta));
    }
  }
  if (!items.length) return;
  const pasted = relinkCopies(items);
  const selection = new Set(pasted.map((_, index) => slide.objects.length + index));
  replaceCurrentSlide({ ...slide, objects: [...slide.objects, ...pasted] }, selection);
  canvas.focus({ preventScroll: true });
}

let clipMarker = '';
function pastePlainText(value: string) {
  const slide = editableSlide();
  const text = value.replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  if (slide && deck && text) insertObject(slide, editObjectText(createTextBox(deck, slide), { start: 0, end: 0, text }));
}

async function pasteSystem(point?: Point) {
  const slide = editableSlide();
  if (!slide) return;
  try {
    const items = await navigator.clipboard.read();
    for (const item of items) {
      const type = item.types.find(t => t === 'image/png' || t === 'image/jpeg');
      if (!type) continue;
      const file = new File([await item.getType(type)], type === 'image/png' ? 'image.png' : 'image.jpg', { type });
      if (editableSlide() === slide) await insertPicture(file);
      return;
    }
    for (const item of items) {
      if (item.types.includes('text/html') && clipMarker && editor?.objectClipboard?.length &&
          (await (await item.getType('text/html')).text()).includes(clipMarker)) break;
      if (item.types.includes('text/plain')) {
        const text = await (await item.getType('text/plain')).text();
        if (editableSlide() === slide) pastePlainText(text);
        return;
      }
    }
  } catch { /* Browsers may only allow reading through the paste event. */ }
  if (editableSlide() === slide && !objectClipboard('paste', point)) showError(t('请在画布上按 Ctrl/⌘ + V 粘贴。'));
}

function canvasClipboard(event: ClipboardEvent) {
  if (!canEdit() || event.defaultPrevented || !event.clipboardData || inlineText.active ||
    !(event.target instanceof Node) || (event.target instanceof Element &&
      event.target.closest('input, textarea, select, [contenteditable=true], dialog')) ||
    !(paper.contains(event.target) || pane.contains(event.target) || event.target === document.body)) return;
  const data = event.clipboardData;
  if (event.type === 'paste') {
    const file = Array.from(data.files).find(f => /^image\/(png|jpeg)$/.test(f.type));
    if (file) void insertPicture(file);
    else if (clipMarker && editor?.objectClipboard?.length && data.getData('text/html').includes(clipMarker)) objectClipboard('paste');
    else if (data.getData('text/plain')) pastePlainText(data.getData('text/plain'));
    else if (!objectClipboard('paste')) return;
  } else if (!objectClipboard(event.type === 'cut' ? 'cut' : 'copy', undefined, data)) return;
  event.preventDefault();
}
for (const type of ['copy', 'cut', 'paste'] as const) document.addEventListener(type, canvasClipboard);

function objectClipboard(action: 'cut' | 'copy' | 'paste' | 'duplicate', point?: Point, data?: DataTransfer) {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide || !editor) return false;
  if (action === 'paste') {
    if (!editor.objectClipboard?.length) return false;
    pasteObjects(editor.objectClipboard, (++editor.objectPasteCount % 8) * 16, point);
  } else {
    const copies = selectedObjectCopies(slide);
    if (!copies.length) return false;
    if (action === 'duplicate') pasteObjects(copies, 16);
    else {
      editor.objectClipboard = copies;
      clipMarker = 'owl-' + newGuid().slice(1, -1);
      const text = copies.map(o => o.kind === 'shape' ? objectText(o) : o.layerName || o.name || '').join('\n');
      const span = document.createElement('span');
      span.dataset.owl = clipMarker;
      span.textContent = text || '\u200b';
      if (data) {
        data.setData('text/plain', text);
        data.setData('text/html', span.outerHTML);
      } else if (navigator.clipboard?.write && typeof ClipboardItem !== 'undefined') {
        void navigator.clipboard.write([new ClipboardItem({
          'text/plain': new Blob([text], { type: 'text/plain' }),
          'text/html': new Blob([span.outerHTML], { type: 'text/html' }),
        })]).catch(() => { /* The in-document clipboard remains available. */ });
      }
      editor.objectPasteCount = action === 'cut' ? -1 : 0;
      if (action === 'cut') deleteObjects();
      else syncHomeText();
    }
  }
  return true;
}

function runObjectAction(action: ObjectAction) {
  const slide = editableSlide();
  if (!slide) return;
  switch (action) {
    case 'cut': case 'copy': case 'paste': case 'duplicate':
      if (action === 'paste') void pasteSystem(objectPastePoint);
      else objectClipboard(action);
      break;
    case 'background': openBackground(); break;
    case 'edit':
      if (selector.single !== undefined) beginText(selector.single);
      break;
    case 'delete': deleteObjects(); break;
    case 'format':
      selectTab(byId<HTMLButtonElement>('tab-format'));
      byId<HTMLInputElement>('format-x').select();
      break;
    case 'replace': replacementFile.click(); break;
    case 'crop': editPhoto('crop'); break;
    case 'flip-x': case 'flip-y':
      selector.cancelGesture();
      transformObjects(flipFrames(selectedFrames(), action === 'flip-x'));
      break;
    case 'rotate-left': selector.rotate(-Math.PI / 2); break;
    case 'rotate-right': selector.rotate(Math.PI / 2); break;
    case 'text-box': beginText(-1); break;
    case 'select-all': selector.selectAll(); break;
    case 'pane':
      search.close();
      chartTools.close();
      review.closeComments();
      closeMasterPanes();
      selectionPane.open = true;
      syncEditorControls();
      (pane.querySelector<HTMLElement>('[data-selected] .selection-label') ?? pane.querySelector<HTMLElement>('.selection-label'))
        ?.focus({ preventScroll: true });
      break;
    default: arrangeObjects(action);
  }
}

function openObjectMenu(x: number, y: number, anchor: HTMLElement, index?: number, point?: Point) {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide) return;
  selector.cancelGesture();
  if (index === -1) selector.clear();
  else if (index !== undefined && !selector.indices.has(index)) selector.select(index);
  const selected = Boolean(selector.indices.size);
  const single = selector.single;
  const object = single === undefined ? undefined : slide.objects[single];
  objectPastePoint = selected ? undefined : point;
  objectMenu.open(x, y, anchor, selected, {
    ...objectArrangements(slide),
    cut: selected, copy: selected, paste: Boolean(editor?.objectClipboard?.length || typeof navigator.clipboard?.read === 'function'), duplicate: selected, delete: selected,
    format: selected, 'flip-x': selected, 'flip-y': selected, replace: object?.kind === 'picture', crop: canCrop(object),
    'rotate-left': selected, 'rotate-right': selected, edit: object?.kind === 'table' ? cellAt(object) >= 0 : object?.kind === 'shape' && Boolean(object.editableText),
    background: true, 'text-box': true, 'select-all': slide.objects.some((item) => editableObject(slide, item)), pane: true,
  });
}

function openPaneObjectMenu(event: MouseEvent | KeyboardEvent, index: number, anchor: HTMLElement) {
  if (!canEdit()) return;
  const bounds = anchor.getBoundingClientRect();
  const mouse = event instanceof MouseEvent;
  openObjectMenu(mouse ? event.clientX : bounds.right, mouse ? event.clientY : bounds.top, anchor, index);
  event.preventDefault();
  event.stopPropagation();
}

function refreshDocument(index: number, preserveSelection = false, selection?: number[]) {
  if (!editor) return;
  deck = editor.document;
  byId('total').textContent = String(deck.slides.length);
  populateThumbnails(deck);
  selectPage(index, true, preserveSelection, selection);
}

function slideActions(index: number | undefined): Record<SlideAction, boolean> {
  const count = deck?.slides.length ?? 0;
  const hasSlide = index !== undefined && index >= 0 && index < count;
  const edit = hasSlide && canEdit() && !masterMode;
  const indices = hasSlide ? rail.targets(index) : [];
  const section = hasSlide && deck?.slides[index].section;
  return {
    background: edit, add: canEdit() && canInsertSlide(), duplicate: edit, delete: edit && count > indices.length,
    cut: edit && count > indices.length, copy: edit, paste: canEdit() && Boolean(editor?.slideClipboard?.length),
    up: edit && indices[0] > 0, down: edit && indices.at(-1)! < count - 1, hide: edit, present: hasSlide && !loading && !masterMode,
    'add-section': edit && format !== 'ppt' && (!section || deck?.slides[index - 1]?.section?.id === section.id),
    'rename-section': edit && Boolean(section), 'remove-section': edit && Boolean(section),
    'remove-sections': edit && Boolean(section),
  };
}

function syncMasterPicker() {
  const session = editor;
  const layouts = session?.source.layouts ?? [];
  const owners = new Map(layouts.map(l => [l.masterPart, l.masterName]));
  masterPicker.hidden = !!masterMode || owners.size < 2;
  byId('master-name').hidden = !masterPicker.hidden;
  if (masterPicker.hidden || !session) return;
  masterPicker.disabled = !canEdit() || !!saving;
  const targets = rail.targets(page);
  masterPicker.title = t('切换所选 {0} 张幻灯片的母版', targets.length);
  const selected = new Set(targets.map(i => {
    const part = session.document.slides[i]?.layoutPart;
    return layouts.find(l => l.part === part)?.masterPart ?? session.source.masterPart;
  }));
  const options = [...owners].map(([part, name], i) => new Option((i + 1) + ' · ' + name, part));
  if (selected.size > 1) {
    const mixed = new Option(t('多套母版'), '');
    mixed.disabled = true;
    options.unshift(mixed);
  }
  masterPicker.replaceChildren(...options);
  masterPicker.value = selected.size === 1 ? [...selected][0] ?? '' : '';
}

masterPicker.onchange = () => {
  const owner = masterPicker.value;
  if (!owner || !editor) return;
  const layouts = editor.source.layouts;
  void switchLayouts(current => current?.masterPart === owner ? undefined : correspondingLayout(layouts, owner, current));
};

// Resolve inherited styles through the normal package reader. Commit all selected pages as one undo step.
async function switchLayouts(target: (current?: SlideLayout) => SlideLayout | undefined) {
  if (!editor || masterMode || !canEdit() || saving) return;
  inlineText.finish();
  crop.finish(true);
  selector.cancelGesture();
  const session = editor, index = page, selected = rail.targets(page);
  const slides = session.document.slides.slice();
  const changes = new Map<number, string>();
  for (const i of selected) {
    const current = session.source.layouts.find(l => l.part === slides[i].layoutPart);
    const next = target(current);
    if (!next) continue;
    slides[i] = applyLayout(slides[i], next);
    changes.set(i, next.part);
  }
  if (!changes.size) return;
  loading = updatingDesign = true;
  byId('loading').hidden = false;
  byId('notice').hidden = true;
  stage.setAttribute('aria-busy', 'true');
  syncControls();
  try {
    const { writePptx } = await import('./pptx-write');
    const blob = await writePptx({ ...session.document, slides }, session.source);
    const result = await readPptxDocument(await blob.arrayBuffer());
    for (const [i, part] of changes) {
      if (result.source.slides[i]?.original.layoutPart !== part) throw new Error(t('无法切换幻灯片母版。'));
    }
    session.rebase(index, result.source);
    homeText.resetDocumentFonts();
    refreshDocument(index, false, selected);
  } catch (error) {
    showError(error instanceof Error ? error.message : t('无法切换幻灯片母版。'));
  } finally {
    loading = updatingDesign = false;
    byId('loading').hidden = true;
    stage.setAttribute('aria-busy', 'false');
    syncControls();
    selector.draw();
  }
}

function chooseLayout(layout: SlideLayout, insert: boolean) {
  if (!editor || !canEdit() || !editor.source.layouts.includes(layout)) return;
  if (!insert && (rail.targets(page).length > 1 || currentMaster() !== layout.masterPart)) {
    void switchLayouts(() => layout);
    return;
  }
  inlineText.finish();
  const slides = editor.document.slides.slice();
  if (insert) slides.splice(page + 1, 0, { ...slideFromLayout(layout), section: slides[page].section });
  else slides[page] = applyLayout(slides[page], layout);
  editor.apply(page, slides);
  refreshDocument(insert ? page + 1 : page);
  canvas.focus({ preventScroll: true });
}

function currentMaster() {
  const part = editor?.document.slides[page]?.layoutPart;
  return editor?.source.layouts.find(layout => layout.part === part)?.masterPart ?? editor?.source.masterPart;
}

function showDesignSession(session: EditSession, index: number) {
  editor = session;
  rail.reset();
  homeText.resetDocumentFonts();
  refreshDocument(index);
  canvas.focus({ preventScroll: true });
}

// A master draft has its own history. Only commit the parent after the edited package fully reopens.
async function updateDesign(action: 'enter' | 'apply' | 'cancel' | ThemePreset) {
  if (!editor || !canEdit() || saving === editor) return;
  if (action === 'apply' && masterMode && !sectionForm.hidden) {
    sectionForm.requestSubmit();
    if (!sectionForm.hidden) return;
  }
  inlineText.finish();
  crop.finish(action !== 'cancel');
  selector.cancelGesture();
  search.close();
  const session = editor;
  const parent = masterMode?.parent ?? editor;
  const index = masterMode?.page ?? page;
  const part = currentMaster();
  const returnTab = ribbonTabs.find(button => button.getAttribute('aria-selected') === 'true');
  loading = updatingDesign = true;
  byId('loading').hidden = false;
  byId('notice').hidden = true;
  stage.setAttribute('aria-busy', 'true');
  syncControls();
  try {
    if (action === 'enter') {
      if (!part || masterMode) return;
      const source = await readMasterSource(parent.source, part, parent.document.slides);
      masterMode = { parent, page: index, tab: returnTab ?? byId('tab-design'), thumbnailsVisible: showThumbnails.checked };
      if (!showThumbnails.checked) showThumbnails.click();
      design.setMasterMode(true);
      showDesignSession(new EditSession(parent.document, source), source.slides.findIndex(s => s.part === part));
      selectTab(byId('tab-design'));
      byId('panel-design').scrollLeft = 0;
      return;
    }
    if (typeof action === 'string' ? !masterMode : !!masterMode) return;
    if (typeof action !== 'string' || (action === 'apply' && session.dirty)) {
      const { writePptx } = await import('./pptx-write');
      const edit = typeof action === 'string' ? { master: session } : { theme: action };
      // Work on a snapshot so errors and cancellation cannot alter the parent.
      const doc = masterMode ? { ...parent.document,
        slides: clearLinkedBackgrounds(
          syncLayoutPlaceholders(parent.document.slides, session.document.slides, parent.source.blankLayout),
          parent.source, session.document.slides) } : parent.document;
      const blob = await writePptx(doc, parent.source, edit);
      const result = await readPptxDocument(await blob.arrayBuffer());
      if (masterMode) {
        // The normal reader can skip damaged unused layouts. Reject a partial master commit.
        for (const master of session.document.slides.filter(s => s.design?.kind === 'master')) {
          const owner = master.design!.owner;
          const expected = session.document.slides.filter(s => s.design?.kind === 'layout' && s.design.owner === owner);
          const actual = result.source.layouts.filter(l => l.masterPart === owner);
          if (actual.length < expected.length) throw new Error(t('无法保存幻灯片母版。'));
        }
      }
      parent.rebase(index, result.source);
    }
    const tab = masterMode?.tab;
    if (masterMode) {
      if (showThumbnails.checked !== masterMode.thumbnailsVisible) showThumbnails.click();
      masterMode = undefined;
      design.setMasterMode(false);
    }
    showDesignSession(parent, index);
    if (action === 'apply' && parent.dirty) files.feedback(t('母版已应用，请保存文稿。'));
    if (tab) selectTab(tab);
  } catch (error) {
    showError(error instanceof Error ? error.message : t('应用设计失败。'));
  } finally {
    loading = updatingDesign = false;
    byId('loading').hidden = true;
    stage.setAttribute('aria-busy', 'false');
    syncControls();
    selector.draw();
  }
}

for (const button of document.querySelectorAll('[data-edit-master]')) {
  button.addEventListener('click', () => void updateDesign(masterMode ? 'apply' : 'enter'));
}
byId('apply-master').addEventListener('click', () => void updateDesign('apply'));
byId('cancel-master').addEventListener('click', () => void updateDesign('cancel'));

byId<HTMLInputElement>('follow-master').onchange = event => {
  if (!masterMode || !editor || !canEdit()) return;
  inlineText.finish();
  editor.apply(page, toggleMasterFollow(editor.document.slides, page, (event.target as HTMLInputElement).checked));
  refreshDocument(page, true);
};

function runLayoutAction(action: LayoutAction, master = false, name?: string) {
  if (layoutMenu.matches(':popover-open')) layoutMenu.hidePopover();
  const actions = master ? masterActions : layoutActions;
  if (!masterMode || !editor || !canEdit() || !actions(editor.document.slides, page)[action]) return;
  inlineText.finish();
  const slide = editor.document.slides[page];
  if (action === 'rename' && name === undefined) {
    if (!showThumbnails.checked) showThumbnails.click();
    sectionForm.hidden = false;
    byId('section-label').textContent = master ? t('重命名母版') : t('重命名版式');
    sectionInput.value = slide.name;
    sectionInput.focus();
    sectionInput.select();
    sectionForm.onsubmit = event => {
      event.preventDefault();
      if (sectionInput.value.trim()) runLayoutAction('rename', master, sectionInput.value.trim());
    };
    return;
  }
  if (action === 'rename' && name === slide.name) return byId('cancel-section').click();
  const change = master
    ? changeMasterTree(editor.document.slides, page, action, editor.source, editor.document, name)
    : changeLayoutTree(editor.document.slides, page, action, name);
  if (!change) {
    if (action === 'rename') {
      showError(master ? t('母版名称已存在。') : t('版式名称已存在。'));
      sectionInput.select();
    }
    return;
  }
  byId('notice').hidden = true;
  editor.apply(page, change.slides);
  refreshDocument(change.index);
  thumbButtons[page]?.focus({ preventScroll: true });
}

byId('edit-prompt').onclick = () => {
  if (masterMode && selector.single !== undefined) beginText(selector.single);
};
byId('reset-prompt').onclick = () => {
  inlineText.finish();
  const slide = editableSlide(), index = selector.single;
  if (slide?.design?.kind !== 'layout' || index === undefined) return;
  const slot = slide.objects[index];
  if (slot?.kind !== 'shape' || !slot.placeholder) return;
  commitText(index, editObjectText(slot, { start: 0, end: objectText(slot).length, text: '' }), false);
  canvas.focus({ preventScroll: true });
};

bindRibbonPopover(byId('insert-placeholder'), placeholderMenu);
for (const button of placeholderButtons) {
  button.onclick = () => {
    placeholderMenu.hidePopover();
    inlineText.finish();
    const slide = editableSlide();
    if (!canEdit() || !deck || !slide || !masterMode) return;
    const slot = createLayoutPlaceholder(slide, button.dataset.placeholder as LayoutRole, deck);
    if (slot) insertObject(slide, slot);
  };
}

for (const button of masterButtons) {
  button.onclick = () => runLayoutAction(button.dataset.masterAction as LayoutAction, true);
}
for (const button of layoutButtons) {
  button.onclick = () => runLayoutAction(button.dataset.layoutAction as LayoutAction);
}

function openLayoutMenu(index: number, x: number, y: number) {
  if (!masterMode || !canEdit()) return;
  selectPage(index);
  thumbButtons[index]?.focus({ preventScroll: true });
  layoutMenu.showPopover();
  layoutMenu.style.left = Math.max(4, Math.min(x, innerWidth - layoutMenu.offsetWidth - 6)) + 'px';
  layoutMenu.style.top = Math.max(4, Math.min(y, innerHeight - layoutMenu.offsetHeight - 6)) + 'px';
  layoutMenu.querySelector<HTMLButtonElement>('button:enabled:not([hidden])')?.focus({ preventScroll: true });
}
layoutMenu.onkeydown = event => {
  event.stopPropagation();
  if (!['ArrowDown', 'ArrowUp'].includes(event.key)) return;
  event.preventDefault();
  const buttons = Array.from(layoutMenu.querySelectorAll<HTMLButtonElement>('button:enabled:not([hidden])'));
  const i = buttons.indexOf(document.activeElement as HTMLButtonElement);
  buttons[(i + (event.key === 'ArrowDown' ? 1 : -1) + buttons.length) % buttons.length]?.focus();
};

function openBackground() {
  if (!canEdit()) return;
  crop.finish(true);
  review.closeComments();
  prepareMasterPane();
  backgrounds.show();
  syncEditorControls();
}
byId('format-background').onclick = () => backgrounds.open ? backgrounds.close() : openBackground();
byId('quick-picture').onclick = () => {
  openBackground();
  backgroundFile.click();
};
const backgroundFile = byId<HTMLInputElement>('background-file');
byId('picture-bg').onclick = () => backgroundFile.click();
backgroundFile.onchange = () => {
  const file = backgroundFile.files?.[0];
  backgroundFile.value = '';
  if (!file || !editableSlide() || !deck) return;
  const size = deck;
  void uploadBackground(readPictureFile(file).then(picture => ({
    kind: 'image', ...picture, ...backgroundPlacement(size, picture.image, 'cover')
  })));
};
async function uploadBackground(pending: Promise<Extract<SlideBackground, { kind: 'image' }>>) {
  inlineText.finish();
  const target = editableSlide();
  const version = loadVersion;
  loading = true;
  stage.setAttribute('aria-busy', 'true');
  byId('notice').hidden = true;
  syncControls();
  try {
    const picture = await pending;
    if (version !== loadVersion) return;
    loading = false;
    if (target && target === editableSlide()) changeBackground(picture, false);
  } catch (error) {
    if (version === loadVersion) showError(error instanceof Error ? error.message : t('无法读取所选图片。'));
  } finally {
    if (version === loadVersion) {
      loading = false;
      stage.setAttribute('aria-busy', 'false');
      syncControls();
    }
  }
}

function changeBackground(color: SlideBackground, all: boolean) {
  editBackground(all, slide => {
    if (slide.design?.kind === 'layout') return withBackground({ ...slide, suspendedBackground: undefined }, color);
    if (masterMode && color === null && slide.source) {
      const original = slide.source.original;
      return { ...slide, background: original.background, customBackground: original.customBackground, backgroundOverride: undefined };
    }
    return withBackground(slide, color, editor?.source.layouts.find(item => item.part === slide.layoutPart));
  });
}

function editBackground(all: boolean, change: (slide: EditableSlide) => EditableSlide) {
  if (!editor || !canEdit() || (all && masterMode)) return;
  inlineText.finish();
  const selected = masterMode ? [page] : rail.targets(page);
  const targets = new Set(selected);
  const slides = editor.document.slides.map((slide, index) => all || targets.has(index) ? change(slide) : slide);
  editor.apply(page, slides);
  refreshDocument(page, true, selected);
}

function applySlides(change?: SlideChange) {
  if (!editor || masterMode || !canEdit() || !change) return;
  editor.apply(page, change.slides);
  refreshDocument(change.selected[0], false, change.selected);
  thumbButtons[page]?.focus({ preventScroll: true });
}

function runSection(action: SectionAction, index: number) {
  if (!editor || !slideActions(index)[action]) return;
  const slides = editor.document.slides;
  const commit = (name?: string) => {
    sectionForm.hidden = true;
    if (slides !== editor?.document.slides) return;
    const updated = changeSection(slides, index, action, name);
    if (updated !== slides) applySlides({ slides: updated, selected: [index] });
  };
  if (action === 'remove-section' || action === 'remove-sections') return commit();
  byId('rail').hidden = false;
  byId<HTMLInputElement>('toggle-thumbnails').checked = true;
  search.close();
  sectionForm.hidden = false;
  byId('section-label').textContent = action === 'add-section' ? t('添加节') : t('重命名节');
  sectionInput.value = action === 'add-section' ? t('未命名节') : slides[index].section!.name;
  sectionInput.focus();
  sectionInput.select();
  sectionForm.onsubmit = event => {
    event.preventDefault();
    if (sectionInput.value.trim()) commit(sectionInput.value);
  };
}

function changeSlides(action: Exclude<SlideAction, 'present' | 'background'>, index = page) {
  if (!editor || !slideActions(index)[action]) return;
  inlineText.finish();
  const slides = editor.document.slides;
  const indices = rail.targets(index);
  const last = indices.at(-1)!;
  switch (action) {
    case 'add': {
      const slide = slides[index];
      const { layouts, blankLayout } = editor.source;
      const active = layouts.find(item => item.part === slide.layoutPart);
      const blank = layouts.find(item => item.masterPart === active?.masterPart && item.type === 'blank')
        ?? layouts.find(item => item.part === blankLayout);
      const next = slides.slice();
      const inserted = blank ? slideFromLayout(blank) :
        { name: t('空白幻灯片'), commentsLocked: !!editor.source.legacy, fontPalette: slide.fontPalette, objects: [], omitted: 0 };
      next.splice(index + 1, 0, { ...inserted, section: slide.section });
      return applySlides({ slides: next, selected: [index + 1] });
    }
    case 'up': case 'down': return applySlides(stepSlides(slides, indices, action === 'up' ? -1 : 1));
    case 'copy': case 'cut':
      editor.slideClipboard = indices.map(i => slides[i]);
      if (action === 'cut') return applySlides(deleteSlides(slides, indices));
      syncHomeText();
      return;
    case 'paste': return applySlides(insertCopies(slides, last, editor.slideClipboard!));
    case 'duplicate': return applySlides(insertCopies(slides, last, indices.map(i => slides[i])));
    case 'delete': return applySlides(deleteSlides(slides, indices));
    case 'hide': {
      const hidden = !indices.every(i => slides[i].hidden);
      const next = slides.slice();
      for (const i of indices) next[i] = { ...slides[i], hidden };
      return applySlides({ slides: next, selected: indices });
    }
    default: runSection(action, index);
  }
}

function openSlideMenu(x: number, y: number, index: number | undefined) {
  const actions = slideActions(index);
  if (browsing || loading || !Object.values(actions).some(Boolean)) return false;
  if (slideMenu.matches(':popover-open')) slideMenu.hidePopover();
  if (index !== undefined) {
    selectPage(index, false, false, rail.targets(index));
    thumbButtons[index]?.focus({ preventScroll: true });
  }
  slideMenuIndex = index;
  slideMenu.querySelector<HTMLElement>('.slide-menu-current')!.hidden = index === undefined;
  byId('slide-menu-visibility').textContent = rail.selected.every(i => deck?.slides[i]?.hidden) ? t('取消隐藏幻灯片') : t('隐藏幻灯片');
  for (const button of slideMenuButtons) button.disabled = !actions[button.dataset.slideAction as SlideAction];
  slideMenu.showPopover();
  const { width, height } = slideMenu.getBoundingClientRect();
  slideMenu.style.left = `${Math.max(8, Math.min(x, window.innerWidth - width - 8))}px`;
  slideMenu.style.top = `${Math.max(8, Math.min(y, window.innerHeight - height - 8))}px`;
  slideMenuButtons.find((button) => !button.disabled && !button.closest('[hidden]'))?.focus({ preventScroll: true });
  return true;
}

function changeHistory(redo: boolean) {
  if (!editor || !canEdit()) return;
  const railFocused = thumbnails.contains(document.activeElement);
  const source = editor.source;
  const index = redo ? editor.redo(page) : editor.undo(page);
  if (index === undefined) return;
  if (source !== editor.source) homeText.resetDocumentFonts();
  const textIndex = inlineText.index;
  const keepEditing = textIndex !== undefined && index === page && inlineText.restore(editor.document.slides[index]?.objects[textIndex]);
  if (!keepEditing) inlineText.finish();
  const keepTable = selector.single !== undefined && index === page &&
    tableTools.retainsSelection(editor.document.slides[index]?.objects[selector.single]);
  const keepChart = selector.single !== undefined && index === page &&
    chartTools.retainsSelection(editor.document.slides[index]?.objects[selector.single]);
  const slot = masterMode && selector.single !== undefined && index === page
    ? deck?.slides[page].objects[selector.single]?.placeholder : undefined;
  const keepSlot = !!slot && selector.single !== undefined &&
    editor.document.slides[index]?.objects[selector.single]?.placeholder === slot;
  refreshDocument(index, keepEditing || keepTable || keepChart || keepSlot);
  if (railFocused) thumbButtons[index]?.focus({ preventScroll: true });
  if (textIndex !== undefined && !keepEditing) canvas.focus({ preventScroll: true });
}

function beginText(index: number, point?: Point) {
  if (!canEdit()) return;
  if (inlineText.active && inlineText.index === index) return;
  inlineText.finish();
  const slide = editableSlide();
  if (!slide || !deck) return;
  selector.cancelGesture();
  if (index < 0) {
    selector.clear();
    inlineText.begin(slide.objects.length, createTextBox(deck, slide), true);
  } else {
    const object = slide.objects[index];
    if (!object || !editableObject(slide, object)) return;
    if (object.kind === 'group' && (point || selector.member)) {
      if (selector.member) inlineText.beginGroup(index, object, selector.member.path, point);
      else inlineText.beginGroup(index, object, [], point);
      return;
    }
    if (object.kind === 'picture') {
      if (canCrop(object)) editPhoto('crop');
      else selectTab(byId<HTMLButtonElement>('tab-format'));
      return;
    }
    if (object?.kind === 'chart') {
      chartTools.open();
      return;
    }
    if (object?.kind === 'table') {
      selectTab(byId('tab-home'));
      const position = point ? cellAt(object, point) : tableTools.position;
      if (object.cells[position]?.editableText) inlineText.beginCell(index, object, position, point);
      return;
    }
    if (!slide.design && object?.kind === 'shape' && object.placeholder?.role === 'pic') {
      pictureFile.click();
      return;
    }
    if (object?.kind === 'shape' && object.editableText) inlineText.begin(index, object, false, point);
  }
}

function handleObjectKey(event: KeyboardEvent) {
  const child = selector.member;
  if (event.key === 'Escape') {
    if (!selector.cancelGesture()) {
      if (child) selector.select(child.index);
      else selector.clear();
    }
  } else if (event.key === 'Delete' || event.key === 'Backspace') {
    if (!child) deleteObjects();
  }
  else if (event.key === 'Enter' || event.key === 'F2') {
    if (child) beginText(child.index);
    else if (selector.single !== undefined) beginText(selector.single);
  } else {
    const step = event.shiftKey ? 10 : 1;
    const moves: Record<string, Point> = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] };
    if (!Object.hasOwn(moves, event.key)) return false;
    selector.cancelGesture();
    selector.nudge(moves[event.key]);
  }
  event.preventDefault();
  return true;
}

async function makePresentation(snapshot: EditablePresentation, source: EditSession['source'], name: string) {
  const blob = await writePresentation(snapshot, source);
  return new File([blob], name, { type: blob.type });
}

async function savePresentation(mode: 'save' | 'saveAs' | 'copy' = 'save', asName?: string): Promise<boolean> {
  if (!editor || !canEdit() || masterMode) throw new Error('Open an editable presentation and close Slide Master before saving.');
  if (saving) throw new Error('A save is already in progress.');
  if (document.activeElement instanceof HTMLInputElement) document.activeElement.blur();
  inlineText.finish();
  crop.finish(true);
  const session = editor;
  const { document: snapshot, source } = session;
  const name = (asName || exportName(byId('filename').textContent ?? '')) + (source.legacy ? '.ppt' : '.pptx');
  const makeFile = () => makePresentation(snapshot, source, name);
  const copy = mode === 'copy';
  // Keep the snapshot reachable by Undo if more notes arrive during the write.
  if (!copy) notesSession = undefined;
  const target = destination;
  const onSave = host?.options.onSave;
  const picker = browserPicker();
  byId('notice').hidden = true;
  saving = session;
  syncEditorControls();
  try {
    let downloaded = false;
    if (!copy && onSave) {
      await onSave(await makeFile());
    } else if (!copy && picker) {
      const written = mode === 'saveAs' ? await target.writeAs(name, makeFile, picker)
        : await target.write(name, makeFile, picker);
      if (!written) return false;
    } else {
      downloadBlob(await makeFile(), name);
      downloaded = true;
    }
    // Downloading a copy does not update an existing file or the host's stored document.
    if (!downloaded) {
      session.saved = snapshot;
      if (editor === session) files.saved(onSave ? undefined : target.name);
    } else if (editor === session) files.feedback(t('下载已开始'));
    return true;
  } finally {
    saving = undefined;
    syncEditorControls();
  }
}

function saveFromUI(saveAs = false) {
  if (masterMode) {
    if (window.confirm(t('需要先应用母版并返回幻灯片，再保存文稿。现在应用并返回吗？'))) void updateDesign('apply');
    return;
  }
  if (!canEdit() || saving) return;
  void savePresentation(saveAs ? 'saveAs' : 'save').catch(error => {
    if (!host?.options.onSave && error instanceof DOMException && ['NotAllowedError', 'SecurityError'].includes(error.name)) {
      showError(t('文件写入权限已失效，请重新选择文件或下载副本。'));
      return;
    }
    const fallback = t('保存失败，请重试或下载副本。');
    showError(error instanceof Error && error.message ? fallback + ' ' + error.message : fallback);
  });
}

async function download(asName?: string) {
  if (!canEdit() || masterMode || saving) return;
  try {
    await savePresentation('copy', asName);
  } catch (error) {
    showError(error instanceof Error ? error.message : t('无法生成演示文稿文件。'));
  }
}

// Capture once, before notes, inline text and chart cells handle their local shortcuts.
document.addEventListener('keydown', event => {
  if (event.defaultPrevented || event.isComposing || event.altKey || !(event.ctrlKey || event.metaKey) ||
      event.key.toLowerCase() !== 's' || !canEdit()) return;
  event.preventDefault();
  event.stopPropagation();
  if (event.repeat) return;
  if (byId('file-menu').matches(':popover-open')) byId('file-menu').hidePopover();
  saveFromUI();
}, true);

const connectorMenu = byId('connector-menu');
bindRibbonPopover(byId('insert-connector'), connectorMenu);
for (const choice of connectorMenu.querySelectorAll<HTMLButtonElement>('[data-connector]')) {
  choice.onclick = () => {
    connectorMenu.hidePopover();
    inlineText.finish();
    const slide = editableSlide();
    if (!slide || !deck) return;
    const objects = withKeys(slide.objects);
    const targets = [...selector.indices].map(index => objects[index]);
    const line = createConnector(deck, targets, choice.dataset.connector as ConnectorType, choice.hasAttribute('data-arrow'));
    insertObject({ ...slide, objects }, line);
  };
}

byId('insert-chart').onclick = () => {
  inlineText.finish();
  const slide = editableSlide();
  if (!slide || !deck) return;
  insertObject(slide, createChart(deck));
  chartTools.open();
};

const tableMenu = byId<HTMLFormElement>('table-menu');
const rows = byId<HTMLInputElement>('table-rows');
const columns = byId<HTMLInputElement>('table-columns');
bindRibbonPopover(byId('insert-table'), tableMenu);
function markGrid(r: number, c: number) {
  byId('table-title').textContent = c + t(' 列 × ') + r + t(' 行');
  for (const [i, button] of byId('table-grid').querySelectorAll('button').entries()) {
    button.classList.toggle('active', i % 10 < c && Math.floor(i / 10) < r);
  }
}
for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) {
  const button = document.createElement('button');
  button.type = 'button';
  onLanguageChange(() => { button.setAttribute('aria-label', c + t(' 列 ') + r + t(' 行')); });
  const choose = () => {
    rows.value = String(r);
    columns.value = String(c);
    markGrid(r, c);
  };
  button.onpointerenter = button.onfocus = () => markGrid(r, c);
  button.onclick = () => { choose(); tableMenu.requestSubmit(); };
  byId('table-grid').append(button);
}
const showTableSize = () => markGrid(rows.valueAsNumber || 0, columns.valueAsNumber || 0);
tableMenu.oninput = tableMenu.onbeforetoggle = showTableSize;
byId('table-grid').onpointerleave = showTableSize;
byId('table-grid').addEventListener('keydown', event => {
  const delta: Record<string, number> = { ArrowUp: -10, ArrowDown: 10, ArrowLeft: -1, ArrowRight: 1 };
  if (!Object.hasOwn(delta, event.key)) return;
  event.stopPropagation();
  event.preventDefault();
  const choices = Array.from(byId('table-grid').querySelectorAll('button'));
  choices[choices.indexOf(event.target as HTMLButtonElement) + delta[event.key]]?.focus();
});
tableMenu.onsubmit = event => {
  event.preventDefault();
  tableMenu.hidePopover();
  inlineText.finish();
  const slide = editableSlide();
  if (!slide || !deck) return;
  insertObject(slide, createTable(deck, rows.valueAsNumber, columns.valueAsNumber, slide.fontPalette?.theme[4].color ?? '#2B579A'));
  beginText(slide.objects.length);
};

byId('insert-text').addEventListener('click', () => beginText(-1));
byId('home-insert-text').addEventListener('click', () => beginText(-1));
for (const id of ['home-insert-picture', 'insert-picture']) {
  byId(id).addEventListener('click', () => pictureFile.click());
}
pictureFile.addEventListener('change', () => {
  const image = pictureFile.files?.[0];
  if (image) void insertPicture(image);
  pictureFile.value = '';
});
replacementFile.addEventListener('change', () => {
  const image = replacementFile.files?.[0];
  if (image) void insertPicture(image, true);
  replacementFile.value = '';
});
byId('replace-picture').onclick = () => runObjectAction('replace');
byId('crop-picture').onclick = () => editPhoto('crop');
byId('crop-reset').onclick = () => editPhoto('reset');
byId('crop-fill').onclick = () => editPhoto('fill');
for (const button of document.querySelectorAll<HTMLButtonElement>('[data-format-action]')) {
  button.addEventListener('click', () => {
    closeArrangeMenu();
    runObjectAction(button.dataset.formatAction as ObjectAction);
  });
}
function closeArrangeMenu() {
  if (arrangeMenu.matches(':popover-open')) arrangeMenu.hidePopover();
}
byId('edit-text').addEventListener('click', () => {
  closeArrangeMenu();
  const index = selector.member?.index ?? selector.single;
  if (index !== undefined) beginText(index);
});
byId('delete-object').addEventListener('click', () => {
  closeArrangeMenu();
  deleteObjects();
});
byId('rotate-left').addEventListener('click', () => {
  closeArrangeMenu();
  selector.rotate(-Math.PI / 2);
});
byId('rotate-right').addEventListener('click', () => {
  closeArrangeMenu();
  selector.rotate(Math.PI / 2);
});
bindRibbonPopover(alignmentToggle, alignmentMenu);
for (const button of referenceButtons) {
  button.addEventListener('click', () => {
    alignToSlide = button.dataset.reference === 'slide';
    syncAlignment(selector.indices.size);
  });
}
for (const button of alignmentButtons) {
  button.addEventListener('click', () => {
    alignmentMenu.hidePopover();
    const slide = editableSlide();
    if (!slide || !deck) return;
    selector.cancelGesture();
    const frames = new Map(Array.from(selector.indices, index => [index, slide.objects[index].frame]));
    transformObjects(alignFrames(frames, deck, button.dataset.alignment as Alignment, frames.size === 1 || alignToSlide));
    canvas.focus({ preventScroll: true });
  });
}
bindRibbonPopover(arrangeToggle, arrangeMenu);
for (const button of arrangeButtons) {
  button.addEventListener('click', () => {
    arrangeMenu.hidePopover();
    arrangeObjects(button.dataset.arrange as ArrangeAction);
  });
}
byId('toggle-selection-pane').addEventListener('click', () => {
  closeArrangeMenu();
  selector.cancelGesture();
  search.close();
  chartTools.close();
  review.closeComments();
  closeMasterPanes();
  selectionPane.open = !selectionPane.open;
  syncEditorControls();
});
byId('close-selection-pane').addEventListener('click', () => {
  selectionPane.open = false;
  syncEditorControls();
  if (arrangeToggle.getClientRects().length) arrangeToggle.focus({ preventScroll: true });
  else canvas.focus({ preventScroll: true });
});
byId('select-all-objects').addEventListener('click', () => selector.selectAll());
paper.addEventListener('contextmenu', (event) => {
  if (!canEdit()) return;
  const { index, point } = selector.contextTarget(event);
  openObjectMenu(event.clientX, event.clientY, canvas, index, point);
  event.preventDefault();
});
paper.addEventListener('keydown', (event) => {
  if (!canEdit() || inlineText.active || (event.key !== 'ContextMenu' && !(event.shiftKey && event.key === 'F10'))) return;
  const bounds = (selector.indices.size ? byId('selection-resize') : canvas).getBoundingClientRect();
  const left = bounds.width ? bounds.right : canvas.getBoundingClientRect().left;
  const top = bounds.height ? bounds.top : canvas.getBoundingClientRect().top;
  openObjectMenu(left, top, event.target instanceof HTMLElement ? event.target : canvas);
  event.preventDefault();
  event.stopPropagation();
});
viewport.addEventListener('scroll', () => objectMenu.close(), { passive: true });
byId('hide-master').addEventListener('change', event => {
  editBackground(false, slide => ({ ...slide, hideMaster: (event.target as HTMLInputElement).checked }));
});
function openSearch(replacing: boolean) {
  if (!deck || loading || document.fullscreenElement === stage) return;
  const input = byId<HTMLTextAreaElement>('text-input');
  sectionForm.hidden = true;
  const query = inlineText.hasSelection ? input.value.slice(input.selectionStart, input.selectionEnd) : '';
  inlineText.finish();
  selectionPane.open = false;
  syncEditorControls();
  chartTools.close();
  review.closeComments();
  closeMasterPanes();
  search.open(replacing, query);
}
for (const id of ['find', 'replace']) byId(id).onmousedown = event => event.preventDefault();
byId('find').onclick = () => openSearch(false);
byId('replace').onclick = () => openSearch(true);
document.addEventListener('keydown', event => {
  const key = event.key.toLowerCase();
  if (!deck || !(event.metaKey || event.ctrlKey) || event.isComposing ||
    !(key === 'f' || (event.ctrlKey && key === 'h')) || document.fullscreenElement === stage) return;
  event.preventDefault();
  event.stopPropagation();
  openSearch(key === 'h' || event.altKey);
}, true);
paper.addEventListener('pointerdown', event => {
  if (event.button === 0 && rail.selected.length > 1) { rail.sync(page); syncEditorControls(); }
}, true);
bindRibbonPopover(byId<HTMLButtonElement>('sections'), sectionMenu);
for (const button of sectionButtons) button.onclick = () => {
  sectionMenu.hidePopover();
  changeSlides(button.dataset.sectionAction as SectionAction);
};
byId('cancel-section').onclick = () => {
  sectionForm.hidden = true;
  thumbButtons[page]?.focus({ preventScroll: true });
};
sectionInput.onkeydown = event => { if (event.key === 'Escape') byId('cancel-section').click(); };
byId('add-slide').addEventListener('click', () => changeSlides('add'));
byId('duplicate-current-slide').addEventListener('click', () => changeSlides('duplicate'));
byId('delete-slide').addEventListener('click', () => changeSlides('delete'));
thumbnails.addEventListener('focusin', syncHomeText);
thumbnails.addEventListener('focusout', () => queueMicrotask(syncHomeText));
thumbnails.addEventListener('contextmenu', (event) => {
  const button = (event.target as Element).closest<HTMLButtonElement>('.thumbnail');
  const index = button ? thumbButtons.indexOf(button) : undefined;
  if (masterMode && index !== undefined) {
    event.preventDefault();
    openLayoutMenu(index, event.clientX, event.clientY);
  } else if (openSlideMenu(event.clientX, event.clientY, index)) event.preventDefault();
});
thumbnails.addEventListener('keydown', (event) => {
  const index = thumbButtons.indexOf(event.target as HTMLButtonElement);
  if (index < 0) return;
  if (masterMode) {
    const root = thumbButtons[index].dataset.design === 'master';
    if (index !== page) selectPage(index);
    if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
      const bounds = thumbButtons[index].getBoundingClientRect();
      openLayoutMenu(index, bounds.right, bounds.top);
    } else if (event.key === 'F2') runLayoutAction('rename', root);
    else if (event.key === 'Delete' || event.key === 'Backspace') runLayoutAction('delete', root);
    else if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'd') runLayoutAction('duplicate', root);
    else return;
    event.preventDefault();
    event.stopPropagation();
    return;
  }
  if (event.ctrlKey || event.metaKey) {
    const key = event.key.toLowerCase();
    if (!['a', 'c', 'x', 'v', 'd'].includes(key) || !canEdit()) return;
    event.preventDefault();
    event.stopPropagation();
    if (key === 'a') selectPage(index, false, false, range(0, thumbButtons.length - 1));
    else changeSlides(key === 'x' ? 'cut' : key === 'c' ? 'copy' : key === 'v' ? 'paste' : 'duplicate', index);
    return;
  }
  if (event.shiftKey && ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) {
    event.preventDefault();
    event.stopPropagation();
    const target = event.key === 'Home' ? 0 : event.key === 'End' ? thumbButtons.length - 1
      : index + (['ArrowUp', 'ArrowLeft'].includes(event.key) ? -1 : 1);
    if (thumbButtons[target]) rail.pick(target, event);
    return;
  }
  if (event.key === 'Escape') { selectPage(index); return; }
  if (event.altKey) {
    if (canEdit() && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) {
      event.preventDefault();
      changeSlides(event.key === 'ArrowUp' ? 'up' : 'down', index);
    }
    return;
  }
  if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
    const bounds = thumbButtons[index].getBoundingClientRect();
    if (openSlideMenu(bounds.right, bounds.top, index)) event.preventDefault();
  } else if (['Delete', 'Backspace'].includes(event.key) && slideActions(index).delete) {
    changeSlides('delete', index);
    thumbButtons[page]?.focus({ preventScroll: true });
    event.preventDefault();
  }
});
thumbnails.addEventListener('scroll', () => {
  if (slideMenu.matches(':popover-open')) slideMenu.hidePopover();
}, { passive: true });
slideMenu.addEventListener('keydown', (event) => {
  event.stopPropagation();
  if (event.key === 'Escape' || event.key === 'Tab') {
    slideMenu.hidePopover();
    if (event.key === 'Escape') event.preventDefault();
    return;
  }
  if (!['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
  event.preventDefault();
  const buttons = slideMenuButtons.filter((button) => !button.disabled && !button.closest('[hidden]'));
  const current = buttons.findIndex((button) => button === document.activeElement);
  const offset = event.key === 'ArrowUp' ? -1 : 1;
  const next = event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1
    : (current + offset + buttons.length) % buttons.length;
  buttons[next]?.focus();
});
for (const button of slideMenuButtons) {
  button.addEventListener('click', () => {
    if (!slideMenu.matches(':popover-open')) return;
    const action = button.dataset.slideAction as SlideAction;
    slideMenu.hidePopover();
    if (action === 'background') openBackground();
    else if (action === 'present') {
      void present(false);
    } else {
      changeSlides(action, slideMenuIndex ?? (deck?.slides.length ?? 1) - 1);
      if (sectionForm.hidden) thumbButtons[page]?.focus({ preventScroll: true });
    }
  });
}
byId('undo').addEventListener('click', () => changeHistory(false));
byId('redo').addEventListener('click', () => changeHistory(true));
byId('save').addEventListener('click', () => saveFromUI());
byId('download').addEventListener('click', () => { void download(); });
window.addEventListener('beforeunload', (event) => {
  const unsaved = masterMode ? editor?.dirty || masterMode.parent.dirty : editor?.dirty && !files.currentSaved;
  if (host || (!saving && !unsaved)) return;
  event.preventDefault();
  event.returnValue = '';
});

for (const id of ['open', 'empty-open']) {
  byId(id).addEventListener('click', () => file.click());
}
byId('open-example').addEventListener('click', () => openBundled('forma.pptx', t('FORMA 空间设计.pptx')));
byId('new-deck').addEventListener('click', () => openBundled('blank.pptx', t('未命名演示文稿.pptx')));
file.addEventListener('change', () => {
  if (file.files?.[0]) openFile(file.files[0]);
  file.value = '';
});
byId('dismiss').addEventListener('click', () => { byId('notice').hidden = true; });
previous.addEventListener('click', () => selectPage(adjacentPage(page, -1) ?? page, true));
next.addEventListener('click', () => selectPage(adjacentPage(page, 1) ?? page, true));
byId('fit').addEventListener('click', fitSlide);
byId('fit-footer').addEventListener('click', fitSlide);
byId('zoom-reset').addEventListener('click', () => changeZoom(100));
byId('zoom-in').addEventListener('click', () => changeZoom(displayPercent + 10));
byId('zoom-out').addEventListener('click', () => changeZoom(displayPercent - 10));
zoom.addEventListener('input', () => changeZoom(Number(zoom.value)));
const showThumbnails = byId<HTMLInputElement>('toggle-thumbnails');
showThumbnails.addEventListener('change', () => {
  if (slideMenu.matches(':popover-open')) slideMenu.hidePopover();
  byId('rail').hidden = !showThumbnails.checked;
  byId('browse-thumbnails').setAttribute('aria-pressed', String(showThumbnails.checked));
});
async function present(fromStart: boolean) {
  if (loading || masterMode) return;
  objectMenu.close();
  inlineText.finish();
  selector.cancelGesture();
  const start = fromStart ? deck?.slides.findIndex((slide) => !slide.hidden) : page;
  if (start === -1 || start === undefined) {
    showError(t('所有幻灯片均已隐藏。'));
    return;
  }
  try {
    await stage.requestFullscreen();
    if (fromStart) selectPage(start, true);
    canvas.focus({ preventScroll: true });
  } catch {
    showError(t('当前浏览器无法进入全屏模式。'));
  }
}

for (const id of ['present', 'present-footer']) byId(id).addEventListener('click', () => { void present(false); });
byId('present-start').addEventListener('click', () => { void present(true); });

const ribbon = document.querySelector<HTMLElement>('.ribbon')!;
const ribbonBack = byId<HTMLButtonElement>('ribbon-back');
const ribbonForward = byId<HTMLButtonElement>('ribbon-forward');
const activePanel = () => ribbon.querySelector<HTMLElement>('.ribbon-panel:not([hidden])')!;

function syncRibbonSteps() {
  const panel = activePanel();
  // Compare against the full ribbon so the arrows never cause their own overflow.
  const fits = panel.scrollWidth <= ribbon.clientWidth;
  ribbonBack.hidden = ribbonForward.hidden = fits;
  ribbonBack.disabled = panel.scrollLeft < 1;
  ribbonForward.disabled = panel.scrollLeft + panel.clientWidth >= panel.scrollWidth - 1;
}

const ribbonSize = new ResizeObserver(syncRibbonSteps);
ribbonSize.observe(ribbon);
for (const panel of ribbon.querySelectorAll<HTMLElement>('.ribbon-panel')) {
  panel.addEventListener('scroll', syncRibbonSteps, { passive: true });
  for (const group of panel.children) ribbonSize.observe(group);
}
for (const step of [ribbonBack, ribbonForward]) {
  step.onmousedown = event => event.preventDefault();
  step.onclick = () => {
    const panel = activePanel();
    panel.scrollBy({ left: (step === ribbonBack ? -1 : 1) * panel.clientWidth * .8,
      behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'instant' : 'smooth' });
  };
}

const ribbonTabs = Array.from(byId('ribbon-tabs').querySelectorAll<HTMLButtonElement>('[role="tab"]'));
function selectTab(selected: HTMLButtonElement) {
  if (selected.id !== 'tab-design') closeMasterPanes();
  for (const tab of ribbonTabs) {
    const isSelected = tab === selected;
    tab.setAttribute('aria-selected', String(isSelected));
    tab.tabIndex = isSelected ? 0 : -1;
    byId(tab.getAttribute('aria-controls')!).hidden = !isSelected;
  }
  selected.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  syncRibbonSteps();
  tableTools.draw();
}

for (const tab of ribbonTabs) {
  tab.addEventListener('click', () => selectTab(tab));
  tab.addEventListener('keydown', (event) => {
    if (event.altKey || event.metaKey || event.ctrlKey) return;
    const visible = ribbonTabs.filter(button => !button.hidden);
    const count = visible.length, index = visible.indexOf(tab);
    const keys: Record<string, number> = {
      ArrowLeft: (index + count - 1) % count, ArrowRight: (index + 1) % count,
      Home: 0, End: count - 1,
    };
    if (!Object.hasOwn(keys, event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    const selected = visible[keys[event.key]];
    selectTab(selected);
    selected.focus();
  });
}

let scaleBeforeFullscreen: number | undefined;
document.addEventListener('fullscreenchange', () => {
  if (document.fullscreenElement === stage) {
    scaleBeforeFullscreen = scale;
    fitSlide();
  } else {
    scale = scaleBeforeFullscreen;
    schedulePaint();
  }
  syncPageControls();
  syncEditorControls();
  selector.draw();
});

document.addEventListener('keydown', (event) => {
  if (!deck || event.defaultPrevented || event.isComposing ||
      event.target instanceof HTMLSelectElement || event.target instanceof HTMLTextAreaElement) return;
  const input = event.target instanceof HTMLInputElement ? event.target : undefined;
  if (browsing && !readOnly && event.key === 'Escape' && !document.fullscreenElement &&
      !document.querySelector(':popover-open, dialog[open]')) {
    event.preventDefault();
    if (search.active) search.close();
    else switchMode(false, false);
    return;
  }
  if (event.key === 'Escape' && backgrounds.open && !document.querySelector(':popover-open, dialog[open]')) {
    backgrounds.close();
    event.preventDefault();
    return;
  }
  if (masterMode && event.key === 'Escape' && canEdit() && !inlineText.active &&
      (!input || input.type === 'checkbox' || input.id === 'background-color' || input.id === 'background-transparency') &&
      !document.querySelector(':popover-open, dialog[open]')) {
    event.preventDefault();
    if (selector.cancelGesture()) return;
    if (levelPane.open || masterThemePane.open || footerPane.open) { closeMasterPanes(); return; }
    if (selector.member) selector.select(selector.member.index);
    else if (selector.indices.size) selector.clear();
    else void updateDesign('apply');
    return;
  }
  if (input) return;
  if (event.altKey) {
    if (canEdit() && (selector.member || selector.indices.size) && !event.ctrlKey && !event.metaKey && event.target instanceof Node &&
      (paper.contains(event.target) || pane.contains(event.target)) && ['ArrowLeft', 'ArrowRight'].includes(event.key)) {
      event.preventDefault();
      selector.rotate(event.key === 'ArrowLeft' ? -rotationStep : rotationStep);
    }
    return;
  }
  if (editor && canEdit() && (event.metaKey || event.ctrlKey)) {
    const key = event.key.toLowerCase();
    if (key === 'd' && !event.shiftKey && event.target instanceof Node &&
      (paper.contains(event.target) || pane.contains(event.target))) {
      if (objectClipboard('duplicate')) event.preventDefault();
    } else if (key === 'a') {
      event.preventDefault();
      selector.selectAll();
      if (!(event.target instanceof Node && pane.contains(event.target))) canvas.focus({ preventScroll: true });
    } else if (key === 'z' || key === 'y') {
      event.preventDefault();
      changeHistory(key === 'y' || event.shiftKey);
    } else if (key === 'g' && selector.indices.size) {
      event.preventDefault();
      arrangeObjects(event.shiftKey ? 'ungroup' : 'group');
    }
    return;
  }
  if (event.metaKey || event.ctrlKey) return;
  if (canEdit()) {
    if (event.key === 'Escape' && selector.cancelGesture()) {
      event.preventDefault();
      return;
    }
    if (event.target === canvas && (selector.member || selector.indices.size) && handleObjectKey(event)) return;
    if (event.target instanceof Node && pane.contains(event.target)) {
      if (selector.indices.size && event.key !== 'Enter') handleObjectKey(event);
      return;
    }
  }
  let index: number | undefined;
  if (['ArrowRight', 'ArrowDown', 'PageDown'].includes(event.key)) index = adjacentPage(page, 1);
  else if (['ArrowLeft', 'ArrowUp', 'PageUp'].includes(event.key)) index = adjacentPage(page, -1);
  else if (event.key === 'Home') index = adjacentPage(-1, 1);
  else if (event.key === 'End') index = adjacentPage(deck.slides.length, -1);
  else return;
  event.preventDefault();
  if (index === undefined || index === page) return;
  selectPage(index, true);
  if (event.target instanceof Node && thumbnails.contains(event.target)) thumbButtons[index]?.focus({ preventScroll: true });
});

const dropOverlay = byId('drop-overlay');
const isFileDrag = (event: DragEvent) => event.dataTransfer?.types.includes('Files');
window.addEventListener('dragenter', (event) => {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  dragDepth++;
  const picture = canEdit() && Array.from(event.dataTransfer?.items ?? []).some(item => /^image\/(png|jpeg)$/.test(item.type));
  dropOverlay.querySelector('strong')!.textContent = picture ? t('松开以插入图片') : t('松开以打开演示文稿');
  dropOverlay.querySelector('span:last-child')!.textContent = picture ? 'PNG / JPEG' : t('支持 .ppt 和 .pptx 文件');
  dropOverlay.hidden = false;
});
window.addEventListener('dragover', (event) => {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  if (event.dataTransfer) event.dataTransfer.dropEffect = 'copy';
});
window.addEventListener('dragleave', () => {
  dragDepth = Math.max(0, dragDepth - 1);
  if (!dragDepth) dropOverlay.hidden = true;
});
window.addEventListener('drop', (event) => {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  dragDepth = 0;
  dropOverlay.hidden = true;
  const dropped = event.dataTransfer?.files[0];
  if (dropped && /^image\/(png|jpeg)$/.test(dropped.type)) {
    if (canEdit()) void insertPicture(dropped);
  } else if (dropped) openFile(dropped);
});

new ResizeObserver(schedulePaint).observe(viewport);
window.addEventListener('resize', schedulePaint);
drawIcons();
const setLocale = initializeLanguage(byId('language'), () => {
  inlineText.finish();
  if (masterMode) design.setMasterMode(true);
  if (deck) {
    populateThumbnails(deck);
    selectPage(page, true, true, rail.selected);
  } else syncControls();
  syncBrowseBar();
  review.refreshLanguage();
  search.refreshLanguage();
  syncRibbonSteps();
}, host?.options);
syncBrowseBar();
syncControls();
if (host) initializeEmbed(host);
else if (new URLSearchParams(location.search).get('sample') === 'ppt') {
  openBundled('forma.ppt', presentationName(t('FORMA 空间设计.pptx'), 'ppt'));
} else openBundled('forma.pptx', t('FORMA 空间设计.pptx'));

function syncBrowseBar() {
  app.toggleAttribute('data-browsing', browsing);
  byId('browse-mode').hidden = host?.options.showBrowseMode === false;
  byId('browse-tools').hidden = !browsing;
  byId('exit-browse').hidden = readOnly;
  byId('save-extension').textContent = format === 'ppt' ? '.ppt' : '.pptx';
  const title = format === 'ppt' ? t('保存 PPT (Ctrl/⌘ + S)') : t('保存 PPTX (Ctrl/⌘ + S)');
  byId('save').title = byId('file-save-pptx').title = title;
  byId('download').title = format === 'ppt' ? t('下载 PPT') : t('下载 PPTX');
  byId('browse-thumbnails').setAttribute('aria-pressed', String(showThumbnails.checked));
}

function switchMode(browse: boolean, locked: boolean) {
  if (masterMode || updatingDesign) throw new Error('Close Slide Master before switching modes.');
  requestedBrowse = locked || browse;
  const next = requestedBrowse;
  if (next === browsing && readOnly === locked) return;
  inlineText.finish();
  crop.finish(true);
  selector.cancelGesture();
  selector.clear();
  objectMenu.close();
  chartTools.close();
  review.closeComments();
  selectionPane.open = false;
  byId('notes-panel').hidden = true;
  sectionForm.hidden = true;
  for (const menu of document.querySelectorAll<HTMLElement>(':popover-open')) menu.hidePopover();
  readOnly = locked;
  browsing = next;
  syncBrowseBar();
  if (deck) {
    populateThumbnails(deck);
    selectPage(page, true);
  }
  syncControls();
  syncRibbonSteps();
  if (!host) {
    const url = new URL(location.href);
    if (browsing) url.searchParams.set('mode', 'browse');
    else url.searchParams.delete('mode');
    history.replaceState(history.state, '', url);
  }
  if (browsing || byId('browse-mode').hidden) canvas.focus({ preventScroll: true });
  else byId('browse-mode').focus({ preventScroll: true });
}

byId('browse-mode').onclick = () => switchMode(true, readOnly);
byId('exit-browse').onclick = () => switchMode(false, readOnly);
byId('browse-thumbnails').onclick = () => showThumbnails.click();
byId('browse-find').onclick = () => openSearch(false);
byId('browse-present').onclick = () => { void present(false); };

function initializeEmbed(bridge: SlideHost) {
  byId('loading').hidden = true;
  byId('empty').hidden = false;
  stage.setAttribute('aria-busy', 'false');
  bridge.api = {
    async open(input, filename) {
      const file = await input;
      if (saving || masterMode || updatingDesign) throw new Error('Finish saving or editing the master before opening another presentation.');
      inlineText.finish();
      await load(inputBytes(file), filename ?? ('name' in file ? file.name : ''), undefined, true);
    },
    async exportFile() {
      if (!editor || loading || masterMode) throw new Error('Open a presentation and close Slide Master before exporting.');
      if (document.activeElement instanceof HTMLInputElement) document.activeElement.blur();
      inlineText.finish();
      crop.finish(true);
      return makePresentation(editor.document, editor.source, byId('filename').textContent || t('未命名演示文稿.pptx'));
    },
    save: () => savePresentation(),
    get dirty() { return !!editor?.dirty || !!masterMode?.parent.dirty; },
    setLocale,
    setReadOnly: value => switchMode(value, value),
    setBrowseMode: value => switchMode(value, readOnly),
    goToSlide(number) {
      if (masterMode) throw new Error('Close Slide Master before navigating to a slide.');
      if (!deck || !Number.isInteger(number) || number < 1 || number > deck.slides.length) {
        throw new RangeError('Slide number out of range.');
      }
      selectPage(number - 1, true);
    },
    get currentSlide() { return deck ? (masterMode?.page ?? page) + 1 : 0; },
    get slideCount() { return (masterMode?.parent.document ?? deck)?.slides.length ?? 0; },
    get isBrowsing() { return browsing; },
    get format() { return format; },
  };
}
