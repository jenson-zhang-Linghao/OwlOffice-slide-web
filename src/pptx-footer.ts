import type JSZip from 'jszip';
import type { EditablePresentation, EditableSlide } from './edit-session';
import { defaultFooterBox, footerPatch, footerPlaceholder, footerRoles, footerText, type FooterBoxes, type FooterRole, type Footers } from './footers';
import { attr, child, children, number } from './ooxml';
import { element, nextId, readXml, saveXml, type Namespaces } from './pptx-xml';
import { newGuid } from './slide-batch';
import { t } from './i18n';

const names = { dt: '日期', ftr: '页脚', sldNum: '幻灯片编号' } as const;
const align = { dt: 'l', ftr: 'ctr', sldNum: 'r' } as const;
type Indices = Partial<Record<FooterRole, number>>;

function appendPlaceholder(tree: Element, key: FooterRole, idx: number, ns: Namespaces) {
  const used = new Set(Array.from(tree.getElementsByTagNameNS(ns.p, 'cNvPr'), n => number(n, 'id')));
  const sp = tree.insertBefore(element(tree, ns.p, 'p:sp'), child(tree, 'extLst') ?? null);
  const nv = sp.appendChild(element(sp, ns.p, 'p:nvSpPr'));
  nv.append(element(nv, ns.p, 'p:cNvPr', { name: t(names[key]), id: nextId(used, 2, 0xffffffff) }));
  nv.appendChild(element(nv, ns.p, 'p:cNvSpPr')).append(element(nv, ns.a, 'a:spLocks', { noGrp: 1 }));
  nv.appendChild(element(nv, ns.p, 'p:nvPr')).append(element(nv, ns.p, 'p:ph', { type: key, idx }));
  sp.append(element(sp, ns.p, 'p:spPr'));
  return sp;
}

function setBox(sp: Element, box: NonNullable<FooterBoxes[FooterRole]>, ns: Namespaces) {
  const props = child(sp, 'spPr')!;
  const transform = child(props, 'xfrm') ?? props.insertBefore(element(sp, ns.a, 'a:xfrm'), props.firstChild);
  const offset = child(transform, 'off') ?? transform.insertBefore(element(sp, ns.a, 'a:off'), transform.firstChild);
  const extent = child(transform, 'ext') ?? transform.appendChild(element(sp, ns.a, 'a:ext'));
  const emu = (n: number) => String(Math.round(n * 9525));
  offset.setAttribute('x', emu(box.x));
  offset.setAttribute('y', emu(box.y));
  extent.setAttribute('cx', emu(box.width));
  extent.setAttribute('cy', emu(box.height));
}

// Retain native transforms, paragraph alignment and character styling on existing placeholders.
function setValue(sp: Element, text: string, field: string | undefined, key: FooterRole, fallback: boolean, ns: Namespaces) {
  let body = child(sp, 'txBody');
  if (!body) {
    body = sp.insertBefore(element(sp, ns.p, 'p:txBody'), child(sp, 'extLst') ?? null);
    body.append(element(body, ns.a, 'a:bodyPr', { anchor: 'ctr' }), element(body, ns.a, 'a:lstStyle'));
  }
  const paragraphs = children(body, 'p');
  const p = paragraphs.shift() ?? body.appendChild(element(body, ns.a, 'a:p'));
  for (const other of paragraphs) other.remove();
  const first = child(p, 'fld') ?? child(p, 'r');
  const oldProps = child(first, 'rPr');
  const run = field ? element(p, ns.a, 'a:fld', { id: attr(first, 'id') ?? newGuid(), type: field }) : element(p, ns.a, 'a:r');
  if (fallback) {
    const pr = element(p, ns.a, 'a:pPr', { algn: align[key] });
    pr.append(element(p, ns.a, 'a:buNone'));
    const style = pr.appendChild(element(pr, ns.a, 'a:defRPr', { sz: 1200 }));
    style.appendChild(element(style, ns.a, 'a:solidFill')).append(element(style, ns.a, 'a:schemeClr', { val: 'tx1' }));
    p.prepend(pr);
  }
  if (oldProps) run.append(oldProps);
  run.appendChild(element(run, ns.a, 'a:t')).textContent = text;
  for (const n of Array.from(p.children)) if (['r', 'fld', 'br'].includes(n.localName)) n.remove();
  p.insertBefore(run, child(p, 'endParaRPr') ?? null);
}

function writeFooters(root: Element, patch: Partial<Footers>, size: EditablePresentation, ns: Namespaces,
  page: number, layout?: Indices, draft?: EditableSlide, inherited: Indices = {}) {
  const tree = child(child(root, 'cSld'), 'spTree');
  if (!tree) throw new Error(t('无法保存幻灯片母版。'));
  const used = new Set([...draft?.design?.reservedIndices ?? [], ...Array.from(tree.getElementsByTagNameNS(ns.p, 'ph'), node => number(node, 'idx'))]);
  const indices: Indices = {};
  for (const key of footerRoles) {
    const value = patch[key];
    const shapes = children(tree, 'sp').filter(s => attr(footerPlaceholder(s), 'type') === key);
    if (shapes.length) indices[key] = number(footerPlaceholder(shapes[0]), 'idx');
    const box = draft?.footerMoves?.[key];
    if (value === undefined && !box) continue;
    if (!layout && value !== undefined) {
      const flags = child(root, 'hf') ?? root.insertBefore(element(root, ns.p, 'p:hf'),
        child(root, 'txStyles') ?? child(root, 'extLst') ?? null);
      flags.setAttribute(key, value === false ? '0' : '1');
    }
    if (value === false) {
      if (layout) for (const shape of shapes) shape.remove();
      continue;
    }
    const idx = indices[key] ?? layout?.[key] ?? nextId(used, 10, 0xffffffff);
    used.add(idx);
    indices[key] = idx;
    const shape = shapes[0] ?? appendPlaceholder(tree, key, idx, ns);
    const fallback = !shapes.length && !layout && inherited[key] === undefined;
    if (box || fallback) setBox(shape, box ?? defaultFooterBox(key, size), ns);
    if (value === undefined) continue;
    const field = key === 'sldNum' ? 'slidenum' : key === 'dt' && patch.dt && patch.dt.fixed === undefined ? 'datetime1' : undefined;
    setValue(shape, footerText(patch, key, page), field, key, fallback, ns);
  }
  return indices;
}

// Run after the ordinary object writer, whose origin paths refer to the unmodified shape tree.
export async function saveFooters(zip: JSZip, ns: Namespaces, parts: Map<EditableSlide, string>,
  pages: EditablePresentation, pageParts: string[], firstNumber: number, blank?: string) {
  if (![...parts.keys()].some(d => d.footerEdit || d.footerMoves || (!d.source && d.design?.kind === 'layout'))) return;
  const masters = new Map<string, { draft: EditableSlide; indices: Indices }>();
  const layouts = new Map<string, { patch: Partial<Footers>; indices: Indices }>();
  for (const [draft, part] of parts) {
    if (draft.design?.kind !== 'master') continue;
    const patch = footerPatch(draft);
    const root = await readXml(zip, part);
    if (!root) throw new Error(t('无法保存幻灯片母版。'));
    const indices = writeFooters(root, patch, pages, ns, firstNumber, undefined, draft);
    masters.set(part, { draft, indices });
    if (draft.footerMoves || footerRoles.some(key => key in patch)) saveXml(zip, part, root);
  }
  for (const [draft, part] of parts) {
    if (draft.design?.kind !== 'layout') continue;
    const parent = masters.get(draft.design.owner);
    const patch = footerPatch(draft, parent?.draft);
    if (!draft.footerMoves && !footerRoles.some(key => key in patch)) continue;
    const root = await readXml(zip, part);
    if (!root) throw new Error(t('无法保存幻灯片母版。'));
    const indices = writeFooters(root, patch, pages, ns, firstNumber, undefined, draft, parent?.indices);
    if (footerRoles.some(key => key in patch)) layouts.set(part, { patch, indices });
    saveXml(zip, part, root);
  }
  for (const [index, slide] of pages.slides.entries()) {
    const part = pageParts[index];
    const layout = layouts.get(slide.layoutPart ?? (!slide.source ? blank : undefined) ?? '');
    if (!layout) continue;
    const root = await readXml(zip, part);
    if (!root) throw new Error(t('无法读取需要保存的幻灯片。'));
    writeFooters(root, layout.patch, pages, ns, firstNumber + index, layout.indices);
    saveXml(zip, part, root);
  }
}
