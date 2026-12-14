import { t } from './i18n';
import type JSZip from 'jszip';
import type { EditableSlide } from './edit-session';
import type { PptxSource } from './pptx';
import { attr, child, children, number, relationshipPath, resolvePart } from './ooxml';
import { addRelationship, colorMapping, createRelationships, declarations, element, namespaceSet, nextId,
  nextPart, override, parseXml, readXml, saveXml, slideTree, type Namespaces } from './pptx-xml';
import { notesBody, paragraphText } from './review-data';

function related(rels: Element, from: string, type: string) {
  const ref = children(rels, 'Relationship').find(r => attr(r, 'Type')?.endsWith('/' + type) && attr(r, 'TargetMode') !== 'External');
  return ref ? resolvePart(from, attr(ref, 'Target') ?? '') : undefined;
}

function placeholder(ns: Namespaces, type: 'body' | 'sldImg', id: number) {
  const image = type === 'sldImg';
  return parseXml(`<p:sp ${declarations(ns)}><p:nvSpPr><p:cNvPr id="${id}" name="${image ? t('幻灯片') : t('备注')}"/>
    <p:cNvSpPr/><p:nvPr><p:ph type="${type}" idx="${image ? 0 : 1}"/></p:nvPr></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="457200" y="${image ? 457200 : 4800600}"/>
    <a:ext cx="5943600" cy="${image ? 3886200 : 3657600}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`);
}

function writeNotesText(root: Element, ns: Namespaces, text: string) {
  const tree = child(child(root, 'cSld'), 'spTree');
  if (!tree) throw new Error(t('备注页缺少形状列表。'));
  let shape = notesBody(root);
  if (!shape) {
    const used = new Set(Array.from(tree.getElementsByTagNameNS(ns.p, 'cNvPr'), n => number(n, 'id')));
    shape = tree.insertBefore(placeholder(ns, 'body', nextId(used, 2, 0xffffffff)), child(tree, 'extLst') ?? null);
  }
  const body = child(shape, 'txBody') ?? shape.insertBefore(element(shape, ns.p, 'p:txBody'), child(shape, 'extLst') ?? null);
  if (!child(body, 'bodyPr')) body.prepend(element(body, ns.a, 'a:bodyPr'));
  const old = children(body, 'p');
  const paragraphs = text.split('\n').map((line, i) => {
    const prior = old[i];
    if (prior && paragraphText(prior) === line) return prior;
    const p = element(body, ns.a, 'a:p');
    const style = child(prior, 'pPr');
    if (style) p.append(style.cloneNode(true));
    if (line) {
      const run = p.appendChild(element(p, ns.a, 'a:r'));
      const props = child(child(prior, 'r'), 'rPr')?.cloneNode(true) as Element | undefined;
      if (props) {
        child(props, 'hlinkClick')?.remove();
        child(props, 'hlinkMouseOver')?.remove();
        run.append(props);
      }
      run.appendChild(element(run, ns.a, 'a:t')).textContent = line;
    }
    return p;
  });
  old.forEach(p => p.remove());
  for (const p of paragraphs) body.insertBefore(p, child(body, 'extLst') ?? null);
}

export function reviewChanged(slide: EditableSlide) {
  const original = slide.source?.original;
  return slide.notes !== original?.notes || slide.comments !== original?.comments ||
    !!(slide.duplicate && slide.comments?.length && !slide.commentsLocked);
}

export function reviewWriter(zip: JSZip, source: PptxSource, main: Element, rels: Element, types: Element) {
  const ns = namespaceSet(main);
  const dir = source.mainPart.slice(0, source.mainPart.lastIndexOf('/') + 1);
  const create = (owner: string, links: Element, kind: string, stem: string) => {
    // Some readers look up the singleton author list by its conventional path.
    const singleton = dir + 'commentAuthors.xml';
    const path = kind === 'commentAuthors' && !zip.file(singleton) ? singleton : nextPart(zip, dir + stem);
    override(types, path, kind);
    const id = addRelationship(links, owner, path, ns.r + '/' + kind);
    return { path, id };
  };
  function notesMaster() {
    const existing = related(rels, source.mainPart, 'notesMaster');
    if (existing) return existing;
    const { path, id } = create(source.mainPart, rels, 'notesMaster', 'notesMasters/notesMaster');
    const list = child(main, 'notesMasterIdLst') ?? main.insertBefore(element(main, ns.p, 'p:notesMasterIdLst'),
      child(main, 'handoutMasterIdLst') ?? child(main, 'sldIdLst') ?? null);
    list.appendChild(element(list, ns.p, 'p:notesMasterId')).setAttributeNS(ns.r, 'r:id', id);
    const master = parseXml(`<p:notesMaster ${declarations(ns)}><p:cSld>${slideTree}</p:cSld>
      <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3"
        accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
      <p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>`);
    child(child(master, 'cSld'), 'spTree')!.append(placeholder(ns, 'sldImg', 2), placeholder(ns, 'body', 3));
    saveXml(zip, path, master);
    const theme = source.themeParts[0] ?? related(rels, source.mainPart, 'theme');
    if (theme) {
      const links = createRelationships();
      addRelationship(links, path, theme, ns.r + '/theme');
      saveXml(zip, relationshipPath(path), links);
    }
    return path;
  }

  async function writeNotes(part: string, links: Element, text: string) {
    let path = related(links, part, 'notesSlide');
    let root: Element | undefined;
    if (path) root = await readXml(zip, path);
    else {
      if (!text) return;
      path = create(part, links, 'notesSlide', 'notesSlides/notesSlide').path;
      root = parseXml(`<p:notes ${declarations(ns)}><p:cSld>${slideTree}</p:cSld>${colorMapping}</p:notes>`);
      child(child(root, 'cSld'), 'spTree')!.append(placeholder(ns, 'sldImg', 2));
      const back = createRelationships();
      addRelationship(back, path, notesMaster(), ns.r + '/notesMaster');
      addRelationship(back, path, part, ns.r + '/slide');
      saveXml(zip, relationshipPath(path), back);
    }
    if (!root) throw new Error(t('无法读取原备注页。'));
    writeNotesText(root, ns, text);
    saveXml(zip, path, root);
  }

  async function writeComments(part: string, links: Element, slide: EditableSlide) {
    const items = slide.comments ?? [];
    let path = related(links, part, 'comments');
    if (!path && !items.length) return;
    const root = path ? await readXml(zip, path) : parseXml(`<p:cmLst ${declarations(ns)}/>`);
    if (!root || root.localName !== 'cmLst' || root.namespaceURI !== ns.p) throw new Error(t('无法读取原批注。'));
    path ??= create(part, links, 'comments', 'comments/comment').path;
    let authorsPath = related(rels, source.mainPart, 'commentAuthors');
    const authors = authorsPath ? await readXml(zip, authorsPath) : parseXml(`<p:cmAuthorLst ${declarations(ns)}/>`);
    if (!authors) throw new Error(t('无法读取批注作者。'));
    authorsPath ??= create(source.mainPart, rels, 'commentAuthors', 'commentAuthors').path;
    const existing = children(root, 'cm');
    existing.forEach(cm => cm.remove());
    for (const [i, item] of items.entries()) {
      const old = item.sourceIndex === undefined ? undefined : existing[item.sourceIndex];
      const cm = old ?? element(root, ns.p, 'p:cm');
      if (!old || slide.duplicate) {
        const all = children(authors, 'cmAuthor');
        let author = all.find(a => old ? attr(a, 'id') === attr(old, 'authorId') : attr(a, 'name') === item.author);
        if (!author) {
          const id = nextId(new Set(all.map(a => number(a, 'id'))), 0, 0xffffffff);
          author = authors.appendChild(element(authors, ns.p, 'p:cmAuthor',
            { id, name: item.author, initials: Array.from(item.author).slice(0, 2).join(''), lastIdx: 0, clrIdx: id % 8 }));
        }
        const idx = String(number(author, 'lastIdx') + 1);
        author.setAttribute('lastIdx', idx);
        cm.setAttribute('authorId', attr(author, 'id')!);
        cm.setAttribute('idx', idx);
      }
      if (!old) {
        if (item.date) cm.setAttribute('dt', item.date);
        cm.append(element(cm, ns.p, 'p:pos', { x: 60 + i % 8 * 70, y: 60 + i % 8 * 70 }));
      }
      const text = child(cm, 'text') ?? cm.insertBefore(element(cm, ns.p, 'p:text'), child(cm, 'extLst') ?? null);
      text.textContent = item.text;
      root.append(cm);
    }
    saveXml(zip, path, root);
    saveXml(zip, authorsPath, authors);
  }

  return async (part: string, slide: EditableSlide) => {
    if (!reviewChanged(slide)) return;
    const path = relationshipPath(part);
    const links = await readXml(zip, path) ?? createRelationships();
    const original = slide.source?.original;
    if (slide.notes !== original?.notes) await writeNotes(part, links, slide.notes ?? '');
    if (!slide.commentsLocked && (slide.comments !== original?.comments || slide.duplicate)) await writeComments(part, links, slide);
    saveXml(zip, path, links);
  };
}
