import type { EditablePresentation, EditableSlide } from './edit-session';
import { footerBox, effectiveFooters, footerDate, type FooterRole, footerRoles, footerText, type Footers } from './footers';
import { t } from './i18n';

const el = (id: string) => document.getElementById(id)!;
const input = (id: string) => el('footer-' + id) as HTMLInputElement;

export class FooterPane {
  private readonly pane = el('footer-pane');
  private readonly preview = el('footer-preview');
  private readonly trigger = el('edit-footers');
  private current?: EditableSlide;
  private master?: EditableSlide;
  private size?: EditablePresentation;

  constructor(prepare: () => void, private commit: (slide: EditableSlide) => void) {
    footerRoles.forEach((key, i) => this.bindMove(this.preview.children[i] as HTMLElement, key));
    this.trigger.onclick = () => {
      if (this.open) return this.close();
      prepare();
      this.preview.hidden = this.pane.hidden = false;
      this.trigger.setAttribute('aria-expanded', 'true');
      this.render();
    };
    const dismiss = () => { this.close(); this.trigger.focus(); };
    el('close-footers').onclick = dismiss;
    this.pane.onkeydown = e => {
      if (e.key === 'Escape') {
        e.preventDefault();
        this.render();
        dismiss();
      } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement && e.target.type === 'text') {
        e.preventDefault();
        e.target.blur();
      }
    };
    const patch = (changes: Partial<Footers>) => {
      if (this.current) this.commit({ ...this.current, footerEdit: { ...this.current.footerEdit, ...changes } });
    };
    input('number').onchange = () => patch({ sldNum: input('number').checked });
    input('title').onchange = () => patch({ hideTitle: input('title').checked });
    input('label').onchange = () => {
      patch({ ftr: input('label').checked ? input('text').value : false });
      if (input('label').checked) input('text').focus();
    };
    input('text').onchange = () => patch({ ftr: input('text').value });
    const date = () => patch({ dt: !input('date').checked ? false :
      input('auto').checked ? {} : { fixed: input('day').value.trim() || footerDate() } });
    for (const key of ['date', 'auto', 'fixed', 'day']) input(key).onchange = date;
    input('day').oninput = input('text').oninput = () => this.draw();
    el('footer-inherit').onclick = () => {
      if (!this.master || !this.current) return;
      const { dt, ftr, sldNum } = effectiveFooters(this.master);
      this.commit({ ...this.current, footerEdit: { dt, ftr, sldNum } });
    };
    el('footer-reset').onclick = () => {
      if (this.current) this.commit({ ...this.current, footerEdit: undefined, footerMoves: undefined });
    };
  }

  get open() { return !this.pane.hidden; }

  close() {
    this.pane.hidden = this.preview.hidden = true;
    this.trigger.setAttribute('aria-expanded', 'false');
  }

  sync(slide?: EditableSlide, deck?: EditablePresentation) {
    this.current = slide;
    this.size = deck;
    this.master = slide?.design?.kind === 'layout'
      ? deck?.slides.find(s => s.design?.kind === 'master' && s.design.owner === slide.design?.owner) : undefined;
    el('footer-tools').hidden = !slide?.design;
    if (!slide?.design) this.close();
    else if (this.open) this.render();
  }

  private render() {
    const slide = this.current;
    if (!slide?.design) return;
    const values = effectiveFooters(slide, this.master);
    const hidden = !!(slide.design.titleLayout && this.master && effectiveFooters(this.master).hideTitle);
    el('footer-scope').textContent = t(this.master ? '当前版式 · 关联 {0} 页' : '当前母版 · 关联 {0} 页', slide.design.uses);
    (el('footer-fields') as HTMLFieldSetElement).disabled = hidden;
    el('footer-title-option').hidden = !!this.master;
    el('footer-inherit').hidden = !this.master || hidden;
    input('title').checked = values.hideTitle;
    input('number').checked = values.sldNum;
    input('label').checked = values.ftr !== false;
    input('text').disabled = values.ftr === false;
    input('text').value = values.ftr || '';
    input('date').checked = !!values.dt;
    input('auto').disabled = input('fixed').disabled = !values.dt;
    input('fixed').checked = !!values.dt && values.dt.fixed !== undefined;
    input('auto').checked = !input('fixed').checked;
    input('day').disabled = !input('fixed').checked;
    input('day').value = values.dt && values.dt.fixed || footerDate();
    (el('footer-reset') as HTMLButtonElement).disabled = !slide.footerEdit && !slide.footerMoves;
    el('footer-hint').textContent = hidden ? t('此标题版式已在母版中隐藏页脚。') : t('应用并返回后，修改的字段会更新到关联页。');
    this.draw();
  }

  private bindMove(node: HTMLElement, key: FooterRole) {
    const move = (dx: number, dy: number, save: boolean) => {
      if (!this.current || !this.size || !this.open) return;
      const box = footerBox(this.current, this.master, key, this.size);
      const x = Math.max(0, Math.min(box.x + dx, this.size.width - box.width));
      const y = Math.max(0, Math.min(box.y + dy, this.size.height - box.height));
      node.style.left = x / this.size.width * 100 + '%';
      node.style.top = y / this.size.height * 100 + '%';
      if (save && (x !== box.x || y !== box.y)) {
        this.commit({ ...this.current, footerMoves: { ...this.current.footerMoves, [key]: { ...box, x, y } } });
      }
    };
    node.onkeydown = e => {
      const step = e.shiftKey ? 10 : 1;
      const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
      const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
      if (dx || dy) { e.preventDefault(); move(dx, dy, true); }
    };
    node.onpointerdown = start => {
      start.stopPropagation();
      if (start.button !== 0 || !start.isPrimary || !this.size) return;
      node.setPointerCapture(start.pointerId);
      const slide = this.current;
      const bounds = this.preview.getBoundingClientRect();
      const sx = this.size.width / bounds.width, sy = this.size.height / bounds.height;
      node.onpointermove = node.onpointerup = e => {
        if (e.pointerId !== start.pointerId || slide !== this.current) return;
        move((e.clientX - start.clientX) * sx, (e.clientY - start.clientY) * sy, e.type === 'pointerup');
      };
      node.onlostpointercapture = () => {
        node.onpointermove = node.onpointerup = null;
        if (this.open) this.draw();
      };
    };
  }

  private draw() {
    const size = this.size;
    if (!size || !this.current?.design) return;
    const values = effectiveFooters(this.current, this.master);
    values.ftr = input('text').value;
    if (input('fixed').checked) values.dt = { fixed: input('day').value };
    footerRoles.forEach((key, i) => {
      const node = this.preview.children[i] as HTMLElement;
      const box = footerBox(this.current!, this.master, key, size);
      node.textContent = key === 'sldNum' && values.sldNum ? '‹#›' : footerText(values, key, 1);
      node.hidden = !node.textContent;
      node.style.left = box.x / size.width * 100 + '%';
      node.style.top = box.y / size.height * 100 + '%';
      node.style.width = box.width / size.width * 100 + '%';
      node.style.height = box.height / size.height * 100 + '%';
    });
  }
}
