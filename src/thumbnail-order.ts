const slideMime = 'application/x-owloffice-slide';

// The marker denotes a gap before removing the dragged slide.
export function destination(from: number, gap: number) {
  return gap > from ? gap - 1 : gap;
}

export function bindThumbnailOrder(rail: HTMLElement, buttons: HTMLButtonElement[],
  enabled: () => boolean, move: (from: number, gap: number) => void) {
  let source: HTMLButtonElement | undefined;
  let marker: HTMLButtonElement | undefined;
  const horizontal = matchMedia('(max-width: 560px)');
  const clearMarker = () => {
    marker?.removeAttribute('data-drop');
    marker = undefined;
  };
  const clear = () => {
    clearMarker();
    source?.removeAttribute('data-dragging');
    source = undefined;
  };
  const target = (event: DragEvent) => {
    if (!source || !enabled() || !event.dataTransfer?.types.includes(slideMime)) return;
    const from = buttons.indexOf(source);
    if (from < 0) return;
    const row = horizontal.matches;
    const before = buttons.findIndex(button => {
      if (button.hidden) return false;
      const box = button.getBoundingClientRect();
      return row ? event.clientX < box.left + box.width / 2 : event.clientY < box.top + box.height / 2;
    });
    const gap = before < 0 ? buttons.length : before;
    return { from, to: destination(from, gap), gap };
  };
  rail.addEventListener('dragstart', event => {
    const button = (event.target as Element).closest<HTMLButtonElement>('.thumbnail');
    if (!button || !event.dataTransfer || !enabled() || buttons.length < 2) {
      event.preventDefault();
      return;
    }
    source = button;
    source.setAttribute('data-dragging', '');
    event.dataTransfer.setData(slideMime, String(buttons.indexOf(button)));
    event.dataTransfer.effectAllowed = 'move';
  });
  rail.addEventListener('dragover', event => {
    const slot = target(event);
    if (!slot) return;
    event.preventDefault();
    event.dataTransfer!.dropEffect = 'move';
    clearMarker();
    if (slot.from === slot.to) return;
    marker = buttons[slot.gap] ?? buttons.at(-1);
    marker?.setAttribute('data-drop', slot.gap === buttons.length ? 'after' : 'before');
  });
  rail.addEventListener('dragleave', event => {
    if (!(event.relatedTarget instanceof Node && rail.contains(event.relatedTarget))) clearMarker();
  });
  rail.addEventListener('drop', event => {
    const slot = target(event);
    if (!slot) return;
    event.preventDefault();
    clear();
    if (slot.from !== slot.to) move(slot.from, slot.gap);
  });
  rail.addEventListener('dragend', clear);
  return clear;
}
