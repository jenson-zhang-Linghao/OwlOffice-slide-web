import type { LayerMove } from './arrange';

export type ObjectAction = LayerMove | 'cut' | 'copy' | 'paste' | 'duplicate' | 'edit' | 'group' | 'ungroup'
  | 'crop' | 'replace' | 'format' | 'flip-x' | 'flip-y' | 'rotate-left' | 'rotate-right' | 'delete' | 'select-all' | 'text-box' | 'pane' | 'background';

export class ObjectContextMenu {
  private readonly commands: HTMLButtonElement[];
  private readonly branches: HTMLButtonElement[];
  private branch?: { button: HTMLButtonElement; menu: HTMLElement };
  private anchor?: HTMLElement;

  constructor(private readonly root: HTMLElement, run: (action: ObjectAction) => void) {
    this.commands = Array.from(root.querySelectorAll('[data-object-action]'));
    this.branches = Array.from(root.querySelectorAll('[data-object-branch]'));
    root.addEventListener('beforetoggle', (event) => {
      if (event.newState === 'closed') this.closeBranch();
    });
    root.addEventListener('pointerover', (event) => {
      if (event.pointerType !== 'mouse' || !this.isOpen) return;
      const button = this.buttonAt(event.target);
      if (button?.closest('[role=menu]') !== root) return;
      if (button.dataset.objectBranch && !button.disabled) this.openBranch(button);
      else this.closeBranch();
    });
    root.addEventListener('click', (event) => {
      const button = this.buttonAt(event.target);
      if (!button || button.disabled || !this.isOpen) return;
      if (button.dataset.objectBranch) this.openBranch(button, true);
      else {
        const action = button.dataset.objectAction as ObjectAction;
        this.close(true);
        run(action);
      }
    });
    root.addEventListener('keydown', (event) => this.keydown(event));
    window.addEventListener('resize', () => this.close());
  }

  get isOpen() { return this.root.matches(':popover-open'); }

  open(x: number, y: number, anchor: HTMLElement, selected: boolean, actions: Record<ObjectAction, boolean>) {
    this.close();
    this.anchor = anchor;
    anchor.focus({ preventScroll: true });
    for (const group of this.root.querySelectorAll<HTMLElement>('[data-object-selection], [data-empty-slide]')) {
      group.hidden = group.hasAttribute('data-object-selection') ? !selected : selected;
    }
    for (const command of this.commands) {
      const action = command.dataset.objectAction as ObjectAction;
      command.disabled = !actions[action];
      if (action === 'crop' || action === 'replace') command.hidden = !actions.replace;
      if (action === 'edit') command.hidden = actions.replace;
    }
    for (const button of this.branches) button.disabled = !this.items(this.branchFor(button)).length;
    this.root.showPopover();
    this.place(this.root, x, y);
    this.items(this.root)[0]?.focus({ preventScroll: true });
  }

  close(restore = false) {
    if (!this.isOpen) return;
    this.root.hidePopover();
    if (restore) this.anchor?.focus({ preventScroll: true });
  }

  private buttonAt(target: EventTarget | null) {
    return target instanceof Element ? target.closest<HTMLButtonElement>('button[role=menuitem]') : null;
  }

  private items(menu: HTMLElement) {
    return Array.from(menu.querySelectorAll<HTMLButtonElement>('button[role=menuitem]:not(:disabled)'))
      .filter((button) => button.closest('[role=menu]') === menu && !button.closest('[hidden]'));
  }

  private branchFor(button: HTMLButtonElement) {
    return document.getElementById(button.dataset.objectBranch!)!;
  }

  private place(menu: HTMLElement, x: number, y: number) {
    const { width, height } = menu.getBoundingClientRect();
    menu.style.left = `${Math.max(8, Math.min(x, window.innerWidth - width - 8))}px`;
    menu.style.top = `${Math.max(8, Math.min(y, window.innerHeight - height - 8))}px`;
  }

  private openBranch(button: HTMLButtonElement, focus = false) {
    if (this.branch?.button !== button) {
      this.closeBranch();
      const menu = this.branchFor(button);
      const row = button.getBoundingClientRect();
      const parent = this.root.getBoundingClientRect();
      menu.showPopover();
      const width = menu.getBoundingClientRect().width;
      const right = window.innerWidth - parent.right - 8;
      const left = parent.left - 8;
      const x = right >= width || right >= left ? parent.right - 1 : parent.left - width + 1;
      this.place(menu, x, row.top - 4);
      button.setAttribute('aria-expanded', 'true');
      this.branch = { button, menu };
    }
    if (focus) this.items(this.branch.menu)[0]?.focus({ preventScroll: true });
  }

  private closeBranch(restore = false) {
    const branch = this.branch;
    if (!branch) return;
    this.branch = undefined;
    if (branch.menu.matches(':popover-open')) branch.menu.hidePopover();
    branch.button.setAttribute('aria-expanded', 'false');
    if (restore) branch.button.focus({ preventScroll: true });
  }

  private keydown(event: KeyboardEvent) {
    event.stopPropagation();
    const button = this.buttonAt(event.target);
    const menu = button?.closest<HTMLElement>('[role=menu]') ?? this.root;
    if (event.key === 'Tab') this.close();
    if (event.key === 'Escape') {
      event.preventDefault();
      if (this.branch) this.closeBranch(true);
      else this.close(true);
    }
    if (event.key === 'ArrowRight' && button?.dataset.objectBranch) {
      event.preventDefault();
      this.openBranch(button, true);
    }
    if (event.key === 'ArrowLeft' && menu !== this.root) {
      event.preventDefault();
      this.closeBranch(true);
    }
    if (!['Home', 'End', 'ArrowUp', 'ArrowDown'].includes(event.key)) return;
    event.preventDefault();
    if (menu === this.root) this.closeBranch();
    const items = this.items(menu);
    const current = button ? items.indexOf(button) : -1;
    const offset = event.key === 'ArrowUp' ? -1 : 1;
    const index = event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 : (current + offset + items.length) % items.length;
    items[index]?.focus();
  }
}
