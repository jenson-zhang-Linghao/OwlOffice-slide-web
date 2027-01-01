export type SlideLocale = 'zh-CN' | 'en';

export interface SlideOptions {
  locale?: SlideLocale;
  /** Handle Save and Ctrl/Cmd+S. Reject on failure to keep changes marked unsaved. */
  onSave?: (file: File) => void | Promise<void>;
  /** Force the browsing UI until the host calls setReadOnly(false). */
  readOnly?: boolean;
  /** Start in temporary browse mode, with an exit button. */
  browseMode?: boolean;
  /** Show the browse button in the editing ribbon. Defaults to true. */
  showBrowseMode?: boolean;
}

export type SlideInput = File | Blob | ArrayBuffer | Uint8Array;

export interface SlideEditor {
  /** Detect the format from the file contents. Save and export preserve the detected PPT or PPTX format. */
  open(input: SlideInput | Promise<SlideInput>, filename?: string): Promise<void>;
  readonly format: 'ppt' | 'pptx' | undefined;
  exportFile(): Promise<File>;
  /** Returns false on picker cancellation. Download fallback returns true but leaves dirty unchanged. */
  save(): Promise<boolean>;
  readonly dirty: boolean;
  setReadOnly(value: boolean): void;
  setBrowseMode(value: boolean): void;
  setLocale(locale: SlideLocale): void;
  /** Navigate by one-based slide number. */
  goToSlide(number: number): void;
  readonly currentSlide: number;
  readonly slideCount: number;
  readonly isBrowsing: boolean;
  destroy(): void;
}

/** @internal */
export interface SlideHost {
  options: SlideOptions;
  blank: () => ArrayBuffer;
  api?: Omit<SlideEditor, 'destroy'>;
}

// Replaced by scripts/build-library.mjs with first-party application assets.
declare const SLIDE_SHELL: string;
declare const SLIDE_CSS: string;
declare const SLIDE_RUNTIME: string;
declare const SLIDE_BLANK: string;

/** Mount an independent editor. The container must be connected and have a height. */
export function createSlideEditor(container: HTMLElement, options: SlideOptions = {}): SlideEditor {
  if (!container.isConnected) throw new Error('Mount the editor in a connected element.');
  const frame = container.ownerDocument.createElement('iframe');
  frame.title = 'OwlOffice Slide';
  frame.allowFullscreen = true;
  frame.style.cssText = 'display:block;width:100%;height:100%;border:0';
  container.append(frame);
  const host: SlideHost = {
    options: { ...options, onSave: options.onSave && (file =>
      options.onSave!(new File([file], file.name, { type: file.type }))) },
    blank: () => Uint8Array.from(atob(SLIDE_BLANK), char => char.charCodeAt(0)).buffer,
  };
  // Each instance owns its document, CSS, keyboard shortcuts and fullscreen state.
  // File names and contents are passed through the API, never through HTML.
  try {
    const doc = frame.contentDocument!;
    doc.documentElement.innerHTML = SLIDE_SHELL;
    const style = doc.createElement('style');
    style.textContent = SLIDE_CSS;
    doc.head.append(style);
    Object.assign(frame.contentWindow!, { __owlSlide: host });
    const script = doc.createElement('script');
    script.textContent = SLIDE_RUNTIME;
    doc.body.append(script);
    if (!host.api) throw new Error('Slide initialization failed. Check the page content security policy.');
  } catch (error) {
    frame.remove();
    throw error;
  }

  function api() {
    if (!host.api || !frame.isConnected) throw new Error('Slide instance is no longer mounted.');
    return host.api;
  }
  return {
    open: async (input, filename) => api().open(input, filename),
    get format() { return api().format; },
    save: async () => api().save(),
    get dirty() { return api().dirty; },
    exportFile: async () => {
      const result = await api().exportFile();
      return new File([result], result.name, { type: result.type });
    },
    setReadOnly: value => api().setReadOnly(value),
    setBrowseMode: value => api().setBrowseMode(value),
    setLocale: locale => api().setLocale(locale),
    goToSlide: number => api().goToSlide(number),
    get currentSlide() { return api().currentSlide; },
    get slideCount() { return api().slideCount; },
    get isBrowsing() { return api().isBrowsing; },
    destroy() {
      host.api = undefined;
      frame.remove();
    },
  };
}

export function createSlideViewer(container: HTMLElement, options: Omit<SlideOptions, 'readOnly'> = {}): SlideEditor {
  return createSlideEditor(container, { ...options, readOnly: true });
}
