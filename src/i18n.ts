import { english } from './en';

type Language = 'zh-CN' | 'en';
type Message = keyof typeof english;
const preference = 'owloffice.slide.language';
let language: Language = 'zh-CN';
const bindings: (() => void)[] = [];

export function chooseLanguage(query: string | null, saved: string | null, browser: string): Language {
  for (const value of [query, saved, browser]) {
    if (/^en(-|$)/i.test(value ?? '')) return 'en';
    if (/^zh(-|$)/i.test(value ?? '')) return 'zh-CN';
  }
  return 'zh-CN';
}

export function formatMessage(locale: Language, key: Message, ...args: (number | string)[]): string {
  const template = locale === 'en' ? english[key] : key;
  return template.replace(/\{(\d+)\}/g, (token, i) => args[i] === undefined ? token : String(args[i]));
}

export function t(key: Message, ...args: (number | string)[]) {
  return formatMessage(language, key, ...args);
}

// Only permanent controls belong here. Document-dependent panels refresh via their own sync methods.
export function onLanguageChange(update: () => void) {
  bindings.push(update);
}

function bindLabel(source: string, write: (label: string) => void) {
  const key = source.trim();
  if (!Object.hasOwn(english, key)) return;
  onLanguageChange(() => write(source.replace(key, () => t(key as Message))));
}

export function initializeLanguage(toggle: HTMLButtonElement, refresh: () => void, embedded?: { locale?: Language }) {
  // Capture the original shell once, before any presentation or user data is loaded.
  const walker = document.createTreeWalker(document.documentElement, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = node;
    bindLabel(text.nodeValue ?? '', value => { text.nodeValue = value; });
  }
  for (const element of document.querySelectorAll('[title],[aria-label],[placeholder],[alt],optgroup[label]')) {
    for (const name of ['title', 'aria-label', 'placeholder', 'alt', 'label']) {
      const value = element.getAttribute(name);
      if (value) bindLabel(value, label => element.setAttribute(name, label));
    }
  }
  function apply(locale: Language) {
    language = locale;
    document.documentElement.lang = locale;
    toggle.lang = locale === 'en' ? 'zh-CN' : 'en';
    for (const update of bindings) update();
  }
  let saved = null;
  try { saved = localStorage.getItem(preference); } catch { /* Storage may be blocked. */ }
  apply(embedded ? embedded.locale ?? chooseLanguage(null, null, navigator.language)
    : chooseLanguage(new URL(location.href).searchParams.get('lang'), saved, navigator.language));
  function change(locale: Language) {
    apply(locale);
    refresh();
  }
  toggle.onclick = () => {
    const next = language === 'en' ? 'zh-CN' : 'en';
    if (embedded) return change(next);
    try { localStorage.setItem(preference, next); } catch { /* The switch still works in this tab. */ }
    const url = new URL(location.href);
    url.searchParams.set('lang', next);
    history.replaceState(history.state, '', url);
    change(next);
  };
  return change;
}
