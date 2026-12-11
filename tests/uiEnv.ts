/**
 * Gives Node a browser-like environment (jsdom) so React and Fluent UI can render.
 * Import this before anything that touches `document`.
 */
import { JSDOM } from 'jsdom';

const dom = new JSDOM('<!doctype html><html><head></head><body></body></html>', {
  url: 'https://contoso.sharepoint.com/sites/people/SitePages/Onboarding.aspx',
  pretendToBeVisual: true,
});

const g: any = globalThis;
const win: any = dom.window;

// Expose every window property the global scope does not already have.
const SKIP = ['window', 'document', 'navigator', 'self', 'top', 'parent', 'frames', 'globalThis', 'location'];
Object.getOwnPropertyNames(win).forEach((key) => {
  if (key in g || SKIP.indexOf(key) >= 0) return;
  try {
    Object.defineProperty(g, key, { configurable: true, get: () => win[key], set: (v) => { win[key] = v; } });
  } catch { /* some properties cannot be redefined */ }
});
g.window = win;
g.self = win;
g.document = win.document;
g.location = win.location;
Object.defineProperty(g, 'navigator', { configurable: true, value: win.navigator });
g.IS_REACT_ACT_ENVIRONMENT = true;
// React's scheduler would otherwise use Node's MessageChannel, whose open port keeps the process
// alive after the tests finish.  Without it the scheduler falls back to setTimeout.
g.MessageChannel = undefined;

if (!win.matchMedia) {
  win.matchMedia = (query: string) => ({
    matches: false, media: query, onchange: null,
    addListener: () => undefined, removeListener: () => undefined,
    addEventListener: () => undefined, removeEventListener: () => undefined, dispatchEvent: () => false,
  });
}
class NoopObserver {
  public observe(): void { /* not needed */ }
  public unobserve(): void { /* not needed */ }
  public disconnect(): void { /* not needed */ }
  public takeRecords(): unknown[] { return []; }
}
['ResizeObserver', 'IntersectionObserver'].forEach((name) => {
  if (!win[name]) win[name] = NoopObserver;
  if (!g[name]) g[name] = NoopObserver;
});
win.HTMLElement.prototype.scrollIntoView = (): void => undefined;
win.Element.prototype.scrollTo = (): void => undefined;
win.scrollTo = (): void => undefined;

// Fluent logs a warning for every missing CSS feature in jsdom; keep the test output readable.
const originalError = console.error;
console.error = (...args: unknown[]): void => {
  const text = String(args[0] ?? '');
  if (/not wrapped in act|Not implemented|Could not parse CSS|useLayoutEffect does nothing/.test(text)) return;
  originalError.apply(console, args as any);
};

export const jsdomWindow = win;
