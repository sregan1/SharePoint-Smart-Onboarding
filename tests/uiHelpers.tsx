import { ILaunch } from '../src/webparts/smartOnboarding/utils/launch';
import './uiEnv';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { act } from 'react-dom/test-utils';
import { App } from '../src/webparts/smartOnboarding/components/App';
import { OnboardingService } from '../src/webparts/smartOnboarding/services/OnboardingService';
import { DEFAULT_BRAND } from '../src/webparts/smartOnboarding/utils/theme';

export interface IMounted {
  container: HTMLElement;
  unmount: () => void;
}

const mounted: IMounted[] = [];

export async function mount(service: OnboardingService, defaultTab: 'auto' | 'tasks' | 'newHire' | 'hires' | 'admin' = 'auto', launch?: ILaunch): Promise<IMounted> {
  const container = document.createElement('div');
  document.body.appendChild(container);
  await act(async () => {
    ReactDOM.render(React.createElement(App, { service, defaultTab, brand: DEFAULT_BRAND, isInverted: false, launch }), container);
  });
  const m: IMounted = {
    container,
    unmount: () => {
      ReactDOM.unmountComponentAtNode(container);
      container.remove();
    },
  };
  mounted.push(m);
  return m;
}

export function cleanup(): void {
  while (mounted.length) mounted.pop()!.unmount();
  document.body.innerHTML = '';
}

export async function tick(ms = 20): Promise<void> {
  await act(async () => {
    await new Promise((r) => setTimeout(r, ms));
  });
}

export async function waitFor<T>(probe: () => T | null | undefined | false, what: string, timeout = 8000): Promise<T> {
  const start = Date.now();
  for (;;) {
    const v = probe();
    if (v) return v;
    if (Date.now() - start > timeout) {
      throw new Error(`Timed out waiting for ${what}.  Page text:\n${document.body.textContent?.replace(/\s+/g, ' ').slice(0, 1500)}`);
    }
    await tick();
  }
}

export function text(): string {
  return (document.body.textContent || '').replace(/\s+/g, ' ');
}

export function hasText(s: string): boolean {
  return text().indexOf(s) >= 0;
}

export async function waitForText(s: string, timeout?: number): Promise<void> {
  await waitFor(() => hasText(s), `text "${s}"`, timeout);
}

export async function waitForGone(s: string, timeout?: number): Promise<void> {
  await waitFor(() => !hasText(s), `text "${s}" to disappear`, timeout);
}

function candidates(selector: string, label: string, exact: boolean): HTMLElement[] {
  return Array.from(document.querySelectorAll<HTMLElement>(selector)).filter((el) => {
    const t = (el.textContent || '').replace(/\s+/g, ' ').trim();
    const aria = el.getAttribute('aria-label') || '';
    return exact ? t === label || aria === label : t.indexOf(label) === 0 || aria.indexOf(label) === 0;
  });
}

export function findButton(label: string, exact = false): HTMLElement | null {
  const all = candidates('button, [role="button"]', label, exact);
  return all.filter((b) => !(b as HTMLButtonElement).disabled)[0] || all[0] || null;
}

export function findTab(label: string): HTMLElement | null {
  return candidates('[role="tab"]', label, false)[0] || null;
}

export async function click(el: HTMLElement): Promise<void> {
  await act(async () => {
    el.click();
  });
}

export async function clickButton(label: string, exact = false): Promise<void> {
  const b = await waitFor(() => findButton(label, exact), `button "${label}"`);
  await click(b);
}

export async function clickTab(label: string): Promise<void> {
  const t = await waitFor(() => findTab(label), `tab "${label}"`);
  await click(t);
}

/** Sets the value of an input, textarea or select the way a user edit would. */
export async function setValue(el: HTMLElement, value: string): Promise<void> {
  await act(async () => {
    const proto = Object.getPrototypeOf(el);
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')!.set!;
    setter.call(el, value);
    const type = el.tagName === 'SELECT' ? 'change' : 'input';
    el.dispatchEvent(new window.Event(type, { bubbles: true }));
  });
}

export function byId<T extends HTMLElement = HTMLElement>(id: string): T | null {
  return document.getElementById(id) as T | null;
}

/** The dialog currently open, if any. */
export function dialog(): HTMLElement | null {
  return document.querySelector<HTMLElement>('[role="dialog"]');
}

export function within(root: HTMLElement, selector: string): HTMLElement[] {
  return Array.from(root.querySelectorAll<HTMLElement>(selector));
}
