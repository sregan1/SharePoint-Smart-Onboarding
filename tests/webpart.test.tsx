import { after, afterEach, describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { act } from 'react-dom/test-utils';
import { cleanup, findTab, tick, waitFor } from './uiHelpers';
import { jsdomWindow } from './uiEnv';
import { FakeSharePoint } from './fakeSharePoint';
import SmartOnboardingWebPart from '../src/webparts/smartOnboarding/SmartOnboardingWebPart';

afterEach(() => cleanup());
after(() => { cleanup(); jsdomWindow.close(); });

function newPart(): { part: any; sp: FakeSharePoint } {
  const sp = new FakeSharePoint();
  sp.signInAsOwner();
  const part: any = new (SmartOnboardingWebPart as any)();
  part.__setContext(sp.context());
  part.__setProperties({ defaultTab: 'auto' });
  return { part, sp };
}

const theme = { isInverted: false, palette: { themePrimary: '#8a2be2', themeDarkAlt: '#7a1fd0', themeDark: '#6a1bb0', themeDarker: '#50148a', themeLight: '#d9c2f5', themeLighter: '#efe4fb' } };

describe('web part lifecycle', () => {
  it('survives onThemeChanged and render before onInit (the SPFx "[object Object]" failure)', () => {
    const { part } = newPart();
    assert.doesNotThrow(() => part.onThemeChanged(theme));
    assert.doesNotThrow(() => part.render());
    assert.equal(part.domElement.innerHTML, '', 'nothing is painted before init');
  });

  it('does not read properties or context before init', () => {
    const { part } = newPart();
    // The stub throws if either getter is touched early, so reaching here proves neither was.
    part.onThemeChanged(undefined);
    part.render();
  });

  it('renders the app once initialized', async () => {
    const { part } = newPart();
    part.onThemeChanged(theme);
    await part.onInit();
    document.body.appendChild(part.domElement);
    await act(async () => { part.render(); });
    await waitFor(() => /Smart Onboarding/.test(part.domElement.textContent || ''), 'the app header');
    await waitFor(() => /Set up Smart Onboarding/.test(part.domElement.textContent || ''), 'the first-run setup');
    part.onDispose();
  });

  it('repaints on a theme change after init and keeps working', async () => {
    const { part, sp } = newPart();
    await part.onInit();
    document.body.appendChild(part.domElement);
    await act(async () => { part.render(); });
    await act(async () => { part.onThemeChanged({ ...theme, isInverted: true }); });
    await tick(50);
    assert.match(part.domElement.textContent || '', /Smart Onboarding/);
    part.onDispose();
  });

  it('opens the tab chosen in the property pane', async () => {
    const { part, sp } = newPart();
    await part.onInit();
    // Set the site up first so tabs exist.
    const { OnboardingService } = await import('../src/webparts/smartOnboarding/services/OnboardingService');
    await new OnboardingService(sp.context()).runSetup(() => undefined);
    part.__setProperties({ defaultTab: 'admin' });
    document.body.appendChild(part.domElement);
    await act(async () => { part.render(); });
    await waitFor(() => findTab('Admin'), 'the Admin tab');
    await waitFor(() => /Add task template/.test(part.domElement.textContent || ''), 'the Admin tab content');
    part.onDispose();
  });

  it('describes a property pane with a tab dropdown', async () => {
    const { part } = newPart();
    await part.onInit();
    const pane = part.getPropertyPaneConfiguration();
    const field = pane.pages[0].groups[0].groupFields[0];
    assert.equal(field.key, 'defaultTab');
    assert.deepEqual(field.options.options.map((o: any) => o.key), ['auto', 'tasks', 'newHire', 'hires', 'admin']);
    assert.equal(field.options.selectedKey, 'auto');
  });

  it('exposes a data version', () => {
    const { part } = newPart();
    assert.ok(part.dataVersion);
  });
});
