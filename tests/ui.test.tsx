import { after, afterEach, describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import {
  byId,
  cleanup,
  click,
  clickButton,
  clickTab,
  dialog,
  findButton,
  findTab,
  hasText,
  mount,
  setValue,
  tick,
  waitFor,
  waitForGone,
  waitForText,
  within,
} from './uiHelpers';
import { asUser, hireValues, newSite, person, setUpSite, submittersGroup, taskOwnersGroup, template, activeFields } from './helpers';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { jsdomWindow } from './uiEnv';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';

afterEach(() => cleanup());

// jsdom keeps timers alive; closing the window lets the process exit when the tests are done.
after(() => { cleanup(); jsdomWindow.close(); });

/** A set-up site with templates and one submitted hire (Ian has two tasks, Hana one, Maya one). */
async function siteWithHire(): Promise<Awaited<ReturnType<typeof setUpSite>>> {
  const site = await setUpSite();
  const { sp, svc } = site;
  await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3, sortOrder: 10, instructions: 'Use the standard template.' }));
  await svc.saveTemplate(template({ title: 'Order laptop', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -10, sortOrder: 20, conditionField: 'EquipmentNeeded', conditionValues: ['Laptop'] }));
  await svc.saveTemplate(template({ title: 'Welcome meeting', assignToManager: true, dueOffsetDays: 1, sortOrder: 30 }));
  await svc.saveTemplate(template({ title: 'Payroll setup', assignedTo: person(sp, 'Hana Hr'), dueOffsetDays: -5, sortOrder: 40 }));
  const fields = await activeFields(svc);
  await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
  sp.emails.length = 0;
  return site;
}

describe('first run', () => {
  it('lets a site owner run setup from the page', async () => {
    const { sp, svc } = newSite();
    await mount(svc);
    await waitForText('Set up Smart Onboarding');
    assert.ok(hasText('Onboarding Hires'));
    assert.ok(hasText('Not created'));
    await clickButton('Set up now');
    await waitFor(() => findTab('Admin'), 'the Admin tab after setup');
    assert.equal(Object.keys(sp.lists).length, 4);
    assert.ok(findTab('New request'));
    assert.ok(findTab('My tasks'));
    assert.ok(findTab('People'));
  });

  it('tells a non-owner that setup has not happened', async () => {
    const { sp, svc } = newSite();
    sp.signInAs(sp.user('Ian IT').id, []);
    await mount(svc);
    await waitForText("isn't set up on this site yet");
    assert.equal(findButton('Set up now'), null);
  });

  it('shows a clear message to someone with no access', async () => {
    const site = await setUpSite();
    const svc = asUser(site, site.sp.user('Maya Manager').id, []);
    await mount(svc);
    await waitForText("You don't have access to onboarding yet");
    assert.equal(findTab('My tasks'), null);
  });

  it('offers to try again when the site cannot be read', async () => {
    const { sp, svc } = newSite();
    sp.failWhen = () => true;
    await mount(svc);
    await waitForText("Couldn't load Smart Onboarding");
    sp.failWhen = null;
    await clickButton('Try again');
    await waitForText('Set up Smart Onboarding');
  });
});

describe('roles', () => {
  it('shows a task owner only My tasks', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Ian IT').id, [taskOwnersGroup(site.sp)]);
    await mount(svc);
    await waitFor(() => findTab('My tasks'), 'My tasks tab');
    assert.equal(findTab('People'), null);
    assert.equal(findTab('New request'), null);
    assert.equal(findTab('Admin'), null);
  });

  it('shows a submitter My tasks, New hire and Hires but not Admin', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Hana Hr').id, [submittersGroup(site.sp)]);
    await mount(svc);
    await waitFor(() => findTab('New request'), 'New request tab');
    assert.ok(findTab('My tasks'));
    assert.ok(findTab('People'));
    assert.equal(findTab('Admin'), null);
  });

  it('opens on My tasks when the person has open tasks, with a count', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Ian IT').id, [taskOwnersGroup(site.sp)]);
    await mount(svc);
    await waitForText('Create accounts');
    assert.match(findTab('My tasks')!.textContent || '', /2/);
  });

  it('opens on New hire when the submitter has no tasks', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Nobody Email').id, [submittersGroup(site.sp)]);
    await mount(svc);
    await waitForText('New hire details');
  });

  it('honors the tab chosen in the property pane', async () => {
    const site = await siteWithHire();
    await mount(site.svc, 'hires');
    await waitForText('Ada Lovelace');
    assert.equal(hasText('New hire details'), false);
  });
});

describe('My tasks', () => {
  it('lists the person\'s tasks with counts and completes one', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    const svc = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);
    await mount(svc);
    await waitForText('Create accounts');
    assert.ok(hasText('Order laptop'));
    assert.ok(!hasText('Payroll setup'), 'someone else\'s task must not appear');
    assert.ok(hasText('Ada Lovelace'));
    assert.ok(hasText('Overdue'));

    const box = await waitFor(() => document.querySelector<HTMLInputElement>('input[aria-label="Mark complete: Create accounts"]'), 'checkbox');
    await click(box);
    await waitFor(() => sp.rows(LIST_TITLES.tasks).filter((r) => r.TaskStatus === 'Complete').length === 1, 'task saved as complete');
    await waitFor(() => document.querySelector('input[aria-label="Mark complete: Create accounts"]') === null, 'task to leave the Open list');
    assert.match(findTab('My tasks')!.textContent || '', /1/);

    await clickTab('Completed');
    await waitFor(() => document.querySelector('input[aria-label="Reopen: Create accounts"]'), 'completed task');
    assert.ok(!hasText('Order laptop'));
  });

  it('shows instructions on request and starts a task', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    const svc = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);
    await mount(svc);
    await waitForText('Create accounts');
    await clickButton('Show instructions');
    await waitForText('Use the standard template.');
    await clickButton('Start');
    await waitFor(() => sp.rows(LIST_TITLES.tasks).some((r) => r.TaskStatus === 'In progress'), 'in-progress status saved');
    await waitForText('In progress');
  });

  it('shows an encouraging empty state when nothing is assigned', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Maya Manager').id, [submittersGroup(site.sp)]);
    await mount(svc, 'tasks');
    await waitForText('Welcome meeting');
    const hana = asUser(site, site.sp.user('Nobody Email').id, [taskOwnersGroup(site.sp)]);
    cleanup();
    await mount(hana);
    await waitForText('No tasks assigned to you');
  });

  it('lets a site owner view everyone\'s tasks', async () => {
    const { svc } = await siteWithHire();
    await mount(svc, 'tasks');
    await waitFor(() => findTab('My tasks'), 'tabs');
    assert.ok(!hasText('Payroll setup'));
    const toggle = await waitFor(() => document.querySelector<HTMLInputElement>('input[role="switch"]'), 'switch');
    await click(toggle);
    await waitForText('Payroll setup');
    assert.ok(hasText('Hana Hr'));
  });

  it('shows an error and reloads when saving a task fails', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    const svc = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);
    await mount(svc);
    await waitForText('Create accounts');
    sp.failWhen = (r) => r.method === 'POST' && r.url.indexOf('/items(') > 0;
    const box = await waitFor(() => document.querySelector<HTMLInputElement>('input[aria-label="Mark complete: Create accounts"]'), 'checkbox');
    await click(box);
    await waitForText('Writing');
    sp.failWhen = null;
    assert.ok(document.querySelector('input[aria-label="Mark complete: Create accounts"]'));
  });
});

describe('New hire', () => {
  it('validates required answers before submitting', async () => {
    const site = await siteWithHire();
    const svc = asUser(site, site.sp.user('Hana Hr').id, [submittersGroup(site.sp)]);
    await mount(svc, 'newHire');
    await waitForText('New hire details');
    await clickButton('Submit new hire');
    await waitForText('Full name is required.');
    assert.ok(hasText('Start date is required.'));
    assert.ok(hasText('Manager is required.'));
    assert.equal(site.sp.rows(LIST_TITLES.hires).length, 1, 'nothing new was saved');
  });

  it('shows the task preview to admins only', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    await mount(asUser(site, sp.user('Hana Hr').id, [submittersGroup(sp)]), 'newHire');
    await waitForText('New hire details');
    assert.ok(!hasText('Tasks that will be created'));
  });

  it('submits a hire end to end, previewing and then creating the tasks', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    const before = sp.rows(LIST_TITLES.tasks).length;
    const svc = asUser(site, 1, [sp.ownersGroupId]);
    await mount(svc, 'newHire');
    await waitForText('New hire details');
    assert.ok(hasText('Tasks that will be created'));
    assert.ok(hasText('Create accounts'));
    assert.ok(!hasText('Order laptop'), 'a rule-based task is not previewed until its answer is chosen');

    await setValue(byId('onb-field-Title')!, 'Katherine Johnson');
    await setValue(byId('onb-field-StartDate')!, '2027-02-01');
    await setValue(byId('onb-field-JobTitle')!, 'Mathematician');
    await setValue(byId('onb-field-Department')!, 'Research');

    const laptop = within(document.body, 'input[type="checkbox"]').filter((i) => (i.parentElement?.textContent || '').indexOf('Laptop') >= 0)[0];
    await click(laptop);
    await waitForText('Order laptop');

    const manager = byId('onb-field-Manager') as HTMLInputElement;
    await setValue(manager, 'maya');
    const option = await waitFor(() => document.querySelector<HTMLElement>('[role="option"]'), 'people search result');
    await click(option);
    await waitFor(() => hasText('Maya Manager'), 'chosen manager');

    await clickButton('Submit new hire');
    await waitForText('Katherine Johnson has been submitted');
    assert.ok(hasText('tasks were created') || hasText('task was created'));

    const hires = sp.rows(LIST_TITLES.hires);
    assert.equal(hires.length, 2);
    const hire = hires.filter((h) => h.Title === 'Katherine Johnson')[0];
    assert.equal(hire.ManagerId, sp.user('Maya Manager').id);
    assert.deepEqual(hire.EquipmentNeeded, ['Laptop']);
    assert.equal(sp.rows(LIST_TITLES.tasks).length - before, 4);
    assert.ok(sp.emails.length >= 2);

    await clickButton('Add another hire');
    await waitForText('New hire details');
    assert.equal((byId('onb-field-Title') as HTMLInputElement).value, '');
  });

  it('switches to the departure form and creates departure tasks', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    await site.svc.saveTemplate(template({ title: 'Disable accounts', process: 'Offboarding', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: 0, sortOrder: 10 }));
    const svc = asUser(site, 1, [sp.ownersGroupId]);
    await mount(svc, 'newHire');
    await waitForText('New hire details');
    assert.ok(byId('onb-field-StartDate'));

    await clickTab('Departure');
    await waitForText('Departure details');
    await waitFor(() => byId('onb-field-LastDay'), 'the departure form');
    assert.equal(byId('onb-field-StartDate'), null);
    assert.ok(hasText('Disable accounts'));
    assert.ok(!hasText('Create accounts'), 'new hire templates are not previewed on the departure form');

    await clickButton('Submit departure');
    await waitForText('Last day is required.');
    assert.ok(hasText('Reason for leaving is required.'));

    await setValue(byId('onb-field-Title')!, 'Linus Leaver');
    await setValue(byId('onb-field-LastDay')!, '2027-03-05');
    await setValue(byId('onb-field-ReasonForLeaving')!, 'Retirement');
    await setValue(byId('onb-field-Manager') as HTMLInputElement, 'maya');
    const option = await waitFor(() => document.querySelector<HTMLElement>('[role="option"]'), 'people search result');
    await click(option);
    await waitFor(() => hasText('Maya Manager'), 'chosen manager');
    await clickButton('Submit departure');
    await waitForText('Linus Leaver has been submitted');
    assert.ok(hasText('for the') && hasText('last day'));

    const row = sp.rows(LIST_TITLES.hires).filter((h) => h.Title === 'Linus Leaver')[0];
    assert.equal(row.Process, 'Offboarding');
    const tasks = sp.rows(LIST_TITLES.tasks).filter((t) => t.Process === 'Offboarding');
    assert.equal(tasks.length, 1);
    await clickButton('Add another departure');
    await waitForText('Departure details');
  });

  it('keeps the form and shows the problem when saving fails', async () => {
    const site = await siteWithHire();
    const { sp } = site;
    const svc = asUser(site, sp.user('Hana Hr').id, [submittersGroup(sp)]);
    await mount(svc, 'newHire');
    await waitForText('New hire details');
    await setValue(byId('onb-field-Title')!, 'Alan Turing');
    await setValue(byId('onb-field-StartDate')!, '2027-02-01');
    await setValue(byId('onb-field-JobTitle')!, 'Cryptanalyst');
    await setValue(byId('onb-field-Department')!, 'Research');
    await setValue(byId('onb-field-Manager')!, 'maya');
    await click(await waitFor(() => document.querySelector<HTMLElement>('[role="option"]'), 'search result'));
    sp.failWhen = (r) => r.method === 'POST' && r.url.indexOf("getbytitle('Onboarding Hires')/items") > 0;
    await clickButton('Submit new hire');
    await waitForText('could not be fully submitted');
    sp.failWhen = null;
    assert.equal((byId('onb-field-Title') as HTMLInputElement).value, 'Alan Turing');
  });
});

describe('Hires', () => {
  it('shows progress, details and tasks, then deletes a hire', async () => {
    const { sp, svc } = await siteWithHire();
    await mount(svc, 'hires');
    await waitForText('Ada Lovelace');
    assert.ok(hasText('0 of 4 tasks done'));
    assert.ok(hasText('Not started'));

    const row = await waitFor(() => document.querySelector<HTMLElement>('button[aria-expanded]'), 'hire row');
    await click(row);
    await waitForText('Create accounts');
    assert.ok(hasText('Analyst'));
    assert.ok(hasText('Maya Manager'));
    assert.ok(hasText('Laptop, Monitor'));

    await clickButton('Delete');
    await waitFor(() => dialog(), 'confirm dialog');
    assert.ok(hasText('Delete Ada Lovelace?'));
    await click(within(dialog()!, 'button').filter((b) => b.textContent === 'Delete')[0]);
    await waitForText('No hires or departures have been submitted yet.');
    assert.equal(sp.rows(LIST_TITLES.hires).length, 0);
    assert.equal(sp.rows(LIST_TITLES.tasks).length, 0);
  });

  it('flags a hire whose tasks were never created and fills them in', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT') }));
    const fields = await activeFields(svc);
    sp.failWhen = (r) => r.method === 'POST' && r.url.indexOf("getbytitle('Onboarding Tasks')/items") > 0;
    const templates = await svc.getTemplates(false);
    await assert.rejects(() => svc.submitHire(fields, hireValues(sp), templates));
    sp.failWhen = null;

    await mount(svc, 'hires');
    await waitForText('Tasks pending');
    await click(await waitFor(() => document.querySelector<HTMLElement>('button[aria-expanded]'), 'hire row'));
    await clickButton('Create missing tasks');
    await waitForText('1 task created');
    await waitFor(() => sp.rows(LIST_TITLES.tasks).length === 1, 'the task');
    await waitForText('Not started');
  });

  it('filters by search and by completion', async () => {
    const { svc, sp } = await siteWithHire();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp, { Title: 'Zed Zebra' }), []);
    await mount(svc, 'hires');
    await waitForText('Zed Zebra');
    await setValue(document.querySelector<HTMLInputElement>('input[placeholder="Search people"]')!, 'zebra');
    await waitForGone('Ada Lovelace');
    assert.ok(hasText('Zed Zebra'));
    await setValue(document.querySelector<HTMLInputElement>('input[placeholder="Search people"]')!, '');
    await clickTab('Complete');
    await waitFor(() => !hasText('Ada Lovelace'), 'in-progress hire to be hidden');
  });
});

describe('Admin', () => {
  it('adds a task template', async () => {
    const { sp, svc } = await setUpSite();
    await mount(svc, 'admin');
    await waitForText('Add task template');
    await clickButton('Add task template');
    await waitFor(() => dialog(), 'template dialog');
    const d = dialog()!;
    await setValue(within(d, 'input')[0], 'Set up phone');
    const search = d.querySelector<HTMLInputElement>('input[placeholder="Search by name or email"]')!;
    await setValue(search, 'ian');
    await click(await waitFor(() => d.querySelector<HTMLElement>('[role="option"]'), 'person result'));
    await setValue(d.querySelector<HTMLInputElement>('input[type="number"]')!, '-2');
    await click(within(d, 'button').filter((b) => b.textContent === 'Save')[0]);
    await waitFor(() => !dialog(), 'dialog to close');
    await waitForText('Set up phone');
    const rows = sp.rows(LIST_TITLES.templates);
    assert.equal(rows.length, 1);
    assert.equal(rows[0].Title, 'Set up phone');
    assert.equal(rows[0].DueOffsetDays, -2);
    assert.equal(rows[0].AssignedToId, sp.user('Ian IT').id);
  });

  it('requires an assignee', async () => {
    const { svc } = await setUpSite();
    await mount(svc, 'admin');
    await clickButton('Add task template');
    await waitFor(() => dialog(), 'template dialog');
    await setValue(within(dialog()!, 'input')[0], 'No one');
    await click(within(dialog()!, 'button').filter((b) => b.textContent === 'Save')[0]);
    await waitForText('Choose who the task is assigned to.');
  });

  it('adds an intake form question that then appears on the form', async () => {
    const { sp, svc } = await setUpSite();
    await mount(svc, 'admin');
    await clickTab('Forms');
    await waitForText('Add question');
    await clickButton('Add question');
    await waitFor(() => dialog(), 'question dialog');
    const d = dialog()!;
    await setValue(within(d, 'input')[0], 'Shirt size');
    await setValue(d.querySelector<HTMLSelectElement>('select')!, 'Choice');
    await setValue(d.querySelector<HTMLTextAreaElement>('textarea')!, 'S\nM\nL');
    await click(within(d, 'button').filter((b) => b.textContent === 'Save')[0]);
    await waitFor(() => !dialog(), 'dialog to close');
    await waitForText('Shirt size');
    assert.ok(sp.list(LIST_TITLES.hires).fields.some((f) => f.name === 'ShirtSize' && f.type === 'Choice'));

    await clickTab('New request');
    await waitForText('New hire details');
    const select = await waitFor(() => byId<HTMLSelectElement>('onb-field-ShirtSize'), 'the new question');
    assert.deepEqual(within(select, 'option').map((o) => o.textContent), ['Select…', 'S', 'M', 'L']);
  });

  it('shows who can do what and sends overdue reminders', async () => {
    const { sp, svc } = await siteWithHire();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp, { Title: 'Past Hire', StartDate: addDays(todayDateOnly(), -2) }), await svc.getTemplates(false));
    await mount(svc, 'admin');
    await clickTab('Access and setup');
    await waitForText('Who can do what');
    assert.ok(hasText('Onboarding Submitters'));
    assert.ok(hasText('Onboarding Task Owners'));
    assert.ok(hasText('Site owners'));
    await clickButton('Email overdue reminders');
    await waitForText('Send overdue reminders?');
    await clickButton('Send');
    await waitForText('Reminders sent to 3 people');
  });

  it('repairs setup from the access tab', async () => {
    const { sp, svc } = await setUpSite();
    sp.list(LIST_TITLES.tasks).fields = sp.list(LIST_TITLES.tasks).fields.filter((f) => f.name !== 'DueDate');
    await mount(svc, 'admin');
    await waitForText('Set up Smart Onboarding');
  });
});

describe('theme', () => {
  it('renders without error for the dark theme', async () => {
    const site = await siteWithHire();
    const React = await import('react');
    const ReactDOM = await import('react-dom');
    const { act } = await import('react-dom/test-utils');
    const { App } = await import('../src/webparts/smartOnboarding/components/App');
    const { DEFAULT_BRAND } = await import('../src/webparts/smartOnboarding/utils/theme');
    const container = document.createElement('div');
    document.body.appendChild(container);
    await act(async () => {
      ReactDOM.render(React.createElement(App, { service: site.svc, defaultTab: 'hires', brand: DEFAULT_BRAND, isInverted: true }), container);
    });
    await waitForText('Ada Lovelace');
    await tick();
  });
});


describe('People view with departures', () => {
  it('labels departures and filters by kind', async () => {
    const site = await siteWithHire();
    const { sp, svc } = site;
    await svc.saveTemplate(template({ title: 'Disable accounts', process: 'Offboarding', assignedTo: person(sp, 'Ian IT'), sortOrder: 10 }));
    const fields = await svc.getFormFields(false, 'Offboarding');
    await svc.submitHire(fields, {
      Title: 'Linus Leaver', LastDay: '2027-03-05', Manager: person(sp, 'Maya Manager'), ReasonForLeaving: 'Resignation',
    }, await svc.getTemplates(false, 'Offboarding'), undefined, 'Offboarding');
    await mount(svc, 'hires');
    await waitForText('Linus Leaver');
    assert.ok(hasText('Ada Lovelace'));
    assert.ok(hasText('Last day'));
    assert.ok(hasText('Offboarding'));

    await clickTab('Departures');
    await waitForGone('Ada Lovelace');
    assert.ok(hasText('Linus Leaver'));
    await clickTab('New hires');
    await waitForGone('Linus Leaver');
    assert.ok(hasText('Ada Lovelace'));
  });
});
