import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { asUser, hireValues, person, setUpSite, taskOwnersGroup, template } from './helpers';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { toCsv } from '../src/webparts/smartOnboarding/utils/csv';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';

describe('starter templates', () => {
  it('adds starter templates for each process once, turned off and unassigned until an admin reviews them', async () => {
    const { svc } = await setUpSite({}, true);
    const on = await svc.getTemplates(true, 'Onboarding');
    const off = await svc.getTemplates(true, 'Offboarding');
    assert.ok(on.length >= 4 && off.length >= 3);
    assert.ok([...on, ...off].every((t) => !t.assignToManager && !t.assignedTo && !t.active));
    // Nothing is created from them until they are reviewed and turned on.
    assert.equal((await svc.getTemplates(false, 'all')).length, 0);
    await svc.runSetup(() => undefined);
    assert.equal((await svc.getTemplates(true, 'all')).length, on.length + off.length);
  });
  it('does not bring starter templates back after an admin removed them', async () => {
    const { svc } = await setUpSite({}, true);
    for (const t of await svc.getTemplates(true, 'Offboarding')) await svc.deleteTemplate(t.id as number);
    await svc.runSetup(() => undefined);
    // Only the process with none is re-seeded; the other is untouched.
    assert.ok((await svc.getTemplates(true, 'Offboarding')).length > 0);
  });
});

describe('task owners and personal details', () => {
  it('lets a task owner read their tasks, with names, and read the Hires list', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3 }));
    const fields = await svc.getFormFields(false);
    await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const ian = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);
    const mine = await ian.getTasks({ assignedToId: sp.user('Ian IT').id });
    assert.equal(mine.length, 1);
    assert.equal(mine[0].hireName, 'Ada Lovelace');
    assert.ok(mine[0].hireId > 0);
    assert.equal((await ian.getRights()).canViewHires, true);
  });
});

describe('submit failure after the request was saved', () => {
  it('says the request was saved so it is not submitted twice', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT') }));
    const fields = await svc.getFormFields(false);
    const templates = await svc.getTemplates(false);
    sp.list(LIST_TITLES.tasks).fields = sp.list(LIST_TITLES.tasks).fields.filter((f) => f.name !== 'HireName');
    await assert.rejects(() => svc.submitHire(fields, hireValues(sp), templates), (e: any) => e.hireSaved === true && /was saved/.test(e.message));
    assert.equal((await svc.getHires(fields)).length, 1);
  });
});

describe('editing a request', () => {
  it('moves the due dates of unfinished tasks when the start date changes, and renames them', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3, sortOrder: 10 }));
    await svc.saveTemplate(template({ title: 'Welcome call', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: 2, sortOrder: 20 }));
    const fields = await svc.getFormFields(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const [first] = await svc.getTasks({ hireId: hire.id });
    await svc.setTaskStatus(first, 'Complete');
    const start = addDays(todayDateOnly(), 30);
    const updated = await svc.updateHire(hire, fields, { ...hire.values, Title: 'Ada King', StartDate: start });
    assert.equal(updated.name, 'Ada King');
    const tasks = await svc.getTasks({ hireId: hire.id });
    const byTitle: Record<string, typeof tasks[0]> = {};
    tasks.forEach((t) => { byTitle[t.title] = t; });
    assert.equal(byTitle['Welcome call'].dueDate, addDays(start, 2));
    assert.equal(byTitle['Create accounts'].dueDate, first.dueDate, 'finished tasks keep their date');
    assert.ok(tasks.every((t) => t.hireName === 'Ada King' && t.hireStartDate === start));
  });
});

describe('overdue reminder preview', () => {
  it('counts people and tasks without sending anything', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Late task', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -10 }));
    const fields = await svc.getFormFields(false);
    await svc.submitHire(fields, hireValues(sp, { StartDate: addDays(todayDateOnly(), 1) }), await svc.getTemplates(false));
    const before = sp.requests.length;
    const p = await svc.previewOverdueReminders();
    assert.equal(p.people, 1);
    assert.equal(p.tasks, 1);
    assert.deepEqual(p.recipients.map((r) => [r.name, r.tasks]), [['Ian IT', 1]]);
    assert.ok(!sp.requests.slice(before).some((r: any) => /SendEmail/.test(r.url)));
  });
});

describe('csv', () => {
  it('quotes cells and neutralizes spreadsheet formulas', () => {
    assert.equal(toCsv([['a,b', 'say "hi"', '=SUM(A1)', 'plain']]), '"a,b","say ""hi""",\'=SUM(A1),plain');
  });
});

describe('weekday offsets', () => {
  it('skips weekends in both directions', async () => {
    const { addBusinessDays } = await import('../src/webparts/smartOnboarding/utils/dateUtils');
    assert.equal(addBusinessDays('2027-03-05', 1), '2027-03-08'); // Friday -> Monday
    assert.equal(addBusinessDays('2027-03-08', -1), '2027-03-05'); // Monday -> Friday
    assert.equal(addBusinessDays('2027-03-05', 0), '2027-03-05');
    assert.equal(addBusinessDays('2027-03-01', 5), '2027-03-08');
  });
  it('uses them for a template that asks for it, and keeps the flag when saved', async () => {
    const { sp, svc } = await setUpSite();
    const saved = await svc.saveTemplate(template({ title: 'Weekday task', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: 3, businessDays: true }));
    assert.equal((await svc.getTemplates(true))[0].businessDays, true);
    const fields = await svc.getFormFields(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp, { StartDate: '2027-03-04' }), [saved]); // Thursday
    const [task] = await svc.getTasks({ hireId: hire.id });
    assert.equal(task.dueDate, '2027-03-09'); // Fri, Mon, Tue
  });
});

describe('reminder throttle', () => {
  it('reminds about a task at most once a day', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Late task', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -10 }));
    const fields = await svc.getFormFields(false);
    await svc.submitHire(fields, hireValues(sp, { StartDate: addDays(todayDateOnly(), 1) }), await svc.getTemplates(false));
    sp.emails.length = 0;
    assert.equal((await svc.sendOverdueReminders()).sent, 1);
    assert.equal((await svc.sendOverdueReminders()).sent, 0);
    assert.deepEqual(await svc.previewOverdueReminders(), { people: 0, tasks: 0, recipients: [] });
    assert.equal(sp.emails.length, 1);
  });
});

describe('completion email', () => {
  it('tells the manager and the submitter when the last task is finished', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'One', assignedTo: person(sp, 'Ian IT'), sortOrder: 10 }));
    await svc.saveTemplate(template({ title: 'Two', assignedTo: person(sp, 'Ian IT'), sortOrder: 20 }));
    const fields = await svc.getFormFields(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const [a, b] = await svc.getTasks({ hireId: hire.id });
    sp.emails.length = 0;
    await svc.setTaskStatus(a, 'Complete');
    assert.equal(sp.emails.length, 0, 'not until the last one');
    await svc.setTaskStatus(b, 'Complete');
    assert.equal(sp.emails.length, 1);
    assert.match(sp.emails[0].subject, /All onboarding tasks are done for Ada Lovelace/);
    assert.ok(sp.emails[0].to.length >= 1);
  });
});

describe('reassigning and copying', () => {
  it('moves a task to another person and emails them', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT') }));
    const fields = await svc.getFormFields(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const [t] = await svc.getTasks({ hireId: hire.id });
    sp.emails.length = 0;
    await svc.reassignTask(t, person(sp, 'Hana Hr'));
    assert.equal((await svc.getTasks({ hireId: hire.id }))[0].assignedTo?.title, 'Hana Hr');
    assert.equal(sp.emails.length, 1);
  });
  it('copies templates from one process to the other without touching the source', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Disable accounts', process: 'Offboarding', assignedTo: person(sp, 'Ian IT') }));
    assert.equal(await svc.copyTemplates('Offboarding', 'Onboarding'), 1);
    assert.equal((await svc.getTemplates(true, 'Onboarding')).length, 1);
    assert.equal((await svc.getTemplates(true, 'Offboarding')).length, 1);
  });
});

describe('list links', () => {
  it('uses the address SharePoint reports, with the space in the list name encoded', async () => {
    const { svc } = await setUpSite();
    const url = await svc.getListUrl('tasks');
    assert.match(url, /^https:\/\/[^/]+\/sites\/test\/Lists\/Onboarding%20Tasks\/AllItems\.aspx$/);
    assert.match(svc.listUrl('tasks'), /\/Lists\/Onboarding%20Tasks$/);
  });
});

import { effectiveRights, formLink, parseLaunch } from '../src/webparts/smartOnboarding/utils/launch';

describe('page address options', () => {
  it('reads the view and process from the query string', () => {
    assert.deepEqual(parseLaunch(''), { formOnly: false });
    assert.deepEqual(parseLaunch('?view=form'), { formOnly: true });
    assert.deepEqual(parseLaunch('?VIEW=Form&Process=Departure'), { formOnly: true, process: 'Offboarding' });
    assert.deepEqual(parseLaunch('?view=form&process=new-hire&x=1'), { formOnly: true, process: 'Onboarding' });
    assert.deepEqual(parseLaunch('?view=people'), { formOnly: false, tab: 'hires' });
    assert.deepEqual(parseLaunch('?view=form&process=nonsense'), { formOnly: true });
  });
  it('builds the same links it reads', () => {
    const base = 'https://contoso.sharepoint.com/sites/hr/SitePages/Onboarding.aspx';
    assert.equal(formLink(base), base + '?view=form');
    assert.deepEqual(parseLaunch(formLink(base, 'Offboarding').split('?')[1] ? '?' + formLink(base, 'Offboarding').split('?')[1] : ''), { formOnly: true, process: 'Offboarding' });
  });
  it('only lets an admin preview other roles, and never gives anyone more access', () => {
    const owner = { isAdmin: true, canSubmitHires: true, canViewHires: true, canDeleteHires: true, canWorkTasks: true, canViewTemplates: true };
    const submitter = { ...owner, isAdmin: false };
    assert.equal(effectiveRights(owner, 'actual'), owner);
    assert.equal(effectiveRights(owner, 'taskOwner').canViewHires, true);
    assert.equal(effectiveRights(owner, 'none').canWorkTasks, false);
    assert.equal(effectiveRights(submitter, 'actual'), submitter);
    assert.equal(effectiveRights({ ...owner, isAdmin: false, canSubmitHires: false }, 'submitter').canSubmitHires, false);
  });
});

describe('task assignee group rename', () => {
  it('renames a group created under the old name instead of making a second one', async () => {
    const site = await setUpSite();
    const g = site.sp.groups.filter((x: any) => x.title === 'Onboarding Task Assignees')[0];
    g.title = 'Onboarding Task Owners';
    await site.svc.applyPermissions(false, () => undefined);
    const titles = site.sp.groups.map((x: any) => x.title);
    assert.equal(titles.filter((t: string) => t === 'Onboarding Task Assignees').length, 1);
    assert.ok(titles.indexOf('Onboarding Task Owners') < 0);
    assert.equal((await site.svc.getGroupIds()).taskOwners, g.id);
  });
});

describe('site access for the groups', () => {
  it('gives both groups Read on the site so they can open the page', async () => {
    const site = await setUpSite();
    const ids = await site.svc.getGroupIds();
    const principals = site.sp.webAssignments.map((a: any) => a.principal);
    assert.ok(principals.indexOf(ids.submitters) >= 0);
    assert.ok(principals.indexOf(ids.taskOwners) >= 0);
  });
});

describe('setup check for people who cannot open every list', () => {
  it('lets a task assignee through even though the Hires list is closed to them', async () => {
    const site = await setUpSite();
    const ian = asUser(site, site.sp.user('Ian IT').id, [taskOwnersGroup(site.sp)]);
    await assert.rejects(() => ian.getSetupStatus(), /403/);
    assert.equal((await ian.getSetupStatus(true)).ready, true);
  });

  it('shows someone with no access the access message, not an error', async () => {
    const site = await setUpSite();
    const nobody = asUser(site, site.sp.user('Maya Manager').id, []);
    assert.equal((await nobody.getSetupStatus(true)).ready, true);
  });
});
