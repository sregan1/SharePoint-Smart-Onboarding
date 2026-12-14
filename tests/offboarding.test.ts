import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { hireValues, person, setUpSite, template } from './helpers';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { FieldValue } from '../src/webparts/smartOnboarding/models/types';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';
import { FakeSharePoint } from './fakeSharePoint';

function leaverValues(sp: FakeSharePoint, overrides: Record<string, FieldValue> = {}): Record<string, FieldValue> {
  return {
    Title: 'Linus Leaver',
    LastDay: addDays(todayDateOnly(), 14),
    JobTitle: 'Engineer',
    Department: 'IT',
    Manager: person(sp, 'Maya Manager'),
    ReasonForLeaving: 'Resignation',
    EquipmentToReturn: ['Laptop'],
    ExitInterview: true,
    ...overrides,
  };
}

async function siteWithBoth(): Promise<Awaited<ReturnType<typeof setUpSite>>> {
  const site = await setUpSite();
  const { sp, svc } = site;
  await svc.saveTemplate(template({ title: 'Create accounts', process: 'Onboarding', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3, sortOrder: 10 }));
  await svc.saveTemplate(template({ title: 'Disable accounts', process: 'Offboarding', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: 0, sortOrder: 10 }));
  await svc.saveTemplate(template({ title: 'Collect laptop', process: 'Offboarding', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -1, sortOrder: 20, conditionField: 'EquipmentToReturn', conditionValues: ['Laptop'] }));
  await svc.saveTemplate(template({ title: 'Exit interview', process: 'Offboarding', assignedTo: person(sp, 'Hana Hr'), dueOffsetDays: -2, sortOrder: 30, conditionField: 'ExitInterview', conditionValues: ['Yes'] }));
  await svc.saveTemplate(template({ title: 'Handover meeting', process: 'Offboarding', assignToManager: true, dueOffsetDays: -5, sortOrder: 40 }));
  return site;
}

describe('offboarding setup', () => {
  it('seeds a departure form next to the new hire form and shares common columns', async () => {
    const { sp, svc } = await setUpSite();
    const on = await svc.getFormFields(false);
    const off = await svc.getFormFields(false, 'Offboarding');
    assert.ok(on.some((f) => f.fieldName === 'StartDate') && !on.some((f) => f.fieldName === 'LastDay'));
    assert.ok(off.some((f) => f.fieldName === 'LastDay' && f.isCore) && !off.some((f) => f.fieldName === 'StartDate'));
    assert.ok(off.every((f) => f.process === 'Offboarding') && on.every((f) => f.process === 'Onboarding'));
    const names = sp.list(LIST_TITLES.hires).fields.map((f) => f.name);
    for (const shared of ['JobTitle', 'Department', 'Manager', 'Notes']) {
      assert.equal(names.filter((n) => n === shared).length, 1, shared + ' should be one column');
    }
    assert.ok(names.indexOf('ReasonForLeaving') >= 0 && names.indexOf('Process') >= 0);
    assert.equal((await svc.getFormFields(true, 'all')).length, on.length + off.length);
  });

  it('is safe to run again and keeps admin edits to either form', async () => {
    const { svc } = await setUpSite();
    const off = await svc.getFormFields(true, 'Offboarding');
    const reason = off.filter((f) => f.fieldName === 'ReasonForLeaving')[0];
    await svc.updateFormField({ ...reason, label: 'Why they are leaving' });
    const before = (await svc.getFormFields(true, 'all')).length;
    await svc.runSetup(() => undefined);
    assert.equal((await svc.getFormFields(true, 'all')).length, before);
    const again = (await svc.getFormFields(true, 'Offboarding')).filter((f) => f.fieldName === 'ReasonForLeaving')[0];
    assert.equal(again.label, 'Why they are leaving');
  });

  it('adds a question to one form only', async () => {
    const { svc } = await setUpSite();
    const added = await svc.addFormField({
      process: 'Offboarding', label: 'Parking pass returned', fieldName: '', type: 'YesNo', choices: [], required: false,
      helpText: '', sortOrder: 200, active: true, isCore: false,
    });
    assert.equal(added.process, 'Offboarding');
    assert.ok((await svc.getFormFields(false, 'Offboarding')).some((f) => f.fieldName === added.fieldName));
    assert.ok(!(await svc.getFormFields(false)).some((f) => f.fieldName === added.fieldName));
  });

  it('keeps a shared choice column in step on both forms', async () => {
    const { sp, svc } = await setUpSite();
    const dept = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Department')[0];
    await svc.updateFormField({ ...dept, choices: [...dept.choices, 'Facilities'] });
    const other = (await svc.getFormFields(true, 'Offboarding')).filter((f) => f.fieldName === 'Department')[0];
    assert.ok(other.choices.indexOf('Facilities') >= 0);
    assert.ok(sp.list(LIST_TITLES.hires).fields.some((f) => f.name === 'Department'));
  });
});

describe('offboarding templates', () => {
  it('lists templates for one process at a time', async () => {
    const { svc } = await siteWithBoth();
    assert.deepEqual((await svc.getTemplates(true)).map((t) => t.title), ['Create accounts']);
    assert.deepEqual((await svc.getTemplates(true, 'Offboarding')).map((t) => t.title), ['Disable accounts', 'Collect laptop', 'Exit interview', 'Handover meeting']);
    assert.equal((await svc.getTemplates(true, 'all')).length, 5);
  });
});

describe('submitting a departure', () => {
  it('creates only departure tasks, counted from the last day', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    const templates = await svc.getTemplates(false, 'Offboarding');
    const lastDay = addDays(todayDateOnly(), 14);
    const { hire, result } = await svc.submitHire(fields, leaverValues(sp), templates, undefined, 'Offboarding');

    assert.equal(hire.process, 'Offboarding');
    assert.equal(hire.tasksGenerated, true);
    assert.deepEqual(result.created.map((t) => t.title).sort(), ['Collect laptop', 'Disable accounts', 'Exit interview', 'Handover meeting']);
    const tasks = await svc.getTasks({ hireId: hire.id });
    assert.ok(tasks.every((t) => t.process === 'Offboarding'));
    const due = (title: string): string => tasks.filter((t) => t.title === title)[0].dueDate;
    assert.equal(due('Disable accounts'), lastDay);
    assert.equal(due('Collect laptop'), addDays(lastDay, -1));
    assert.equal(due('Handover meeting'), addDays(lastDay, -5));
    assert.equal(tasks.filter((t) => t.title === 'Handover meeting')[0].assignedTo?.title, 'Maya Manager');
    assert.equal(tasks[0].hireStartDate, lastDay);
  });

  it('applies rules to the departure answers', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    const templates = await svc.getTemplates(false, 'Offboarding');
    const { result } = await svc.submitHire(fields, leaverValues(sp, { EquipmentToReturn: [], ExitInterview: false }), templates, undefined, 'Offboarding');
    assert.deepEqual(result.created.map((t) => t.title).sort(), ['Disable accounts', 'Handover meeting']);
  });

  it('infers the process from the form questions when it is not given', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    const { hire } = await svc.submitHire(fields, leaverValues(sp), await svc.getTemplates(false, 'Offboarding'));
    assert.equal(hire.process, 'Offboarding');
  });

  it('keeps new hires and departures apart in lists and counts', async () => {
    const { sp, svc } = await siteWithBoth();
    const onFields = await svc.getFormFields(false);
    await svc.submitHire(onFields, hireValues(sp), await svc.getTemplates(false));
    const offFields = await svc.getFormFields(false, 'Offboarding');
    await svc.submitHire(offFields, leaverValues(sp), await svc.getTemplates(false, 'Offboarding'), undefined, 'Offboarding');

    const all = await svc.getFormFields(true, 'all');
    assert.equal((await svc.getHires(all)).length, 2);
    assert.deepEqual((await svc.getHires(all, 'Offboarding')).map((h) => h.name), ['Linus Leaver']);
    assert.deepEqual((await svc.getHires(all, 'Onboarding')).map((h) => h.name), ['Ada Lovelace']);
    const departed = (await svc.getHires(all, 'Offboarding'))[0];
    assert.equal(departed.values.LastDay, addDays(todayDateOnly(), 14));
    assert.equal(departed.values.ReasonForLeaving, 'Resignation');
    assert.deepEqual(departed.values.EquipmentToReturn, ['Laptop']);
    assert.equal(departed.values.ExitInterview, true);

    const tasks = await svc.getTasks();
    assert.equal(tasks.filter((t) => t.process === 'Onboarding').length, 1);
    assert.equal(tasks.filter((t) => t.process === 'Offboarding').length, 4);
  });

  it('does not duplicate tasks when run again', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    const templates = await svc.getTemplates(false, 'Offboarding');
    const { hire } = await svc.submitHire(fields, leaverValues(sp), templates, undefined, 'Offboarding');
    const again = await svc.generateTasks(hire, fields, templates);
    assert.equal(again.created.length, 0);
    assert.equal(again.alreadyExisting, 4);
  });

  it('removes a departure and its tasks', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    const { hire } = await svc.submitHire(fields, leaverValues(sp), await svc.getTemplates(false, 'Offboarding'), undefined, 'Offboarding');
    await svc.deleteHire(hire);
    assert.equal((await svc.getTasks()).length, 0);
    assert.equal(sp.rows(LIST_TITLES.hires).length, 0);
  });
});

describe('departure emails', () => {
  it('says the person is leaving and gives the last day', async () => {
    const { sp, svc } = await siteWithBoth();
    const fields = await svc.getFormFields(false, 'Offboarding');
    await svc.submitHire(fields, leaverValues(sp), await svc.getTemplates(false, 'Offboarding'), undefined, 'Offboarding');
    const ian = sp.emails.filter((e) => e.to[0] === 'ian@contoso.com');
    assert.equal(ian.length, 1);
    assert.match(ian[0].subject, /^Offboarding: 2 tasks for Linus Leaver$/);
    assert.match(ian[0].body, /Linus Leaver is leaving; their last day is/);
    assert.match(ian[0].body, /2 offboarding tasks/);
    assert.ok(!/joining/.test(ian[0].body));
  });

  it('words reminders for each kind of overdue task', async () => {
    const { sp, svc } = await siteWithBoth();
    const off = await svc.getFormFields(false, 'Offboarding');
    await svc.submitHire(off, leaverValues(sp, { LastDay: addDays(todayDateOnly(), -2) }), await svc.getTemplates(false, 'Offboarding'), undefined, 'Offboarding');
    sp.emails.length = 0;
    await svc.sendOverdueReminders();
    const ian = sp.emails.filter((e) => e.to[0] === 'ian@contoso.com')[0];
    assert.match(ian.subject, /^Overdue offboarding tasks/);

    const on = await svc.getFormFields(false);
    await svc.submitHire(on, hireValues(sp, { StartDate: addDays(todayDateOnly(), 1) }), await svc.getTemplates(false));
    sp.emails.length = 0;
    await svc.sendOverdueReminders();
    const mixed = sp.emails.filter((e) => e.to[0] === 'ian@contoso.com')[0];
    // The departure tasks were already reminded about today, so only the new onboarding task is included.
    assert.match(mixed.subject, /^Overdue onboarding task \(1\)$/);

    // On a later day everything overdue is reminded about again, and the wording covers both kinds.
    for (const t of await svc.getTasks()) await svc['mergeItem']('tasks', t.id, { LastReminded: null });
    sp.emails.length = 0;
    await svc.sendOverdueReminders();
    const both = sp.emails.filter((e) => e.to[0] === 'ian@contoso.com')[0];
    assert.match(both.subject, /^Overdue onboarding and offboarding tasks \(3\)$/);
  });
});
