import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { activeFields, hireValues, person, setUpSite, template } from './helpers';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';

async function siteWithTasks(): Promise<Awaited<ReturnType<typeof setUpSite>>> {
  const site = await setUpSite();
  const { sp, svc } = site;
  await svc.saveTemplate(template({ title: 'Accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -5, sortOrder: 10 }));
  await svc.saveTemplate(template({ title: 'Laptop', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -4, sortOrder: 20 }));
  await svc.saveTemplate(template({ title: 'Payroll', assignedTo: person(sp, 'Hana Hr'), dueOffsetDays: 3, sortOrder: 30 }));
  const fields = await activeFields(svc);
  // Start date 2 days from now: Accounts and Laptop are overdue, Payroll is due soon.
  await svc.submitHire(fields, hireValues(sp, { Title: 'Grace Hopper', StartDate: addDays(todayDateOnly(), 2) }), await svc.getTemplates(false));
  sp.emails.length = 0;
  return site;
}

describe('getTasks', () => {
  it('filters by assignee and by hire and maps every column', async () => {
    const { sp, svc } = await siteWithTasks();
    const ian = sp.user('Ian IT').id;
    const mine = await svc.getTasks({ assignedToId: ian });
    assert.deepEqual(mine.map((t) => t.title).sort(), ['Accounts', 'Laptop']);
    const t = mine.filter((x) => x.title === 'Accounts')[0];
    assert.equal(t.hireName, 'Grace Hopper');
    assert.equal(t.assignedTo?.email, 'ian@contoso.com');
    assert.equal(t.status, 'Not started');
    assert.equal(t.dueDate, addDays(todayDateOnly(), -3));
    assert.equal((await svc.getTasks()).length, 3);
    assert.equal((await svc.getTasks({ hireId: t.hireId })).length, 3);
    assert.equal((await svc.getTasks({ hireId: 9999 })).length, 0);
    assert.equal((await svc.getTasks({ assignedToId: 9999 })).length, 0);
  });

  it('returns tasks in due-date order', async () => {
    const { svc } = await siteWithTasks();
    const due = (await svc.getTasks()).map((t) => t.dueDate);
    assert.deepEqual(due, due.slice().sort());
  });
});

describe('setTaskStatus', () => {
  it('marks a task complete, recording who and when, and can reopen it', async () => {
    const { sp, svc } = await siteWithTasks();
    const task = (await svc.getTasks()).filter((t) => t.title === 'Accounts')[0];
    const done = await svc.setTaskStatus(task, 'Complete');
    assert.equal(done.status, 'Complete');
    assert.equal(done.completedBy, 'Olivia Owner');
    assert.ok(done.completedDate);
    const row = sp.rows(LIST_TITLES.tasks).filter((r) => r.Id === task.id)[0];
    assert.equal(row.TaskStatus, 'Complete');
    assert.equal(row.CompletedById, 1);
    assert.ok(row.CompletedDate);

    const reread = (await svc.getTasks()).filter((t) => t.id === task.id)[0];
    assert.equal(reread.status, 'Complete');
    assert.equal(reread.completedBy, 'Olivia Owner');

    const reopened = await svc.setTaskStatus(done, 'Not started');
    assert.equal(reopened.status, 'Not started');
    assert.equal(reopened.completedBy, '');
    const row2 = sp.rows(LIST_TITLES.tasks).filter((r) => r.Id === task.id)[0];
    assert.equal(row2.CompletedById, null);
    assert.equal(row2.CompletedDate, null);
  });

  it('supports in progress', async () => {
    const { svc } = await siteWithTasks();
    const task = (await svc.getTasks())[0];
    const started = await svc.setTaskStatus(task, 'In progress');
    assert.equal(started.status, 'In progress');
    assert.equal(started.completedBy, '');
  });
});

describe('overdue reminders', () => {
  it('emails each person once about their overdue open tasks only', async () => {
    const { sp, svc } = await siteWithTasks();
    const result = await svc.sendOverdueReminders();
    assert.equal(result.sent, 1);
    assert.equal(sp.emails.length, 1);
    assert.deepEqual(sp.emails[0].to, ['ian@contoso.com']);
    assert.match(sp.emails[0].subject, /\(2\)/);
    assert.match(sp.emails[0].body, /Accounts/);
    assert.match(sp.emails[0].body, /Laptop/);
    assert.match(sp.emails[0].body, /Overdue by/);
  });

  it('leaves out completed tasks and sends nothing when none are overdue', async () => {
    const { sp, svc } = await siteWithTasks();
    for (const t of (await svc.getTasks({ assignedToId: sp.user('Ian IT').id }))) await svc.setTaskStatus(t, 'Complete');
    const result = await svc.sendOverdueReminders();
    assert.equal(result.sent, 0);
    assert.equal(sp.emails.length, 0);
  });

  it('reports people it could not email', async () => {
    const { sp, svc } = await siteWithTasks();
    sp.failEmailFor = ['ian@contoso.com'];
    const result = await svc.sendOverdueReminders();
    assert.equal(result.sent, 0);
    assert.equal(result.warnings.length, 1);
    assert.match(result.warnings[0], /Ian IT/);
  });
});
