import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { activeFields, hireValues, person, setUpSite, template } from './helpers';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';

async function withTemplates(options = {}): Promise<Awaited<ReturnType<typeof setUpSite>>> {
  const site = await setUpSite(options);
  const { sp, svc } = site;
  await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3, sortOrder: 10, instructions: 'Use the standard template.' }));
  await svc.saveTemplate(template({ title: 'Order laptop', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -10, sortOrder: 20, conditionField: 'EquipmentNeeded', conditionValues: ['Laptop'] }));
  await svc.saveTemplate(template({ title: 'Welcome meeting', assignToManager: true, dueOffsetDays: 1, sortOrder: 30 }));
  await svc.saveTemplate(template({ title: 'Payroll setup', assignedTo: person(sp, 'Hana Hr'), dueOffsetDays: -5, sortOrder: 40, conditionField: 'EmploymentType', conditionValues: ['Full-time', 'Part-time'] }));
  await svc.saveTemplate(template({ title: 'Retired task', assignedTo: person(sp, 'Hana Hr'), active: false, sortOrder: 50 }));
  return site;
}

describe('submitHire', () => {
  it('saves the hire, creates the matching tasks and emails each assignee once', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const templates = await svc.getTemplates(false);
    const progress: string[] = [];
    const { hire, result } = await svc.submitHire(fields, hireValues(sp, { StartDate: '2026-12-21' }), templates, (m) => progress.push(m));

    assert.equal(hire.name, 'Ada Lovelace');
    assert.equal(hire.values.StartDate, '2026-12-21');
    assert.equal(hire.values.Department, 'IT');
    assert.deepEqual(hire.values.EquipmentNeeded, ['Laptop', 'Monitor']);
    assert.equal((hire.values.Manager as any).title, 'Maya Manager');
    assert.equal(hire.tasksGenerated, true);

    assert.equal(result.created.length, 4);
    assert.deepEqual(result.created.map((t) => t.title), ['Create accounts', 'Order laptop', 'Welcome meeting', 'Payroll setup']);
    assert.deepEqual(result.created.map((t) => t.dueDate), ['2026-12-18', '2026-12-11', '2026-12-22', '2026-12-16']);
    assert.equal(result.created[2].assignedTo?.title, 'Maya Manager');
    assert.deepEqual(result.skipped, []);
    assert.equal(result.emailsSent, 3);
    assert.equal(sp.emails.length, 3);
    assert.ok(progress.length > 3);

    const rows = sp.rows(LIST_TITLES.tasks);
    assert.equal(rows.length, 4);
    assert.ok(rows.every((r) => r.HireId === hire.id && r.TaskStatus === 'Not started'));
    assert.deepEqual(sp.unknownRoutes, []);
  });

  it('writes the hire columns in the shapes SharePoint expects', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const row = sp.rows(LIST_TITLES.hires)[0];
    assert.equal(row.Title, 'Ada Lovelace');
    assert.equal(row.ManagerId, sp.user('Maya Manager').id);
    assert.deepEqual(row.EquipmentNeeded, ['Laptop', 'Monitor']);
    assert.equal(row.Department, 'IT');
    assert.equal(row.TasksGenerated, true);
  });

  it('skips templates whose rule does not match', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const values = hireValues(sp, { EquipmentNeeded: ['Phone'], EmploymentType: 'Contractor' });
    const { result } = await svc.submitHire(fields, values, await svc.getTemplates(false));
    assert.deepEqual(result.created.map((t) => t.title), ['Create accounts', 'Welcome meeting']);
  });

  it('does not email when no tasks are created', async () => {
    const { sp, svc } = await setUpSite();
    const fields = await activeFields(svc);
    const { result } = await svc.submitHire(fields, hireValues(sp), []);
    assert.equal(result.created.length, 0);
    assert.equal(sp.emails.length, 0);
  });

  it('reports tasks that have nobody to go to and leaves the hire flagged for a retry', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Manager intro', assignToManager: true }));
    const fields = await activeFields(svc);
    const { hire, result } = await svc.submitHire(fields, hireValues(sp, { Manager: null }), await svc.getTemplates(false));
    assert.deepEqual(result.skipped, ['Manager intro']);
    assert.equal(result.created.length, 0);
    assert.equal(hire.tasksGenerated, false);
  });

  it('treats a person column that comes back as an object of nulls as empty', async () => {
    const { sp, svc } = await setUpSite({ emptyUser: 'object' });
    await svc.saveTemplate(template({ title: 'Manager intro', assignToManager: true, assignedTo: person(sp, 'Ian IT') }));
    const fields = await activeFields(svc);
    const { hire, result } = await svc.submitHire(fields, hireValues(sp, { Manager: null }), await svc.getTemplates(false));
    assert.equal(hire.values.Manager, null);
    assert.equal(result.created[0].assignedTo?.title, 'Ian IT');
  });

  it('resolves a person picked from a people search (id not yet known)', async () => {
    const { sp, svc } = await setUpSite();
    const found = await svc.searchPeople('maya');
    assert.equal(found.length, 1);
    assert.equal(found[0].id, 0);
    const fields = await activeFields(svc);
    const { hire } = await svc.submitHire(fields, hireValues(sp, { Manager: found[0] }), []);
    assert.equal((hire.values.Manager as any).id, sp.user('Maya Manager').id);
  });

  for (const tz of [-8, 0, 10, 13]) {
    it(`keeps the start date and due dates on the same calendar day (web time zone UTC${tz >= 0 ? '+' : ''}${tz})`, async () => {
      const { sp, svc } = await withTemplates({ timeZoneOffsetHours: tz });
      const fields = await activeFields(svc);
      const { hire, result } = await svc.submitHire(fields, hireValues(sp, { StartDate: '2027-01-04' }), await svc.getTemplates(false));
      assert.equal(hire.values.StartDate, '2027-01-04');
      assert.equal(result.created[0].dueDate, '2027-01-01');
      const reread = await svc.getTasks({ hireId: hire.id });
      assert.equal(reread.filter((t) => t.title === 'Create accounts')[0].dueDate, '2027-01-01');
      assert.equal(reread.filter((t) => t.title === 'Create accounts')[0].hireStartDate, '2027-01-04');
    });
  }
});

describe('task generation retries', () => {
  it('can be run again without duplicating tasks', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const templates = await svc.getTemplates(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp), templates);
    sp.emails.length = 0;
    const again = await svc.generateTasks(hire, fields, templates);
    assert.equal(again.created.length, 0);
    assert.equal(again.alreadyExisting, 4);
    assert.equal(sp.rows(LIST_TITLES.tasks).length, 4);
    assert.equal(sp.emails.length, 0);
  });

  it('after a dropped connection, fills only the gaps and emails only for the new tasks', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const templates = await svc.getTemplates(false);
    let taskPosts = 0;
    sp.failWhen = (r) => {
      if (r.method === 'POST' && r.url.indexOf("getbytitle('Onboarding Tasks')/items") > 0 && !r.headers['x-http-method']) {
        taskPosts++;
        return taskPosts === 3;
      }
      return false;
    };
    await assert.rejects(() => svc.submitHire(fields, hireValues(sp), templates), /Writing/);
    assert.equal(sp.rows(LIST_TITLES.tasks).length, 2);
    assert.equal(sp.rows(LIST_TITLES.hires)[0].TasksGenerated, false);
    assert.equal(sp.emails.length, 0);

    sp.failWhen = null;
    const hire = (await svc.getHires(fields))[0];
    const retry = await svc.generateTasks(hire, fields, templates);
    assert.equal(retry.alreadyExisting, 2);
    assert.equal(retry.created.length, 2);
    assert.equal(sp.rows(LIST_TITLES.tasks).length, 4);
    assert.equal((await svc.getHires(fields))[0].tasksGenerated, true);
  });

  it('creates tasks for a template that was added after the hire was submitted', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const { hire } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    await svc.saveTemplate(template({ title: 'Badge photo', assignedTo: person(sp, 'Hana Hr'), sortOrder: 60 }));
    const result = await svc.generateTasks(hire, fields, await svc.getTemplates(false));
    assert.deepEqual(result.created.map((t) => t.title), ['Badge photo']);
  });
});

describe('notification email', () => {
  it('sends one message per person listing all of their tasks', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const ian = sp.emails.filter((e) => e.to[0] === 'ian@contoso.com');
    assert.equal(ian.length, 1);
    assert.match(ian[0].subject, /2 tasks for Ada Lovelace/);
    assert.match(ian[0].body, /Create accounts/);
    assert.match(ian[0].body, /Order laptop/);
    assert.doesNotMatch(ian[0].body, /Payroll setup/);
    assert.match(ian[0].body, /Hi Ian IT/);
    const maya = sp.emails.filter((e) => e.to[0] === 'maya@contoso.com')[0];
    assert.match(maya.subject, /a task for Ada Lovelace/);
  });

  it('escapes the hire name in the email body', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp, { Title: '<img src=x onerror=alert(1)>' }), await svc.getTemplates(false));
    assert.ok(sp.emails.length > 0);
    sp.emails.forEach((e) => assert.doesNotMatch(e.body, /<img/));
  });

  it('warns about assignees without an email address but still creates their tasks', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Keys', assignedTo: person(sp, 'Nobody Email') }));
    const fields = await activeFields(svc);
    const { result } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    assert.equal(result.created.length, 1);
    assert.equal(result.emailsSent, 0);
    assert.equal(result.emailWarnings.length, 1);
    assert.match(result.emailWarnings[0], /Nobody Email/);
  });

  it('does not fail the submission when the mail service rejects a message', async () => {
    const { sp, svc } = await withTemplates();
    sp.failEmailFor = ['ian@contoso.com'];
    const fields = await activeFields(svc);
    const { result } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    assert.equal(result.created.length, 4);
    assert.equal(result.emailsSent, 2);
    assert.equal(result.emailWarnings.length, 1);
    assert.match(result.emailWarnings[0], /Ian IT/);
    assert.equal(result.emailBlocked, '');
  });

  for (const mode of ['token', 'forbidden'] as const) {
    it(`creates the tasks and reports one calm note when Graph is blocked (${mode})`, async () => {
      const { sp, svc } = await withTemplates();
      sp.graphBlock = mode;
      const emailsBefore = sp.emails.length;
      const fields = await activeFields(svc);
      const { result } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
      assert.equal(result.created.length, 4);
      assert.equal(result.emailsSent, 0);
      assert.equal(sp.emails.length, emailsBefore);
      assert.equal(result.emailWarnings.length, 0, 'one note, not one warning per person');
      assert.match(result.emailBlocked, mode === 'token' ? /Microsoft Graph token/ : /HTTP 403 \/ ErrorAccessDenied/);
    });
  }

  it('sends one FYI copy per "Also notify" address, listing the tasks that name it', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Set up laptop', assignedTo: person(sp, 'Ian IT'), alsoNotify: 'it-helpdesk@contoso.com; IT-Helpdesk@contoso.com' }));
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), alsoNotify: 'it-helpdesk@contoso.com, team@contoso.com' }));
    await svc.saveTemplate(template({ title: 'Welcome call', assignedTo: person(sp, 'Ian IT') }));
    const emailsBefore = sp.emails.length;
    const fields = await activeFields(svc);
    const { result } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    assert.equal(result.created.length, 3);
    const sent = sp.emails.slice(emailsBefore);
    const helpdesk = sent.filter((m) => m.to[0] === 'it-helpdesk@contoso.com');
    const team = sent.filter((m) => m.to[0] === 'team@contoso.com');
    assert.equal(helpdesk.length, 1, 'one email per address even if several tasks and different capitalization');
    assert.match(helpdesk[0].body, /Set up laptop/);
    assert.match(helpdesk[0].body, /Create accounts/);
    assert.ok(helpdesk[0].body.indexOf('Welcome call') < 0);
    assert.equal(team.length, 1);
    assert.ok(team[0].body.indexOf('Set up laptop') < 0);
    assert.equal(sent.filter((m) => m.to[0] === 'ian@contoso.com').length, 1, 'the assignee still gets one email');
    assert.equal(result.emailsSent, 3);
  });

  it('announces every request to the announcement list, with work details only by default', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com; welcome@contoso.com', false);
    assert.equal((await svc.getAnnouncement('Onboarding')).to, 'team@contoso.com; welcome@contoso.com');
    assert.equal((await svc.getAnnouncement('Offboarding')).to, '', 'each process has its own list');
    assert.ok((await svc.getFormFields(true, 'all')).every((f) => f.fieldName.indexOf('__') !== 0), 'the setting is not a form question');
    const emailsBefore = sp.emails.length;
    const fields = await activeFields(svc);
    // No default tasks at all: the announcement still goes out.
    const { result } = await svc.submitHire(fields, hireValues(sp), []);
    assert.equal(result.created.length, 0);
    const sent = sp.emails.slice(emailsBefore);
    assert.equal(sent.length, 1, 'one email addressed to everyone on the list');
    assert.deepEqual(sent[0].to, ['team@contoso.com', 'welcome@contoso.com']);
    assert.match(sent[0].body, /Ada Lovelace is joining/);
    assert.match(sent[0].body, /Analyst/);
    assert.match(sent[0].body, /Maya Manager/);
    assert.ok(sent[0].body.indexOf('ada@example.com') < 0, 'personal details stay out unless asked for');
    assert.ok(sent[0].body.indexOf('standing desk') < 0);
    assert.equal(result.emailsSent, 2);
  });

  it('includes every answer when the announcement is set to full details', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com', true);
    const emailsBefore = sp.emails.length;
    await svc.submitHire(await activeFields(svc), hireValues(sp), []);
    const body = sp.emails[emailsBefore].body;
    assert.match(body, /ada@example\.com/);
    assert.match(body, /standing desk/);
  });

  it('sends no announcement when the list is empty, and clears it again', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com', false);
    await svc.saveAnnouncement('Onboarding', '  ', false);
    const emailsBefore = sp.emails.length;
    await svc.submitHire(await activeFields(svc), hireValues(sp), []);
    assert.equal(sp.emails.length, emailsBefore);
  });

  it('does not announce twice when missing tasks are created later', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com', false);
    const fields = await activeFields(svc);
    const { hire } = await svc.submitHire(fields, hireValues(sp), []);
    const emailsBefore = sp.emails.length;
    await svc.generateTasks(hire, fields, await svc.getTemplates(false));
    assert.equal(sp.emails.filter((m, i) => i >= emailsBefore && m.to[0] === 'team@contoso.com').length, 0);
  });

  it('reports a blocked announcement as the calm note', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com', false);
    sp.graphBlock = 'forbidden';
    const { result } = await svc.submitHire(await activeFields(svc), hireValues(sp), []);
    assert.match(result.emailBlocked, /ErrorAccessDenied/);
  });

  it('sends as the signed-in person by default and from the shared mailbox when one is set', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    assert.ok(sp.graphPaths.length > 0 && sp.graphPaths.every((p) => p === '/me/sendMail'));
    sp.graphPaths.length = 0;
    await svc.saveSenderMailbox(' onboarding@contoso.com ');
    assert.equal(await svc.getSenderMailbox(), 'onboarding@contoso.com');
    await svc.submitHire(fields, hireValues(sp, { Title: 'Second Hire' }), await svc.getTemplates(false));
    assert.ok(sp.graphPaths.length > 0);
    assert.ok(sp.graphPaths.every((p) => p === '/users/onboarding%40contoso.com/sendMail'));
    assert.ok((await svc.getFormFields(true, 'all')).every((f) => f.fieldName.indexOf('__') !== 0), 'the setting is not a form question');
    // Clearing it goes back to sending as the signed-in person.
    await svc.saveSenderMailbox('');
    sp.graphPaths.length = 0;
    await svc.submitHire(fields, hireValues(sp, { Title: 'Third Hire' }), await svc.getTemplates(false));
    assert.ok(sp.graphPaths.every((p) => p === '/me/sendMail'));
  });

  it('sends a test email to the signed-in person, and explains a failure', async () => {
    const { sp, svc } = await setUpSite();
    const before = sp.emails.length;
    const r = await svc.sendTestEmail();
    assert.ok(r.to);
    assert.equal(sp.emails.length, before + 1);
    assert.deepEqual(sp.emails[before].to, [r.to]);
    assert.match(sp.emails[before].subject, /test email/i);
    sp.graphBlock = 'forbidden';
    await assert.rejects(() => svc.sendTestEmail(), /Mail\.Send/);
    await svc.saveSenderMailbox('onboarding@contoso.com');
    await assert.rejects(() => svc.sendTestEmail(), /shared mailbox onboarding@contoso\.com/);
  });

  it('saves and reads back the Also notify addresses tidied up', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'X', assignedTo: person(sp, 'Ian IT'), alsoNotify: ' a@x.com ;b@x.com,  a@x.com ' }));
    assert.equal((await svc.getTemplates(true))[0].alsoNotify, 'a@x.com; b@x.com');
  });

  it('stops sending overdue reminders at the first blocked email and says so', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    await svc.submitHire(fields, hireValues(sp, { StartDate: '2020-01-01' }), await svc.getTemplates(false));
    sp.graphBlock = 'forbidden';
    const r = await svc.sendOverdueReminders();
    assert.equal(r.sent, 0);
    assert.match(r.blocked, /Mail\.Send/);
  });
});

describe('reading and deleting hires', () => {
  it('reads every hire across pages and keeps answers from questions that were turned off', async () => {
    const { sp, svc } = await setUpSite({ pageSize: 2 });
    const fields = await activeFields(svc);
    for (let i = 1; i <= 5; i++) await svc.submitHire(fields, hireValues(sp, { Title: 'Hire ' + i }), []);
    const all = await svc.getFormFields(true);
    const notes = all.filter((f) => f.fieldName === 'Notes')[0];
    await svc.updateFormField({ ...notes, active: false });
    const hires = await svc.getHires(await svc.getFormFields(true));
    assert.equal(hires.length, 5);
    assert.deepEqual(hires.map((h) => h.name).sort(), ['Hire 1', 'Hire 2', 'Hire 3', 'Hire 4', 'Hire 5']);
    assert.equal(hires[0].values.Notes, 'Needs a standing desk.');
    assert.equal(hires[0].createdBy, 'Olivia Owner');
    assert.ok(sp.requests.some((r) => r.url.indexOf('$skiptoken') > 0));
  });

  it('deletes a hire together with its tasks', async () => {
    const { sp, svc } = await withTemplates();
    const fields = await activeFields(svc);
    const first = await svc.submitHire(fields, hireValues(sp, { Title: 'First' }), await svc.getTemplates(false));
    await svc.submitHire(fields, hireValues(sp, { Title: 'Second' }), await svc.getTemplates(false));
    await svc.deleteHire(first.hire);
    const hires = await svc.getHires(fields);
    assert.deepEqual(hires.map((h) => h.name), ['Second']);
    const tasks = await svc.getTasks();
    assert.equal(tasks.length, 4);
    assert.ok(tasks.every((t) => t.hireName === 'Second'));
  });

  it('stores a hire with a custom question and reads it back', async () => {
    const { sp, svc } = await setUpSite();
    const added = await svc.addFormField({ label: 'Shirt size', fieldName: '', type: 'Choice', choices: ['S', 'M', 'L'], required: false, helpText: '', sortOrder: 200, active: true, isCore: false });
    assert.equal(added.fieldName, 'ShirtSize');
    const fields = await activeFields(svc);
    const { hire } = await svc.submitHire(fields, hireValues(sp, { ShirtSize: 'M' }), []);
    assert.equal(hire.values.ShirtSize, 'M');
    const read = (await svc.getHires(await svc.getFormFields(true)))[0];
    assert.equal(read.values.ShirtSize, 'M');
  });

  it('leaves an unanswered optional choice empty', async () => {
    const { sp, svc } = await setUpSite();
    const fields = await activeFields(svc);
    const { hire } = await svc.submitHire(fields, hireValues(sp, { WorkLocation: '' }), []);
    assert.equal(hire.values.WorkLocation, '');
  });
});
