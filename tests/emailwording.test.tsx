import { after, afterEach, describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { cleanup, click, clickButton, clickTab, hasText, mount, setValue, waitFor, waitForText, within } from './uiHelpers';
import { asUser, hireValues, person, setUpSite, template } from './helpers';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { jsdomWindow } from './uiEnv';
import {
  BLOCK_PLACEHOLDERS,
  DEFAULT_EMAILS,
  EMAIL_TYPES,
  renderEmail,
  sampleValues,
  unknownPlaceholders,
  validateWording,
} from '../src/webparts/smartOnboarding/utils/emailTemplates';
import type { ProcessType } from '../src/webparts/smartOnboarding/models/types';

afterEach(() => cleanup());
after(() => { cleanup(); jsdomWindow.close(); });

const PROCESSES: ProcessType[] = ['Onboarding', 'Offboarding'];

describe('rendering email wording', () => {
  it('fills placeholders, makes paragraphs and escapes everything typed', () => {
    const out = renderEmail(
      { subject: 'Hello {name}\n{process}', body: 'Hi <b>{name}</b> & co,\nsecond line\n\n{taskList}\n\n{link} now' },
      { name: '<i>Eve</i> & Co', process: 'Onboarding' },
      { taskList: '<ul><li>One</li></ul>', link: '<a href="#">Open</a>' }
    );
    assert.equal(out.subject, 'Hello <i>Eve</i> & Co Onboarding', 'a subject is plain text');
    assert.equal(out.html, '<p>Hi &lt;b&gt;&lt;i&gt;Eve&lt;/i&gt; &amp; Co&lt;/b&gt; &amp; co,<br>second line</p><ul><li>One</li></ul><p><a href="#">Open</a> now</p>');
  });

  it('drops a paragraph that comes out empty and leaves an unknown placeholder visible', () => {
    const out = renderEmail({ subject: 'S', body: 'A\n\n{details}\n\nB {nope}' }, {}, { details: '' });
    assert.equal(out.html, '<p>A</p><p>B {nope}</p>');
  });

  it('rejects wording that cannot be used', () => {
    assert.match(validateWording('allDone', { subject: '', body: 'x' }), /subject/i);
    assert.match(validateWording('allDone', { subject: 'x', body: '  ' }), /message/i);
    assert.match(validateWording('allDone', { subject: 'x', body: 'Hi {assignee}' }), /\{assignee\} is not available/);
    assert.match(validateWording('assignment', { subject: '{taskList}', body: 'x' }), /subject cannot use \{taskList\}/);
    assert.match(validateWording('assignment', { subject: 'x'.repeat(256), body: 'x' }), /too long/);
    assert.equal(validateWording('assignment', { subject: '{name}', body: 'Hi {assignee} {taskList} {link}' }), '');
    assert.deepEqual(unknownPlaceholders('{name} {foo} {foo}', 'assignment'), ['{foo}']);
  });

  it('has valid built-in wording for every email and process, with nothing left unfilled', () => {
    for (const t of EMAIL_TYPES) {
      for (const p of PROCESSES) {
        const w = DEFAULT_EMAILS[t.key][p];
        assert.equal(validateWording(t.key, w), '', `${t.key} ${p}`);
        const s = sampleValues(t.key, p);
        const out = renderEmail(w, s.text, s.blocks);
        assert.ok(out.subject.indexOf('{') < 0 && out.html.indexOf('{') < 0, `${t.key} ${p} has an unfilled placeholder`);
      }
      assert.ok(t.placeholders.every((ph) => ph.name && ph.help));
    }
    assert.deepEqual(BLOCK_PLACEHOLDERS, ['taskList', 'details', 'link']);
  });

  it('words the offboarding defaults differently from the onboarding ones where it matters', () => {
    assert.match(DEFAULT_EMAILS.assignment.Onboarding.body, /is joining on/);
    assert.match(DEFAULT_EMAILS.assignment.Offboarding.body, /is leaving; their last day is/);
    assert.match(DEFAULT_EMAILS.announcement.Offboarding.subject, /^Departure:/);
  });
});

describe('email wording in the service', () => {
  it('keeps the built-in wording until an admin changes it', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -3 }));
    const before = sp.emails.length;
    await svc.submitHire(await svc.getFormFields(false), hireValues(sp), await svc.getTemplates(false));
    const mail = sp.emails.slice(before)[0];
    assert.equal(mail.subject, 'Onboarding: a task for Ada Lovelace');
    assert.match(mail.body, /<p>Hi Ian IT,<\/p>/);
    assert.match(mail.body, /Ada Lovelace is joining on /);
    assert.match(mail.body, /You have 1 onboarding task:/);
    assert.match(mail.body, /<li><strong>Create accounts<\/strong>/);
    assert.match(mail.body, /<a href="[^"]+">Open your tasks<\/a> to view the details and mark them complete\./);
    assert.equal((await svc.getEmailWording('assignment', 'Onboarding')).custom, false);
  });

  it('uses custom wording for the assignment email, per process, and escapes it', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'Create accounts', assignedTo: person(sp, 'Ian IT') }));
    await svc.saveEmailWording('assignment', 'Onboarding', { subject: 'TODO for {name}', body: 'Hello {assignee}!\n\n{taskList}\n\nWelcome {name} <script>' });
    assert.equal((await svc.getEmailWording('assignment', 'Offboarding')).custom, false, 'the other process is untouched');
    const before = sp.emails.length;
    await svc.submitHire(await svc.getFormFields(false), hireValues(sp, { Title: 'Eve <b>& Co</b>' }), await svc.getTemplates(false));
    const mail = sp.emails.slice(before)[0];
    assert.equal(mail.subject, 'TODO for Eve <b>& Co</b>');
    assert.match(mail.body, /<p>Hello Ian IT!<\/p>/);
    assert.match(mail.body, /Welcome Eve &lt;b&gt;&amp; Co&lt;\/b&gt; &lt;script&gt;/);
    assert.ok(mail.body.indexOf('<script>') < 0 && mail.body.indexOf('<b>') < 0);
  });

  it('uses custom wording for all six emails', async () => {
    const { sp, svc } = await setUpSite();
    await svc.saveAnnouncement('Onboarding', 'team@contoso.com', false);
    await svc.saveTemplate(template({ title: 'One', assignedTo: person(sp, 'Ian IT'), dueOffsetDays: -10, alsoNotify: 'fyi@contoso.com' }));
    const custom = (type: any, who = '{name}', extra = ''): Promise<void> => svc.saveEmailWording(type, 'Onboarding', { subject: `X-${type} ${who}`, body: `Body of ${type} ${who}${extra}` });
    await custom('assignment');
    await custom('alsoNotify');
    await custom('announcement');
    await custom('allDone');
    await custom('reassigned');
    await custom('reminder', '{assignee}', ' {taskCount}');

    sp.emails.length = 0;
    const { hire } = await svc.submitHire(await svc.getFormFields(false), hireValues(sp, { StartDate: addDays(todayDateOnly(), 1) }), await svc.getTemplates(false));
    const subjects = (): string[] => sp.emails.map((m) => m.subject);
    assert.ok(subjects().indexOf('X-assignment Ada Lovelace') >= 0, 'assignment');
    assert.ok(subjects().indexOf('X-alsoNotify Ada Lovelace') >= 0, 'also notify');
    assert.ok(subjects().indexOf('X-announcement Ada Lovelace') >= 0, 'announcement');

    sp.emails.length = 0;
    await svc.sendOverdueReminders();
    assert.deepEqual(subjects(), ['X-reminder Ian IT']);
    assert.match(sp.emails[0].body, /Body of reminder Ian IT 1/);

    const [task] = await svc.getTasks({ hireId: hire.id });
    sp.emails.length = 0;
    await svc.reassignTask(task, person(sp, 'Hana Hr'));
    assert.deepEqual(subjects(), ['X-reassigned Ada Lovelace']);

    sp.emails.length = 0;
    const [moved] = await svc.getTasks({ hireId: hire.id });
    await svc.setTaskStatus(moved, 'Complete');
    assert.deepEqual(subjects(), ['X-allDone Ada Lovelace']);
  });

  it('goes back to the built-in wording on reset, and refuses wording with a mistake', async () => {
    const { svc } = await setUpSite();
    await svc.saveEmailWording('allDone', 'Offboarding', { subject: 'Done {name}', body: 'All done.' });
    const got = await svc.getEmailWording('allDone', 'Offboarding');
    assert.deepEqual([got.custom, got.wording.subject], [true, 'Done {name}']);
    await assert.rejects(() => svc.saveEmailWording('allDone', 'Offboarding', { subject: 'x', body: '{taskList}' }), /not available/);
    assert.equal((await svc.getEmailWording('allDone', 'Offboarding')).wording.subject, 'Done {name}', 'a refused save changes nothing');
    await svc.resetEmailWording('allDone', 'Offboarding');
    assert.deepEqual(await svc.getEmailWording('allDone', 'Offboarding'), { wording: DEFAULT_EMAILS.allDone.Offboarding, custom: false });
    assert.ok((await svc.getFormFields(true, 'all')).every((f) => f.fieldName.indexOf('__') !== 0), 'wording is not a form question');
  });

  it('lets a task assignee send emails that use the custom wording (they can read the setting)', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    await svc.saveEmailWording('allDone', 'Onboarding', { subject: 'Finished {name}', body: 'Done.' });
    await svc.saveTemplate(template({ title: 'One', assignedTo: person(sp, 'Ian IT') }));
    const { hire } = await svc.submitHire(await svc.getFormFields(false), hireValues(sp), await svc.getTemplates(false));
    const ian = asUser(site, sp.user('Ian IT').id, [sp.groups.filter((g: any) => g.title === 'Onboarding Task Assignees')[0].id]);
    const [task] = await ian.getTasks({ hireId: hire.id });
    sp.emails.length = 0;
    await ian.setTaskStatus(task, 'Complete');
    assert.deepEqual(sp.emails.map((m) => m.subject), ['Finished Ada Lovelace']);
  });

  it('sends a test with example values to the signed-in person, marked as a test', async () => {
    const { sp, svc } = await setUpSite();
    const before = sp.emails.length;
    const r = await svc.sendSampleEmail('assignment', 'Offboarding', { subject: '{process} for {name}', body: 'Hi {assignee}\n\n{taskList}\n\n{link}' });
    assert.ok(r.to);
    const mail = sp.emails[before];
    assert.deepEqual(mail.to, [r.to]);
    assert.equal(mail.subject, '[Test] Offboarding for Jordan Lee');
    assert.match(mail.body, /Hi Alex Rivera/);
    assert.match(mail.body, /Disable accounts/);
    await assert.rejects(() => svc.sendSampleEmail('assignment', 'Onboarding', { subject: '{bad}', body: 'x' }), /not available|cannot use/);
    sp.graphBlock = 'forbidden';
    await assert.rejects(() => svc.sendSampleEmail('assignment', 'Onboarding', DEFAULT_EMAILS.assignment.Onboarding), /Mail\.Send/);
  });
});

describe('email wording in Admin', () => {
  it('edits, previews, tests, saves and resets an email', async () => {
    const { sp, svc } = await setUpSite();
    await mount(svc, 'admin');
    await clickTab('Email');
    await waitForText('Email wording');
    await clickButton('Task assigned');
    const subject = await waitFor(() => within(document.body, 'input').filter((i) => (i as HTMLInputElement).value === DEFAULT_EMAILS.assignment.Onboarding.subject)[0] as HTMLInputElement, 'the subject box');
    await setValue(subject, 'My subject for {name}');
    await clickButton('Preview');
    await waitForText('Subject: My subject for Taylor Morgan');
    assert.ok(hasText('Shown with example values.'));

    const before = sp.emails.length;
    await clickButton('Send a test to me');
    await waitForText('A test email with example values was sent to');
    assert.equal(sp.emails.length, before + 1);
    assert.equal(sp.emails[before].subject, '[Test] My subject for Taylor Morgan');

    await clickButton('Save');
    await waitFor(() => hasText('Customized') || null, 'the Customized badge');
    assert.equal((await svc.getEmailWording('assignment', 'Onboarding')).wording.subject, 'My subject for {name}');

    await setValue(subject, '{taskList}');
    assert.ok(hasText('subject cannot use {taskList}'), 'a mistake is explained and cannot be saved');

    await setValue(subject, 'My subject for {name}');
    await clickButton('Reset to built-in wording');
    await waitForText('Back to the built-in wording.');
    assert.equal((await svc.getEmailWording('assignment', 'Onboarding')).custom, false);
    assert.equal(subject.value, DEFAULT_EMAILS.assignment.Onboarding.subject);
  });

  it('keeps Onboarding and Offboarding wording separate', async () => {
    const { svc } = await setUpSite();
    await mount(svc, 'admin');
    await clickTab('Email');
    await waitForText('Email wording');
    await click(await waitFor(() => within(document.body, '[role="tab"]').filter((b) => (b.textContent || '').trim().indexOf('Offboarding') === 0).pop(), 'the Offboarding tab'));
    await clickButton('All tasks done');
    await waitFor(() => within(document.body, 'input').filter((i) => (i as HTMLInputElement).value === DEFAULT_EMAILS.allDone.Offboarding.subject)[0], 'the offboarding subject');
    const box = within(document.body, 'input').filter((i) => (i as HTMLInputElement).value === DEFAULT_EMAILS.allDone.Offboarding.subject)[0] as HTMLInputElement;
    await setValue(box, 'Departure finished for {name}');
    await clickButton('Save');
    await waitForText('Saved.');
    assert.equal((await svc.getEmailWording('allDone', 'Offboarding')).wording.subject, 'Departure finished for {name}');
    assert.equal((await svc.getEmailWording('allDone', 'Onboarding')).custom, false);
  });
});
