import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { person, setUpSite, template } from './helpers';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';
import { IFormField } from '../src/webparts/smartOnboarding/models/types';

function draft(o: Partial<IFormField>): IFormField {
  return { label: 'Q', fieldName: '', type: 'Text', choices: [], required: false, helpText: '', sortOrder: 500, active: true, isCore: false, ...o };
}

describe('form questions', () => {
  it('adds a question and a matching column of the right type', async () => {
    const { sp, svc } = await setUpSite();
    const cases: [IFormField['type'], string][] = [
      ['Text', 'Text'], ['Note', 'Note'], ['Choice', 'Choice'], ['MultiChoice', 'MultiChoice'],
      ['Date', 'DateTime'], ['Person', 'User'], ['YesNo', 'Boolean'], ['Number', 'Number'],
    ];
    for (const [type, spType] of cases) {
      const added = await svc.addFormField(draft({ label: 'Custom ' + type, type, choices: type === 'Choice' || type === 'MultiChoice' ? ['One', 'Two'] : [] }));
      const col = sp.list(LIST_TITLES.hires).fields.filter((f) => f.name === added.fieldName)[0];
      assert.ok(col, 'column for ' + type);
      assert.equal(col.type, spType);
      assert.equal(col.displayName, 'Custom ' + type);
      assert.ok(added.id);
    }
    assert.equal((await svc.getFormFields(true)).length, 18);
    assert.deepEqual(sp.unknownRoutes, []);
  });

  it('gives questions with the same label different column names', async () => {
    const { svc } = await setUpSite();
    const a = await svc.addFormField(draft({ label: 'Badge number' }));
    const b = await svc.addFormField(draft({ label: 'Badge number' }));
    assert.equal(a.fieldName, 'BadgeNumber');
    assert.equal(b.fieldName, 'BadgeNumber2');
  });

  it('does not collide with the built-in question columns', async () => {
    const { svc } = await setUpSite();
    const added = await svc.addFormField(draft({ label: 'Job title' }));
    assert.equal(added.fieldName, 'JobTitle2');
  });

  it('escapes special characters in labels and choices', async () => {
    const { sp, svc } = await setUpSite();
    const added = await svc.addFormField(draft({ label: 'R&D team', type: 'Choice', choices: ['A & B', 'C "quoted"', '<tag>'] }));
    const col = sp.list(LIST_TITLES.hires).fields.filter((f) => f.name === added.fieldName)[0];
    assert.deepEqual(col.choices, ['A & B', 'C "quoted"', '<tag>']);
    assert.equal(col.displayName, 'R&D team');
  });

  it('updates the label, choices and requirement but keeps the column', async () => {
    const { sp, svc } = await setUpSite();
    const dept = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Department')[0];
    await svc.updateFormField({ ...dept, label: 'Team', choices: ['IT', 'HR', 'Finance', 'Legal'], required: false, helpText: 'Pick one' });
    const read = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Department')[0];
    assert.equal(read.label, 'Team');
    assert.deepEqual(read.choices, ['IT', 'HR', 'Finance', 'Legal']);
    assert.equal(read.required, false);
    assert.equal(read.helpText, 'Pick one');
    const col = sp.list(LIST_TITLES.hires).fields.filter((f) => f.name === 'Department')[0];
    assert.equal(col.displayName, 'Team');
    assert.deepEqual(col.choices, ['IT', 'HR', 'Finance', 'Legal']);
  });

  it('renames the title question without touching a column', async () => {
    const { svc } = await setUpSite();
    const title = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Title')[0];
    await svc.updateFormField({ ...title, label: 'Legal name' });
    assert.equal((await svc.getFormFields(true)).filter((f) => f.fieldName === 'Title')[0].label, 'Legal name');
  });

  it('hides inactive questions from the form list but not from the admin list', async () => {
    const { svc } = await setUpSite();
    const notes = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Notes')[0];
    await svc.updateFormField({ ...notes, active: false });
    assert.ok((await svc.getFormFields(false)).every((f) => f.fieldName !== 'Notes'));
    assert.ok((await svc.getFormFields(true)).some((f) => f.fieldName === 'Notes'));
  });

  it('reorders questions through sort order', async () => {
    const { svc } = await setUpSite();
    const fields = await svc.getFormFields(true);
    const [a, b] = [fields[2], fields[3]];
    await svc.updateFormField({ ...a, sortOrder: b.sortOrder });
    await svc.updateFormField({ ...b, sortOrder: a.sortOrder });
    const after = await svc.getFormFields(true);
    assert.equal(after[2].fieldName, b.fieldName);
    assert.equal(after[3].fieldName, a.fieldName);
  });

  it('removes only the question row when deleted, keeping the column and its data', async () => {
    const { sp, svc } = await setUpSite();
    const notes = (await svc.getFormFields(true)).filter((f) => f.fieldName === 'Notes')[0];
    await svc.deleteFormField(notes);
    assert.ok((await svc.getFormFields(true)).every((f) => f.fieldName !== 'Notes'));
    assert.ok(sp.list(LIST_TITLES.hires).fields.some((f) => f.name === 'Notes'));
  });

  it('refuses to update a question that was never saved', async () => {
    const { svc } = await setUpSite();
    await assert.rejects(() => svc.updateFormField(draft({})), /not been created/);
  });
});

describe('task templates', () => {
  it('saves, reads, updates and deletes a template', async () => {
    const { sp, svc } = await setUpSite();
    const saved = await svc.saveTemplate(template({
      title: 'Order laptop',
      assignedTo: person(sp, 'Ian IT'),
      dueOffsetDays: -7,
      instructions: 'Check stock first.',
      conditionField: 'Department',
      conditionValues: ['IT', 'R&D / special'],
      sortOrder: 20,
    }));
    assert.ok(saved.id);
    let read = (await svc.getTemplates(true))[0];
    assert.equal(read.title, 'Order laptop');
    assert.equal(read.assignedTo?.title, 'Ian IT');
    assert.equal(read.assignedTo?.email, 'ian@contoso.com');
    assert.equal(read.dueOffsetDays, -7);
    assert.deepEqual(read.conditionValues, ['IT', 'R&D / special']);
    assert.equal(read.instructions, 'Check stock first.');
    assert.equal(read.active, true);

    await svc.saveTemplate({ ...read, title: 'Order a laptop', assignedTo: null, assignToManager: true, active: false });
    read = (await svc.getTemplates(true))[0];
    assert.equal(read.title, 'Order a laptop');
    assert.equal(read.assignedTo, null);
    assert.equal(read.assignToManager, true);
    assert.equal(read.active, false);
    assert.equal((await svc.getTemplates(false)).length, 0);

    await svc.deleteTemplate(read.id as number);
    assert.equal((await svc.getTemplates(true)).length, 0);
    assert.deepEqual(sp.unknownRoutes, []);
  });

  it('returns templates in sort order', async () => {
    const { svc } = await setUpSite();
    await svc.saveTemplate(template({ title: 'C', sortOrder: 30 }));
    await svc.saveTemplate(template({ title: 'A', sortOrder: 10 }));
    await svc.saveTemplate(template({ title: 'B', sortOrder: 20 }));
    assert.deepEqual((await svc.getTemplates(true)).map((t) => t.title), ['A', 'B', 'C']);
  });

  it('adds the person to the site when only a login is known', async () => {
    const { sp, svc } = await setUpSite();
    const found = await svc.searchPeople('hana');
    const saved = await svc.saveTemplate(template({ title: 'T', assignedTo: found[0] }));
    assert.equal(saved.assignedTo?.id, sp.user('Hana Hr').id);
  });
});

describe('people search', () => {
  it('needs at least two characters', async () => {
    const { sp, svc } = await setUpSite();
    const n = sp.requests.length;
    assert.deepEqual(await svc.searchPeople('m'), []);
    assert.deepEqual(await svc.searchPeople('  '), []);
    assert.equal(sp.requests.length, n);
  });
  it('matches on name or email', async () => {
    const { svc } = await setUpSite();
    assert.equal((await svc.searchPeople('Manager')).length, 1);
    assert.equal((await svc.searchPeople('ian@contoso')).length, 1);
    assert.equal((await svc.searchPeople('zzzz')).length, 0);
  });
  it('does not look up a person whose id is already known', async () => {
    const { sp, svc } = await setUpSite();
    const known = person(sp, 'Ian IT');
    const n = sp.requests.length;
    assert.equal(await svc.ensureUser(known), known);
    assert.equal(sp.requests.length, n);
  });
});
