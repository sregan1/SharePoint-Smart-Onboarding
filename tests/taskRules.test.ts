import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import {
  computeDueDate,
  makeInternalName,
  planTasks,
  resolveAssignee,
  templateApplies,
  valueAsStrings,
} from '../src/webparts/smartOnboarding/utils/taskRules';
import { IFormField, IPerson } from '../src/webparts/smartOnboarding/models/types';

const maya: IPerson = { id: 5, title: 'Maya Manager', email: 'maya@contoso.com' };
const ian: IPerson = { id: 6, title: 'Ian IT', email: 'ian@contoso.com' };

function field(name: string, type: IFormField['type'], choices: string[] = []): IFormField {
  return { label: name, fieldName: name, type, choices, required: false, helpText: '', sortOrder: 10, active: true, isCore: false };
}
const fields = [
  field('Department', 'Choice', ['IT', 'HR']),
  field('Equipment', 'MultiChoice', ['Laptop', 'Phone']),
  field('Remote', 'YesNo'),
  field('Manager', 'Person'),
  field('Level', 'Number'),
];

function tpl(o: Record<string, unknown>): any {
  return { title: 't', assignedTo: ian, assignToManager: false, dueOffsetDays: 0, instructions: '', conditionField: '', conditionValues: [], active: true, sortOrder: 10, ...o };
}

describe('valueAsStrings', () => {
  it('turns each kind of value into comparable text', () => {
    assert.deepEqual(valueAsStrings('IT', 'Choice'), ['IT']);
    assert.deepEqual(valueAsStrings(['A', 'B'], 'MultiChoice'), ['A', 'B']);
    assert.deepEqual(valueAsStrings(true, 'YesNo'), ['Yes']);
    assert.deepEqual(valueAsStrings(false, 'YesNo'), ['No']);
    assert.deepEqual(valueAsStrings(maya, 'Person'), ['Maya Manager']);
    assert.deepEqual(valueAsStrings(42, 'Number'), ['42']);
  });
  it('treats empty values as no values', () => {
    assert.deepEqual(valueAsStrings('', 'Choice'), []);
    assert.deepEqual(valueAsStrings(null, 'Choice'), []);
    assert.deepEqual(valueAsStrings(undefined, 'Choice'), []);
  });
});

describe('templateApplies', () => {
  it('applies to everyone when there is no rule', () => {
    assert.equal(templateApplies(tpl({}), {}, fields), true);
    assert.equal(templateApplies(tpl({ conditionField: 'Department', conditionValues: [] }), {}, fields), true);
  });
  it('matches a choice value, ignoring case', () => {
    const t = tpl({ conditionField: 'Department', conditionValues: ['it'] });
    assert.equal(templateApplies(t, { Department: 'IT' }, fields), true);
    assert.equal(templateApplies(t, { Department: 'HR' }, fields), false);
    assert.equal(templateApplies(t, {}, fields), false);
  });
  it('matches when any of several values match', () => {
    const t = tpl({ conditionField: 'Department', conditionValues: ['IT', 'HR'] });
    assert.equal(templateApplies(t, { Department: 'HR' }, fields), true);
  });
  it('matches multi-choice when any selected option is listed', () => {
    const t = tpl({ conditionField: 'Equipment', conditionValues: ['Laptop'] });
    assert.equal(templateApplies(t, { Equipment: ['Phone', 'Laptop'] }, fields), true);
    assert.equal(templateApplies(t, { Equipment: ['Phone'] }, fields), false);
    assert.equal(templateApplies(t, { Equipment: [] }, fields), false);
  });
  it('matches Yes/No answers', () => {
    const yes = tpl({ conditionField: 'Remote', conditionValues: ['Yes'] });
    assert.equal(templateApplies(yes, { Remote: true }, fields), true);
    assert.equal(templateApplies(yes, { Remote: false }, fields), false);
    const no = tpl({ conditionField: 'Remote', conditionValues: ['No'] });
    assert.equal(templateApplies(no, { Remote: false }, fields), true);
  });
  it('still creates the task when the rule points at a field that was removed', () => {
    const t = tpl({ conditionField: 'Gone', conditionValues: ['x'] });
    assert.equal(templateApplies(t, {}, fields), true);
  });
});

describe('resolveAssignee', () => {
  it('uses the named person by default', () => {
    assert.equal(resolveAssignee(tpl({}), { Manager: maya }), ian);
  });
  it('uses the manager when asked', () => {
    assert.equal(resolveAssignee(tpl({ assignToManager: true }), { Manager: maya }), maya);
  });
  it('falls back to the named person when there is no manager', () => {
    assert.equal(resolveAssignee(tpl({ assignToManager: true }), { Manager: null }), ian);
  });
  it('is null when nobody can be determined', () => {
    assert.equal(resolveAssignee(tpl({ assignToManager: true, assignedTo: null }), {}), null);
    assert.equal(resolveAssignee(tpl({ assignedTo: null }), { Manager: maya }), null);
  });
});

describe('computeDueDate', () => {
  it('offsets the start date', () => {
    assert.equal(computeDueDate('2026-12-21', 0), '2026-12-21');
    assert.equal(computeDueDate('2026-12-21', 5), '2026-12-26');
    assert.equal(computeDueDate('2026-12-21', -7), '2026-12-14');
  });
  it('has no due date without a start date', () => {
    assert.equal(computeDueDate('', 3), '');
  });
});

describe('planTasks', () => {
  const templates = [
    tpl({ title: 'C', sortOrder: 30 }),
    tpl({ title: 'A', sortOrder: 10, dueOffsetDays: -2 }),
    tpl({ title: 'Inactive', sortOrder: 15, active: false }),
    tpl({ title: 'ITOnly', sortOrder: 20, conditionField: 'Department', conditionValues: ['IT'] }),
    tpl({ title: 'Mgr', sortOrder: 25, assignToManager: true, assignedTo: null }),
  ];
  it('keeps active, matching templates in sort order with computed dates and assignees', () => {
    const plan = planTasks(templates, { StartDate: '2026-12-21', Department: 'IT', Manager: maya }, fields);
    assert.deepEqual(plan.map((p) => p.template.title), ['A', 'ITOnly', 'Mgr', 'C']);
    assert.equal(plan[0].dueDate, '2026-12-19');
    assert.equal(plan[2].assignee, maya);
  });
  it('drops rule-based tasks that do not match', () => {
    const plan = planTasks(templates, { StartDate: '2026-12-21', Department: 'HR', Manager: maya }, fields);
    assert.deepEqual(plan.map((p) => p.template.title), ['A', 'Mgr', 'C']);
  });
  it('plans tasks with no due date when the start date is missing', () => {
    const plan = planTasks(templates, { Department: 'IT', Manager: maya }, fields);
    assert.ok(plan.every((p) => p.dueDate === ''));
  });
  it('flags a manager task as unassigned when there is no manager', () => {
    const plan = planTasks(templates, { StartDate: '2026-12-21', Department: 'IT' }, fields);
    assert.equal(plan.filter((p) => p.template.title === 'Mgr')[0].assignee, null);
  });
});

describe('makeInternalName', () => {
  it('builds a PascalCase name from the label', () => {
    assert.equal(makeInternalName('Shirt size', []), 'ShirtSize');
    assert.equal(makeInternalName('  badge   photo  taken?', []), 'BadgePhotoTaken');
  });
  it('drops symbols and keeps digits', () => {
    assert.equal(makeInternalName('Q&A #1', []), 'QA1');
  });
  it('prefixes a label that starts with a digit or is empty', () => {
    assert.equal(makeInternalName('401k plan', []), 'Field401kPlan');
    assert.equal(makeInternalName('???', []), 'Field');
  });
  it('avoids names already taken, ignoring case', () => {
    assert.equal(makeInternalName('Job title', ['jobtitle']), 'JobTitle2');
    assert.equal(makeInternalName('Job title', ['JobTitle', 'JobTitle2']), 'JobTitle3');
  });
  it('avoids names SharePoint or this app already uses', () => {
    assert.equal(makeInternalName('Title', []), 'Title2');
    assert.equal(makeInternalName('Created', []), 'Created2');
    assert.equal(makeInternalName('Due date', []), 'DueDate2');
  });
  it('keeps names within 28 characters before any suffix', () => {
    assert.ok(makeInternalName('A very long question label that keeps going and going', []).length <= 28);
  });
});
