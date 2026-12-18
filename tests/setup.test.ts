import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { newSite, setUpSite, asUser, submittersGroup, taskOwnersGroup } from './helpers';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';

const ROLE_READER = 1073741826;
const ROLE_CONTRIBUTOR = 1073741827;
const ROLE_FULL = 1073741829;

describe('setup status', () => {
  it('reports every list missing on a fresh site', async () => {
    const { svc } = newSite();
    const status = await svc.getSetupStatus();
    assert.equal(status.ready, false);
    assert.equal(status.lists.length, 4);
    assert.ok(status.lists.every((l) => !l.exists));
  });
});

describe('runSetup', () => {
  it('creates the four lists with their columns and makes the site ready', async () => {
    const { sp, svc } = newSite();
    const steps: string[] = [];
    await svc.runSetup((m) => steps.push(m));
    assert.deepEqual(Object.keys(sp.lists).sort(), Object.keys(LIST_TITLES).map((k) => (LIST_TITLES as any)[k]).sort());
    const status = await svc.getSetupStatus();
    assert.equal(status.ready, true, JSON.stringify(status));
    assert.ok(steps.length > 10);
    assert.deepEqual(sp.unknownRoutes, []);
  });

  it('names the title column of each list', async () => {
    const { sp } = await setUpSite();
    const title = (list: string): string => (sp.list(list).fields.filter((f) => f.name === 'Title')[0] as any).displayName;
    assert.equal(title(LIST_TITLES.hires), 'Full name');
    assert.equal(title(LIST_TITLES.tasks), 'Task');
    assert.equal(title(LIST_TITLES.templates), 'Task title');
    assert.equal(title(LIST_TITLES.fields), 'Label');
  });

  it('seeds the starter form and creates a column on Hires for each question', async () => {
    const { sp, svc } = await setUpSite();
    const fields = await svc.getFormFields(true);
    assert.equal(fields.length, 10);
    assert.deepEqual(fields.map((f) => f.sortOrder), fields.map((f) => f.sortOrder).slice().sort((a, b) => a - b));
    const hireColumns = sp.list(LIST_TITLES.hires).fields.map((f) => f.name);
    fields.filter((f) => f.fieldName !== 'Title').forEach((f) => assert.ok(hireColumns.indexOf(f.fieldName) >= 0, 'missing column ' + f.fieldName));
    const types: Record<string, string> = {};
    sp.list(LIST_TITLES.hires).fields.forEach((f) => { types[f.name] = f.type; });
    assert.equal(types.StartDate, 'DateTime');
    assert.equal(types.Manager, 'User');
    assert.equal(types.EquipmentNeeded, 'MultiChoice');
    assert.equal(types.Department, 'Choice');
    assert.equal(types.Notes, 'Note');
    assert.equal(types.TasksGenerated, 'Boolean');
    const core = fields.filter((f) => f.isCore).map((f) => f.fieldName).sort();
    assert.deepEqual(core, ['Manager', 'StartDate', 'Title']);
  });

  it('gives Tasks a lookup to the Hires list', async () => {
    const { sp } = await setUpSite();
    const hire = sp.list(LIST_TITLES.tasks).fields.filter((f) => f.name === 'Hire')[0];
    assert.equal(hire.type, 'Lookup');
    assert.equal(hire.lookupListId, sp.list(LIST_TITLES.hires).id);
  });

  it('is safe to run again: nothing is duplicated and edits survive', async () => {
    const { sp, svc } = await setUpSite();
    const before = await svc.getFormFields(true);
    const edited = { ...before[2], label: 'Position', required: false };
    await svc.updateFormField(edited);
    const columnCount = sp.list(LIST_TITLES.hires).fields.length;
    const groupCount = sp.groups.length;
    await svc.runSetup(() => undefined);
    const after = await svc.getFormFields(true);
    assert.equal(after.length, before.length);
    assert.equal(after[2].label, 'Position');
    assert.equal(sp.list(LIST_TITLES.hires).fields.length, columnCount);
    assert.equal(sp.groups.length, groupCount);
    assert.deepEqual(sp.unknownRoutes, []);
  });

  it('repairs a missing column', async () => {
    const { sp, svc } = await setUpSite();
    const tasks = sp.list(LIST_TITLES.tasks);
    tasks.fields = tasks.fields.filter((f) => f.name !== 'DueDate');
    let status = await svc.getSetupStatus();
    assert.equal(status.ready, false);
    assert.deepEqual(status.lists.filter((l) => l.key === 'tasks')[0].missingColumns, ['DueDate']);
    await svc.runSetup(() => undefined);
    status = await svc.getSetupStatus();
    assert.equal(status.ready, true);
  });

  it('repairs a missing form-question column on Hires', async () => {
    const { sp, svc } = await setUpSite();
    const hires = sp.list(LIST_TITLES.hires);
    hires.fields = hires.fields.filter((f) => f.name !== 'Department');
    await svc.runSetup(() => undefined);
    assert.ok(sp.list(LIST_TITLES.hires).fields.some((f) => f.name === 'Department'));
  });

  it('can be resumed after a failure part-way through', async () => {
    const { sp, svc } = newSite();
    sp.failWhen = (r) => r.method === 'POST' && r.url.endsWith('/_api/web/lists') && r.body && r.body.Title === LIST_TITLES.templates;
    await assert.rejects(() => svc.runSetup(() => undefined), /Writing/);
    assert.equal((await svc.getSetupStatus()).ready, false);
    sp.failWhen = null;
    await svc.runSetup(() => undefined);
    assert.equal((await svc.getSetupStatus()).ready, true);
    assert.equal((await svc.getFormFields(true)).length, 10);
  });
});

describe('permissions', () => {
  it('creates the two groups', async () => {
    const { sp } = await setUpSite();
    assert.ok(submittersGroup(sp) > 0);
    assert.ok(taskOwnersGroup(sp) > 0);
  });

  it('applies the documented layout to every list', async () => {
    const { sp } = await setUpSite();
    const owners = sp.ownersGroupId;
    const sub = submittersGroup(sp);
    const own = taskOwnersGroup(sp);
    const layout = (title: string): string => sp.list(title).assignments.map((a) => `${a.principal}:${a.role}`).sort().join(',');
    const expect = (pairs: [number, number][]): string => pairs.map(([p, r]) => `${p}:${r}`).sort().join(',');
    assert.equal(layout(LIST_TITLES.hires), expect([[owners, ROLE_FULL], [sub, ROLE_CONTRIBUTOR], [own, ROLE_READER]]));
    assert.equal(layout(LIST_TITLES.tasks), expect([[owners, ROLE_FULL], [sub, ROLE_CONTRIBUTOR], [own, ROLE_CONTRIBUTOR]]));
    assert.equal(layout(LIST_TITLES.templates), expect([[owners, ROLE_FULL], [sub, ROLE_READER]]));
    assert.equal(layout(LIST_TITLES.fields), expect([[owners, ROLE_FULL], [sub, ROLE_READER], [own, ROLE_READER]]));
    Object.keys(sp.lists).forEach((k) => assert.equal(sp.lists[k].unique, true));
  });

  it('leaves customized permissions alone on re-run, and resets them on request', async () => {
    const { sp, svc } = await setUpSite();
    const hires = sp.list(LIST_TITLES.hires);
    hires.assignments.push({ principal: 999, role: ROLE_READER });
    await svc.runSetup(() => undefined);
    assert.ok(hires.assignments.some((a) => a.principal === 999));
    await svc.applyPermissions(true, () => undefined);
    assert.ok(!hires.assignments.some((a) => a.principal === 999));
    assert.equal(hires.assignments.length, 3);
  });

  it('gives each role the right effective rights', async () => {
    const site = await setUpSite();
    const { sp } = site;
    const sub = submittersGroup(sp);
    const own = taskOwnersGroup(sp);

    const owner = await asUser(site, 1, [sp.ownersGroupId]).getRights();
    assert.deepEqual(owner, { isAdmin: true, canSubmitHires: true, canViewHires: true, canDeleteHires: true, canWorkTasks: true, canViewTemplates: true });

    const submitter = await asUser(site, sp.user('Hana Hr').id, [sub]).getRights();
    assert.deepEqual(submitter, { isAdmin: false, canSubmitHires: true, canViewHires: true, canDeleteHires: true, canWorkTasks: false, canViewTemplates: true });

    const owner2 = await asUser(site, sp.user('Ian IT').id, [own]).getRights();
    assert.deepEqual(owner2, { isAdmin: false, canSubmitHires: false, canViewHires: true, canDeleteHires: false, canWorkTasks: true, canViewTemplates: false });

    const nobody = await asUser(site, sp.user('Maya Manager').id, []).getRights();
    assert.deepEqual(nobody, { isAdmin: false, canSubmitHires: false, canViewHires: false, canDeleteHires: false, canWorkTasks: false, canViewTemplates: false });
  });

  it('caches rights until refreshed', async () => {
    const { sp, svc } = await setUpSite();
    await svc.getRights();
    const n = sp.requests.length;
    await svc.getRights();
    assert.equal(sp.requests.length, n);
    await svc.getRights(true);
    assert.ok(sp.requests.length > n);
  });

  it('exposes group ids for the access panel', async () => {
    const { sp, svc } = await setUpSite();
    const ids = await svc.getGroupIds();
    assert.equal(ids.submitters, submittersGroup(sp));
    assert.equal(ids.taskOwners, taskOwnersGroup(sp));
    assert.equal(ids.owners, sp.ownersGroupId);
    assert.match(svc.groupMembersUrl(ids.submitters), /MembershipGroupId=\d+/);
  });
});

describe('list views', () => {
  it('shows every column in each list\'s default view, and fills in ones a repair finds missing', async () => {
    const { sp, svc } = await setUpSite();
    for (const key of ['hires', 'tasks', 'templates', 'fields'] as const) {
      const list = sp.list(LIST_TITLES[key]);
      const custom = list.fields.map((f: any) => f.name).filter((n: string) => ['Id', 'Title', 'Created', 'Author'].indexOf(n) < 0);
      assert.ok(custom.length > 0);
      assert.ok(custom.every((n: string) => list.viewFields.indexOf(n) >= 0), `${LIST_TITLES[key]} shows all its columns`);
    }
    // A view that lost a column gets it back on the next Set up, and nothing is duplicated.
    const tasks = sp.list(LIST_TITLES.tasks);
    tasks.viewFields = tasks.viewFields.filter((n: string) => n !== 'DueDate');
    await svc.runSetup(() => undefined);
    assert.ok(tasks.viewFields.indexOf('DueDate') >= 0);
    assert.equal(tasks.viewFields.filter((n: string) => n === 'DueDate').length, 1);
  });
});
