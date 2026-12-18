import { describe, it } from 'node:test';
import * as assert from 'node:assert/strict';
import { asUser, hireValues, person, setUpSite, newSite, submittersGroup, taskOwnersGroup, template } from './helpers';
import { LIST_TITLES } from '../src/webparts/smartOnboarding/services/OnboardingService';
const ROLE_READER = 1073741826;

describe('what each kind of user can do', () => {
  it('gives each role exactly the rights it should', async () => {
    const site = await setUpSite();
    const { sp } = site;
    const sub = submittersGroup(sp);
    const own = taskOwnersGroup(sp);
    const rightsOf = async (userId: number, groups: number[]) => asUser(site, userId, groups).getRights();

    const owner = await rightsOf(1, [sp.ownersGroupId]);
    assert.deepEqual([owner.isAdmin, owner.canSubmitHires, owner.canViewHires, owner.canWorkTasks, owner.canViewTemplates], [true, true, true, true, true]);

    const submitter = await rightsOf(sp.user('Hana Hr').id, [sub]);
    assert.deepEqual([submitter.isAdmin, submitter.canSubmitHires, submitter.canWorkTasks], [false, true, false], 'a submitter submits but does not work tasks');

    const assignee = await rightsOf(sp.user('Ian IT').id, [own]);
    assert.deepEqual([assignee.isAdmin, assignee.canSubmitHires, assignee.canViewHires, assignee.canWorkTasks, assignee.canViewTemplates], [false, false, true, true, false]);

    const both = await rightsOf(sp.user('Maya Manager').id, [sub, own]);
    assert.deepEqual([both.canSubmitHires, both.canWorkTasks], [true, true], 'someone in both groups gets both');

    const nobody = await rightsOf(sp.user('Nobody Email').id, []);
    assert.deepEqual([nobody.isAdmin, nobody.canSubmitHires, nobody.canViewHires, nobody.canWorkTasks], [false, false, false, false]);
  });

  it('treats an assignee who arrives through a Microsoft 365 or security group as an assignee', async () => {
    const site = await setUpSite();
    const { sp } = site;
    sp.indirectGroups = [taskOwnersGroup(sp)];
    const rights = await asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]).getRights();
    assert.equal(rights.canWorkTasks, true);
    assert.equal(rights.canSubmitHires, false);
  });

  it('does not let a submitter who arrives indirectly work tasks', async () => {
    const site = await setUpSite();
    const { sp } = site;
    sp.indirectGroups = [submittersGroup(sp)];
    const rights = await asUser(site, sp.user('Hana Hr').id, [submittersGroup(sp)]).getRights();
    assert.equal(rights.canSubmitHires, true);
    assert.equal(rights.canWorkTasks, false);
  });

  it('keeps working when the group lookup fails', async () => {
    const site = await setUpSite();
    const { sp } = site;
    const svc = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);
    sp.failWhen = (r) => r.url.indexOf('sitegroups/getbyname') >= 0;
    const rights = await svc.getRights();
    assert.equal(rights.canWorkTasks, true, 'an assignee cannot submit, so the lookup is not needed');
    sp.failWhen = null;
  });
});

describe('site access for the groups', () => {
  it('gives both groups Read on the site once, however often setup runs', async () => {
    const site = await setUpSite();
    await site.svc.applyPermissions(true, () => undefined);
    const ids = await site.svc.getGroupIds();
    for (const id of [ids.submitters, ids.taskOwners]) {
      assert.ok(site.sp.webAssignments.filter((a: any) => a.principal === id).length >= 1);
    }
    assert.equal(site.sp.groups.filter((g: any) => g.title === 'Onboarding Task Assignees').length, 1);
  });

  it('on a subsite that inherits permissions, adds nothing and tells the owner what to do', async () => {
    const site = newSite();
    site.sp.webInherits = true;
    const steps: string[] = [];
    await site.svc.runSetup((m) => steps.push(m));
    assert.equal(site.sp.webAssignments.length, 0);
    assert.ok(steps.some((m) => /parent site/.test(m)), 'the owner is told to grant Read on the parent site');
    assert.equal((await site.svc.getSetupStatus()).ready, true, 'setup still finishes');
  });
});

describe('the setup check for people who cannot open every list', () => {
  it('is strict for owners: a missing list is reported', async () => {
    const site = newSite();
    const status = await site.svc.getSetupStatus();
    assert.equal(status.ready, false);
    assert.ok(status.lists.every((l) => !l.exists));
  });

  it('reports a site with no lists as not set up, even for someone with no rights', async () => {
    const site = newSite();
    const nobody = asUser(site, site.sp.user('Maya Manager').id, []);
    assert.equal((await nobody.getSetupStatus(true)).ready, false);
  });

  it('ignores a list this person cannot open when the Tasks list is there', async () => {
    const site = await setUpSite();
    const ian = asUser(site, site.sp.user('Ian IT').id, [taskOwnersGroup(site.sp)]);
    const strict = ian.getSetupStatus();
    await assert.rejects(() => strict, /403/);
    const lenient = await ian.getSetupStatus(true);
    assert.equal(lenient.ready, true);
    assert.ok(lenient.lists.every((l) => l.exists && l.missingColumns.length === 0));
  });

  it('still reports missing columns on a list the person can open', async () => {
    const site = await setUpSite();
    const tasks = site.sp.lists[LIST_TITLES.tasks];
    tasks.fields = tasks.fields.filter((f: any) => f.name !== 'HireName');
    const hana = asUser(site, site.sp.user('Hana Hr').id, [submittersGroup(site.sp)]);
    const status = await hana.getSetupStatus(true);
    assert.equal(status.ready, false);
    assert.deepEqual(status.lists.filter((l) => l.missingColumns.length > 0).map((l) => l.key), ['tasks']);
  });
});

describe('copying default tasks between processes', () => {
  it('says how many were copied when it fails partway', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    for (let i = 1; i <= 3; i++) {
      await svc.saveTemplate(template({ title: `Leaver task ${i}`, assignedTo: person(sp, 'Ian IT'), process: 'Offboarding', sortOrder: i * 10 }));
    }
    let posts = 0;
    sp.failWhen = (r) => {
      if (r.method === 'POST' && r.url.indexOf("getbytitle('Onboarding Task Templates')/items") > 0 && !r.headers['x-http-method']) {
        posts++;
        return posts === 2;
      }
      return false;
    };
    await assert.rejects(() => svc.copyTemplates('Offboarding', 'Onboarding'), /Copied 1 of 3 default tasks/);
    sp.failWhen = null;
    assert.equal((await svc.getTemplates(true, 'Onboarding')).length, 1);
  });
});

describe('task assignees and request details', () => {
  it('lets an assignee read a request\'s answers, minus the questions an admin hid', async () => {
    const site = await setUpSite();
    const { sp, svc } = site;
    await svc.saveTemplate(template({ title: 'Set up laptop', assignedTo: person(sp, 'Ian IT') }));
    const fields = await svc.getFormFields(false);
    const { hire } = await svc.submitHire(fields, hireValues(sp), await svc.getTemplates(false));
    const ian = asUser(site, sp.user('Ian IT').id, [taskOwnersGroup(sp)]);

    let rows = await ian.getHireDetails(hire.id, 'Onboarding');
    const labels = rows.map((r) => r.label);
    assert.ok(labels.indexOf('Job title') >= 0 && labels.indexOf('Personal email') >= 0);
    assert.ok(!labels.some((l) => /full name/i.test(l)), 'the name is already on the task');
    assert.equal(rows.filter((r) => r.label === 'Personal email')[0].text, 'ada@example.com');

    await svc.saveAssigneeHidden('Onboarding', ['PersonalEmail', 'Notes']);
    assert.deepEqual(await ian.getAssigneeHidden('Onboarding'), ['PersonalEmail', 'Notes']);
    assert.deepEqual(await ian.getAssigneeHidden('Offboarding'), []);
    rows = await ian.getHireDetails(hire.id, 'Onboarding');
    assert.ok(!rows.some((r) => r.label === 'Personal email'));
    assert.ok(rows.some((r) => r.label === 'Job title'));
  });

  it('adds Read on Hires for assignees on an upgraded site without removing anything', async () => {
    const { sp, svc } = await setUpSite();
    const own = taskOwnersGroup(sp);
    const hires = sp.list(LIST_TITLES.hires);
    hires.assignments = hires.assignments.filter((a) => a.principal !== own);
    hires.assignments.push({ principal: 999, role: ROLE_READER });
    await svc.runSetup(() => undefined);
    assert.ok(hires.assignments.some((a) => a.principal === own && a.role === ROLE_READER), 'assignees can read Hires again');
    assert.ok(hires.assignments.some((a) => a.principal === 999), 'custom sharing is kept');
  });
});
