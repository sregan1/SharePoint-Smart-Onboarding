import { FakeSharePoint, IFakeOptions } from './fakeSharePoint';
import { OnboardingService, GROUP_SUBMITTERS, GROUP_TASK_OWNERS } from '../src/webparts/smartOnboarding/services/OnboardingService';
import { addDays, todayDateOnly } from '../src/webparts/smartOnboarding/utils/dateUtils';
import { FieldValue, IFormField, IPerson, ITaskTemplate } from '../src/webparts/smartOnboarding/models/types';

export interface ISite {
  sp: FakeSharePoint;
  svc: OnboardingService;
}

/** A fake site with the signed-in user set to the site owner and nothing set up yet. */
export function newSite(options: IFakeOptions = {}): ISite {
  const sp = new FakeSharePoint(options);
  sp.signInAsOwner();
  return { sp, svc: new OnboardingService(sp.context()) };
}

/** A fake site where setup has already run. */
/** Sets a site up.  The starter task templates are removed unless asked for, so tests start from none. */
export async function setUpSite(options: IFakeOptions = {}, keepStarterTemplates = false): Promise<ISite> {
  const site = newSite(options);
  await site.svc.runSetup(() => undefined);
  if (!keepStarterTemplates) {
    for (const t of await site.svc.getTemplates(true, 'all')) await site.svc.deleteTemplate(t.id as number);
  }
  return site;
}

/** A new service instance for the same fake site, as another signed-in person would have. */
export function asUser(site: ISite, userId: number, groups: number[]): OnboardingService {
  site.sp.signInAs(userId, groups);
  return new OnboardingService(site.sp.context());
}

export function submittersGroup(sp: FakeSharePoint): number {
  return sp.groupId(GROUP_SUBMITTERS);
}
export function taskOwnersGroup(sp: FakeSharePoint): number {
  return sp.groupId(GROUP_TASK_OWNERS);
}

export function person(sp: FakeSharePoint, title: string): IPerson {
  const u = sp.user(title);
  return { id: u.id, title: u.title, email: u.email };
}

export function template(overrides: Partial<ITaskTemplate>): ITaskTemplate {
  return {
    title: 'Task',
    assignedTo: null,
    assignToManager: false,
    dueOffsetDays: 0,
    instructions: '',
    conditionField: '',
    conditionValues: [],
    active: true,
    sortOrder: 10,
    ...overrides,
  };
}

/** Typical answers for the starter form. */
export function hireValues(sp: FakeSharePoint, overrides: Record<string, FieldValue> = {}): Record<string, FieldValue> {
  return {
    Title: 'Ada Lovelace',
    StartDate: addDays(todayDateOnly(), 10),
    JobTitle: 'Analyst',
    Department: 'IT',
    Manager: person(sp, 'Maya Manager'),
    WorkLocation: 'Remote',
    EmploymentType: 'Full-time',
    PersonalEmail: 'ada@example.com',
    EquipmentNeeded: ['Laptop', 'Monitor'],
    Notes: 'Needs a standing desk.',
    ...overrides,
  };
}

export async function activeFields(svc: OnboardingService): Promise<IFormField[]> {
  return svc.getFormFields(false);
}

export function lastRequest(sp: FakeSharePoint, method: string, fragment: string): any {
  const hits = sp.requests.filter((r) => r.method === method && r.url.indexOf(fragment) >= 0);
  return hits[hits.length - 1];
}
