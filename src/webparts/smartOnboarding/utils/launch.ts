import { IUserRights, ProcessType } from '../models/types';

/** What the page address asks for: `?view=form&process=departure`, `?view=people`, and so on. */
export interface ILaunch {
  /** Show only the request form, with no tabs. */
  formOnly: boolean;
  /** Lock the form to one kind of request. */
  process?: ProcessType;
  /** Start on this tab. */
  tab?: 'tasks' | 'newHire' | 'hires' | 'admin';
}

const ONBOARDING = ['onboarding', 'newhire', 'new-hire', 'hire', 'join', 'joiner'];
const OFFBOARDING = ['offboarding', 'departure', 'leaver', 'exit', 'leave'];

export function parseLaunch(search: string): ILaunch {
  const q: Record<string, string> = {};
  (search || '').replace(/^\?/, '').split('&').forEach((pair) => {
    if (!pair) return;
    const i = pair.indexOf('=');
    const key = decodeURIComponent((i < 0 ? pair : pair.slice(0, i)).replace(/\+/g, ' ')).toLowerCase();
    const val = i < 0 ? '' : decodeURIComponent(pair.slice(i + 1).replace(/\+/g, ' '));
    if (!(key in q)) q[key] = val;
  });
  const view = (q.view || '').toLowerCase();
  const proc = (q.process || q.type || '').toLowerCase();
  const launch: ILaunch = { formOnly: view === 'form' };
  if (ONBOARDING.indexOf(proc) >= 0) launch.process = 'Onboarding';
  else if (OFFBOARDING.indexOf(proc) >= 0) launch.process = 'Offboarding';
  if (view === 'tasks' || view === 'mytasks') launch.tab = 'tasks';
  else if (view === 'people' || view === 'hires') launch.tab = 'hires';
  else if (view === 'request' || view === 'new') launch.tab = 'newHire';
  else if (view === 'admin') launch.tab = 'admin';
  return launch;
}

/** The address of the form-only page for a kind of request (or either, when none is given). */
export function formLink(pageUrl: string, process?: ProcessType): string {
  const proc = process === 'Onboarding' ? '&process=onboarding' : process === 'Offboarding' ? '&process=departure' : '';
  return `${pageUrl}?view=form${proc}`;
}

/** Roles an admin can preview.  Only the screens change; real permissions stay the same. */
export type ViewAs = 'actual' | 'submitter' | 'taskOwner' | 'none';

export const VIEW_AS_LABELS: Record<ViewAs, string> = {
  actual: 'Site owner (you)',
  submitter: 'Submitter',
  taskOwner: 'Task assignee',
  none: 'No access',
};

/** What each permission group sees, matching the lists' permission layout. */
export const VIEW_AS_RIGHTS: Record<Exclude<ViewAs, 'actual'>, IUserRights> = {
  submitter: { isAdmin: false, canSubmitHires: true, canViewHires: true, canDeleteHires: true, canWorkTasks: false, canViewTemplates: true },
  taskOwner: { isAdmin: false, canSubmitHires: false, canViewHires: true, canDeleteHires: false, canWorkTasks: true, canViewTemplates: false },
  none: { isAdmin: false, canSubmitHires: false, canViewHires: false, canDeleteHires: false, canWorkTasks: false, canViewTemplates: false },
};

export function effectiveRights(actual: IUserRights, viewAs: ViewAs): IUserRights {
  return actual.isAdmin && viewAs !== 'actual' ? VIEW_AS_RIGHTS[viewAs] : actual;
}
