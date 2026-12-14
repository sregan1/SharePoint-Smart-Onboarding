import { DEFAULT_PROCESS, FieldValue, IFormField, IHire, IPerson, ITaskTemplate, PROCESS_INFO, ProcessType } from '../models/types';
import { addBusinessDays, addDays } from './dateUtils';

/** Internal names the task rules depend on.  These are core fields and always exist. */
export const START_DATE_FIELD = 'StartDate';
export const LAST_DAY_FIELD = 'LastDay';
export const MANAGER_FIELD = 'Manager';

/** The core date a process counts task due dates from: start date, or last day. */
export function dateFieldFor(process: ProcessType | undefined): string {
  return PROCESS_INFO[process || DEFAULT_PROCESS].dateField;
}

/** Plain-text list of the values a field holds, used to compare against rule values. */
export function valueAsStrings(value: FieldValue, type: IFormField['type']): string[] {
  if (value === null || value === undefined || value === '') return [];
  if (type === 'YesNo') return [value ? 'Yes' : 'No'];
  if (Array.isArray(value)) return value.map(String);
  if (typeof value === 'object') return [(value as IPerson).title];
  return [String(value)];
}

/** True when the template's rule (if any) matches the hire's answers. */
export function templateApplies(
  template: ITaskTemplate,
  values: Record<string, FieldValue>,
  fields: IFormField[]
): boolean {
  if (!template.conditionField || template.conditionValues.length === 0) return true;
  const field = fields.filter((f) => f.fieldName === template.conditionField)[0];
  if (!field) return true; // The field was removed; don't silently drop the task.
  const actual = valueAsStrings(values[field.fieldName], field.type).map((s) => s.toLowerCase());
  return template.conditionValues.some((v) => actual.indexOf(v.toLowerCase()) >= 0);
}

/** Who a template's task goes to for this hire; null when nobody can be determined. */
export function resolveAssignee(
  template: ITaskTemplate,
  values: Record<string, FieldValue>
): IPerson | null {
  if (template.assignToManager) {
    const manager = values[MANAGER_FIELD];
    if (manager && typeof manager === 'object' && !Array.isArray(manager)) return manager as IPerson;
  }
  return template.assignedTo;
}

export function computeDueDate(startDate: string, offsetDays: number, businessDays = false): string {
  if (!startDate) return '';
  return businessDays ? addBusinessDays(startDate, offsetDays) : addDays(startDate, offsetDays);
}

export interface IPlannedTask {
  template: ITaskTemplate;
  assignee: IPerson | null;
  dueDate: string;
}

/** The tasks a request with these answers would get, in template order. */
export function planTasks(
  templates: ITaskTemplate[],
  values: Record<string, FieldValue>,
  fields: IFormField[],
  process: ProcessType = DEFAULT_PROCESS
): IPlannedTask[] {
  const dateField = dateFieldFor(process);
  const startDate = typeof values[dateField] === 'string' ? (values[dateField] as string) : '';
  return templates
    .filter((t) => (t.process || DEFAULT_PROCESS) === process && t.active && templateApplies(t, values, fields))
    .sort((a, b) => a.sortOrder - b.sortOrder)
    .map((t) => ({
      template: t,
      assignee: resolveAssignee(t, values),
      dueDate: computeDueDate(startDate, t.dueOffsetDays, !!t.businessDays),
    }));
}

export function hireStartDate(hire: IHire): string {
  const v = hire.values[dateFieldFor(hire.process)];
  return typeof v === 'string' ? v : '';
}

const RESERVED = [
  'id', 'title', 'author', 'editor', 'created', 'modified', 'contenttype', 'attachments',
  'tasksgenerated', 'hire', 'assignedto', 'duedate', 'taskstatus', 'instructions',
  'completeddate', 'completedby', 'templateid', 'hirestartdate', 'process', 'startdate', 'lastday', 'manager',
];

/** Builds a column internal name from a label: letters and digits only, unique among `taken`. */
export function makeInternalName(label: string, taken: string[]): string {
  const words = label.replace(/[^A-Za-z0-9 ]+/g, ' ').trim().split(/\s+/).filter(Boolean);
  let base = words.map((w) => w.charAt(0).toUpperCase() + w.slice(1)).join('');
  if (!base || /^\d/.test(base)) base = 'Field' + base;
  base = base.slice(0, 28);
  const lower = taken.map((t) => t.toLowerCase());
  let name = base;
  let n = 2;
  while (lower.indexOf(name.toLowerCase()) >= 0 || RESERVED.indexOf(name.toLowerCase()) >= 0) {
    name = base + n;
    n++;
  }
  return name;
}
