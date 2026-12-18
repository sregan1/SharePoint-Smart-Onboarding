/** Column types an admin can choose for an intake form field. */
export type FieldType =
  | 'Text'
  | 'Note'
  | 'Choice'
  | 'MultiChoice'
  | 'Date'
  | 'Person'
  | 'YesNo'
  | 'Number';

export const FIELD_TYPE_LABELS: Record<FieldType, string> = {
  Text: 'Single line of text',
  Note: 'Multiple lines of text',
  Choice: 'Choice (pick one)',
  MultiChoice: 'Choice (pick several)',
  Date: 'Date',
  Person: 'Person',
  YesNo: 'Yes / No',
  Number: 'Number',
};

/** The two kinds of request the web part handles.  Each has its own form questions and task templates. */
export type ProcessType = 'Onboarding' | 'Offboarding';
export const PROCESSES: ProcessType[] = ['Onboarding', 'Offboarding'];
export const DEFAULT_PROCESS: ProcessType = 'Onboarding';

export interface IProcessInfo {
  type: ProcessType;
  /** Lowercase noun for sentences: "onboarding". */
  word: string;
  /** Who the request is about: "new hire". */
  person: string;
  /** Internal name of the core date field the task due dates count from. */
  dateField: string;
  /** Label of that date: "Start date". */
  dateLabel: string;
  /** Short phrase for the date in lists: "Starts" / "Last day". */
  dateShort: string;
  /** Text for the submit button and headings. */
  submitLabel: string;
}

export const PROCESS_INFO: Record<ProcessType, IProcessInfo> = {
  Onboarding: {
    type: 'Onboarding', word: 'onboarding', person: 'new hire', dateField: 'StartDate',
    dateLabel: 'Start date', dateShort: 'Starts', submitLabel: 'Submit new hire',
  },
  Offboarding: {
    type: 'Offboarding', word: 'offboarding', person: 'departing employee', dateField: 'LastDay',
    dateLabel: 'Last day', dateShort: 'Last day', submitLabel: 'Submit departure',
  },
};

export interface IPerson {
  id: number;
  title: string;
  email: string;
}

/** A value on a hire, shaped by the field's type. Dates are 'YYYY-MM-DD' strings. */
export type FieldValue = string | string[] | number | boolean | IPerson | null | undefined;

export interface IFormField {
  /** List item id; undefined for a field that has not been saved yet. */
  id?: number;
  /** Which form the question belongs to; Onboarding when not given. */
  process?: ProcessType;
  label: string;
  /** Internal name of the matching column on the Hires list. */
  fieldName: string;
  type: FieldType;
  choices: string[];
  required: boolean;
  helpText: string;
  sortOrder: number;
  active: boolean;
  /** Core fields (name, start date, manager) are used by the task rules and cannot be removed. */
  isCore: boolean;
}

export interface IHire {
  id: number;
  process: ProcessType;
  name: string;
  values: Record<string, FieldValue>;
  tasksGenerated: boolean;
  created: string;
  createdBy: string;
}

export interface ITaskTemplate {
  id?: number;
  /** Which kind of request the template creates tasks for; Onboarding when not given. */
  process?: ProcessType;
  title: string;
  assignedTo: IPerson | null;
  /** When true the task goes to the hire's manager instead of (or when there is no) named person. */
  assignToManager: boolean;
  /** Days relative to the start date (onboarding) or last day (offboarding).  Negative = before it. */
  dueOffsetDays: number;
  /** Count the offset in weekdays instead of calendar days. */
  businessDays?: boolean;
  instructions: string;
  /** Extra email addresses (a team mailbox or group) that get a copy of this task's email.  They do not own the task. */
  alsoNotify?: string;
  /** Internal name of a form field the rule looks at, or '' for "always create". */
  conditionField: string;
  /** Values that make the rule match; any one is enough. */
  conditionValues: string[];
  active: boolean;
  sortOrder: number;
}

export type TaskStatus = 'Not started' | 'In progress' | 'Complete';
export const TASK_STATUSES: TaskStatus[] = ['Not started', 'In progress', 'Complete'];

export interface ITask {
  id: number;
  process: ProcessType;
  title: string;
  hireId: number;
  hireName: string;
  hireStartDate: string;
  assignedTo: IPerson | null;
  dueDate: string;
  status: TaskStatus;
  instructions: string;
  completedDate: string;
  completedBy: string;
  templateId: number;
  /** Date-only day a reminder was last emailed for this task. */
  lastReminded?: string;
  /** Addresses told when the last task of the request is finished. */
  notifyOnDone?: string;
}

export type ListKey = 'hires' | 'tasks' | 'templates' | 'fields';

export interface IListStatus {
  key: ListKey;
  title: string;
  exists: boolean;
  missingColumns: string[];
}

export interface ISetupStatus {
  lists: IListStatus[];
  /** True when every list exists with every column. */
  ready: boolean;
}

export interface IUserRights {
  /** Site owner: may run setup and edit templates and form fields. */
  isAdmin: boolean;
  canSubmitHires: boolean;
  canViewHires: boolean;
  canDeleteHires: boolean;
  canWorkTasks: boolean;
  canViewTemplates: boolean;
}

export interface IGenerateResult {
  created: ITask[];
  alreadyExisting: number;
  skipped: string[];
  emailsSent: number;
  emailWarnings: string[];
  /** Why no email could be sent at all (permission, mailbox or sign-in).  Empty when email worked. */
  emailBlocked: string;
}
