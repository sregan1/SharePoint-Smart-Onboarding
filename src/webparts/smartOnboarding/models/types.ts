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
  name: string;
  values: Record<string, FieldValue>;
  tasksGenerated: boolean;
  created: string;
  createdBy: string;
}

export interface ITaskTemplate {
  id?: number;
  title: string;
  assignedTo: IPerson | null;
  /** When true the task goes to the hire's manager instead of (or when there is no) named person. */
  assignToManager: boolean;
  /** Days relative to the hire's start date.  Negative = before the start date. */
  dueOffsetDays: number;
  instructions: string;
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
}
