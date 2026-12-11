import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import {
  FieldType,
  FieldValue,
  IFormField,
  IGenerateResult,
  IHire,
  IListStatus,
  IPerson,
  ISetupStatus,
  ITask,
  ITaskTemplate,
  IUserRights,
  ListKey,
  TaskStatus,
} from '../models/types';
import { fromSharePointDate, toSharePointDate, describeDue, formatDate, daysFromToday, todayDateOnly } from '../utils/dateUtils';
import {
  MANAGER_FIELD,
  START_DATE_FIELD,
  makeInternalName,
  planTasks,
} from '../utils/taskRules';

// ---------------------------------------------------------------------------------------------
// Names of the four lists.  Everything the solution stores lives in these lists on the host site.
// ---------------------------------------------------------------------------------------------

export const LIST_TITLES: Record<ListKey, string> = {
  hires: 'Onboarding Hires',
  tasks: 'Onboarding Tasks',
  templates: 'Onboarding Task Templates',
  fields: 'Onboarding Form Fields',
};

const LIST_DESCRIPTIONS: Record<ListKey, string> = {
  hires: 'New hires submitted through Smart Onboarding.',
  tasks: 'Onboarding tasks created for each new hire.',
  templates: 'Templates that decide which tasks are created for a new hire.',
  fields: 'The questions on the new hire intake form.',
};

export const GROUP_SUBMITTERS = 'Onboarding Submitters';
export const GROUP_TASK_OWNERS = 'Onboarding Task Owners';

const ROLE_READER = 2;
const ROLE_CONTRIBUTOR = 3;
const ROLE_ADMINISTRATOR = 5;

const NO_META = 'application/json;odata=nometadata';
const VERBOSE = 'application/json;odata=verbose';

// SharePoint permission bits (PermissionKind - 1) in the "Low" half of a base-permission mask.
const BIT_VIEW_ITEMS = 0;
const BIT_ADD_ITEMS = 1;
const BIT_EDIT_ITEMS = 2;
const BIT_DELETE_ITEMS = 3;
const BIT_MANAGE_WEB = 30;

function hasBit(low: number | string, bit: number): boolean {
  return Math.floor(Number(low) / Math.pow(2, bit)) % 2 === 1;
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function odataString(s: string): string {
  return s.replace(/'/g, "''");
}

/** Reads an expanded person column; an empty column can come back as null or as an object of nulls. */
function toPerson(raw: any): IPerson | null {
  if (!raw || raw.Id === null || raw.Id === undefined) return null;
  return { id: raw.Id, title: raw.Title || '', email: raw.EMail || '' };
}

function htmlEscape(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// ---------------------------------------------------------------------------------------------
// Column definitions (SharePoint field schema XML)
// ---------------------------------------------------------------------------------------------

interface IColumnDef {
  name: string;
  /** Builds the schema XML.  `ctx.hiresListId` is only needed by the lookup column. */
  xml: (ctx: { hiresListId: string }) => string;
}

function textXml(name: string, label: string, extra = ''): string {
  return `<Field Type="Text" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" ${extra} />`;
}
function noteXml(name: string, label: string): string {
  return `<Field Type="Note" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" NumLines="6" RichText="FALSE" />`;
}
function choiceXml(name: string, label: string, choices: string[], multi: boolean, def?: string): string {
  const items = choices.map((c) => `<CHOICE>${esc(c)}</CHOICE>`).join('');
  const defXml = def ? `<Default>${esc(def)}</Default>` : '';
  return multi
    ? `<Field Type="MultiChoice" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}"><CHOICES>${items}</CHOICES></Field>`
    : `<Field Type="Choice" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" Format="Dropdown">${defXml}<CHOICES>${items}</CHOICES></Field>`;
}
function dateXml(name: string, label: string, dateOnly = true): string {
  return `<Field Type="DateTime" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" Format="${dateOnly ? 'DateOnly' : 'DateTime'}" />`;
}
function personXml(name: string, label: string): string {
  return `<Field Type="User" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" List="UserInfo" ShowField="ImnName" UserSelectionMode="PeopleOnly" UserSelectionScope="0" />`;
}
function boolXml(name: string, label: string, def: boolean): string {
  return `<Field Type="Boolean" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}"><Default>${def ? 1 : 0}</Default></Field>`;
}
function numberXml(name: string, label: string): string {
  return `<Field Type="Number" DisplayName="${esc(label)}" Name="${name}" StaticName="${name}" Decimals="0" />`;
}

/** Schema XML for a form field's column on the Hires list. */
export function formFieldXml(f: IFormField): string {
  switch (f.type) {
    case 'Text': return textXml(f.fieldName, f.label);
    case 'Note': return noteXml(f.fieldName, f.label);
    case 'Choice': return choiceXml(f.fieldName, f.label, f.choices, false);
    case 'MultiChoice': return choiceXml(f.fieldName, f.label, f.choices, true);
    case 'Date': return dateXml(f.fieldName, f.label);
    case 'Person': return personXml(f.fieldName, f.label);
    case 'YesNo': return boolXml(f.fieldName, f.label, false);
    case 'Number': return numberXml(f.fieldName, f.label);
  }
}

const HIRES_SYSTEM_COLUMNS: IColumnDef[] = [
  { name: 'TasksGenerated', xml: () => boolXml('TasksGenerated', 'Tasks generated', false) },
];

const TASK_COLUMNS: IColumnDef[] = [
  { name: 'Hire', xml: (c) => `<Field Type="Lookup" DisplayName="Hire" Name="Hire" StaticName="Hire" List="{${c.hiresListId}}" ShowField="Title" />` },
  { name: 'AssignedTo', xml: () => personXml('AssignedTo', 'Assigned to') },
  { name: 'HireStartDate', xml: () => dateXml('HireStartDate', 'Hire start date') },
  { name: 'DueDate', xml: () => dateXml('DueDate', 'Due date') },
  { name: 'TaskStatus', xml: () => choiceXml('TaskStatus', 'Task status', ['Not started', 'In progress', 'Complete'], false, 'Not started') },
  { name: 'Instructions', xml: () => noteXml('Instructions', 'Instructions') },
  { name: 'CompletedDate', xml: () => dateXml('CompletedDate', 'Completed date', false) },
  { name: 'CompletedBy', xml: () => personXml('CompletedBy', 'Completed by') },
  { name: 'TemplateId', xml: () => numberXml('TemplateId', 'Template ID') },
];

const TEMPLATE_COLUMNS: IColumnDef[] = [
  { name: 'AssignedTo', xml: () => personXml('AssignedTo', 'Assigned to') },
  { name: 'AssignToManager', xml: () => boolXml('AssignToManager', 'Assign to hire’s manager', false) },
  { name: 'DueOffsetDays', xml: () => numberXml('DueOffsetDays', 'Due (days from start date)') },
  { name: 'Instructions', xml: () => noteXml('Instructions', 'Instructions') },
  { name: 'ConditionField', xml: () => textXml('ConditionField', 'Condition field') },
  { name: 'ConditionValue', xml: () => textXml('ConditionValue', 'Condition values', 'MaxLength="255"') },
  { name: 'IsActive', xml: () => boolXml('IsActive', 'Active', true) },
  { name: 'SortOrder', xml: () => numberXml('SortOrder', 'Sort order') },
];

const FIELD_LIST_COLUMNS: IColumnDef[] = [
  { name: 'FieldName', xml: () => textXml('FieldName', 'Column name') },
  { name: 'FieldType', xml: () => choiceXml('FieldType', 'Field type', ['Text', 'Note', 'Choice', 'MultiChoice', 'Date', 'Person', 'YesNo', 'Number'], false, 'Text') },
  { name: 'Choices', xml: () => noteXml('Choices', 'Choices') },
  { name: 'IsRequired', xml: () => boolXml('IsRequired', 'Required', false) },
  { name: 'HelpText', xml: () => textXml('HelpText', 'Help text', 'MaxLength="255"') },
  { name: 'SortOrder', xml: () => numberXml('SortOrder', 'Sort order') },
  { name: 'IsActive', xml: () => boolXml('IsActive', 'Active', true) },
  { name: 'IsCore', xml: () => boolXml('IsCore', 'Core field', false) },
];

/** The questions a fresh install starts with.  Admins can change all but the core ones. */
const DEFAULT_FORM_FIELDS: IFormField[] = [
  { label: 'Full name', fieldName: 'Title', type: 'Text', choices: [], required: true, helpText: '', sortOrder: 10, active: true, isCore: true },
  { label: 'Start date', fieldName: START_DATE_FIELD, type: 'Date', choices: [], required: true, helpText: 'Task due dates are counted from this date.', sortOrder: 20, active: true, isCore: true },
  { label: 'Job title', fieldName: 'JobTitle', type: 'Text', choices: [], required: true, helpText: '', sortOrder: 30, active: true, isCore: false },
  { label: 'Department', fieldName: 'Department', type: 'Choice', choices: ['Clinical', 'Finance', 'HR', 'IT', 'Legal', 'Operations', 'Research', 'Sales'], required: true, helpText: '', sortOrder: 40, active: true, isCore: false },
  { label: 'Manager', fieldName: MANAGER_FIELD, type: 'Person', choices: [], required: true, helpText: 'Tasks can be assigned to the manager.', sortOrder: 50, active: true, isCore: true },
  { label: 'Work location', fieldName: 'WorkLocation', type: 'Choice', choices: ['Main office', 'Remote', 'Other'], required: false, helpText: '', sortOrder: 60, active: true, isCore: false },
  { label: 'Employment type', fieldName: 'EmploymentType', type: 'Choice', choices: ['Full-time', 'Part-time', 'Contractor', 'Intern'], required: false, helpText: '', sortOrder: 70, active: true, isCore: false },
  { label: 'Personal email', fieldName: 'PersonalEmail', type: 'Text', choices: [], required: false, helpText: 'Used before the work account exists.', sortOrder: 80, active: true, isCore: false },
  { label: 'Equipment needed', fieldName: 'EquipmentNeeded', type: 'MultiChoice', choices: ['Laptop', 'Monitor', 'Phone', 'Headset', 'Badge or key card'], required: false, helpText: '', sortOrder: 90, active: true, isCore: false },
  { label: 'Notes', fieldName: 'Notes', type: 'Note', choices: [], required: false, helpText: '', sortOrder: 100, active: true, isCore: false },
];

// ---------------------------------------------------------------------------------------------
// Service
// ---------------------------------------------------------------------------------------------

export class OnboardingService {
  private readonly http: SPHttpClient;
  private readonly web: string;
  private currentUser: IPerson | undefined;
  private rights: IUserRights | undefined;

  constructor(private readonly context: WebPartContext) {
    this.http = context.spHttpClient;
    this.web = context.pageContext.web.absoluteUrl.replace(/\/$/, '');
  }

  public get pageUrl(): string {
    return typeof window === 'undefined' ? this.web : window.location.href.split('#')[0].split('?')[0];
  }

  public get siteUrl(): string {
    return this.web;
  }

  // ------------------------------------------------------------------ low-level REST helpers

  private async send(method: 'GET' | 'POST', url: string, body?: unknown, mode: 'nometadata' | 'verbose' = 'nometadata', extraHeaders?: Record<string, string>): Promise<SPHttpClientResponse> {
    const headers: Record<string, string> = {
      Accept: NO_META,
      'Content-Type': mode === 'verbose' ? VERBOSE : NO_META,
      'odata-version': '',
      ...(extraHeaders || {}),
    };
    return this.http.fetch(url, SPHttpClient.configurations.v1, {
      method,
      headers,
      body: body === undefined ? undefined : JSON.stringify(body),
    });
  }

  private async fail(res: SPHttpClientResponse, what: string): Promise<never> {
    let detail = '';
    try {
      const j = await res.json();
      detail = j?.error?.message?.value ?? j?.error?.message ?? j?.['odata.error']?.message?.value ?? '';
    } catch { /* body wasn't JSON */ }
    const err = new Error(`${what} failed (${res.status}${detail ? ': ' + detail : ''})`);
    (err as any).status = res.status;
    throw err;
  }

  private async getJson<T>(path: string): Promise<T> {
    const res = await this.send('GET', this.web + path);
    if (!res.ok) await this.fail(res, 'Reading ' + path.split('?')[0]);
    return (await res.json()) as T;
  }

  /** Reads every page of a collection. */
  private async getAll<T>(path: string): Promise<T[]> {
    const out: T[] = [];
    let url: string | undefined = this.web + path;
    while (url) {
      const res: SPHttpClientResponse = await this.send('GET', url);
      if (!res.ok) await this.fail(res, 'Reading ' + path.split('?')[0]);
      const json: any = await res.json();
      (json.value as T[]).forEach((v) => out.push(v));
      url = json['odata.nextLink'] || json['@odata.nextLink'];
    }
    return out;
  }

  private async post(path: string, body?: unknown, mode: 'nometadata' | 'verbose' = 'nometadata', extra?: Record<string, string>): Promise<any> {
    const res = await this.send('POST', this.web + path, body === undefined ? {} : body, mode, extra);
    if (!res.ok) await this.fail(res, 'Writing ' + path.split('?')[0].split('(')[0]);
    if (res.status === 204) return undefined;
    const text = await res.text();
    return text ? JSON.parse(text) : undefined;
  }

  private listPath(key: ListKey): string {
    return `/_api/web/lists/getbytitle('${odataString(LIST_TITLES[key])}')`;
  }

  // ------------------------------------------------------------------------- current user

  public async getCurrentUser(): Promise<IPerson> {
    if (!this.currentUser) {
      const u = await this.getJson<any>('/_api/web/currentuser?$select=Id,Title,Email');
      this.currentUser = { id: u.Id, title: u.Title, email: u.Email || '' };
    }
    return this.currentUser;
  }

  // ------------------------------------------------------------------------ status & rights

  public async getSetupStatus(): Promise<ISetupStatus> {
    const keys: ListKey[] = ['hires', 'tasks', 'templates', 'fields'];
    const lists: IListStatus[] = [];
    for (const key of keys) {
      const res = await this.send('GET', `${this.web}${this.listPath(key)}/fields?$select=InternalName`);
      if (res.status === 404) {
        lists.push({ key, title: LIST_TITLES[key], exists: false, missingColumns: [] });
        continue;
      }
      if (!res.ok) await this.fail(res, 'Checking ' + LIST_TITLES[key]);
      const names = ((await res.json()).value as any[]).map((f) => f.InternalName as string);
      const required = this.requiredColumns(key).filter((n) => names.indexOf(n) < 0);
      lists.push({ key, title: LIST_TITLES[key], exists: true, missingColumns: required });
    }
    return { lists, ready: lists.every((l) => l.exists && l.missingColumns.length === 0) };
  }

  private requiredColumns(key: ListKey): string[] {
    switch (key) {
      case 'hires': return HIRES_SYSTEM_COLUMNS.map((c) => c.name);
      case 'tasks': return TASK_COLUMNS.map((c) => c.name);
      case 'templates': return TEMPLATE_COLUMNS.map((c) => c.name);
      case 'fields': return FIELD_LIST_COLUMNS.map((c) => c.name);
    }
  }

  /** What the signed-in person may do, derived from their effective permissions on each list. */
  public async getRights(force = false): Promise<IUserRights> {
    if (this.rights && !force) return this.rights;
    const read = async (path: string): Promise<{ Low: string; High: string } | null> => {
      const res = await this.send('GET', `${this.web}${path}?$select=EffectiveBasePermissions`);
      if (!res.ok) return null;
      return (await res.json()).EffectiveBasePermissions;
    };
    const [web, hires, tasks, templates] = await Promise.all([
      read('/_api/web'),
      read(this.listPath('hires')),
      read(this.listPath('tasks')),
      read(this.listPath('templates')),
    ]);
    const has = (p: { Low: string } | null, bit: number): boolean => !!p && hasBit(p.Low, bit);
    this.rights = {
      isAdmin: has(web, BIT_MANAGE_WEB),
      canSubmitHires: has(hires, BIT_ADD_ITEMS) && has(tasks, BIT_ADD_ITEMS),
      canViewHires: has(hires, BIT_VIEW_ITEMS),
      canDeleteHires: has(hires, BIT_DELETE_ITEMS) && has(tasks, BIT_DELETE_ITEMS),
      canWorkTasks: has(tasks, BIT_EDIT_ITEMS),
      canViewTemplates: has(templates, BIT_VIEW_ITEMS),
    };
    return this.rights;
  }

  // ------------------------------------------------------------------------------- people

  public async searchPeople(query: string): Promise<IPerson[]> {
    const q = query.trim();
    if (q.length < 2) return [];
    const res = await this.send('POST', `${this.web}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser`, {
      queryParams: {
        __metadata: { type: 'SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters' },
        AllowEmailAddresses: false,
        AllowMultipleEntities: false,
        AllUrlZones: false,
        MaximumEntitySuggestions: 8,
        PrincipalSource: 15,
        PrincipalType: 1,
        QueryString: q,
      },
    }, 'verbose', { Accept: VERBOSE });
    if (!res.ok) await this.fail(res, 'Searching people');
    const json: any = await res.json();
    const raw = json?.d?.ClientPeoplePickerSearchUser ?? '[]';
    const found = JSON.parse(raw) as any[];
    // Ids are resolved lazily (ensureUser) so a search is a single request.
    return found.map((p) => ({
      id: 0,
      title: p.DisplayText as string,
      email: (p.EntityData?.Email as string) || '',
      loginName: p.Key as string,
    } as IPerson & { loginName: string }));
  }

  /** Makes sure the person has a user record on this site and returns it with its id. */
  public async ensureUser(person: IPerson & { loginName?: string }): Promise<IPerson> {
    if (person.id > 0) return person;
    const login = person.loginName || person.email;
    const u = await this.post('/_api/web/ensureuser', { logonName: login });
    return { id: u.Id, title: u.Title || person.title, email: u.Email || person.email };
  }

  // --------------------------------------------------------------------------- form fields

  public async getFormFields(includeInactive = false): Promise<IFormField[]> {
    const filter = includeInactive ? '' : '&$filter=IsActive eq 1';
    const items = await this.getAll<any>(`${this.listPath('fields')}/items?$select=Id,Title,FieldName,FieldType,Choices,IsRequired,HelpText,SortOrder,IsActive,IsCore&$orderby=SortOrder asc,Id asc&$top=500${filter}`);
    return items.map((i) => this.mapFormField(i));
  }

  private mapFormField(i: any): IFormField {
    return {
      id: i.Id,
      label: i.Title || '',
      fieldName: i.FieldName || '',
      type: (i.FieldType || 'Text') as FieldType,
      choices: String(i.Choices || '').split(/\r?\n/).map((s) => s.trim()).filter(Boolean),
      required: !!i.IsRequired,
      helpText: i.HelpText || '',
      sortOrder: Number(i.SortOrder) || 0,
      active: i.IsActive !== false,
      isCore: !!i.IsCore,
    };
  }

  private formFieldBody(f: IFormField): Record<string, unknown> {
    return {
      Title: f.label,
      FieldName: f.fieldName,
      FieldType: f.type,
      Choices: f.choices.join('\n'),
      IsRequired: f.required,
      HelpText: f.helpText,
      SortOrder: f.sortOrder,
      IsActive: f.active,
      IsCore: f.isCore,
    };
  }

  private async getColumnNames(key: ListKey): Promise<string[]> {
    const fields = await this.getAll<any>(`${this.listPath(key)}/fields?$select=InternalName&$top=500`);
    return fields.map((f) => f.InternalName as string);
  }

  private async addColumn(key: ListKey, xml: string): Promise<void> {
    await this.post(`${this.listPath(key)}/fields/createfieldasxml`, {
      parameters: {
        __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
        SchemaXml: xml,
        Options: 9, // AddFieldInternalNameHint | AddFieldToDefaultView
      },
    }, 'verbose');
  }

  /** Adds a new question: creates its column on the Hires list, then saves the form-field row. */
  public async addFormField(draft: IFormField): Promise<IFormField> {
    const taken = await this.getColumnNames('hires');
    const field: IFormField = { ...draft, fieldName: makeInternalName(draft.label, taken) };
    await this.addColumn('hires', formFieldXml(field));
    const created = await this.post(`${this.listPath('fields')}/items`, this.formFieldBody(field));
    return { ...field, id: created.Id };
  }

  /** Saves changes to an existing question; its type and column name are fixed once created. */
  public async updateFormField(field: IFormField): Promise<void> {
    if (!field.id) throw new Error('The field has not been created yet.');
    await this.mergeItem('fields', field.id, this.formFieldBody(field));
    if (field.fieldName !== 'Title') {
      // Keep the column's display name (and choices) in step with the form.
      const body: Record<string, unknown> = { __metadata: { type: field.type === 'Choice' ? 'SP.FieldChoice' : field.type === 'MultiChoice' ? 'SP.FieldMultiChoice' : 'SP.Field' }, Title: field.label };
      if (field.type === 'Choice' || field.type === 'MultiChoice') {
        body.Choices = { __metadata: { type: 'Collection(Edm.String)' }, results: field.choices };
      }
      await this.post(`${this.listPath('hires')}/fields/getbyinternalnameortitle('${odataString(field.fieldName)}')`, body, 'verbose', { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    }
  }

  /** Form-field rows only; the column and any data already collected are kept. */
  public async deleteFormField(field: IFormField): Promise<void> {
    if (!field.id) return;
    await this.deleteItem('fields', field.id);
  }

  private async mergeItem(key: ListKey, id: number, body: Record<string, unknown>): Promise<void> {
    await this.post(`${this.listPath(key)}/items(${id})`, body, 'nometadata', { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
  }

  private async deleteItem(key: ListKey, id: number): Promise<void> {
    await this.post(`${this.listPath(key)}/items(${id})`, undefined, 'nometadata', { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' });
  }

  // ------------------------------------------------------------------------------ templates

  public async getTemplates(includeInactive = true): Promise<ITaskTemplate[]> {
    const filter = includeInactive ? '' : '&$filter=IsActive eq 1';
    const items = await this.getAll<any>(`${this.listPath('templates')}/items?$select=Id,Title,AssignedTo/Id,AssignedTo/Title,AssignedTo/EMail,AssignToManager,DueOffsetDays,Instructions,ConditionField,ConditionValue,IsActive,SortOrder&$expand=AssignedTo&$orderby=SortOrder asc,Id asc&$top=500${filter}`);
    return items.map((i) => ({
      id: i.Id,
      title: i.Title || '',
      assignedTo: toPerson(i.AssignedTo),
      assignToManager: !!i.AssignToManager,
      dueOffsetDays: Number(i.DueOffsetDays) || 0,
      instructions: i.Instructions || '',
      conditionField: i.ConditionField || '',
      conditionValues: String(i.ConditionValue || '').split('|').map((s) => s.trim()).filter(Boolean),
      active: i.IsActive !== false,
      sortOrder: Number(i.SortOrder) || 0,
    }));
  }

  public async saveTemplate(t: ITaskTemplate): Promise<ITaskTemplate> {
    const person = t.assignedTo ? await this.ensureUser(t.assignedTo) : null;
    const body: Record<string, unknown> = {
      Title: t.title,
      AssignedToId: person ? person.id : null,
      AssignToManager: t.assignToManager,
      DueOffsetDays: t.dueOffsetDays,
      Instructions: t.instructions,
      ConditionField: t.conditionField,
      ConditionValue: t.conditionValues.join('|'),
      IsActive: t.active,
      SortOrder: t.sortOrder,
    };
    if (t.id) {
      await this.mergeItem('templates', t.id, body);
      return { ...t, assignedTo: person };
    }
    const created = await this.post(`${this.listPath('templates')}/items`, body);
    return { ...t, id: created.Id, assignedTo: person };
  }

  public async deleteTemplate(id: number): Promise<void> {
    await this.deleteItem('templates', id);
  }

  // --------------------------------------------------------------------------------- hires

  private hireSelect(fields: IFormField[]): { select: string; expand: string } {
    const select = ['Id', 'Title', 'TasksGenerated', 'Created', 'Author/Title'];
    const expand = ['Author'];
    fields.forEach((f) => {
      if (f.fieldName === 'Title') return;
      if (f.type === 'Person') {
        select.push(`${f.fieldName}/Id`, `${f.fieldName}/Title`, `${f.fieldName}/EMail`);
        expand.push(f.fieldName);
      } else {
        select.push(f.fieldName);
      }
    });
    return { select: select.join(','), expand: expand.join(',') };
  }

  private mapHire(i: any, fields: IFormField[]): IHire {
    const values: Record<string, FieldValue> = {};
    fields.forEach((f) => {
      const raw = i[f.fieldName];
      switch (f.type) {
        case 'Person':
          values[f.fieldName] = toPerson(raw);
          break;
        case 'Date':
          values[f.fieldName] = fromSharePointDate(raw);
          break;
        case 'MultiChoice':
          values[f.fieldName] = Array.isArray(raw) ? raw : (raw && raw.results) || [];
          break;
        case 'YesNo':
          values[f.fieldName] = !!raw;
          break;
        case 'Number':
          values[f.fieldName] = raw === null || raw === undefined ? null : Number(raw);
          break;
        default:
          values[f.fieldName] = raw === null || raw === undefined ? '' : String(raw);
      }
    });
    values.Title = i.Title || '';
    return {
      id: i.Id,
      name: i.Title || '',
      values,
      tasksGenerated: !!i.TasksGenerated,
      created: i.Created,
      createdBy: i.Author?.Title || '',
    };
  }

  /** `fields` should include inactive questions so older answers still display. */
  public async getHires(fields: IFormField[]): Promise<IHire[]> {
    const { select, expand } = this.hireSelect(fields);
    const items = await this.getAll<any>(`${this.listPath('hires')}/items?$select=${select}&$expand=${expand}&$orderby=Created desc&$top=500`);
    return items.map((i) => this.mapHire(i, fields));
  }

  public async getHire(id: number, fields: IFormField[]): Promise<IHire> {
    const { select, expand } = this.hireSelect(fields);
    const i = await this.getJson<any>(`${this.listPath('hires')}/items(${id})?$select=${select}&$expand=${expand}`);
    return this.mapHire(i, fields);
  }

  private async hireBody(fields: IFormField[], values: Record<string, FieldValue>): Promise<Record<string, unknown>> {
    const body: Record<string, unknown> = {};
    for (const f of fields) {
      const v = values[f.fieldName];
      switch (f.type) {
        case 'Person': {
          if (v && typeof v === 'object' && !Array.isArray(v)) {
            const p = await this.ensureUser(v as IPerson);
            body[f.fieldName + 'Id'] = p.id;
          } else {
            body[f.fieldName + 'Id'] = null;
          }
          break;
        }
        case 'Date':
          body[f.fieldName] = typeof v === 'string' ? toSharePointDate(v) : null;
          break;
        case 'MultiChoice':
          body[f.fieldName] = Array.isArray(v) ? v : [];
          break;
        case 'YesNo':
          body[f.fieldName] = !!v;
          break;
        case 'Number':
          body[f.fieldName] = v === '' || v === null || v === undefined ? null : Number(v);
          break;
        case 'Choice':
          body[f.fieldName] = v === null || v === undefined || v === '' ? null : String(v);
          break;
        default:
          body[f.fieldName] = v === null || v === undefined ? '' : String(v);
      }
    }
    return body;
  }

  /**
   * Saves a hire, creates its tasks from the templates and emails the assignees.
   * `onProgress` receives short status lines for the submit screen.
   */
  public async submitHire(
    fields: IFormField[],
    values: Record<string, FieldValue>,
    templates: ITaskTemplate[],
    onProgress?: (message: string) => void
  ): Promise<{ hire: IHire; result: IGenerateResult }> {
    const progress = onProgress || ((): void => undefined);
    progress('Saving the new hire…');
    const body = await this.hireBody(fields.filter((f) => f.active), values);
    const created = await this.post(`${this.listPath('hires')}/items`, body);
    const hire = await this.getHire(created.Id, fields);
    const result = await this.generateTasks(hire, fields, templates, progress);
    // generateTasks sets the flag on the saved item; reflect that on the copy we hand back.
    return { hire: { ...hire, tasksGenerated: result.skipped.length === 0 }, result };
  }

  /**
   * Creates the tasks a hire should have.  Safe to run again: a template whose task already
   * exists for the hire is skipped, so a retry after a dropped connection only fills the gaps.
   */
  public async generateTasks(
    hire: IHire,
    fields: IFormField[],
    templates: ITaskTemplate[],
    onProgress?: (message: string) => void
  ): Promise<IGenerateResult> {
    const progress = onProgress || ((): void => undefined);
    const planned = planTasks(templates, hire.values, fields);
    const existing = await this.getTasks({ hireId: hire.id });
    const have: Record<number, boolean> = {};
    existing.forEach((t) => { have[t.templateId] = true; });
    const startDate = typeof hire.values[START_DATE_FIELD] === 'string' ? (hire.values[START_DATE_FIELD] as string) : '';

    const result: IGenerateResult = { created: [], alreadyExisting: 0, skipped: [], emailsSent: 0, emailWarnings: [] };
    let n = 0;
    for (const p of planned) {
      n++;
      if (p.template.id && have[p.template.id]) {
        result.alreadyExisting++;
        continue;
      }
      if (!p.assignee) {
        result.skipped.push(p.template.title);
        continue;
      }
      progress(`Creating task ${n} of ${planned.length}…`);
      const assignee = await this.ensureUser(p.assignee);
      const body: Record<string, unknown> = {
        Title: p.template.title,
        HireId: hire.id,
        AssignedToId: assignee.id,
        HireStartDate: toSharePointDate(startDate),
        DueDate: toSharePointDate(p.dueDate),
        TaskStatus: 'Not started',
        Instructions: p.template.instructions,
        TemplateId: p.template.id ?? 0,
      };
      const row = await this.post(`${this.listPath('tasks')}/items`, body);
      result.created.push({
        id: row.Id,
        title: p.template.title,
        hireId: hire.id,
        hireName: hire.name,
        hireStartDate: startDate,
        assignedTo: assignee,
        dueDate: p.dueDate,
        status: 'Not started',
        instructions: p.template.instructions,
        completedDate: '',
        completedBy: '',
        templateId: p.template.id ?? 0,
      });
    }

    if (result.skipped.length === 0) {
      await this.mergeItem('hires', hire.id, { TasksGenerated: true });
    }

    if (result.created.length > 0) {
      progress('Emailing the people who have tasks…');
      const mail = await this.notifyAssignees(hire, result.created);
      result.emailsSent = mail.sent;
      result.emailWarnings = mail.warnings;
    }
    return result;
  }

  public async deleteHire(hire: IHire): Promise<void> {
    const tasks = await this.getTasks({ hireId: hire.id });
    for (const t of tasks) await this.deleteItem('tasks', t.id);
    await this.deleteItem('hires', hire.id);
  }

  // ---------------------------------------------------------------------------------- tasks

  public async getTasks(opts: { assignedToId?: number; hireId?: number } = {}): Promise<ITask[]> {
    const filters: string[] = [];
    if (opts.assignedToId) filters.push(`AssignedToId eq ${opts.assignedToId}`);
    if (opts.hireId) filters.push(`HireId eq ${opts.hireId}`);
    const filter = filters.length ? `&$filter=${filters.join(' and ')}` : '';
    const items = await this.getAll<any>(`${this.listPath('tasks')}/items?$select=Id,Title,Hire/Id,Hire/Title,AssignedTo/Id,AssignedTo/Title,AssignedTo/EMail,HireStartDate,DueDate,TaskStatus,Instructions,CompletedDate,CompletedBy/Title,TemplateId&$expand=Hire,AssignedTo,CompletedBy&$orderby=DueDate asc,Id asc&$top=1000${filter}`);
    return items.map((i) => ({
      id: i.Id,
      title: i.Title || '',
      hireId: i.Hire && i.Hire.Id ? i.Hire.Id : 0,
      hireName: i.Hire && i.Hire.Title ? i.Hire.Title : '',
      hireStartDate: fromSharePointDate(i.HireStartDate),
      assignedTo: toPerson(i.AssignedTo),
      dueDate: fromSharePointDate(i.DueDate),
      status: (i.TaskStatus || 'Not started') as TaskStatus,
      instructions: i.Instructions || '',
      completedDate: i.CompletedDate || '',
      completedBy: i.CompletedBy && i.CompletedBy.Title ? i.CompletedBy.Title : '',
      templateId: Number(i.TemplateId) || 0,
    }));
  }

  public async setTaskStatus(task: ITask, status: TaskStatus): Promise<ITask> {
    const me = await this.getCurrentUser();
    const done = status === 'Complete';
    const completedDate = done ? new Date().toISOString() : '';
    await this.mergeItem('tasks', task.id, {
      TaskStatus: status,
      CompletedDate: done ? completedDate : null,
      CompletedById: done ? me.id : null,
    });
    return { ...task, status, completedDate, completedBy: done ? me.title : '' };
  }

  // --------------------------------------------------------------------------------- email

  private async sendEmail(to: string[], subject: string, html: string): Promise<void> {
    await this.post('/_api/SP.Utilities.Utility.SendEmail', {
      properties: {
        __metadata: { type: 'SP.Utilities.EmailProperties' },
        To: { results: to },
        Subject: subject,
        Body: html,
      },
    }, 'verbose');
  }

  private taskRowsHtml(tasks: ITask[]): string {
    const rows = tasks.map((t) => {
      const due = t.dueDate ? `${htmlEscape(formatDate(t.dueDate))}` : 'No due date';
      return `<li><strong>${htmlEscape(t.title)}</strong> &mdash; ${htmlEscape(t.hireName)}, due ${due}</li>`;
    });
    return `<ul>${rows.join('')}</ul>`;
  }

  /** One email per person listing the tasks just assigned to them. */
  private async notifyAssignees(hire: IHire, tasks: ITask[]): Promise<{ sent: number; warnings: string[] }> {
    const byPerson: Record<number, { person: IPerson; tasks: ITask[] }> = {};
    tasks.forEach((t) => {
      if (!t.assignedTo) return;
      const entry = byPerson[t.assignedTo.id] || (byPerson[t.assignedTo.id] = { person: t.assignedTo, tasks: [] });
      entry.tasks.push(t);
    });
    let sent = 0;
    const warnings: string[] = [];
    const startDate = typeof hire.values[START_DATE_FIELD] === 'string' ? (hire.values[START_DATE_FIELD] as string) : '';
    for (const key of Object.keys(byPerson)) {
      const { person, tasks: mine } = byPerson[Number(key)];
      if (!person.email) {
        warnings.push(`${person.title} has no email address on file.`);
        continue;
      }
      const html =
        `<p>Hi ${htmlEscape(person.title)},</p>` +
        `<p>${htmlEscape(hire.name)} is joining${startDate ? ' on ' + htmlEscape(formatDate(startDate)) : ''}.  ` +
        `You have ${mine.length} onboarding ${mine.length === 1 ? 'task' : 'tasks'}:</p>` +
        this.taskRowsHtml(mine) +
        `<p><a href="${this.pageUrl}">Open your tasks</a> to view the details and mark them complete.</p>`;
      try {
        await this.sendEmail([person.email], `Onboarding: ${mine.length === 1 ? 'a task' : mine.length + ' tasks'} for ${hire.name}`, html);
        sent++;
      } catch (e) {
        warnings.push(`Could not email ${person.title}: ${(e as Error).message}`);
      }
    }
    return { sent, warnings };
  }

  /** Emails each person who has overdue open tasks.  Returns how many people were emailed. */
  public async sendOverdueReminders(): Promise<{ sent: number; warnings: string[] }> {
    const all = await this.getTasks();
    const overdue = all.filter((t) => t.status !== 'Complete' && t.assignedTo && (daysFromToday(t.dueDate) ?? 0) < 0 && t.dueDate);
    const byPerson: Record<number, { person: IPerson; tasks: ITask[] }> = {};
    overdue.forEach((t) => {
      const entry = byPerson[t.assignedTo!.id] || (byPerson[t.assignedTo!.id] = { person: t.assignedTo!, tasks: [] });
      entry.tasks.push(t);
    });
    let sent = 0;
    const warnings: string[] = [];
    for (const key of Object.keys(byPerson)) {
      const { person, tasks } = byPerson[Number(key)];
      if (!person.email) {
        warnings.push(`${person.title} has no email address on file.`);
        continue;
      }
      const rows = tasks.map((t) => `<li><strong>${htmlEscape(t.title)}</strong> &mdash; ${htmlEscape(t.hireName)} (${htmlEscape(describeDue(t.dueDate))})</li>`).join('');
      const html = `<p>Hi ${htmlEscape(person.title)},</p><p>These onboarding tasks are overdue:</p><ul>${rows}</ul><p><a href="${this.pageUrl}">Open your tasks</a> to finish them.</p>`;
      try {
        await this.sendEmail([person.email], `Overdue onboarding ${tasks.length === 1 ? 'task' : 'tasks'} (${tasks.length})`, html);
        sent++;
      } catch (e) {
        warnings.push(`Could not email ${person.title}: ${(e as Error).message}`);
      }
    }
    return { sent, warnings };
  }

  // ----------------------------------------------------------------------------------- setup

  /**
   * Creates (or repairs) the four lists, their columns, the starter form questions and the
   * two permission groups.  Needs site-owner rights.  Safe to run repeatedly: anything that
   * already exists is left alone.
   */
  public async runSetup(onStep: (message: string) => void): Promise<void> {
    const ensureList = async (key: ListKey): Promise<string> => {
      const res = await this.send('GET', `${this.web}${this.listPath(key)}?$select=Id`);
      if (res.ok) return (await res.json()).Id as string;
      if (res.status !== 404) await this.fail(res, 'Checking ' + LIST_TITLES[key]);
      onStep(`Creating the "${LIST_TITLES[key]}" list…`);
      const created = await this.post('/_api/web/lists', {
        __metadata: { type: 'SP.List' },
        BaseTemplate: 100,
        Title: LIST_TITLES[key],
        Description: LIST_DESCRIPTIONS[key],
        AllowContentTypes: false,
        ContentTypesEnabled: false,
      }, 'verbose');
      return created.Id as string;
    };

    const ensureColumns = async (key: ListKey, defs: IColumnDef[], ctx: { hiresListId: string }): Promise<void> => {
      const existing = await this.getColumnNames(key);
      for (const def of defs) {
        if (existing.indexOf(def.name) >= 0) continue;
        onStep(`Adding the "${def.name}" column to ${LIST_TITLES[key]}…`);
        await this.addColumn(key, def.xml(ctx));
      }
    };

    const renameTitle = async (key: ListKey, label: string): Promise<void> => {
      await this.post(`${this.listPath(key)}/fields/getbyinternalnameortitle('Title')`, { __metadata: { type: 'SP.Field' }, Title: label }, 'verbose', { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    };

    const hiresListId = await ensureList('hires');
    await ensureList('tasks');
    await ensureList('templates');
    await ensureList('fields');
    const ctx = { hiresListId };

    await ensureColumns('fields', FIELD_LIST_COLUMNS, ctx);
    await ensureColumns('hires', HIRES_SYSTEM_COLUMNS, ctx);
    await ensureColumns('tasks', TASK_COLUMNS, ctx);
    await ensureColumns('templates', TEMPLATE_COLUMNS, ctx);

    onStep('Naming the title columns…');
    await renameTitle('hires', 'Full name');
    await renameTitle('tasks', 'Task');
    await renameTitle('templates', 'Task title');
    await renameTitle('fields', 'Label');

    // Starter intake form: only when the list is empty, so an admin's edits are never undone.
    const rows = await this.getAll<any>(`${this.listPath('fields')}/items?$select=Id&$top=1`);
    if (rows.length === 0) {
      onStep('Adding the starter intake form questions…');
      const taken = await this.getColumnNames('hires');
      for (const f of DEFAULT_FORM_FIELDS) {
        if (f.fieldName !== 'Title' && taken.indexOf(f.fieldName) < 0) {
          await this.addColumn('hires', formFieldXml(f));
        }
        await this.post(`${this.listPath('fields')}/items`, this.formFieldBody(f));
      }
    } else {
      // Make sure each question has its column (covers a setup that stopped part-way).
      const taken = await this.getColumnNames('hires');
      const all = await this.getFormFields(true);
      for (const f of all) {
        if (f.fieldName !== 'Title' && taken.indexOf(f.fieldName) < 0) {
          onStep(`Adding the "${f.label}" column…`);
          await this.addColumn('hires', formFieldXml(f));
        }
      }
    }

    await this.applyPermissions(false, onStep);
    this.rights = undefined;
  }

  private async ensureGroup(title: string, description: string): Promise<number> {
    const res = await this.send('GET', `${this.web}/_api/web/sitegroups/getbyname('${odataString(title)}')?$select=Id`);
    if (res.ok) return (await res.json()).Id as number;
    const created = await this.post('/_api/web/sitegroups', {
      __metadata: { type: 'SP.Group' },
      Title: title,
      Description: description,
      OnlyAllowMembersViewMembership: false,
    }, 'verbose');
    return created.Id as number;
  }

  private async roleDefinitionId(kind: number): Promise<number> {
    const defs = await this.getJson<{ value: any[] }>(`/_api/web/roledefinitions?$filter=RoleTypeKind eq ${kind}&$select=Id`);
    if (defs.value.length === 0) throw new Error('A standard permission level is missing from this site.');
    return defs.value[0].Id as number;
  }

  public async getGroupIds(): Promise<{ submitters: number; taskOwners: number; owners: number }> {
    const get = async (name: string): Promise<number> => {
      const res = await this.send('GET', `${this.web}/_api/web/sitegroups/getbyname('${odataString(name)}')?$select=Id`);
      return res.ok ? ((await res.json()).Id as number) : 0;
    };
    const owners = await this.getJson<any>('/_api/web/associatedownergroup?$select=Id');
    return { submitters: await get(GROUP_SUBMITTERS), taskOwners: await get(GROUP_TASK_OWNERS), owners: owners.Id };
  }

  /**
   * Creates the two groups and sets each list's permissions:
   *
   *   Hires      owners: full control   Submitters: contribute  Task Owners: read
   *   Tasks      owners: full control   Submitters: contribute  Task Owners: contribute
   *   Templates  owners: full control   Submitters: read
   *   Questions  owners: full control   Submitters: read        Task Owners: read
   *
   * `force` re-applies the layout to lists an admin had already customized.
   */
  public async applyPermissions(force: boolean, onStep: (message: string) => void): Promise<void> {
    onStep('Creating the permission groups…');
    const submitters = await this.ensureGroup(GROUP_SUBMITTERS, 'People who submit new hires in Smart Onboarding.');
    const taskOwners = await this.ensureGroup(GROUP_TASK_OWNERS, 'People who are assigned and complete onboarding tasks.');
    const owners = (await this.getJson<any>('/_api/web/associatedownergroup?$select=Id')).Id as number;
    const reader = await this.roleDefinitionId(ROLE_READER);
    const contributor = await this.roleDefinitionId(ROLE_CONTRIBUTOR);
    const fullControl = await this.roleDefinitionId(ROLE_ADMINISTRATOR);

    const layout: Record<ListKey, { principal: number; role: number }[]> = {
      hires: [{ principal: owners, role: fullControl }, { principal: submitters, role: contributor }, { principal: taskOwners, role: reader }],
      tasks: [{ principal: owners, role: fullControl }, { principal: submitters, role: contributor }, { principal: taskOwners, role: contributor }],
      templates: [{ principal: owners, role: fullControl }, { principal: submitters, role: reader }],
      fields: [{ principal: owners, role: fullControl }, { principal: submitters, role: reader }, { principal: taskOwners, role: reader }],
    };

    const keys: ListKey[] = ['hires', 'tasks', 'templates', 'fields'];
    for (const key of keys) {
      const info = await this.getJson<any>(`${this.listPath(key)}?$select=HasUniqueRoleAssignments`);
      if (info.HasUniqueRoleAssignments && !force) continue;
      onStep(`Setting permissions on ${LIST_TITLES[key]}…`);
      await this.post(`${this.listPath(key)}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
      for (const a of layout[key]) {
        await this.post(`${this.listPath(key)}/roleassignments/addroleassignment(principalid=${a.principal},roledefid=${a.role})`);
      }
    }
  }

  /** Link to the SharePoint page where members of a group are managed. */
  public groupMembersUrl(groupId: number): string {
    return `${this.web}/_layouts/15/people.aspx?MembershipGroupId=${groupId}`;
  }

  public listUrl(key: ListKey): string {
    return `${this.web}/Lists/${LIST_TITLES[key].replace(/ /g, '')}`;
  }

  /** Today's date helper re-exported for views that sort by it. */
  public today(): string {
    return todayDateOnly();
  }
}
