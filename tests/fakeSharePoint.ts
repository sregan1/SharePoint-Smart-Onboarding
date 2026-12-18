/**
 * An in-memory imitation of the parts of the SharePoint REST API that Smart Onboarding uses.
 *
 * It is deliberately strict where SharePoint is strict, so mistakes in the service show up as
 * failures instead of passing silently:
 *   - $select / $filter / $orderby on a column that does not exist returns 400 (as SharePoint does)
 *   - MERGE and DELETE without an IF-MATCH header return 400
 *   - writing to a column that does not exist returns 400
 *   - any route the fake does not know returns 501 and is recorded in `unknownRoutes`
 *   - date-only columns come back as local midnight expressed in UTC, like SharePoint
 *   - collections can be paged (`pageSize`) so next-link handling is exercised
 *
 * It cannot prove the service works against a real tenant; it proves the service is consistent
 * with this model of the REST API.
 */

export interface IFakeUser { id: number; title: string; email: string; login: string }

export interface IRecordedRequest { method: string; url: string; body: any; headers: Record<string, string> }

interface IFakeField {
  name: string;
  displayName: string;
  type: string; // Text, Note, Choice, MultiChoice, DateTime, User, Boolean, Number, Lookup, Counter
  dateOnly?: boolean;
  choices?: string[];
  def?: string;
  lookupListId?: string;
}

interface IFakeItem {
  Id: number;
  Created: string;
  AuthorId: number;
  values: Record<string, any>;
}

interface IFakeList {
  id: string;
  title: string;
  fields: IFakeField[];
  items: IFakeItem[];
  nextId: number;
  unique: boolean;
  assignments: { principal: number; role: number }[];
  /** Columns shown in the default view.  New lists start with only the title, like a real one. */
  viewFields: string[];
}

export interface IFakeOptions {
  /** Web time zone as an hour offset from UTC (SharePoint reports date-only values as local midnight). */
  timeZoneOffsetHours?: number;
  /** Items per page for collection reads, to exercise next links. */
  pageSize?: number;
  /** What an empty person column looks like on an expanded read. */
  emptyUser?: 'null' | 'object';
}

const ROLE_KIND_TO_ID: Record<number, number> = { 2: 1073741826, 3: 1073741827, 5: 1073741829 };
const LOW_ALL = 4294967295;

function bitsFor(roleKind: number): number {
  const bit = (n: number): number => Math.pow(2, n);
  if (roleKind === 2) return bit(0);
  if (roleKind === 3) return bit(0) + bit(1) + bit(2) + bit(3);
  return LOW_ALL;
}

function unescapeOData(s: string): string {
  return s.replace(/''/g, "'");
}

class FakeResponse {
  public readonly ok: boolean;
  constructor(public readonly status: number, private readonly payload: unknown) {
    this.ok = status >= 200 && status < 300;
  }
  public async json(): Promise<any> {
    return this.payload;
  }
  public async text(): Promise<string> {
    return this.payload === undefined ? '' : JSON.stringify(this.payload);
  }
}

export class FakeSharePoint {
  public readonly webUrl = 'https://contoso.sharepoint.com/sites/people';
  public readonly lists: Record<string, IFakeList> = {};
  public users: IFakeUser[] = [];
  public groups: { id: number; title: string }[] = [];
  public emails: { to: string[]; subject: string; body: string }[] = [];
  public requests: IRecordedRequest[] = [];
  public unknownRoutes: string[] = [];
  public failEmailFor: string[] = [];
  /** Imitates Graph refusing mail for the whole sender: no token (consent missing) or a 403. */
  public graphBlock: '' | 'token' | 'forbidden' = '';
  /** The Graph sendMail paths used, so tests can tell "as me" from "as a shared mailbox". */
  public graphPaths: string[] = [];
  /** Return true to make a request fail with a 500. */
  public failWhen: ((r: IRecordedRequest) => boolean) | null = null;

  public currentUserId = 1;
  /** Principals (group ids) the signed-in user belongs to. */
  public currentUserGroups: number[] = [];
  public webAssignments: { principal: number; role: number }[] = [];
  /** A subsite that inherits its parent's permissions: it cannot be given its own role assignments. */
  public webInherits = false;
  /** Groups that give the signed-in user rights without appearing in their own group list, as a Microsoft 365 group does. */
  public indirectGroups: number[] = [];
  public readonly ownersGroupId = 3;

  private nextUserId = 100;
  private nextGroupId = 10;
  private nextListNo = 1;
  public readonly tz: number;
  public readonly pageSize: number;
  public readonly emptyUser: 'null' | 'object';

  constructor(options: IFakeOptions = {}) {
    this.tz = options.timeZoneOffsetHours ?? -8;
    this.pageSize = options.pageSize ?? 1000;
    this.emptyUser = options.emptyUser ?? 'null';
    this.groups.push({ id: this.ownersGroupId, title: 'Contoso Owners' });
    this.users.push({ id: 1, title: 'Olivia Owner', email: 'olivia@contoso.com', login: 'i:0#.f|membership|olivia@contoso.com' });
    this.addUser('Hana Hr', 'hana@contoso.com');
    this.addUser('Ian IT', 'ian@contoso.com');
    this.addUser('Maya Manager', 'maya@contoso.com');
    this.addUser('Nobody Email', '');
  }

  // -------------------------------------------------------------------------- test helpers

  public addUser(title: string, email: string): IFakeUser {
    const login = 'i:0#.f|membership|' + (email || title.toLowerCase().replace(/ /g, '.') + '@contoso.com');
    const u = { id: this.nextUserId++, title, email, login };
    this.users.push(u);
    return u;
  }

  public user(title: string): IFakeUser {
    const u = this.users.filter((x) => x.title === title)[0];
    if (!u) throw new Error('No fake user ' + title);
    return u;
  }

  public groupId(title: string): number {
    const g = this.groups.filter((x) => x.title === title)[0];
    return g ? g.id : 0;
  }

  public list(title: string): IFakeList {
    const l = this.lists[title];
    if (!l) throw new Error('No fake list ' + title);
    return l;
  }

  public rows(title: string): Record<string, any>[] {
    return this.list(title).items.map((i) => ({ Id: i.Id, ...i.values }));
  }

  /** Signs in as a user who belongs to the given groups (ids). */
  public signInAs(userId: number, groupIds: number[]): void {
    this.currentUserId = userId;
    this.currentUserGroups = groupIds;
  }

  public signInAsOwner(): void {
    this.signInAs(1, [this.ownersGroupId]);
  }

  public get isOwner(): boolean {
    return this.currentUserGroups.indexOf(this.ownersGroupId) >= 0;
  }

  /** A stand-in for the SPFx WebPartContext, enough for OnboardingService. */
  public context(): any {
    return {
      spHttpClient: { fetch: (url: string, _cfg: unknown, opts: any) => this.fetch(url, opts) },
      pageContext: { web: { absoluteUrl: this.webUrl } },
      msGraphClientFactory: {
        getClient: async () => {
          if (this.graphBlock === 'token') throw new Error('AADSTS65001: consent has not been granted');
          return {
          api: (path: string) => ({
            post: async (body: any) => {
              if (path !== '/me/sendMail' && !/^\/users\/[^/]+\/sendMail$/.test(path)) throw new Error('Unexpected Graph call ' + path);
              this.graphPaths.push(path);
              if (this.graphBlock === 'forbidden') throw Object.assign(new Error('Access is denied. Check credentials and try again.'), { statusCode: 403, code: 'ErrorAccessDenied' });
              const m = body.message;
              const r = this.sendEmail({
                To: { results: m.toRecipients.map((x: any) => x.emailAddress.address) },
                Subject: m.subject,
                Body: m.body.content,
              });
              if (r.status >= 400) throw new Error('Mail could not be delivered.');
            },
          }),
          };
        },
      },
    };
  }

  // ----------------------------------------------------------------------------- dispatcher

  public async fetch(url: string, opts: { method?: string; headers?: Record<string, string>; body?: string } = {}): Promise<FakeResponse> {
    const headers: Record<string, string> = {};
    Object.keys(opts.headers || {}).forEach((k) => { headers[k.toLowerCase()] = (opts.headers as any)[k]; });
    let body: any;
    if (opts.body) body = JSON.parse(opts.body);
    const req: IRecordedRequest = { method: opts.method || 'GET', url, body, headers };
    this.requests.push(req);
    if (this.failWhen && this.failWhen(req)) return this.error(500, 'Injected failure');
    try {
      return await this.route(req);
    } catch (e) {
      return this.error(500, (e as Error).message);
    }
  }

  private error(status: number, message: string): FakeResponse {
    return new FakeResponse(status, { 'odata.error': { code: String(status), message: { value: message } } });
  }

  private async route(req: IRecordedRequest): Promise<FakeResponse> {
    if (req.url.indexOf(this.webUrl) !== 0) return this.error(404, 'Wrong site');
    const rest = req.url.substring(this.webUrl.length);
    const qIndex = rest.indexOf('?');
    const path = qIndex >= 0 ? rest.substring(0, qIndex) : rest;
    const query = this.parseQuery(qIndex >= 0 ? rest.substring(qIndex + 1) : '');
    const method = (req.headers['x-http-method'] || req.method).toUpperCase();

    let m: RegExpExecArray | null;

    if (path === '/_api/web' && method === 'GET') return this.ok(this.webInfo(query));
    if (path === '/_api/web/currentuser') {
      const u = this.users.filter((x) => x.id === this.currentUserId)[0];
      return this.ok({ Id: u.id, Title: u.title, Email: u.email });
    }
    if (path === '/_api/web/currentuser/groups') return this.ok({ value: this.currentUserGroups.filter((id) => this.indirectGroups.indexOf(id) < 0).map((id) => ({ Id: id })) });
    if ((m = /^\/_api\/web\/roleassignments\/addroleassignment\(principalid=(\d+),roledefid=(\d+)\)$/.exec(path)) && method === 'POST') {
      this.webAssignments.push({ principal: Number(m[1]), role: Number(m[2]) });
      return this.ok({});
    }
    if (path === '/_api/web/associatedownergroup') return this.ok({ Id: this.ownersGroupId });
    if (path === '/_api/web/ensureuser' && method === 'POST') return this.ensureUser(req.body.logonName);
    if (path === '/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser') return this.searchPeople(req.body.queryParams.QueryString);
    if (path === '/_api/SP.Utilities.Utility.SendEmail') return this.sendEmail(req.body.properties);
    if (path === '/_api/web/roledefinitions') {
      const kind = Number(/RoleTypeKind eq (\d+)/.exec(query['$filter'] || '')?.[1]);
      return this.ok({ value: ROLE_KIND_TO_ID[kind] ? [{ Id: ROLE_KIND_TO_ID[kind] }] : [] });
    }
    if (path === '/_api/web/sitegroups' && method === 'POST') {
      const g = { id: this.nextGroupId++, title: req.body.Title as string };
      this.groups.push(g);
      return this.ok({ Id: g.id, Title: g.title }, 201);
    }
    if ((m = /^\/_api\/web\/sitegroups\/getbyname\('(.+)'\)$/.exec(path))) {
      const g = this.groups.filter((x) => x.title === unescapeOData(m![1]))[0];
      if (g && method === 'MERGE') { g.title = req.body.Title as string; return this.ok({}); }
      return g ? this.ok({ Id: g.id }) : this.error(404, 'Group cannot be found.');
    }
    if (path === '/_api/web/lists' && method === 'POST') return this.createList(req.body);

    if ((m = /^\/_api\/web\/lists\/getbytitle\('(.+?)'\)(\/.*)?$/.exec(path))) {
      const list = this.lists[unescapeOData(m[1])];
      if (!list) return this.error(404, 'List does not exist.');
      return this.listRoute(list, m[2] || '', method, req, query);
    }

    this.unknownRoutes.push(method + ' ' + path);
    return this.error(501, 'Route not emulated: ' + method + ' ' + path);
  }

  private ok(payload: unknown, status = 200): FakeResponse {
    return new FakeResponse(status, payload);
  }

  private parseQuery(qs: string): Record<string, string> {
    const out: Record<string, string> = {};
    if (!qs) return out;
    qs.split('&').forEach((pair) => {
      const i = pair.indexOf('=');
      if (i < 0) return;
      out[pair.substring(0, i)] = decodeURIComponent(pair.substring(i + 1));
    });
    return out;
  }

  // ----------------------------------------------------------------------------- web-level

  private webInfo(query: Record<string, string>): unknown {
    if (query['$select'] === 'HasUniqueRoleAssignments') return { HasUniqueRoleAssignments: !this.webInherits };
    if (query['$select'] !== 'EffectiveBasePermissions') return {};
    // Owners hold every right (ManageWeb is bit 30); everyone else can only read.
    const low = this.isOwner ? LOW_ALL : 1;
    return { EffectiveBasePermissions: { High: '0', Low: String(low) } };
  }

  private ensureUser(login: string): FakeResponse {
    let u = this.users.filter((x) => x.login === login || (x.email && x.email === login))[0];
    if (!u) u = this.addUser(login.split('|').pop() || login, login.indexOf('@') > 0 ? login : '');
    return this.ok({ Id: u.id, Title: u.title, Email: u.email });
  }

  private searchPeople(q: string): FakeResponse {
    const needle = q.toLowerCase();
    const found = this.users
      .filter((u) => u.title.toLowerCase().indexOf(needle) >= 0 || u.email.toLowerCase().indexOf(needle) >= 0)
      .map((u) => ({ Key: u.login, DisplayText: u.title, EntityData: { Email: u.email }, IsResolved: true }));
    return this.ok({ d: { ClientPeoplePickerSearchUser: JSON.stringify(found) } });
  }

  private sendEmail(props: { To: { results: string[] }; Subject: string; Body: string }): FakeResponse {
    const to = props.To.results;
    if (to.some((t) => this.failEmailFor.indexOf(t) >= 0)) return this.error(500, 'Mail could not be delivered.');
    this.emails.push({ to, subject: props.Subject, body: props.Body });
    return new FakeResponse(200, undefined);
  }

  // ------------------------------------------------------------------------------- lists

  private createList(body: any): FakeResponse {
    if (this.lists[body.Title]) return this.error(400, 'A list with this title already exists.');
    const list: IFakeList = {
      id: '00000000-0000-0000-0000-' + String(this.nextListNo++).padStart(12, '0'),
      title: body.Title,
      fields: [
        { name: 'Id', displayName: 'ID', type: 'Counter' },
        { name: 'Title', displayName: 'Title', type: 'Text' },
        { name: 'Created', displayName: 'Created', type: 'DateTime' },
        { name: 'Author', displayName: 'Created By', type: 'User' },
      ],
      items: [],
      nextId: 1,
      unique: false,
      assignments: [],
      viewFields: ['LinkTitle'],
    };
    this.lists[list.title] = list;
    return this.ok({ Id: list.id, Title: list.title }, 201);
  }

  private listRoute(list: IFakeList, sub: string, method: string, req: IRecordedRequest, query: Record<string, string>): FakeResponse {
    let m: RegExpExecArray | null;

    if (sub === '') {
      const select = query['$select'] || '';
      if (select === 'Id') return this.ok({ Id: list.id });
      if (select === 'DefaultViewUrl') return this.ok({ DefaultViewUrl: `/sites/test/Lists/${list.title}/AllItems.aspx` });
      if (select === 'HasUniqueRoleAssignments') return this.ok({ HasUniqueRoleAssignments: list.unique });
      if (select === 'EffectiveBasePermissions') return this.ok({ EffectiveBasePermissions: { High: '0', Low: String(this.listPermissions(list)) } });
      return this.error(400, 'Unsupported list select: ' + select);
    }

    if (sub === '/fields' && method === 'GET') {
      // SharePoint refuses to describe a list the person cannot open.
      if ((this.listPermissions(list) & 1) === 0) return this.error(403, 'Access denied.');
      return this.ok({ value: list.fields.map((f) => ({ InternalName: f.name, Hidden: false, FromBaseType: ['Id', 'Title', 'Created', 'Author'].indexOf(f.name) >= 0 })) });
    }
    if (sub === '/DefaultView/ViewFields' && method === 'GET') return this.ok({ Items: list.viewFields });
    if ((m = /^\/DefaultView\/ViewFields\/addviewfield\('(.+)'\)$/.exec(sub)) && method === 'POST') {
      const name = unescapeOData(m[1]);
      if (list.fields.every((f) => f.name !== name)) return this.error(404, 'Field not found.');
      if (list.viewFields.indexOf(name) < 0) list.viewFields.push(name);
      return new FakeResponse(200, undefined);
    }
    if (sub === '/fields/createfieldasxml' && method === 'POST') return this.createField(list, req.body.parameters.SchemaXml);
    if ((m = /^\/fields\/getbyinternalnameortitle\('(.+)'\)$/.exec(sub)) && method === 'MERGE') {
      const f = list.fields.filter((x) => x.name === unescapeOData(m![1]))[0];
      if (!f) return this.error(404, 'Field not found.');
      if (!req.headers['if-match']) return this.error(400, 'IF-MATCH required');
      if (req.body.Title) f.displayName = req.body.Title;
      if (req.body.Choices) f.choices = req.body.Choices.results;
      return new FakeResponse(204, undefined);
    }

    if (sub === '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)' && method === 'POST') {
      list.unique = true;
      list.assignments = [];
      return new FakeResponse(200, undefined);
    }
    if ((m = /^\/roleassignments\/addroleassignment\(principalid=(\d+),roledefid=(\d+)\)$/.exec(sub)) && method === 'POST') {
      if (!list.unique) return this.error(400, 'List still inherits permissions.');
      list.assignments.push({ principal: Number(m[1]), role: Number(m[2]) });
      return new FakeResponse(200, undefined);
    }

    if (sub === '/items' && method === 'GET') return this.readItems(list, query, req.url);
    if (sub === '/items' && method === 'POST') return this.createItem(list, req.body);
    if ((m = /^\/items\((\d+)\)$/.exec(sub))) {
      const item = list.items.filter((i) => i.Id === Number(m![1]))[0];
      if (!item) return this.error(404, 'Item does not exist.');
      if (method === 'GET') {
        const err = this.validateSelect(list, query['$select']);
        if (err) return this.error(400, err);
        return this.ok(this.project(list, item, query['$select'] || ''));
      }
      if (method === 'MERGE') {
        if (!req.headers['if-match']) return this.error(400, 'IF-MATCH required');
        const err = this.applyValues(list, item, req.body);
        return err ? this.error(400, err) : new FakeResponse(204, undefined);
      }
      if (method === 'DELETE') {
        if (!req.headers['if-match']) return this.error(400, 'IF-MATCH required');
        list.items = list.items.filter((i) => i !== item);
        return new FakeResponse(200, undefined);
      }
    }

    this.unknownRoutes.push(method + ' ' + list.title + sub);
    return this.error(501, 'Route not emulated: ' + method + ' ' + sub);
  }

  /** Effective permissions (Low mask) of the signed-in user on a list. */
  public listPermissions(list: IFakeList): number {
    if (!list.unique) return this.isOwner ? LOW_ALL : 1;
    let kinds: number[] = [];
    list.assignments.forEach((a) => {
      if (this.currentUserGroups.indexOf(a.principal) >= 0) {
        const kind = Number(Object.keys(ROLE_KIND_TO_ID).filter((k) => ROLE_KIND_TO_ID[Number(k)] === a.role)[0]);
        kinds.push(kind);
      }
    });
    let low = 0;
    kinds = kinds.filter((k, i) => kinds.indexOf(k) === i);
    kinds.forEach((k) => {
      // Combine masks bit by bit (they overlap, so a sum would double count).
      for (let bit = 0; bit < 32; bit++) {
        const has = (mask: number): boolean => Math.floor(mask / Math.pow(2, bit)) % 2 === 1;
        if (has(bitsFor(k)) && !has(low)) low += Math.pow(2, bit);
      }
    });
    return low;
  }

  // ------------------------------------------------------------------------------ fields

  private createField(list: IFakeList, xml: string): FakeResponse {
    const attr = (n: string): string => new RegExp(`\\b${n}="([^"]*)"`).exec(xml)?.[1] ?? '';
    const name = attr('Name');
    if (!name) return this.error(400, 'Field has no Name.');
    if (list.fields.some((f) => f.name === name)) return this.error(400, `A field with name ${name} already exists.`);
    const type = attr('Type');
    const known = ['Text', 'Note', 'Choice', 'MultiChoice', 'DateTime', 'User', 'Boolean', 'Number', 'Lookup'];
    if (known.indexOf(type) < 0) return this.error(400, 'Unsupported field type ' + type);
    const choices: string[] = [];
    const re = /<CHOICE>(.*?)<\/CHOICE>/g;
    let c: RegExpExecArray | null;
    while ((c = re.exec(xml))) choices.push(c[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'));
    const def = /<Default>(.*?)<\/Default>/.exec(xml)?.[1];
    list.fields.push({
      name,
      displayName: attr('DisplayName').replace(/&amp;/g, '&'),
      type,
      dateOnly: type === 'DateTime' && attr('Format') === 'DateOnly',
      choices,
      def,
      lookupListId: type === 'Lookup' ? attr('List').replace(/[{}]/g, '') : undefined,
    });
    return this.ok({ InternalName: name }, 201);
  }

  private field(list: IFakeList, name: string): IFakeField | undefined {
    return list.fields.filter((f) => f.name === name)[0];
  }

  // ------------------------------------------------------------------------------- items

  private createItem(list: IFakeList, body: any): FakeResponse {
    const item: IFakeItem = { Id: list.nextId++, Created: new Date().toISOString(), AuthorId: this.currentUserId, values: {} };
    // Apply column defaults first, then the caller's values.
    list.fields.forEach((f) => {
      if (f.def === undefined) return;
      item.values[this.storageName(f)] = f.type === 'Boolean' ? f.def === '1' : f.def;
    });
    const err = this.applyValues(list, item, body);
    if (err) {
      list.nextId--;
      return this.error(400, err);
    }
    list.items.push(item);
    return this.ok({ Id: item.Id, ...item.values }, 201);
  }

  private storageName(f: IFakeField): string {
    return f.type === 'User' || f.type === 'Lookup' ? f.name + 'Id' : f.name;
  }

  private applyValues(list: IFakeList, item: IFakeItem, body: Record<string, any>): string | null {
    for (const key of Object.keys(body)) {
      if (key === '__metadata') continue;
      const asLookup = /Id$/.test(key) ? this.field(list, key.replace(/Id$/, '')) : undefined;
      const f = this.field(list, key) || (asLookup && (asLookup.type === 'User' || asLookup.type === 'Lookup') ? asLookup : undefined);
      if (!f) return `Column '${key}' does not exist.  It may have been deleted or renamed.`;
      let v = body[key];
      switch (f.type) {
        case 'DateTime':
          if (v !== null && typeof v !== 'string') return `Column '${key}' needs a date string.`;
          if (v && f.dateOnly) {
            const t = Date.parse(v);
            if (isNaN(t)) return `Column '${key}' has an invalid date.`;
            const local = new Date(t + this.tz * 3600000); // the calendar date in the web's time zone
            v = new Date(Date.UTC(local.getUTCFullYear(), local.getUTCMonth(), local.getUTCDate()) - this.tz * 3600000).toISOString();
          }
          break;
        case 'MultiChoice':
          if (!Array.isArray(v)) return `Column '${key}' needs an array.`;
          break;
        case 'Choice':
          if (v !== null && f.choices && f.choices.length && f.choices.indexOf(v) < 0 && v !== '') return `Value '${v}' is not a choice for '${key}'.`;
          break;
        case 'Boolean':
          if (typeof v !== 'boolean') return `Column '${key}' needs a boolean.`;
          break;
        case 'Number':
          if (v !== null && typeof v !== 'number') return `Column '${key}' needs a number.`;
          break;
        case 'User':
        case 'Lookup':
          if (v !== null && !/Id$/.test(key)) return `Write '${key}Id' for column '${key}'.`;
          if (v !== null && typeof v !== 'number') return `Column '${key}' needs a numeric id.`;
          break;
        default:
          break;
      }
      item.values[f.type === 'User' || f.type === 'Lookup' ? f.name + 'Id' : key] = v;
    }
    return null;
  }

  private validateSelect(list: IFakeList, select: string | undefined): string | null {
    if (!select) return null;
    for (const raw of select.split(',')) {
      const name = raw.split('/')[0];
      const base = /Id$/.test(name) ? this.field(list, name.replace(/Id$/, '')) : undefined;
      const idOfRef = !!base && (base.type === 'Lookup' || base.type === 'User');
      if (!this.field(list, name) && !idOfRef) return `Column '${name}' does not exist.  It may have been deleted or renamed.`;
    }
    return null;
  }

  private readItems(list: IFakeList, query: Record<string, string>, url: string): FakeResponse {
    const selectErr = this.validateSelect(list, query['$select']);
    if (selectErr) return this.error(400, selectErr);
    const expand = (query['$expand'] || '').split(',').filter(Boolean);
    for (const e of expand) if (!this.field(list, e)) return this.error(400, `Column '${e}' does not exist.`);

    let items = list.items.slice();

    const filter = query['$filter'];
    if (filter) {
      for (const clause of filter.split(' and ')) {
        const m = /^(\w+) eq (.+)$/.exec(clause.trim());
        if (!m) return this.error(400, 'Unsupported filter: ' + clause);
        const stored = m[1];
        const base = stored.replace(/Id$/, '');
        if (!this.field(list, stored) && !(this.field(list, base) && /Id$/.test(stored))) return this.error(400, `Column '${stored}' does not exist.`);
        const want: any = /^'.*'$/.test(m[2]) ? unescapeOData(m[2].slice(1, -1)) : Number(m[2]);
        items = items.filter((i) => {
          const have = i.values[stored];
          const f = this.field(list, stored);
          if (f && f.type === 'Boolean') return (have === true ? 1 : 0) === want;
          return have === want;
        });
      }
    }

    const orderby = query['$orderby'];
    if (orderby) {
      const keys = orderby.split(',').map((k) => {
        const [name, dir] = k.trim().split(/\s+/);
        return { name, desc: dir === 'desc' };
      });
      for (const k of keys) if (k.name !== 'Id' && !this.field(list, k.name)) return this.error(400, `Column '${k.name}' does not exist.`);
      items.sort((a, b) => {
        for (const k of keys) {
          const av = k.name === 'Id' ? a.Id : k.name === 'Created' ? a.Created : a.values[k.name];
          const bv = k.name === 'Id' ? b.Id : k.name === 'Created' ? b.Created : b.values[k.name];
          if (av === bv) continue;
          if (av === undefined || av === null) return 1;
          if (bv === undefined || bv === null) return -1;
          return (av < bv ? -1 : 1) * (k.desc ? -1 : 1);
        }
        return 0;
      });
    }

    const skip = Number(query['$skiptoken'] || 0);
    const top = Math.min(Number(query['$top'] || 100), this.pageSize);
    const page = items.slice(skip, skip + top);
    const out: any = { value: page.map((i) => this.project(list, i, query['$select'] || '')) };
    if (skip + top < items.length) {
      const base = url.replace(/&\$skiptoken=\d+/, '');
      out['odata.nextLink'] = base + '&$skiptoken=' + (skip + top);
    }
    return this.ok(out);
  }

  /** Shapes an item the way a REST read with $select / $expand would. */
  private project(list: IFakeList, item: IFakeItem, select: string): Record<string, any> {
    const out: Record<string, any> = {};
    const entries = select ? select.split(',') : ['Id', 'Title'];
    for (const raw of entries) {
      const [name, sub] = raw.split('/');
      const f = this.field(list, name);
      if (!f) {
        // "HireId" / "AssignedToId": the id behind a lookup or person column.
        const base = /Id$/.test(name) ? this.field(list, name.replace(/Id$/, '')) : undefined;
        if (base && !sub && (base.type === 'Lookup' || base.type === 'User')) {
          const v = item.values[name];
          out[name] = v === undefined ? null : v;
        }
        continue;
      }
      if (!sub) {
        out[name] = this.plain(list, f, item);
        continue;
      }
      out[name] = out[name] || this.expanded(f, item, list);
      const target = out[name];
      if (target && typeof target === 'object') {
        const full = this.expandedFull(f, item, list);
        target[sub] = full ? full[sub] : null;
      }
    }
    return out;
  }

  private plain(list: IFakeList, f: IFakeField, item: IFakeItem): any {
    if (f.name === 'Id') return item.Id;
    if (f.name === 'Created') return item.Created;
    if (f.name === 'Title') return item.values.Title ?? '';
    const v = item.values[f.name];
    if (v === undefined) return f.type === 'Boolean' ? false : f.type === 'MultiChoice' ? [] : null;
    return v;
  }

  private expanded(f: IFakeField, item: IFakeItem, list: IFakeList): any {
    const full = this.expandedFull(f, item, list);
    if (full) return {};
    return this.emptyUser === 'object' && f.type === 'User' ? {} : null;
  }

  private expandedFull(f: IFakeField, item: IFakeItem, _list: IFakeList): Record<string, any> | null {
    if (f.name === 'Author') {
      const u = this.users.filter((x) => x.id === item.AuthorId)[0];
      return u ? { Id: u.id, Title: u.title, EMail: u.email } : null;
    }
    const id = item.values[f.name + 'Id'];
    if (id === undefined || id === null) {
      return this.emptyUser === 'object' && f.type === 'User' ? { Id: null, Title: null, EMail: null } : null;
    }
    if (f.type === 'User') {
      const u = this.users.filter((x) => x.id === id)[0];
      return u ? { Id: u.id, Title: u.title, EMail: u.email } : null;
    }
    if (f.type === 'Lookup') {
      const target = Object.keys(this.lists).map((k) => this.lists[k]).filter((l) => l.id === f.lookupListId)[0];
      const row = target && target.items.filter((i) => i.Id === id)[0];
      return row ? { Id: row.Id, Title: row.values.Title } : null;
    }
    return null;
  }
}
