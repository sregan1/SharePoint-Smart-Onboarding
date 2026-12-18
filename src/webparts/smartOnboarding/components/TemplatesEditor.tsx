import * as React from 'react';
import {
  Badge,
  Button,
  Checkbox,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Select,
  Spinner,
  Switch,
  Text,
  Textarea,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import { Add20Regular, ArrowDown20Regular, ArrowUp20Regular, Delete20Regular, Edit20Regular } from '@fluentui/react-icons';
import { IFormField, ITaskTemplate, PROCESS_INFO, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { invalidEmails, parseEmails } from '../utils/email';
import { PeoplePicker } from './shared/PeoplePicker';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  intro: { color: tokens.colorNeutralForeground3 },
  row: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    columnGap: tokens.spacingHorizontalM,
    rowGap: tokens.spacingVerticalXS,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalS, tokens.spacingHorizontalL),
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    boxShadow: tokens.shadow2,
  },
  rowMain: { flexGrow: 1, flexBasis: '240px', minWidth: 0 },
  muted: { color: tokens.colorNeutralForeground3 },
  rowActions: { display: 'flex', columnGap: '2px' },
  form: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  twoCol: { display: 'grid', gridTemplateColumns: '1fr 1fr', columnGap: tokens.spacingHorizontalM },
  checks: { display: 'flex', flexWrap: 'wrap', columnGap: tokens.spacingHorizontalL },
});

function describeRule(t: ITaskTemplate, fields: IFormField[], process: ProcessType): string {
  if (!t.conditionField || t.conditionValues.length === 0) return process === 'Offboarding' ? 'Every departure' : 'Every hire';
  const f = fields.filter((x) => x.fieldName === t.conditionField)[0];
  return `${f ? f.label : t.conditionField} is ${t.conditionValues.join(' or ')}`;
}

function describeDue(days: number, process: ProcessType): string {
  const ref = process === 'Offboarding' ? 'the last day' : 'the start date';
  const short = process === 'Offboarding' ? 'last day' : 'start';
  if (days === 0) return `on ${ref}`;
  return days < 0 ? `${-days} ${days === -1 ? 'day' : 'days'} before ${short}` : `${days} ${days === 1 ? 'day' : 'days'} after ${short}`;
}

const EMPTY: ITaskTemplate = {
  title: '',
  assignedTo: null,
  assignToManager: false,
  dueOffsetDays: 0,
  businessDays: false,
  instructions: '',
  alsoNotify: '',
  conditionField: '',
  conditionValues: [],
  active: true,
  sortOrder: 0,
};

export interface ITemplatesEditorProps {
  service: OnboardingService;
  process: ProcessType;
}

export const TemplatesEditor: React.FC<ITemplatesEditorProps> = ({ service, process }) => {
  const info = PROCESS_INFO[process];
  const who = process === 'Offboarding' ? "Employee's" : "Hire's";
  const whoLower = process === 'Offboarding' ? "employee's" : "hire's";
  const styles = useStyles();
  const [templates, setTemplates] = React.useState<ITaskTemplate[] | null>(null);
  const [fields, setFields] = React.useState<IFormField[]>([]);
  const [error, setError] = React.useState('');
  const [editing, setEditing] = React.useState<ITaskTemplate | null>(null);
  const [saving, setSaving] = React.useState(false);
  const [formError, setFormError] = React.useState('');
  const [deleting, setDeleting] = React.useState<ITaskTemplate | null>(null);
  const [notice, setNotice] = React.useState('');
  // Copying from the other process is bulk and slow to undo, so it takes a confirmation and a tick box.
  const [copyPlan, setCopyPlan] = React.useState<{ from: ProcessType; count: number } | null>(null);
  const [copyAck, setCopyAck] = React.useState(false);
  const [copying, setCopying] = React.useState(false);

  const load = React.useCallback(async (): Promise<void> => {
    try {
      const [t, f] = await Promise.all([service.getTemplates(true, process), service.getFormFields(false, process)]);
      setTemplates(t);
      setFields(f);
      setError('');
    } catch (e) {
      setError((e as Error).message);
    }
  }, [service, process]);

  React.useEffect(() => { setTemplates(null); setEditing(null); void load(); }, [load]);

  if (!templates) {
    return error ? <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar> : <Spinner label="Loading default tasks…" />;
  }

  const ruleFields = fields.filter((f) => f.type === 'Choice' || f.type === 'MultiChoice' || f.type === 'YesNo');
  const choicesFor = (name: string): string[] => {
    const f = fields.filter((x) => x.fieldName === name)[0];
    if (!f) return [];
    return f.type === 'YesNo' ? ['Yes', 'No'] : f.choices;
  };

  const startAdd = (): void => {
    const next = templates.reduce((m, t) => Math.max(m, t.sortOrder), 0) + 10;
    setFormError('');
    setEditing({ ...EMPTY, process, sortOrder: next });
  };

  const save = async (): Promise<void> => {
    if (!editing) return;
    if (!editing.title.trim()) { setFormError('Give the task a title.'); return; }
    if (!editing.assignedTo && !editing.assignToManager) { setFormError('Choose who the task is assigned to.'); return; }
    const bad = invalidEmails(editing.alsoNotify);
    if (bad.length > 0) { setFormError(`These don't look like email addresses: ${bad.join(', ')}`); return; }
    if (parseEmails(editing.alsoNotify).join('; ').length > 255) { setFormError('Also notify is too long.  Use fewer addresses or a group address.'); return; }
    setSaving(true);
    setFormError('');
    try {
      await service.saveTemplate({ ...editing, process, title: editing.title.trim() });
      setEditing(null);
      await load();
    } catch (e) {
      setFormError((e as Error).message);
    } finally {
      setSaving(false);
    }
  };

  const move = async (index: number, dir: -1 | 1): Promise<void> => {
    const other = templates[index + dir];
    const me = templates[index];
    if (!other) return;
    try {
      // Swap sort orders; if they tie, nudge so the swap still takes effect.
      const a = me.sortOrder === other.sortOrder ? other.sortOrder + dir : other.sortOrder;
      await service.saveTemplate({ ...me, sortOrder: a });
      await service.saveTemplate({ ...other, sortOrder: me.sortOrder });
      await load();
    } catch (e) {
      setError((e as Error).message);
    }
  };

  const remove = async (t: ITaskTemplate): Promise<void> => {
    setDeleting(null);
    try {
      if (t.id) await service.deleteTemplate(t.id);
      await load();
    } catch (e) {
      setError((e as Error).message);
    }
  };

  return (
    <div className={styles.root}>
      <Text className={styles.intro}>
        Each default task becomes one task when a {info.person} is submitted.  Add a rule to create a task only for some of them, such as when Department is IT.
        Changing a default task does not change tasks that were already created.
      </Text>
      {error && <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>}
      {notice && <MessageBar intent="success"><MessageBarBody>{notice}</MessageBarBody></MessageBar>}
      <div style={{ display: 'flex', columnGap: tokens.spacingHorizontalM }}>
        <Button appearance="primary" icon={<Add20Regular />} onClick={startAdd}>Add default task</Button>
        <Button
          appearance="subtle"
          style={{ marginLeft: 'auto' }}
          onClick={() => {
            const from: ProcessType = process === 'Onboarding' ? 'Offboarding' : 'Onboarding';
            service.getTemplates(true, from).then(
              (t) => { setCopyAck(false); setCopyPlan({ from, count: t.length }); },
              (e: Error) => setError(e.message)
            );
          }}
        >Copy from {process === 'Onboarding' ? 'offboarding' : 'onboarding'}…</Button>
      </div>

      {templates.length === 0 && <Text className={styles.muted}>No {info.word} default tasks yet.  Add one to start creating tasks.</Text>}
      {templates.map((t, i) => (
        <div key={t.id} className={styles.row}>
          <div className={styles.rowMain}>
            <Text weight="semibold">{t.title}</Text>{' '}
            {!t.active && <Badge appearance="tint" color="subtle" size="small">Inactive</Badge>}
            <Text block size={200} className={styles.muted}>
              {t.assignToManager ? (t.assignedTo ? `${who} manager (otherwise ${t.assignedTo.title})` : `${who} manager`) : t.assignedTo ? t.assignedTo.title : 'No assignee'}
              {' · '}{describeDue(t.dueOffsetDays, process)}{' · '}{describeRule(t, fields, process)}
              {parseEmails(t.alsoNotify).length > 0 && ` · Also notifies ${parseEmails(t.alsoNotify).join(', ')}`}
            </Text>
          </div>
          <div className={styles.rowActions}>
            <Button appearance="subtle" size="small" icon={<ArrowUp20Regular />} aria-label={`Move ${t.title} up`} disabled={i === 0} onClick={() => void move(i, -1)} />
            <Button appearance="subtle" size="small" icon={<ArrowDown20Regular />} aria-label={`Move ${t.title} down`} disabled={i === templates.length - 1} onClick={() => void move(i, 1)} />
            <Button appearance="subtle" size="small" icon={<Edit20Regular />} aria-label={`Edit ${t.title}`} onClick={() => { setFormError(''); setEditing(t); }} />
            <Button appearance="subtle" size="small" icon={<Delete20Regular />} aria-label={`Delete ${t.title}`} onClick={() => setDeleting(t)} />
          </div>
        </div>
      ))}

      <Dialog open={!!editing} onOpenChange={(_e, d) => { if (!d.open && !saving) setEditing(null); }}>
        <DialogSurface>
          {editing && (
            <DialogBody>
              <DialogTitle>{editing.id ? 'Edit default task' : 'New default task'}</DialogTitle>
              <DialogContent className={styles.form}>
                {formError && <MessageBar intent="error"><MessageBarBody>{formError}</MessageBarBody></MessageBar>}
                <Field label="Task title" required>
                  <Input value={editing.title} onChange={(_e, d) => setEditing({ ...editing, title: d.value })} />
                </Field>
                <Field label="Assigned to" hint="A named person who always gets this task.">
                  <PeoplePicker service={service} value={editing.assignedTo} onChange={(p) => setEditing({ ...editing, assignedTo: p })} />
                </Field>
                <Switch
                  label={`Assign to the manager named on the request (the ${whoLower} manager)`}
                  checked={editing.assignToManager}
                  onChange={(_e, d) => setEditing({ ...editing, assignToManager: !!d.checked })}
                />
                <Field
                  label="Also notify (optional)"
                  hint="Email addresses that get a copy, such as a team mailbox (it-helpdesk@company.com).  Separate several with semicolons.  They get an FYI email; the assignee still owns the task."
                >
                  <Input value={editing.alsoNotify || ''} placeholder="it-helpdesk@company.com" onChange={(_e, d) => setEditing({ ...editing, alsoNotify: d.value })} />
                </Field>
                <div className={styles.twoCol}>
                  <Field label={`Due (days from ${info.dateLabel.toLowerCase()})`} hint={`Use a negative number for before the ${info.dateLabel.toLowerCase()}.`}>
                    <Input type="number" value={String(editing.dueOffsetDays)} onChange={(_e, d) => setEditing({ ...editing, dueOffsetDays: d.value === '' || d.value === '-' ? 0 : Math.round(Number(d.value)) })} />
                  </Field>
                  <Switch label="Count weekdays only" checked={!!editing.businessDays} onChange={(_e, d) => setEditing({ ...editing, businessDays: !!d.checked })} />
                  <Field label="Only create this task when…">
                    <Select
                      value={editing.conditionField}
                      onChange={(_e, d) => setEditing({ ...editing, conditionField: d.value, conditionValues: [] })}
                    >
                      <option value="">{process === 'Offboarding' ? 'Always (every departure)' : 'Always (every hire)'}</option>
                      {ruleFields.map((f) => <option key={f.fieldName} value={f.fieldName}>{f.label} is…</option>)}
                    </Select>
                  </Field>
                </div>
                {editing.conditionField && (
                  <Field label="Any of these values">
                    <div className={styles.checks} role="group">
                      {choicesFor(editing.conditionField).map((c) => (
                        <Checkbox
                          key={c}
                          label={c}
                          checked={editing.conditionValues.indexOf(c) >= 0}
                          onChange={(_e, d) => setEditing({
                            ...editing,
                            conditionValues: d.checked ? editing.conditionValues.concat([c]) : editing.conditionValues.filter((x) => x !== c),
                          })}
                        />
                      ))}
                    </div>
                  </Field>
                )}
                <Field label="Instructions" hint="Shown to the person doing the task.">
                  <Textarea rows={4} resize="vertical" value={editing.instructions} onChange={(_e, d) => setEditing({ ...editing, instructions: d.value })} />
                </Field>
                <Switch label="Active" checked={editing.active} onChange={(_e, d) => setEditing({ ...editing, active: !!d.checked })} />
              </DialogContent>
              <DialogActions>
                <Button appearance="secondary" disabled={saving} onClick={() => setEditing(null)}>Cancel</Button>
                <Button appearance="primary" disabled={saving} icon={saving ? <Spinner size="tiny" /> : undefined} onClick={() => void save()}>Save</Button>
              </DialogActions>
            </DialogBody>
          )}
        </DialogSurface>
      </Dialog>

      <Dialog open={!!copyPlan} onOpenChange={(_e, d) => { if (!d.open && !copying) setCopyPlan(null); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Copy {copyPlan?.count} {copyPlan?.from.toLowerCase()} {copyPlan?.count === 1 ? 'default task' : 'default tasks'} here?</DialogTitle>
            <DialogContent className={styles.form}>
              <Text>
                This adds {copyPlan?.count === 1 ? 'a copy' : 'copies'} to the {process.toLowerCase()} default tasks, after the ones you already have.  Nothing is replaced, and running it twice creates duplicates.
                There is no undo: each copy has to be deleted one at a time.
              </Text>
              <Checkbox checked={copyAck} onChange={(_e, d) => setCopyAck(!!d.checked)} label="I understand this adds default tasks I may have to delete by hand" />
            </DialogContent>
            <DialogActions>
              <Button appearance="primary" autoFocus disabled={copying} onClick={() => setCopyPlan(null)}>Cancel</Button>
              <Button
                appearance="secondary"
                disabled={!copyAck || copying || !copyPlan || copyPlan.count === 0}
                onClick={() => {
                  if (!copyPlan) return;
                  const from = copyPlan.from;
                  setCopying(true);
                  service.copyTemplates(from, process).then(
                    (n) => { setNotice(`Copied ${n} ${n === 1 ? 'default task' : 'default tasks'} from ${from.toLowerCase()}.  Check the assignees and rules.`); void load(); },
                    (e: Error) => setError(e.message)
                  ).then(() => { setCopying(false); setCopyPlan(null); });
                }}
              >{copying ? 'Copying…' : 'Copy default tasks'}</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      <Dialog open={!!deleting} onOpenChange={(_e, d) => { if (!d.open) setDeleting(null); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Delete "{deleting?.title}"?</DialogTitle>
            <DialogContent>Tasks already created from this default task are kept.  To stop using one without deleting it, mark it inactive instead.</DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setDeleting(null)}>Cancel</Button>
              <Button appearance="primary" onClick={() => deleting && void remove(deleting)}>Delete</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
};
