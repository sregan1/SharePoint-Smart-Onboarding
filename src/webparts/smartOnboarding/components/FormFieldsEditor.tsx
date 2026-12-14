import * as React from 'react';
import {
  Badge,
  Button,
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
import { Add20Regular, ArrowDown20Regular, ArrowUp20Regular, Edit20Regular } from '@fluentui/react-icons';
import { FIELD_TYPE_LABELS, FieldType, IFormField, PROCESS_INFO, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  intro: { color: tokens.colorNeutralForeground3 },
  row: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    columnGap: tokens.spacingHorizontalM,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalS, tokens.spacingHorizontalL),
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    boxShadow: tokens.shadow2,
  },
  rowMain: { flexGrow: 1, flexBasis: '240px', minWidth: 0 },
  muted: { color: tokens.colorNeutralForeground3 },
  rowActions: { display: 'flex', columnGap: '2px' },
  form: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
});

const TYPES: FieldType[] = ['Text', 'Note', 'Choice', 'MultiChoice', 'Date', 'Person', 'YesNo', 'Number'];

const EMPTY: IFormField = {
  label: '',
  fieldName: '',
  type: 'Text',
  choices: [],
  required: false,
  helpText: '',
  sortOrder: 0,
  active: true,
  isCore: false,
};

export interface IFormFieldsEditorProps {
  service: OnboardingService;
  process: ProcessType;
}

export const FormFieldsEditor: React.FC<IFormFieldsEditorProps> = ({ service, process }) => {
  const info = PROCESS_INFO[process];
  const styles = useStyles();
  const [fields, setFields] = React.useState<IFormField[] | null>(null);
  const [error, setError] = React.useState('');
  const [editing, setEditing] = React.useState<IFormField | null>(null);
  const [choicesText, setChoicesText] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [formError, setFormError] = React.useState('');

  const load = React.useCallback(async (): Promise<void> => {
    try {
      setFields(await service.getFormFields(true, process));
      setError('');
    } catch (e) {
      setError((e as Error).message);
    }
  }, [service, process]);

  React.useEffect(() => { setFields(null); setEditing(null); void load(); }, [load]);

  if (!fields) {
    return error ? <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar> : <Spinner label="Loading the form…" />;
  }

  const open = (f: IFormField): void => {
    setFormError('');
    setChoicesText(f.choices.join('\n'));
    setEditing(f);
  };

  const startAdd = (): void => {
    const next = fields.reduce((m, f) => Math.max(m, f.sortOrder), 0) + 10;
    open({ ...EMPTY, process, sortOrder: next });
  };

  const save = async (): Promise<void> => {
    if (!editing) return;
    const label = editing.label.trim();
    if (!label) { setFormError('Give the question a label.'); return; }
    const choices = choicesText.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
    if ((editing.type === 'Choice' || editing.type === 'MultiChoice') && choices.length === 0) {
      setFormError('Enter at least one choice, one per line.');
      return;
    }
    const draft: IFormField = { ...editing, process, label, choices: editing.type === 'Choice' || editing.type === 'MultiChoice' ? choices : [] };
    setSaving(true);
    setFormError('');
    try {
      if (draft.id) await service.updateFormField(draft);
      else await service.addFormField(draft);
      setEditing(null);
      await load();
    } catch (e) {
      setFormError((e as Error).message);
    } finally {
      setSaving(false);
    }
  };

  const move = async (index: number, dir: -1 | 1): Promise<void> => {
    const other = fields[index + dir];
    const me = fields[index];
    if (!other) return;
    try {
      const a = me.sortOrder === other.sortOrder ? other.sortOrder + dir : other.sortOrder;
      await service.updateFormField({ ...me, sortOrder: a });
      await service.updateFormField({ ...other, sortOrder: me.sortOrder });
      await load();
    } catch (e) {
      setError((e as Error).message);
    }
  };

  const isChoice = editing && (editing.type === 'Choice' || editing.type === 'MultiChoice');

  return (
    <div className={styles.root}>
      <Text className={styles.intro}>
        These are the questions on the {process === 'Offboarding' ? 'Departure' : 'New hire'} form.  Adding a question also adds a column to the Onboarding Hires list.  Questions that are turned off
        stay out of the form but keep any answers already collected.  The name, {info.dateLabel.toLowerCase()} and manager questions are used to build tasks, so they can be renamed but not turned off.
      </Text>
      {error && <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>}
      <div><Button appearance="primary" icon={<Add20Regular />} onClick={startAdd}>Add question</Button></div>

      {fields.map((f, i) => (
        <div key={f.fieldName} className={styles.row}>
          <div className={styles.rowMain}>
            <Text weight="semibold">{f.label}</Text>{' '}
            {f.required && <Badge appearance="tint" size="small" color="danger">Required</Badge>}{' '}
            {f.isCore && <Badge appearance="tint" size="small" color="brand">Core</Badge>}{' '}
            {!f.active && <Badge appearance="tint" size="small" color="subtle">Off</Badge>}
            <Text block size={200} className={styles.muted}>
              {FIELD_TYPE_LABELS[f.type]}{f.choices.length > 0 ? ` · ${f.choices.join(', ')}` : ''}
            </Text>
          </div>
          <div className={styles.rowActions}>
            <Button appearance="subtle" size="small" icon={<ArrowUp20Regular />} aria-label={`Move ${f.label} up`} disabled={i === 0} onClick={() => void move(i, -1)} />
            <Button appearance="subtle" size="small" icon={<ArrowDown20Regular />} aria-label={`Move ${f.label} down`} disabled={i === fields.length - 1} onClick={() => void move(i, 1)} />
            <Button appearance="subtle" size="small" icon={<Edit20Regular />} aria-label={`Edit ${f.label}`} onClick={() => open(f)} />
          </div>
        </div>
      ))}

      <Dialog open={!!editing} onOpenChange={(_e, d) => { if (!d.open && !saving) setEditing(null); }}>
        <DialogSurface>
          {editing && (
            <DialogBody>
              <DialogTitle>{editing.id ? 'Edit question' : 'New question'}</DialogTitle>
              <DialogContent className={styles.form}>
                {formError && <MessageBar intent="error"><MessageBarBody>{formError}</MessageBarBody></MessageBar>}
                <Field label="Label" required>
                  <Input value={editing.label} onChange={(_e, d) => setEditing({ ...editing, label: d.value })} />
                </Field>
                <Field label="Type" hint={editing.id ? 'The type can\'t be changed after a question is created.' : undefined}>
                  <Select
                    value={editing.type}
                    disabled={!!editing.id}
                    onChange={(_e, d) => setEditing({ ...editing, type: d.value as FieldType })}
                  >
                    {TYPES.map((t) => <option key={t} value={t}>{FIELD_TYPE_LABELS[t]}</option>)}
                  </Select>
                </Field>
                {isChoice && (
                  <Field label="Choices" hint="One per line.  Task rules can match on these values.">
                    <Textarea rows={5} resize="vertical" value={choicesText} onChange={(_e, d) => setChoicesText(d.value)} />
                  </Field>
                )}
                <Field label="Help text" hint="Shown under the question on the form.">
                  <Input value={editing.helpText} onChange={(_e, d) => setEditing({ ...editing, helpText: d.value })} />
                </Field>
                <Switch label="Required" checked={editing.required} onChange={(_e, d) => setEditing({ ...editing, required: !!d.checked })} />
                <Switch
                  label="Show on the form"
                  checked={editing.active}
                  disabled={editing.isCore}
                  onChange={(_e, d) => setEditing({ ...editing, active: !!d.checked })}
                />
              </DialogContent>
              <DialogActions>
                <Button appearance="secondary" disabled={saving} onClick={() => setEditing(null)}>Cancel</Button>
                <Button appearance="primary" disabled={saving} icon={saving ? <Spinner size="tiny" /> : undefined} onClick={() => void save()}>Save</Button>
              </DialogActions>
            </DialogBody>
          )}
        </DialogSurface>
      </Dialog>
    </div>
  );
};
