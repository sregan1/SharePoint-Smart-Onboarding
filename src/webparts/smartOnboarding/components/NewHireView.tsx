import * as React from 'react';
import {
  Button,
  Card,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Spinner,
  Tab,
  TabList,
  Text,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import { CheckmarkCircle24Filled, Send24Regular } from '@fluentui/react-icons';
import { FieldValue, IFormField, IGenerateResult, IHire, ITaskTemplate, PROCESS_INFO, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { dateFieldFor, planTasks } from '../utils/taskRules';
import { formatDate } from '../utils/dateUtils';
import { FieldInput, isEmptyValue } from './shared/FieldInput';

const useStyles = makeStyles({
  layout: { display: 'flex', flexWrap: 'wrap', alignItems: 'flex-start', columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalL },
  formCard: {
    flexGrow: 3,
    flexBasis: '420px',
    minWidth: 0,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalL, tokens.spacingHorizontalXL),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    boxShadow: tokens.shadow4,
  },
  grid: { display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(260px, 1fr))', columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalM },
  wide: { gridColumn: '1 / -1' },
  actions: { display: 'flex', alignItems: 'center', columnGap: tokens.spacingHorizontalM, marginTop: tokens.spacingVerticalL },
  side: { flexGrow: 1, flexBasis: '260px', minWidth: 0, position: 'sticky', top: '8px' },
  sideCard: { ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalL) },
  planList: { listStyleType: 'none', ...shorthands.margin('8px', '0', '0'), ...shorthands.padding('0'), display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalS },
  planItem: { display: 'flex', flexDirection: 'column' },
  muted: { color: tokens.colorNeutralForeground3 },
  warn: { color: tokens.colorPaletteDarkOrangeForeground1 },
  success: {
    display: 'flex',
    flexDirection: 'column',
    rowGap: tokens.spacingVerticalM,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalXL, tokens.spacingHorizontalXL),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    boxShadow: tokens.shadow4,
  },
  successHead: { display: 'flex', alignItems: 'center', columnGap: tokens.spacingHorizontalM, color: tokens.colorPaletteGreenForeground1 },
  busy: { display: 'flex', justifyContent: 'center', ...shorthands.padding(tokens.spacingVerticalXXL) },
});

export interface INewHireViewProps {
  service: OnboardingService;
  onViewHires: () => void;
  onChanged: () => void;
}

export const NewHireView: React.FC<INewHireViewProps> = ({ service, onViewHires, onChanged }) => {
  const styles = useStyles();
  const [process, setProcess] = React.useState<ProcessType>('Onboarding');
  const info = PROCESS_INFO[process];
  const [fields, setFields] = React.useState<IFormField[] | null>(null);
  const [templates, setTemplates] = React.useState<ITaskTemplate[]>([]);
  const [templatesReadable, setTemplatesReadable] = React.useState(true);
  const [loadError, setLoadError] = React.useState('');
  const [values, setValues] = React.useState<Record<string, FieldValue>>({});
  const [errors, setErrors] = React.useState<Record<string, string>>({});
  const [submitting, setSubmitting] = React.useState(false);
  const [progress, setProgress] = React.useState('');
  const [submitError, setSubmitError] = React.useState('');
  const [done, setDone] = React.useState<{ hire: IHire; result: IGenerateResult } | null>(null);
  const [canSeeHires, setCanSeeHires] = React.useState(false);
  const [isAdmin, setIsAdmin] = React.useState(false);
  const [savedAnyway, setSavedAnyway] = React.useState(false);

  React.useEffect(() => {
    let cancelled = false;
    setFields(null);
    setValues({});
    setErrors({});
    setSubmitError('');
    setDone(null);
    setSavedAnyway(false);
    (async () => {
      try {
        const f = await service.getFormFields(false, process);
        const rights = await service.getRights();
        let t: ITaskTemplate[] = [];
        let readable = true;
        try {
          t = await service.getTemplates(false, process);
        } catch {
          readable = false;
        }
        if (cancelled) return;
        setFields(f);
        setTemplates(t);
        setTemplatesReadable(readable);
        setCanSeeHires(rights.canViewHires);
        setIsAdmin(rights.isAdmin);
      } catch (e) {
        if (!cancelled) setLoadError((e as Error).message);
      }
    })();
    return () => { cancelled = true; };
  }, [service, process]);

  if (loadError) {
    return <MessageBar intent="error"><MessageBarBody>{loadError}</MessageBarBody></MessageBar>;
  }
  if (!fields) return <div className={styles.busy}><Spinner label="Loading the form…" /></div>;

  const plan = planTasks(templates, values, fields, process);
  const peopleCount = (() => {
    const ids: Record<string, boolean> = {};
    plan.forEach((p) => { if (p.assignee) ids[p.assignee.title] = true; });
    return Object.keys(ids).length;
  })();

  const reset = (): void => {
    setValues({});
    setErrors({});
    setDone(null);
    setSubmitError('');
    setSavedAnyway(false);
  };

  const submit = async (): Promise<void> => {
    const found: Record<string, string> = {};
    fields.forEach((f) => {
      if (f.required && isEmptyValue(values[f.fieldName])) found[f.fieldName] = `${f.label} is required.`;
    });
    setErrors(found);
    if (Object.keys(found).length > 0) {
      const first = fields.filter((f) => found[f.fieldName])[0];
      const el = document.getElementById('onb-field-' + first.fieldName);
      if (el) el.focus();
      return;
    }
    setSubmitting(true);
    setSubmitError('');
    try {
      const outcome = await service.submitHire(fields, values, templates, setProgress, process);
      setDone(outcome);
      onChanged();
    } catch (e) {
      setSubmitError((e as Error).message);
      // The request was saved even though its tasks were not; submitting again would duplicate it.
      if ((e as { hireSaved?: boolean }).hireSaved) setSavedAnyway(true);
    } finally {
      setSubmitting(false);
      setProgress('');
    }
  };

  if (done) {
    const { hire, result } = done;
    const start = hire.values[dateFieldFor(hire.process)];
    return (
      <div className={styles.success}>
        <div className={styles.successHead}>
          <CheckmarkCircle24Filled />
          <Text size={500} weight="semibold">{hire.name} has been submitted</Text>
        </div>
        <Text>
          {result.created.length === 0
            ? 'No tasks were created.'
            : `${result.created.length} ${result.created.length === 1 ? 'task was' : 'tasks were'} created${typeof start === 'string' && start ? (hire.process === 'Offboarding' ? ` for the ${formatDate(start)} last day` : ` for the ${formatDate(start)} start`) : ''}, and ${result.emailsSent} ${result.emailsSent === 1 ? 'person was' : 'people were'} emailed.`}
        </Text>
        {result.skipped.length > 0 && (
          <MessageBar intent="warning">
            <MessageBarBody>
              <MessageBarTitle>Some tasks have no one to assign them to</MessageBarTitle>
              {result.skipped.join(', ')}.  Add an assignee to the template, then open it in the People tab and choose "Create missing tasks".
            </MessageBarBody>
          </MessageBar>
        )}
        {result.emailWarnings.length > 0 && (
          <MessageBar intent="warning">
            <MessageBarBody>
              <MessageBarTitle>Some emails could not be sent</MessageBarTitle>
              {result.emailWarnings.join('  ')}  The tasks were still created and will show in each person's task list.
            </MessageBarBody>
          </MessageBar>
        )}
        <div className={styles.actions}>
          <Button appearance="primary" onClick={reset}>{process === 'Offboarding' ? 'Add another departure' : 'Add another hire'}</Button>
          {canSeeHires && <Button onClick={onViewHires}>View people</Button>}
        </div>
      </div>
    );
  }

  return (
    <div className={styles.layout}>
      <div className={styles.formCard}>
        <TabList size="small" selectedValue={process} onTabSelect={(_e, d) => setProcess(d.value as ProcessType)} style={{ marginBottom: tokens.spacingVerticalM }}>
          <Tab value="Onboarding">New hire</Tab>
          <Tab value="Offboarding">Departure</Tab>
        </TabList>
        <Text as="h3" size={500} weight="semibold" block style={{ marginBottom: tokens.spacingVerticalM }}>{process === 'Offboarding' ? 'Departure details' : 'New hire details'}</Text>
        {submitError && (
          <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
            <MessageBarBody>
              <MessageBarTitle>The {info.person} could not be fully submitted</MessageBarTitle>
              {submitError}  {savedAnyway ? 'Do not submit it again.  Open it in the People tab and choose "Create missing tasks".' : 'Nothing was saved, so you can try again.'}
            </MessageBarBody>
          </MessageBar>
        )}
        <div className={styles.grid}>
          {fields.map((f) => (
            <div key={f.fieldName} className={f.type === 'Note' || f.type === 'MultiChoice' ? styles.wide : undefined}>
              <FieldInput
                service={service}
                field={f}
                value={values[f.fieldName]}
                error={errors[f.fieldName]}
                onChange={(v) => setValues((prev) => ({ ...prev, [f.fieldName]: v }))}
              />
            </div>
          ))}
        </div>
        <div className={styles.actions}>
          <Button appearance="primary" icon={submitting ? <Spinner size="tiny" /> : <Send24Regular />} disabled={submitting || savedAnyway} onClick={() => void submit()}>
            {info.submitLabel}
          </Button>
          {submitting && <Text className={styles.muted} role="status">{progress}</Text>}
          {savedAnyway && canSeeHires && <Button onClick={onViewHires}>View people</Button>}
        </div>
      </div>

      {isAdmin && <div className={styles.side}>
        <Card className={styles.sideCard}>
          <Text weight="semibold" size={400}>Tasks that will be created (admin preview)</Text>
          {!templatesReadable ? (
            <Text className={styles.muted}>The task list can't be previewed with your access, but tasks are still created when you submit.</Text>
          ) : plan.length === 0 ? (
            <Text className={styles.muted}>No {info.word} task templates apply yet.  An admin can add them on the Admin tab.</Text>
          ) : (
            <>
              <Text className={styles.muted}>{plan.length} {plan.length === 1 ? 'task' : 'tasks'} for {peopleCount} {peopleCount === 1 ? 'person' : 'people'}.  This list updates as you fill in the form.</Text>
              <ul className={styles.planList}>
                {plan.map((p, i) => (
                  <li key={i} className={styles.planItem}>
                    <Text>{p.template.title}</Text>
                    <Text size={200} className={p.assignee ? styles.muted : styles.warn}>
                      {p.assignee ? p.assignee.title : p.template.assignToManager ? 'Waiting for a manager' : 'No assignee'}
                      {p.dueDate ? ` · due ${formatDate(p.dueDate)}` : ''}
                    </Text>
                  </li>
                ))}
              </ul>
            </>
          )}
        </Card>
      </div>}
    </div>
  );
};
