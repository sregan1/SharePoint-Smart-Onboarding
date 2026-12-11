import * as React from 'react';
import {
  Badge,
  Button,
  Card,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Input,
  MessageBar,
  MessageBarBody,
  ProgressBar,
  Spinner,
  Tab,
  TabList,
  Text,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import {
  ChevronDown20Regular,
  ChevronUp20Regular,
  Delete20Regular,
  Search20Regular,
} from '@fluentui/react-icons';
import { FieldValue, IFormField, IHire, ITask, ITaskTemplate, IUserRights } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { daysFromToday, formatDate, formatDateTime } from '../utils/dateUtils';
import { START_DATE_FIELD, valueAsStrings } from '../utils/taskRules';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  toolbar: { display: 'flex', alignItems: 'center', flexWrap: 'wrap', justifyContent: 'space-between', columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalS },
  search: { minWidth: '240px' },
  card: { ...shorthands.padding('0') },
  row: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    columnGap: tokens.spacingHorizontalL,
    rowGap: tokens.spacingVerticalXS,
    ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalL),
    width: '100%',
    ...shorthands.border('0'),
    backgroundColor: 'transparent',
    color: 'inherit',
    textAlign: 'left',
    cursor: 'pointer',
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  rowName: { flexGrow: 1, flexBasis: '200px', minWidth: 0 },
  rowProgress: { flexBasis: '200px', flexGrow: 1, maxWidth: '280px' },
  muted: { color: tokens.colorNeutralForeground3 },
  detail: {
    ...shorthands.padding(tokens.spacingVerticalS, tokens.spacingHorizontalL, tokens.spacingVerticalL),
    display: 'flex',
    flexDirection: 'column',
    rowGap: tokens.spacingVerticalM,
    ...shorthands.borderTop('1px', 'solid', tokens.colorNeutralStroke2),
  },
  facts: { display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(220px, 1fr))', columnGap: tokens.spacingHorizontalL, rowGap: tokens.spacingVerticalS },
  taskRow: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    columnGap: tokens.spacingHorizontalM,
    ...shorthands.padding(tokens.spacingVerticalXS, '0'),
    ...shorthands.borderBottom('1px', 'solid', tokens.colorNeutralStroke3),
  },
  taskTitle: { flexGrow: 1, flexBasis: '200px' },
  taskCol: { flexBasis: '150px', color: tokens.colorNeutralForeground3 },
  actions: { display: 'flex', columnGap: tokens.spacingHorizontalS, flexWrap: 'wrap' },
  empty: {
    ...shorthands.padding(tokens.spacingVerticalXXL),
    textAlign: 'center',
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    color: tokens.colorNeutralForeground3,
  },
});

type Filter = 'active' | 'complete' | 'all';
type HireState = 'pending' | 'noTasks' | 'notStarted' | 'inProgress' | 'complete';

interface IHireSummary {
  hire: IHire;
  tasks: ITask[];
  done: number;
  overdue: number;
  state: HireState;
}

function summarize(hire: IHire, tasks: ITask[]): IHireSummary {
  const mine = tasks.filter((t) => t.hireId === hire.id);
  const done = mine.filter((t) => t.status === 'Complete').length;
  const overdue = mine.filter((t) => t.status !== 'Complete' && t.dueDate && (daysFromToday(t.dueDate) ?? 0) < 0).length;
  let state: HireState;
  if (mine.length === 0) state = hire.tasksGenerated ? 'noTasks' : 'pending';
  else if (done === mine.length) state = 'complete';
  else if (done > 0 || mine.some((t) => t.status === 'In progress')) state = 'inProgress';
  else state = 'notStarted';
  return { hire, tasks: mine, done, overdue, state };
}

const STATE_LABEL: Record<HireState, string> = {
  pending: 'Tasks pending',
  noTasks: 'No tasks',
  notStarted: 'Not started',
  inProgress: 'In progress',
  complete: 'Complete',
};

function displayValue(v: FieldValue, f: IFormField): string {
  if (f.type === 'Date' && typeof v === 'string') return formatDate(v);
  if (f.type === 'MultiChoice') return valueAsStrings(v, f.type).join(', ');
  return valueAsStrings(v, f.type).join(', ');
}

export interface IHiresViewProps {
  service: OnboardingService;
  rights: IUserRights;
}

export const HiresView: React.FC<IHiresViewProps> = ({ service, rights }) => {
  const styles = useStyles();
  const [fields, setFields] = React.useState<IFormField[]>([]);
  const [hires, setHires] = React.useState<IHire[] | null>(null);
  const [tasks, setTasks] = React.useState<ITask[]>([]);
  const [error, setError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [filter, setFilter] = React.useState<Filter>('active');
  const [query, setQuery] = React.useState('');
  const [openId, setOpenId] = React.useState<number | null>(null);
  const [busyId, setBusyId] = React.useState<number | null>(null);
  const [confirmDelete, setConfirmDelete] = React.useState<IHire | null>(null);

  const load = React.useCallback(async (): Promise<void> => {
    try {
      const f = await service.getFormFields(true);
      const [h, t] = await Promise.all([service.getHires(f), service.getTasks()]);
      setFields(f);
      setHires(h);
      setTasks(t);
      setError('');
    } catch (e) {
      setError((e as Error).message);
    }
  }, [service]);

  React.useEffect(() => { void load(); }, [load]);

  const createMissing = async (hire: IHire): Promise<void> => {
    setBusyId(hire.id);
    setNotice('');
    setError('');
    try {
      const templates: ITaskTemplate[] = await service.getTemplates(false);
      const result = await service.generateTasks(hire, fields, templates);
      const parts = [`${result.created.length} ${result.created.length === 1 ? 'task' : 'tasks'} created`];
      if (result.alreadyExisting > 0) parts.push(`${result.alreadyExisting} already existed`);
      if (result.skipped.length > 0) parts.push(`${result.skipped.length} skipped for lack of an assignee (${result.skipped.join(', ')})`);
      if (result.emailWarnings.length > 0) parts.push(result.emailWarnings.join('  '));
      setNotice(parts.join(', ') + '.');
      await load();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  const remove = async (hire: IHire): Promise<void> => {
    setConfirmDelete(null);
    setBusyId(hire.id);
    try {
      await service.deleteHire(hire);
      setOpenId(null);
      await load();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  if (!hires) {
    return error ? <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar> : <Spinner label="Loading hires…" />;
  }

  const q = query.trim().toLowerCase();
  const summaries = hires.map((h) => summarize(h, tasks)).filter((s) => {
    if (filter === 'active' && s.state === 'complete') return false;
    if (filter === 'complete' && s.state !== 'complete') return false;
    if (!q) return true;
    if (s.hire.name.toLowerCase().indexOf(q) >= 0) return true;
    return fields.some((f) => displayValue(s.hire.values[f.fieldName], f).toLowerCase().indexOf(q) >= 0);
  });

  return (
    <div className={styles.root}>
      <div className={styles.toolbar}>
        <TabList size="small" selectedValue={filter} onTabSelect={(_e, d) => setFilter(d.value as Filter)}>
          <Tab value="active">In progress</Tab>
          <Tab value="complete">Complete</Tab>
          <Tab value="all">All</Tab>
        </TabList>
        <Input
          className={styles.search}
          contentBefore={<Search20Regular />}
          placeholder="Search hires"
          aria-label="Search hires"
          value={query}
          onChange={(_e, d) => setQuery(d.value)}
        />
      </div>
      {error && <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>}
      {notice && <MessageBar intent="success"><MessageBarBody>{notice}</MessageBarBody></MessageBar>}

      {summaries.length === 0 ? (
        <div className={styles.empty}>
          <Text>{hires.length === 0 ? 'No hires have been submitted yet.' : 'No hires match this view.'}</Text>
        </div>
      ) : (
        summaries.map((s) => {
          const open = openId === s.hire.id;
          const start = s.hire.values[START_DATE_FIELD];
          const busy = busyId === s.hire.id;
          const missingTasks = !s.hire.tasksGenerated;
          return (
            <Card key={s.hire.id} className={styles.card} appearance="filled">
              <button type="button" className={styles.row} aria-expanded={open} onClick={() => setOpenId(open ? null : s.hire.id)}>
                <span className={styles.rowName}>
                  <Text weight="semibold" size={400} block>{s.hire.name}</Text>
                  <Text size={200} className={styles.muted}>
                    {typeof start === 'string' && start ? `Starts ${formatDate(start)}` : 'No start date'}
                  </Text>
                </span>
                <span className={styles.rowProgress}>
                  <ProgressBar value={s.tasks.length === 0 ? 0 : s.done / s.tasks.length} thickness="large" color={s.state === 'complete' ? 'success' : 'brand'} />
                  <Text size={200} className={styles.muted}>{s.done} of {s.tasks.length} tasks done</Text>
                </span>
                <span>
                  <Badge appearance="tint" color={s.state === 'complete' ? 'success' : s.state === 'pending' ? 'warning' : s.state === 'inProgress' ? 'informative' : 'subtle'}>
                    {STATE_LABEL[s.state]}
                  </Badge>
                  {s.overdue > 0 && <>{' '}<Badge appearance="filled" color="danger">{s.overdue} overdue</Badge></>}
                </span>
                {open ? <ChevronUp20Regular /> : <ChevronDown20Regular />}
              </button>

              {open && (
                <div className={styles.detail}>
                  <div className={styles.facts}>
                    {fields.filter((f) => f.fieldName !== 'Title' && (f.active || displayValue(s.hire.values[f.fieldName], f))).map((f) => {
                      const text = displayValue(s.hire.values[f.fieldName], f);
                      return (
                        <div key={f.fieldName}>
                          <Text size={200} className={styles.muted} block>{f.label}</Text>
                          <Text style={{ whiteSpace: 'pre-wrap' }}>{text || '—'}</Text>
                        </div>
                      );
                    })}
                    <div>
                      <Text size={200} className={styles.muted} block>Submitted</Text>
                      <Text>{formatDateTime(s.hire.created)}{s.hire.createdBy ? ` by ${s.hire.createdBy}` : ''}</Text>
                    </div>
                  </div>

                  <div>
                    <Text weight="semibold" block>Tasks</Text>
                    {s.tasks.length === 0 ? (
                      <Text className={styles.muted}>No tasks yet.</Text>
                    ) : (
                      s.tasks.map((t) => (
                        <div key={t.id} className={styles.taskRow}>
                          <Text className={styles.taskTitle}>{t.title}</Text>
                          <Text className={styles.taskCol}>{t.assignedTo ? t.assignedTo.title : 'Unassigned'}</Text>
                          <Text className={styles.taskCol}>{t.dueDate ? `Due ${formatDate(t.dueDate)}` : ''}</Text>
                          <Badge appearance="tint" color={t.status === 'Complete' ? 'success' : t.status === 'In progress' ? 'informative' : 'subtle'}>{t.status}</Badge>
                        </div>
                      ))
                    )}
                  </div>

                  <div className={styles.actions}>
                    {rights.canSubmitHires && (
                      <Button appearance={missingTasks ? 'primary' : 'secondary'} disabled={busy} icon={busy ? <Spinner size="tiny" /> : undefined} onClick={() => void createMissing(s.hire)}>
                        Create missing tasks
                      </Button>
                    )}
                    {rights.canDeleteHires && (
                      <Button appearance="subtle" disabled={busy} icon={<Delete20Regular />} onClick={() => setConfirmDelete(s.hire)}>
                        Delete hire
                      </Button>
                    )}
                  </div>
                </div>
              )}
            </Card>
          );
        })
      )}

      <Dialog open={!!confirmDelete} onOpenChange={(_e, d) => { if (!d.open) setConfirmDelete(null); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Delete {confirmDelete?.name}?</DialogTitle>
            <DialogContent>
              This removes the hire and all of their onboarding tasks.  It can't be undone from here, though SharePoint keeps deleted items in the site recycle bin for a while.
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setConfirmDelete(null)}>Cancel</Button>
              <Button appearance="primary" onClick={() => confirmDelete && void remove(confirmDelete)}>Delete</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
};
