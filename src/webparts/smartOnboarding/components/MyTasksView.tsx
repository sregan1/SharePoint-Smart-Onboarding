import * as React from 'react';
import {
  Badge,
  Input,
  Button,
  Card,
  Checkbox,
  MessageBar,
  MessageBarBody,
  Spinner,
  Switch,
  Tab,
  TabList,
  Text,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import {
  CalendarClock16Regular,
  CheckmarkCircle48Regular,
  ChevronDown16Regular,
  ChevronUp16Regular,
  Person16Regular,
  Search20Regular,
} from '@fluentui/react-icons';
import { IPerson, ITask, IUserRights, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { daysFromToday, describeDue, formatDate } from '../utils/dateUtils';

/** Long lists render a page at a time; "Show more" adds another. */
const GROUPS_PAGE = 20;
const TASKS_PAGE = 25;

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  stats: { display: 'flex', flexWrap: 'wrap', columnGap: tokens.spacingHorizontalM, rowGap: tokens.spacingVerticalS },
  stat: {
    flexGrow: 1,
    flexBasis: '140px',
    ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalL),
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    boxShadow: tokens.shadow2,
  },
  statNumber: { fontSize: tokens.fontSizeHero700, lineHeight: tokens.lineHeightHero700, fontWeight: tokens.fontWeightSemibold },
  statOverdue: { color: tokens.colorPaletteRedForeground1 },
  toolbar: { display: 'flex', alignItems: 'center', flexWrap: 'wrap', columnGap: tokens.spacingHorizontalL, justifyContent: 'space-between' },
  group: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalS },
  groupHeader: { display: 'flex', alignItems: 'baseline', columnGap: tokens.spacingHorizontalS, flexWrap: 'wrap' },
  muted: { color: tokens.colorNeutralForeground3 },
  card: { ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalL) },
  cardRow: { display: 'flex', alignItems: 'flex-start', columnGap: tokens.spacingHorizontalM },
  cardMain: { flexGrow: 1, minWidth: 0, display: 'flex', flexDirection: 'column', rowGap: '4px' },
  done: { textDecorationLine: 'line-through', color: tokens.colorNeutralForeground3 },
  meta: { display: 'flex', flexWrap: 'wrap', alignItems: 'center', columnGap: tokens.spacingHorizontalM, rowGap: '2px', color: tokens.colorNeutralForeground3 },
  metaItem: { display: 'inline-flex', alignItems: 'center', columnGap: '4px' },
  overdue: { color: tokens.colorPaletteRedForeground1, fontWeight: tokens.fontWeightSemibold },
  instructions: {
    whiteSpace: 'pre-wrap',
    marginTop: tokens.spacingVerticalXS,
    ...shorthands.padding(tokens.spacingVerticalS, tokens.spacingHorizontalM),
    backgroundColor: tokens.colorNeutralBackground2,
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
  },
  empty: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    rowGap: tokens.spacingVerticalS,
    ...shorthands.padding(tokens.spacingVerticalXXXL, tokens.spacingHorizontalL),
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    color: tokens.colorNeutralForeground3,
  },
  emptyIcon: { color: tokens.colorPaletteGreenForeground1 },
});

type Filter = 'open' | 'overdue' | 'week' | 'done' | 'all';

export interface IMyTasksViewProps {
  service: OnboardingService;
  me: IPerson;
  rights: IUserRights;
  tasks: ITask[];
  onChanged: (tasks: ITask[]) => void;
  onReload: () => Promise<void>;
}

interface IHireDetailsProps {
  service: OnboardingService;
  hireId: number;
  process: ProcessType;
  name: string;
}

const DETAILS_KEY = 'smartOnboarding.showDetails';

/** Whether this person last left request details open.  Stored in their browser; unavailable storage just means closed. */
function readDetailsPreference(): boolean {
  try { return window.localStorage.getItem(DETAILS_KEY) === '1'; } catch { return false; }
}

function saveDetailsPreference(open: boolean): void {
  try { window.localStorage.setItem(DETAILS_KEY, open ? '1' : '0'); } catch { /* ignore */ }
}

/** The answers on a request's form that an admin allows task assignees to see, loaded when asked for. */
const HireDetails: React.FC<IHireDetailsProps> = ({ service, hireId, process, name }) => {
  const styles = useStyles();
  const [open, setOpen] = React.useState(readDetailsPreference);
  const [rows, setRows] = React.useState<{ label: string; text: string }[] | null>(null);
  const [error, setError] = React.useState('');
  const load = (): void => {
    service.getHireDetails(hireId, process).then(
      setRows,
      () => setError('You do not have access to these details yet.  Ask a site owner to open Admin and run Set up.')
    );
  };
  // Someone who keeps details open sees them without clicking each time.
  React.useEffect(() => { if (open) load(); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const toggle = (): void => {
    const next = !open;
    setOpen(next);
    saveDetailsPreference(next);
    if (next && !rows) load();
  };
  return (
    <div>
      <Button
        appearance="transparent"
        size="small"
        icon={open ? <ChevronUp16Regular /> : <ChevronDown16Regular />}
        onClick={toggle}
        aria-expanded={open}
        aria-label={`${open ? 'Hide' : 'Show'} details for ${name}`}
      >
        {open ? 'Hide details' : 'Show details'}
      </Button>
      {open && (
        <div className={styles.instructions}>
          {error && <Text>{error}</Text>}
          {!error && !rows && <Spinner size="tiny" label="Loading…" />}
          {rows && rows.length === 0 && <Text className={styles.muted}>No more details were entered.</Text>}
          {rows && rows.map((r) => (
            <div key={r.label}><Text weight="semibold">{r.label}: </Text><Text>{r.text}</Text></div>
          ))}
        </div>
      )}
    </div>
  );
};

interface ITaskCardProps {
  task: ITask;
  showAssignee: boolean;
  busy: boolean;
  onToggle: (task: ITask, done: boolean) => void;
  onStart: (task: ITask) => void;
}

const TaskCard: React.FC<ITaskCardProps> = ({ task, showAssignee, busy, onToggle, onStart }) => {
  const styles = useStyles();
  const [open, setOpen] = React.useState(false);
  const done = task.status === 'Complete';
  const days = daysFromToday(task.dueDate);
  const overdue = !done && days !== null && days < 0;
  return (
    <Card className={styles.card} appearance="filled" size="small">
      <div className={styles.cardRow}>
        <Checkbox
          checked={done}
          disabled={busy}
          aria-label={`${done ? 'Reopen' : 'Mark complete'}: ${task.title}`}
          onChange={(_e, d) => onToggle(task, !!d.checked)}
        />
        <div className={styles.cardMain}>
          <Text weight="semibold" className={done ? styles.done : undefined}>{task.title}</Text>
          <div className={styles.meta}>
            {task.dueDate && (
              <span className={`${styles.metaItem} ${overdue ? styles.overdue : ''}`}>
                <CalendarClock16Regular />
                {done ? `Was due ${formatDate(task.dueDate)}` : `${describeDue(task.dueDate)} (${formatDate(task.dueDate)})`}
              </span>
            )}
            {showAssignee && task.assignedTo && (
              <span className={styles.metaItem}><Person16Regular />{task.assignedTo.title}</span>
            )}
            {done && task.completedBy && <span>Completed by {task.completedBy}</span>}
            {task.status === 'In progress' && <Badge appearance="tint" color="informative" size="small">In progress</Badge>}
          </div>
          {task.instructions && (
            <>
              <div>
                <Button
                  appearance="transparent"
                  size="small"
                  icon={open ? <ChevronUp16Regular /> : <ChevronDown16Regular />}
                  onClick={() => setOpen(!open)}
                  aria-expanded={open}
                >
                  {open ? 'Hide instructions' : 'Show instructions'}
                </Button>
              </div>
              {open && <div className={styles.instructions}><Text>{task.instructions}</Text></div>}
            </>
          )}
        </div>
        {!done && task.status === 'Not started' && (
          <Button size="small" appearance="subtle" disabled={busy} onClick={() => onStart(task)}>Start</Button>
        )}
      </div>
    </Card>
  );
};

export const MyTasksView: React.FC<IMyTasksViewProps> = ({ service, me, rights, tasks, onChanged, onReload }) => {
  const styles = useStyles();
  const [filter, setFilter] = React.useState<Filter>('open');
  const [everyone, setEveryone] = React.useState(false);
  const [allTasks, setAllTasks] = React.useState<ITask[] | null>(null);
  const [loadingAll, setLoadingAll] = React.useState(false);
  const [busy, setBusy] = React.useState<Record<number, boolean>>({});
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [groupLimit, setGroupLimit] = React.useState(GROUPS_PAGE);
  const [taskLimits, setTaskLimits] = React.useState<Record<string, number>>({});

  // A new filter or search starts again from the first page.
  React.useEffect(() => { setGroupLimit(GROUPS_PAGE); setTaskLimits({}); }, [filter, query, everyone]);

  React.useEffect(() => {
    if (!everyone) return;
    let cancelled = false;
    setLoadingAll(true);
    service.getTasks().then(
      (t) => { if (!cancelled) { setAllTasks(t); setLoadingAll(false); } },
      (e: Error) => { if (!cancelled) { setError(e.message); setLoadingAll(false); setEveryone(false); } }
    );
    return () => { cancelled = true; };
  }, [everyone, service]);

  const source = everyone ? allTasks || [] : tasks;

  const replace = (updated: ITask): void => {
    onChanged(tasks.map((t) => (t.id === updated.id ? updated : t)));
    if (allTasks) setAllTasks(allTasks.map((t) => (t.id === updated.id ? updated : t)));
  };

  const change = async (task: ITask, status: ITask['status']): Promise<void> => {
    setBusy((b) => ({ ...b, [task.id]: true }));
    setError('');
    try {
      replace(await service.setTaskStatus(task, status));
    } catch (e) {
      setError((e as Error).message);
      void onReload();
    } finally {
      setBusy((b) => ({ ...b, [task.id]: false }));
    }
  };

  const open = source.filter((t) => t.status !== 'Complete');
  const overdue = open.filter((t) => t.dueDate && (daysFromToday(t.dueDate) ?? 0) < 0).length;
  const week = open.filter((t) => { const d = daysFromToday(t.dueDate); return d !== null && d >= 0 && d <= 7; }).length;
  const completed = source.length - open.length;

  const q = query.trim().toLowerCase();
  const matches = (t: ITask): boolean => {
    const d = daysFromToday(t.dueDate);
    switch (filter) {
      case 'all': return true;
      case 'open': return t.status !== 'Complete';
      case 'overdue': return t.status !== 'Complete' && d !== null && d < 0;
      case 'week': return t.status !== 'Complete' && d !== null && d >= 0 && d <= 7;
      default: return t.status === 'Complete';
    }
  };
  const shown = source.filter((t) => matches(t) && (!q || t.title.toLowerCase().indexOf(q) >= 0 || t.hireName.toLowerCase().indexOf(q) >= 0 || (t.assignedTo ? t.assignedTo.title.toLowerCase().indexOf(q) >= 0 : false)));

  // Group by hire, soonest-starting hire first.
  const groups: { key: string; name: string; start: string; process: ITask['process']; tasks: ITask[] }[] = [];
  shown.forEach((t) => {
    const key = String(t.hireId);
    let g = groups.filter((x) => x.key === key)[0];
    if (!g) {
      g = { key, name: t.hireName || 'Unknown hire', start: t.hireStartDate, process: t.process, tasks: [] };
      groups.push(g);
    }
    g.tasks.push(t);
  });
  groups.sort((a, b) => (a.start || '9999').localeCompare(b.start || '9999'));
  // Finished work reads best newest first.
  if (filter === 'done') groups.forEach((g) => g.tasks.sort((a, b) => (b.completedDate || '').localeCompare(a.completedDate || '')));

  return (
    <div className={styles.root}>
      <div className={styles.stats}>
        <div className={styles.stat}>
          <Text className={`${styles.statNumber} ${overdue > 0 ? styles.statOverdue : ''}`} block>{overdue}</Text>
          <Text className={styles.muted}>Overdue</Text>
        </div>
        <div className={styles.stat}>
          <Text className={styles.statNumber} block>{week}</Text>
          <Text className={styles.muted}>Due in the next 7 days</Text>
        </div>
        <div className={styles.stat}>
          <Text className={styles.statNumber} block>{open.length}</Text>
          <Text className={styles.muted}>Open</Text>
        </div>
        <div className={styles.stat}>
          <Text className={styles.statNumber} block>{completed}</Text>
          <Text className={styles.muted}>Completed</Text>
        </div>
      </div>

      {error && <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>}

      <div className={styles.toolbar}>
        <TabList size="small" selectedValue={filter} onTabSelect={(_e, d) => setFilter(d.value as Filter)}>
          <Tab value="open">Open</Tab>
          <Tab value="overdue">Overdue</Tab>
          <Tab value="week">Due this week</Tab>
          <Tab value="done">Completed</Tab>
          <Tab value="all">All</Tab>
        </TabList>
        <Input contentBefore={<Search20Regular />} placeholder="Search tasks" aria-label="Search tasks" value={query} onChange={(_e, d) => setQuery(d.value)} />
        {rights.isAdmin && (
          <Switch
            label="Show everyone's tasks"
            checked={everyone}
            onChange={(_e, d) => setEveryone(!!d.checked)}
          />
        )}
      </div>

      {loadingAll ? (
        <Spinner label="Loading everyone's tasks…" />
      ) : groups.length === 0 ? (
        <div className={styles.empty}>
          <CheckmarkCircle48Regular className={styles.emptyIcon} />
          <Text size={400} weight="semibold">
            {filter === 'done' ? 'Nothing completed yet' : source.length === 0 ? 'No tasks assigned to you' : 'You\'re all caught up'}
          </Text>
          <Text>
            {source.length === 0 ? 'When a new hire or departure is submitted, your tasks will appear here and you\'ll get an email.' : 'Nothing to show for this filter.'}
          </Text>
        </div>
      ) : (
        groups.slice(0, groupLimit).map((g) => (
          <div key={g.key} className={styles.group}>
            <div className={styles.groupHeader}>
              <Text size={400} weight="semibold">{g.name}</Text>
              {g.process === 'Offboarding' && <Badge appearance="tint" color="important" size="small">Offboarding</Badge>}
              {g.start && <Text size={200} className={styles.muted}>{g.process === 'Offboarding' ? 'Last day' : 'Starts'} {formatDate(g.start)}</Text>}
            </div>
            {g.tasks[0] && g.tasks[0].hireId > 0 && <HireDetails service={service} hireId={g.tasks[0].hireId} process={g.process} name={g.name} />}
            {g.tasks.slice(0, taskLimits[g.key] || TASKS_PAGE).map((t) => (
              <TaskCard
                key={t.id}
                task={t}
                showAssignee={everyone}
                busy={!!busy[t.id]}
                onToggle={(task, done) => void change(task, done ? 'Complete' : 'Not started')}
                onStart={(task) => void change(task, 'In progress')}
              />
            ))}
            {g.tasks.length > (taskLimits[g.key] || TASKS_PAGE) && (
              <div>
                <Button size="small" onClick={() => setTaskLimits({ ...taskLimits, [g.key]: (taskLimits[g.key] || TASKS_PAGE) + TASKS_PAGE })}>
                  Show more ({g.tasks.length - (taskLimits[g.key] || TASKS_PAGE)} left)
                </Button>
              </div>
            )}
          </div>
        ))
      )}
      {!loadingAll && groups.length > groupLimit && (
        <div><Button onClick={() => setGroupLimit(groupLimit + GROUPS_PAGE)}>Show more people ({groups.length - groupLimit} left)</Button></div>
      )}
    </div>
  );
};
