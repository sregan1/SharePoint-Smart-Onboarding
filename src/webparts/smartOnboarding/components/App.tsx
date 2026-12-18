import * as React from 'react';
import {
  Badge,
  Button,
  FluentProvider,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  RendererProvider,
  Spinner,
  Tab,
  Select,
  TabList,
  Text,
  createDOMRenderer,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import { PeopleAdd24Regular } from '@fluentui/react-icons';

import { IPerson, ISetupStatus, ITask, IUserRights } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { IBrandColors, buildTheme } from '../utils/theme';
import { MyTasksView } from './MyTasksView';
import { NewHireView } from './NewHireView';
import { HiresView } from './HiresView';
import { AdminView } from './AdminView';
import { SetupPanel } from './SetupPanel';
import { ILaunch, VIEW_AS_LABELS, ViewAs, effectiveRights } from '../utils/launch';

export type AppTab = 'tasks' | 'newHire' | 'hires' | 'admin';

let renderer: ReturnType<typeof createDOMRenderer> | undefined;
try {
  renderer = createDOMRenderer(document);
} catch (e) {
  console.error('[SmartOnboarding] createDOMRenderer failed:', e);
}

const useStyles = makeStyles({
  root: {
    display: 'flex',
    flexDirection: 'column',
    rowGap: tokens.spacingVerticalM,
    ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalM),
    backgroundColor: tokens.colorNeutralBackground2,
    color: tokens.colorNeutralForeground1,
    minHeight: '420px',
    boxSizing: 'border-box',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    columnGap: tokens.spacingHorizontalM,
    rowGap: tokens.spacingVerticalS,
    ...shorthands.padding(tokens.spacingVerticalM, tokens.spacingHorizontalL),
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow4,
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
  },
  logo: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: '40px',
    height: '40px',
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
  },
  titles: { flexGrow: 1, minWidth: '180px' },
  subtitle: { color: tokens.colorNeutralForeground3 },
  center: { display: 'flex', justifyContent: 'center', ...shorthands.padding(tokens.spacingVerticalXXL) },
  body: { minHeight: '300px' },
});

export interface IAppProps {
  service: OnboardingService;
  defaultTab: 'auto' | AppTab;
  brand: IBrandColors;
  isInverted: boolean;
  /** What the page address asked for (form only, a starting tab). */
  launch?: ILaunch;
}

interface IBoundaryState { error: Error | null }

class ErrorBoundary extends React.Component<{ children?: React.ReactNode }, IBoundaryState> {
  public state: IBoundaryState = { error: null };
  public static getDerivedStateFromError(error: Error): IBoundaryState {
    return { error };
  }
  public render(): React.ReactNode {
    if (this.state.error) {
      return (
        <MessageBar intent="error">
          <MessageBarBody>
            <MessageBarTitle>Smart Onboarding hit a problem</MessageBarTitle>
            {this.state.error.message}
          </MessageBarBody>
        </MessageBar>
      );
    }
    return this.props.children;
  }
}

type Phase = 'loading' | 'error' | 'ready';

const Shell: React.FC<IAppProps> = ({ service, defaultTab: configuredTab, launch }) => {
  const defaultTab = launch?.tab ?? configuredTab;
  const formOnly = !!launch?.formOnly;
  const styles = useStyles();
  const [phase, setPhase] = React.useState<Phase>('loading');
  const [error, setError] = React.useState('');
  const [status, setStatus] = React.useState<ISetupStatus | null>(null);
  const [actualRights, setRights] = React.useState<IUserRights | null>(null);
  const [viewAs, setViewAs] = React.useState<ViewAs>('actual');
  const rights = actualRights ? effectiveRights(actualRights, viewAs) : null;
  const [me, setMe] = React.useState<IPerson | null>(null);
  const [myTasks, setMyTasks] = React.useState<ITask[]>([]);
  const [tab, setTab] = React.useState<AppTab | null>(null);

  const load = React.useCallback(async (): Promise<void> => {
    setPhase('loading');
    try {
      const user = await service.getCurrentUser();
      const r = await service.getRights(true);
      // Only a site owner can open all four lists, so anyone else is checked against the ones they can.
      const st = await service.getSetupStatus(!r.isAdmin);
      let tasks: ITask[] = [];
      if (st.ready && r.canWorkTasks) tasks = await service.getTasks({ assignedToId: user.id });
      setStatus(st);
      setMe(user);
      setRights(r);
      setMyTasks(tasks);
      setPhase('ready');
    } catch (e) {
      setError((e as Error).message);
      setPhase('error');
    }
  }, [service]);

  React.useEffect(() => { void load(); }, [load]);

  const tabs: { key: AppTab; label: string }[] = [];
  if (rights && status?.ready && !formOnly) {
    if (rights.canWorkTasks) tabs.push({ key: 'tasks', label: 'My tasks' });
    if (rights.canSubmitHires) tabs.push({ key: 'newHire', label: 'New request' });
    if (rights.isAdmin) tabs.push({ key: 'hires', label: 'People' });
    if (rights.isAdmin) tabs.push({ key: 'admin', label: 'Admin' });
  }

  const openCount = myTasks.filter((t) => t.status !== 'Complete').length;
  const available = (k: AppTab): boolean => tabs.some((t) => t.key === k);
  let active: AppTab | null = tab && available(tab) ? tab : null;
  if (!active && tabs.length > 0) {
    if (defaultTab !== 'auto' && available(defaultTab)) active = defaultTab;
    else if (available('tasks') && openCount > 0) active = 'tasks';
    else if (available('newHire')) active = 'newHire';
    else active = tabs[0].key;
  }

  const refreshTasks = React.useCallback(async (): Promise<void> => {
    if (!me || !actualRights?.canWorkTasks) return;
    setMyTasks(await service.getTasks({ assignedToId: me.id }));
  }, [service, me, actualRights]);

  let content: React.ReactNode;
  if (phase === 'loading') {
    content = <div className={styles.center}><Spinner label="Loading Smart Onboarding…" /></div>;
  } else if (phase === 'error') {
    content = (
      <MessageBar intent="error">
        <MessageBarBody>
          <MessageBarTitle>Couldn't load Smart Onboarding</MessageBarTitle>
          {error}
        </MessageBarBody>
        <Button onClick={() => void load()}>Try again</Button>
      </MessageBar>
    );
  } else if (status && !status.ready) {
    content = actualRights?.isAdmin ? (
      <SetupPanel service={service} status={status} onDone={() => void load()} firstRun />
    ) : (
      <MessageBar intent="warning">
        <MessageBarBody>
          <MessageBarTitle>Onboarding isn't set up on this site yet</MessageBarTitle>
          A site owner needs to open this page once and run the setup.
          {status.lists.filter((l) => !l.exists || l.missingColumns.length > 0).map((l) => (
            <div key={l.key}>
              {l.title}: {!l.exists ? 'missing, or your account can\'t open it' : `missing ${l.missingColumns.length} ${l.missingColumns.length === 1 ? 'column' : 'columns'} (${l.missingColumns.join(', ')})`}
            </div>
          ))}
        </MessageBarBody>
      </MessageBar>
    );
  } else if (formOnly && rights) {
    content = rights.canSubmitHires ? (
      <NewHireView service={service} lockedProcess={launch?.process} formOnly rights={rights} onViewHires={() => undefined} onChanged={() => undefined} />
    ) : (
      <MessageBar intent="info">
        <MessageBarBody>
          <MessageBarTitle>You can't submit requests yet</MessageBarTitle>
          Ask a site owner to add you to the Onboarding Submitters group.
        </MessageBarBody>
      </MessageBar>
    );
  } else if (!active || !rights || !me) {
    content = (
      <MessageBar intent="info">
        <MessageBarBody>
          <MessageBarTitle>You don't have access to onboarding yet</MessageBarTitle>
          Ask a site owner to add you to the Onboarding Submitters or Onboarding Task Assignees group.
        </MessageBarBody>
      </MessageBar>
    );
  } else {
    content = (
      <div className={styles.body}>
        {active === 'tasks' && (
          <MyTasksView service={service} me={me} rights={rights} tasks={myTasks} onChanged={setMyTasks} onReload={refreshTasks} />
        )}
        {active === 'newHire' && <NewHireView service={service} rights={rights} onViewHires={() => setTab('hires')} onChanged={() => void refreshTasks()} />}
        {active === 'hires' && <HiresView service={service} rights={rights} />}
        {active === 'admin' && <AdminView service={service} status={status!} onSetupChanged={() => void load()} />}
      </div>
    );
  }

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.logo} aria-hidden="true"><PeopleAdd24Regular /></div>
        <div className={styles.titles}>
          <Text as="h2" size={500} weight="semibold" block>Smart Onboarding</Text>
          <Text size={200} className={styles.subtitle} block>Submit new hires and departures, and keep every task on track.</Text>
        </div>
        {actualRights?.isAdmin && !formOnly && status?.ready && (
          <Select aria-label="View as" value={viewAs} onChange={(_e, d) => { setViewAs(d.value as ViewAs); setTab(null); }} style={{ minWidth: 150 }}>
            {(Object.keys(VIEW_AS_LABELS) as ViewAs[]).map((k) => <option key={k} value={k}>{k === 'actual' ? 'View as: ' + VIEW_AS_LABELS[k] : VIEW_AS_LABELS[k]}</option>)}
          </Select>
        )}
        {tabs.length > 0 && (
          <TabList selectedValue={active ?? undefined} onTabSelect={(_e, d) => setTab(d.value as AppTab)}>
            {tabs.map((t) => (
              <Tab key={t.key} value={t.key}>
                {t.label}
                {t.key === 'tasks' && openCount > 0 && (
                  <>{' '}<Badge appearance="filled" size="small" color="brand">{openCount}</Badge></>
                )}
              </Tab>
            ))}
          </TabList>
        )}
      </div>
      {viewAs !== 'actual' && actualRights?.isAdmin && !formOnly && (
        <MessageBar intent="warning">
          <MessageBarBody>
            <MessageBarTitle>Previewing as {VIEW_AS_LABELS[viewAs].toLowerCase()}</MessageBarTitle>
            Only the screens change.  You are still a site owner, so what you do here, and the data you see, use your real access.
          </MessageBarBody>
          <Button onClick={() => setViewAs('actual')}>Stop previewing</Button>
        </MessageBar>
      )}
      {content}
    </div>
  );
};

export const App: React.FC<IAppProps> = (props) => {
  const inner = (
    <FluentProvider theme={buildTheme(props.brand, props.isInverted)} style={{ background: 'transparent' }}>
      <ErrorBoundary>
        <Shell {...props} />
      </ErrorBoundary>
    </FluentProvider>
  );
  return renderer ? <RendererProvider renderer={renderer} targetDocument={document}>{inner}</RendererProvider> : inner;
};
