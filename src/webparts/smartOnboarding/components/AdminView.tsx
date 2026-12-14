import * as React from 'react';
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Link,
  MessageBar,
  MessageBarBody,
  Spinner,
  Tab,
  TabList,
  Text,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import { ISetupStatus, ProcessType } from '../models/types';
import { GROUP_SUBMITTERS, GROUP_TASK_OWNERS, OnboardingService } from '../services/OnboardingService';
import { FormFieldsEditor } from './FormFieldsEditor';
import { SetupPanel } from './SetupPanel';
import { TemplatesEditor } from './TemplatesEditor';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM },
  card: {
    display: 'flex',
    flexDirection: 'column',
    rowGap: tokens.spacingVerticalS,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalL, tokens.spacingHorizontalXL),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    boxShadow: tokens.shadow4,
  },
  table: { borderCollapse: 'collapse', width: '100%' },
  cell: { textAlign: 'left', ...shorthands.padding('6px', '10px'), ...shorthands.borderBottom('1px', 'solid', tokens.colorNeutralStroke2) },
  actions: { display: 'flex', flexWrap: 'wrap', columnGap: tokens.spacingHorizontalM, rowGap: tokens.spacingVerticalS, alignItems: 'center' },
  muted: { color: tokens.colorNeutralForeground3 },
});

type Section = 'templates' | 'form' | 'access';

export interface IAdminViewProps {
  service: OnboardingService;
  status: ISetupStatus;
  onSetupChanged: () => void;
}

const AccessPanel: React.FC<{ service: OnboardingService }> = ({ service }) => {
  const styles = useStyles();
  const [groups, setGroups] = React.useState<{ submitters: number; taskOwners: number; owners: number } | null>(null);
  const [message, setMessage] = React.useState<{ kind: 'success' | 'error' | 'warning'; text: string } | null>(null);
  const [busy, setBusy] = React.useState('');
  const [confirmReset, setConfirmReset] = React.useState(false);
  const [pendingReminders, setPendingReminders] = React.useState<{ people: number; tasks: number } | null>(null);

  React.useEffect(() => {
    service.getGroupIds().then(setGroups, (e: Error) => setMessage({ kind: 'error', text: e.message }));
  }, [service]);

  const previewReminders = async (): Promise<void> => {
    setBusy('reminders');
    setMessage(null);
    try {
      const p = await service.previewOverdueReminders();
      if (p.people === 0) setMessage({ kind: 'success', text: 'Nobody has overdue tasks right now.' });
      else setPendingReminders(p);
    } catch (e) {
      setMessage({ kind: 'error', text: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  const reminders = async (): Promise<void> => {
    setPendingReminders(null);
    setBusy('reminders');
    setMessage(null);
    try {
      const r = await service.sendOverdueReminders();
      const text = r.sent === 0 && r.warnings.length === 0
        ? 'Nobody has overdue tasks right now.'
        : `Reminders sent to ${r.sent} ${r.sent === 1 ? 'person' : 'people'}.${r.warnings.length ? '  ' + r.warnings.join('  ') : ''}`;
      setMessage({ kind: r.warnings.length ? 'warning' : 'success', text });
    } catch (e) {
      setMessage({ kind: 'error', text: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  const reset = async (): Promise<void> => {
    setConfirmReset(false);
    setBusy('reset');
    setMessage(null);
    try {
      await service.applyPermissions(true, () => undefined);
      await service.getRights(true);
      setMessage({ kind: 'success', text: 'List permissions were reset to the standard layout.' });
    } catch (e) {
      setMessage({ kind: 'error', text: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  const link = (id: number | undefined, label: string): React.ReactNode =>
    id ? <Link href={service.groupMembersUrl(id)} target="_blank" rel="noopener noreferrer">{label}</Link> : <Text className={styles.muted}>{label} (not created)</Text>;

  return (
    <div className={styles.root}>
      {message && <MessageBar intent={message.kind}><MessageBarBody>{message.text}</MessageBarBody></MessageBar>}

      <div className={styles.card}>
        <Text as="h3" size={400} weight="semibold">Who can do what</Text>
        <Text className={styles.muted}>
          Access is set on the four onboarding lists using two groups plus the site owners.  Add people to a group to give them that role.
        </Text>
        {!groups ? <Spinner size="tiny" /> : (
          <table className={styles.table}>
            <thead>
              <tr>
                <th className={styles.cell} scope="col">Group</th>
                <th className={styles.cell} scope="col">What they can do</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td className={styles.cell}>{link(groups.submitters, GROUP_SUBMITTERS)}</td>
                <td className={styles.cell}>Submit, edit and manage new hires and departures, and see everyone's tasks.  For HR and managers.</td>
              </tr>
              <tr>
                <td className={styles.cell}>{link(groups.taskOwners, GROUP_TASK_OWNERS)}</td>
                <td className={styles.cell}>Work their own tasks.  They can't open the Hires list, which holds personal details.  For IT, facilities and anyone who is assigned tasks.</td>
              </tr>
              <tr>
                <td className={styles.cell}>{link(groups.owners, 'Site owners')}</td>
                <td className={styles.cell}>Everything above, plus this Admin tab: templates, the forms and setup.</td>
              </tr>
            </tbody>
          </table>
        )}
        <Text size={200} className={styles.muted}>
          Everyone in these groups can open every task, so the "My tasks" filter is a convenience rather than a security boundary.
        </Text>
      </div>

      <div className={styles.card}>
        <Text as="h3" size={400} weight="semibold">Maintenance</Text>
        <div className={styles.actions}>
          <Button disabled={!!busy} icon={busy === 'reminders' ? <Spinner size="tiny" /> : undefined} onClick={() => void previewReminders()}>Email overdue reminders</Button>
          <Button disabled={!!busy} icon={busy === 'reset' ? <Spinner size="tiny" /> : undefined} onClick={() => setConfirmReset(true)}>Reset list permissions</Button>
          <Link href={service.listUrl('hires')} target="_blank" rel="noopener noreferrer">Open the Hires list</Link>
          <Link href={service.listUrl('tasks')} target="_blank" rel="noopener noreferrer">Open the Tasks list</Link>
        </div>
      </div>

      <Dialog open={!!pendingReminders} onOpenChange={(_e, d) => { if (!d.open) setPendingReminders(null); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Send overdue reminders?</DialogTitle>
            <DialogContent>
              {pendingReminders ? `${pendingReminders.people} ${pendingReminders.people === 1 ? 'person has' : 'people have'} ${pendingReminders.tasks} overdue ${pendingReminders.tasks === 1 ? 'task' : 'tasks'}.  Each will get one email listing theirs.` : ''}
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setPendingReminders(null)}>Cancel</Button>
              <Button appearance="primary" onClick={() => void reminders()}>Send</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      <Dialog open={confirmReset} onOpenChange={(_e, d) => { if (!d.open) setConfirmReset(false); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Reset list permissions?</DialogTitle>
            <DialogContent>
              This replaces the permissions on the four onboarding lists with the standard layout.  Any custom sharing you added to those lists will be removed.
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setConfirmReset(false)}>Cancel</Button>
              <Button appearance="primary" onClick={() => void reset()}>Reset</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
};

export const AdminView: React.FC<IAdminViewProps> = ({ service, status, onSetupChanged }) => {
  const styles = useStyles();
  const [section, setSection] = React.useState<Section>('templates');
  const [process, setProcess] = React.useState<ProcessType>('Onboarding');
  return (
    <div className={styles.root}>
      <TabList size="small" selectedValue={section} onTabSelect={(_e, d) => setSection(d.value as Section)}>
        <Tab value="templates">Task templates</Tab>
        <Tab value="form">Forms</Tab>
        <Tab value="access">Access and setup</Tab>
      </TabList>
      {section !== 'access' && (
        <TabList size="small" appearance="subtle" selectedValue={process} onTabSelect={(_e, d) => setProcess(d.value as ProcessType)} aria-label="Which process to edit">
          <Tab value="Onboarding">Onboarding</Tab>
          <Tab value="Offboarding">Offboarding</Tab>
        </TabList>
      )}
      {section === 'templates' && <TemplatesEditor service={service} process={process} />}
      {section === 'form' && <FormFieldsEditor service={service} process={process} />}
      {section === 'access' && (
        <>
          <AccessPanel service={service} />
          <SetupPanel service={service} status={status} onDone={onSetupChanged} />
        </>
      )}
    </div>
  );
};
