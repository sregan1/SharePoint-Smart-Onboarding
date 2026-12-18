import * as React from 'react';
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Input,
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
import { AnnouncementEditor } from './AnnouncementEditor';
import { AssigneeVisibility } from './AssigneeVisibility';
import { EmailSettings } from './EmailSettings';
import { EmailWording } from './EmailWording';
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

type Section = 'templates' | 'form' | 'announce' | 'email' | 'access';

export interface IAdminViewProps {
  service: OnboardingService;
  status: ISetupStatus;
  onSetupChanged: () => void;
}

const AccessPanel: React.FC<{ service: OnboardingService }> = ({ service }) => {
  const styles = useStyles();
  const [groups, setGroups] = React.useState<{ submitters: number; taskOwners: number; owners: number } | null>(null);
  const [message, setMessage] = React.useState<{ kind: 'success' | 'error' | 'warning' | 'info'; text: string; details?: string } | null>(null);
  const [busy, setBusy] = React.useState('');
  const [confirmReset, setConfirmReset] = React.useState(false);
  const [listUrls, setListUrls] = React.useState<{ hires: string; tasks: string }>({ hires: service.listUrl('hires'), tasks: service.listUrl('tasks') });
  const [pendingReminders, setPendingReminders] = React.useState<{ people: number; tasks: number; recipients: { name: string; email: string; tasks: number }[] } | null>(null);

  React.useEffect(() => {
    void Promise.all([service.getListUrl('hires'), service.getListUrl('tasks')]).then(([hires, tasks]) => setListUrls({ hires, tasks }));
  }, [service]);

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
      if (r.blocked) {
        setMessage({ kind: 'info', text: r.sent > 0 ? `Reminders sent to ${r.sent} ${r.sent === 1 ? 'person' : 'people'}, then email stopped working.` : 'Reminders were not sent.  Email could not go out from this account.', details: r.blocked });
        return;
      }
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
      {message && (
        <MessageBar intent={message.kind}>
          <MessageBarBody>
            {message.text}
            {message.details && (
              <details style={{ marginTop: 4 }}>
                <summary style={{ cursor: 'pointer' }}>Show details</summary>
                {message.details}
              </details>
            )}
          </MessageBarBody>
        </MessageBar>
      )}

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
                <td className={styles.cell}>Submit new hires and departures using the New request form.  They see no other tab.  For HR and managers who only need to submit.</td>
              </tr>
              <tr>
                <td className={styles.cell}>{link(groups.taskOwners, GROUP_TASK_OWNERS)}</td>
                <td className={styles.cell}>Work their assigned tasks in My tasks, and open a request's details (the answers on its form).  Admin → Forms can hide some answers from them.  For IT, facilities and anyone who is assigned tasks.</td>
              </tr>
              <tr>
                <td className={styles.cell}>{link(groups.owners, 'Site owners')}</td>
                <td className={styles.cell}>Everything above, plus the People tab (view, edit and delete requests) and this Admin tab: default tasks, the forms and setup.</td>
              </tr>
            </tbody>
          </table>
        )}
        <Text size={200} className={styles.muted}>
          Anyone in either group can open every task, so the "My tasks" filter is a convenience rather than a security boundary.
        </Text>
      </div>

      <div className={styles.card}>
        <Text as="h3" size={400} weight="semibold">Form links</Text>
        <Text className={styles.muted}>
          Share a link that opens only the request form, with no tabs.  People still need to be in the Onboarding Submitters group.
        </Text>
        {([['Either form', undefined], ['New hire form', 'Onboarding'], ['Departure form', 'Offboarding']] as [string, ProcessType | undefined][]).map(([label, proc]) => {
          const url = service.formUrl(proc);
          return (
            <div key={label} style={{ display: 'flex', alignItems: 'center', columnGap: tokens.spacingHorizontalS }}>
              <Text style={{ minWidth: 120 }}>{label}</Text>
              <Input readOnly value={url} aria-label={`${label} link`} style={{ flexGrow: 1 }} onFocus={(e) => e.currentTarget.select()} />
              <Button size="small" onClick={() => {
                const done = (): void => setMessage({ kind: 'success', text: `${label} link copied.` });
                if (navigator.clipboard && navigator.clipboard.writeText) void navigator.clipboard.writeText(url).then(done, () => setMessage({ kind: 'warning', text: 'Copy the link from the box.' }));
                else setMessage({ kind: 'warning', text: 'Copy the link from the box.' });
              }}>Copy</Button>
            </div>
          );
        })}
      </div>

      <div className={styles.card}>
        <Text as="h3" size={400} weight="semibold">Maintenance</Text>
        <div className={styles.actions}>
          <Button disabled={!!busy} icon={busy === 'reminders' ? <Spinner size="tiny" /> : undefined} onClick={() => void previewReminders()}>Email overdue reminders</Button>
          <Button disabled={!!busy} icon={busy === 'reset' ? <Spinner size="tiny" /> : undefined} onClick={() => setConfirmReset(true)}>Reset list permissions</Button>
          <Link href={listUrls.hires} target="_blank" rel="noopener noreferrer">Open the Hires list</Link>
          <Link href={listUrls.tasks} target="_blank" rel="noopener noreferrer">Open the Tasks list</Link>
        </div>
      </div>

      <Dialog open={!!pendingReminders} onOpenChange={(_e, d) => { if (!d.open) setPendingReminders(null); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Email overdue reminders?</DialogTitle>
            <DialogContent>
              {pendingReminders && (
                <div style={{ display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalS }}>
                  <Text>
                    This sends one email to each person below, listing their overdue tasks.  Each email links back to this page.
                    {' '}Nothing else changes.  A task is only reminded about once a day, so pressing this twice won't send the same reminder again.
                  </Text>
                  <Text weight="semibold">
                    {pendingReminders.people} {pendingReminders.people === 1 ? 'person' : 'people'}, {pendingReminders.tasks} overdue {pendingReminders.tasks === 1 ? 'task' : 'tasks'}
                  </Text>
                  <ul style={{ margin: 0, paddingLeft: tokens.spacingHorizontalXXL, maxHeight: '200px', overflowY: 'auto' }}>
                    {pendingReminders.recipients.map((r) => (
                      <li key={r.name + r.email}>
                        {r.name} ({r.tasks} {r.tasks === 1 ? 'task' : 'tasks'}){r.email ? '' : ' - no email address, will be skipped'}
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setPendingReminders(null)}>Cancel</Button>
              <Button appearance="primary" onClick={() => void reminders()}>Send reminders</Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      <Dialog open={confirmReset} onOpenChange={(_e, d) => { if (!d.open) setConfirmReset(false); }}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Reset list permissions?</DialogTitle>
            <DialogContent>
              <p style={{ marginTop: 0 }}>Use this only if someone can't get into the app, or sees more than they should.</p>
              <p>It sets each of the four onboarding lists back to: site owners have full control, Onboarding Submitters can add and edit hires and tasks, and Onboarding Task Assignees can update tasks and read hires.</p>
              <p style={{ marginBottom: 0 }}>Nobody is removed from the Onboarding groups.  If you shared one of these lists directly with a person or another group, that sharing is removed.  The user guide has the full table.</p>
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
        <Tab value="templates">Default tasks</Tab>
        <Tab value="form">Forms</Tab>
        <Tab value="announce">Announcements</Tab>
        <Tab value="email">Email</Tab>
        <Tab value="access">Access and setup</Tab>
      </TabList>
      {section !== 'access' && section !== 'email' && (
        <TabList size="small" appearance="subtle" selectedValue={process} onTabSelect={(_e, d) => setProcess(d.value as ProcessType)} aria-label="Which process to edit">
          <Tab value="Onboarding">Onboarding</Tab>
          <Tab value="Offboarding">Offboarding</Tab>
        </TabList>
      )}
      {section === 'templates' && <TemplatesEditor service={service} process={process} />}
      {section === 'form' && (
        <>
          <FormFieldsEditor service={service} process={process} />
          <AssigneeVisibility service={service} process={process} />
        </>
      )}
      {section === 'announce' && <AnnouncementEditor service={service} process={process} />}
      {section === 'email' && (
        <>
          <EmailSettings service={service} />
          <EmailWording service={service} />
        </>
      )}
      {section === 'access' && (
        <>
          <AccessPanel service={service} />
          <SetupPanel service={service} status={status} onDone={onSetupChanged} />
        </>
      )}
    </div>
  );
};
