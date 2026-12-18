import * as React from 'react';
import { Button, Checkbox, Field, MessageBar, MessageBarBody, Spinner, Text, Textarea, makeStyles, tokens } from '@fluentui/react-components';
import { PROCESS_INFO, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { invalidEmails, parseEmails } from '../utils/email';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM, maxWidth: '640px' },
  muted: { color: tokens.colorNeutralForeground3 },
});

export interface IAnnouncementEditorProps {
  service: OnboardingService;
  process: ProcessType;
}

/** Admin: who is emailed (once, with no tasks attached) whenever a request is submitted. */
export const AnnouncementEditor: React.FC<IAnnouncementEditorProps> = ({ service, process }) => {
  const styles = useStyles();
  const info = PROCESS_INFO[process];
  const [loaded, setLoaded] = React.useState(false);
  const [to, setTo] = React.useState('');
  const [full, setFull] = React.useState(false);
  const [error, setError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [saving, setSaving] = React.useState(false);

  React.useEffect(() => {
    setLoaded(false);
    setNotice('');
    setError('');
    service.getAnnouncement(process).then(
      (a) => { setTo(a.to.split('; ').join('\n')); setFull(a.fullDetails); setLoaded(true); },
      (e: Error) => { setError(e.message); setLoaded(true); }
    );
  }, [service, process]);

  const save = async (): Promise<void> => {
    setError('');
    setNotice('');
    const bad = invalidEmails(to);
    if (bad.length > 0) { setError(`These don't look like email addresses: ${bad.join(', ')}`); return; }
    setSaving(true);
    try {
      await service.saveAnnouncement(process, to, full);
      setTo(parseEmails(to).join('\n'));
      setNotice(parseEmails(to).length === 0 ? 'Announcements are off.' : 'Saved.');
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setSaving(false);
    }
  };

  if (!loaded) return <Spinner label="Loading…" />;

  return (
    <div className={styles.root}>
      <Text className={styles.muted}>
        These addresses get one email whenever a {info.person} is submitted, to make them aware of it.  No tasks are attached and nobody has to act on it.
        Use a mail-enabled address such as a distribution list, Microsoft 365 group or shared mailbox.  Leave it empty to send no announcement.
      </Text>
      {error && <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>}
      {notice && <MessageBar intent="success"><MessageBarBody>{notice}</MessageBarBody></MessageBar>}
      <Field label={`Announce every ${info.person} to`} hint="One address per line, or separated by semicolons.">
        <Textarea rows={4} value={to} placeholder="new-hire-team@company.com" onChange={(_e, d) => setTo(d.value)} />
      </Field>
      <Checkbox
        checked={full}
        onChange={(_e, d) => setFull(!!d.checked)}
        label="Include every answer on the form (may include personal details such as a personal email address)"
      />
      <Text size={200} className={styles.muted}>
        {full ? 'The email lists every answer.' : 'The email shows the name, the date, and the job title, department and manager when the form has them.'}
      </Text>
      <div>
        <Button appearance="primary" disabled={saving} onClick={() => void save()}>{saving ? 'Saving…' : 'Save'}</Button>
      </div>
    </div>
  );
};
