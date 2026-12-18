import * as React from 'react';
import { Button, Field, Input, MessageBar, MessageBarBody, Spinner, Text, makeStyles, tokens } from '@fluentui/react-components';
import { OnboardingService } from '../services/OnboardingService';
import { invalidEmails, parseEmails } from '../utils/email';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM, maxWidth: '640px' },
  muted: { color: tokens.colorNeutralForeground3 },
  row: { display: 'flex', columnGap: tokens.spacingHorizontalM, alignItems: 'center' },
});

type Note = { kind: 'success' | 'error' | 'info'; text: string; details?: string };

/** Admin: where emails come from, and a button to prove they work. */
export const EmailSettings: React.FC<{ service: OnboardingService }> = ({ service }) => {
  const styles = useStyles();
  const [loaded, setLoaded] = React.useState(false);
  const [mailbox, setMailbox] = React.useState('');
  const [saved, setSaved] = React.useState('');
  const [busy, setBusy] = React.useState<'' | 'save' | 'test'>('');
  const [note, setNote] = React.useState<Note | null>(null);

  React.useEffect(() => {
    service.getSenderMailbox().then(
      (m) => { setMailbox(m); setSaved(m); setLoaded(true); },
      (e: Error) => { setNote({ kind: 'error', text: e.message }); setLoaded(true); }
    );
  }, [service]);

  const save = async (): Promise<void> => {
    setNote(null);
    const value = mailbox.trim();
    if (value && (parseEmails(value).length !== 1 || invalidEmails(value).length > 0)) {
      setNote({ kind: 'error', text: 'Enter a single email address, or leave it empty.' });
      return;
    }
    setBusy('save');
    try {
      await service.saveSenderMailbox(value);
      setSaved(value);
      setNote({ kind: 'success', text: value ? `Emails will be sent from ${value}.  Choose "Send a test email" to check it.` : 'Emails will be sent as the person who triggers them.' });
    } catch (e) {
      setNote({ kind: 'error', text: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  const test = async (): Promise<void> => {
    setNote(null);
    setBusy('test');
    try {
      const r = await service.sendTestEmail();
      setNote({ kind: 'success', text: `A test email was sent to ${r.to}, from ${r.from === 'you' ? 'you' : r.from}.  Check your inbox.` });
    } catch (e) {
      setNote({ kind: 'error', text: 'The test email could not be sent.', details: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  if (!loaded) return <Spinner label="Loading…" />;

  return (
    <div className={styles.root}>
      <Text className={styles.muted}>
        Emails are sent through Microsoft Graph, as the person who triggered them: the submitter for assignment emails, an admin for reminders.
        A tenant admin must approve <b>Microsoft Graph, Mail.Send</b> once in SharePoint admin center &gt; Advanced &gt; API access.
      </Text>
      {note && (
        <MessageBar intent={note.kind}>
          <MessageBarBody>
            {note.text}
            {note.details && (
              <details style={{ marginTop: 4 }}>
                <summary style={{ cursor: 'pointer' }}>Show details</summary>
                {note.details}
              </details>
            )}
          </MessageBarBody>
        </MessageBar>
      )}
      <Field
        label="Send from a shared mailbox (optional)"
        hint="Leave empty to send as the person who triggered the email.  A shared mailbox needs Microsoft Graph, Mail.Send.Shared approved in API access, and Send As permission on the mailbox for everyone who submits requests and for site owners.  Exchange needs a mail-enabled group for that, so use a mail-enabled security group or Microsoft 365 group with the same people as Onboarding Submitters."
      >
        <Input value={mailbox} placeholder="onboarding@company.com" onChange={(_e, d) => setMailbox(d.value)} />
      </Field>
      <div className={styles.row}>
        <Button appearance="primary" disabled={busy !== '' || mailbox.trim() === saved} onClick={() => void save()}>{busy === 'save' ? 'Saving…' : 'Save'}</Button>
        <Button disabled={busy !== '' || mailbox.trim() !== saved} onClick={() => void test()}>{busy === 'test' ? 'Sending…' : 'Send a test email to me'}</Button>
      </div>
      {mailbox.trim() !== saved && <Text size={200} className={styles.muted}>Save your change before sending a test.</Text>}
    </div>
  );
};
