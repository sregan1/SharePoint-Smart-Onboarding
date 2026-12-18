import * as React from 'react';
import { Button, Checkbox, MessageBar, MessageBarBody, Spinner, Text, makeStyles, tokens } from '@fluentui/react-components';
import { IFormField, ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalS, marginTop: tokens.spacingVerticalXL, maxWidth: '640px' },
  muted: { color: tokens.colorNeutralForeground3 },
});

/** Admin: which answers a task assignee sees when they open the details of a request. */
export const AssigneeVisibility: React.FC<{ service: OnboardingService; process: ProcessType }> = ({ service, process }) => {
  const styles = useStyles();
  const [fields, setFields] = React.useState<IFormField[] | null>(null);
  const [hidden, setHidden] = React.useState<string[]>([]);
  const [msg, setMsg] = React.useState<{ kind: 'success' | 'error'; text: string } | null>(null);
  const [saving, setSaving] = React.useState(false);

  React.useEffect(() => {
    setFields(null);
    setMsg(null);
    Promise.all([service.getFormFields(false, process), service.getAssigneeHidden(process)]).then(
      ([f, h]) => { setFields(f.filter((x) => x.fieldName !== 'Title')); setHidden(h); },
      (e: Error) => { setFields([]); setMsg({ kind: 'error', text: e.message }); }
    );
  }, [service, process]);

  const save = async (): Promise<void> => {
    setSaving(true);
    setMsg(null);
    try {
      await service.saveAssigneeHidden(process, hidden);
      setMsg({ kind: 'success', text: 'Saved.' });
    } catch (e) {
      setMsg({ kind: 'error', text: (e as Error).message });
    } finally {
      setSaving(false);
    }
  };

  if (!fields) return <Spinner label="Loading…" />;

  return (
    <div className={styles.root}>
      <Text as="h3" size={400} weight="semibold">What task assignees can see</Text>
      <Text className={styles.muted}>
        Task assignees can open the details of a request from My tasks.  Untick a question to hide its answer there.
        This only limits what the app shows.  Assignees can read the Onboarding Hires list in SharePoint, so do not rely on it to protect sensitive information.
      </Text>
      {msg && <MessageBar intent={msg.kind}><MessageBarBody>{msg.text}</MessageBarBody></MessageBar>}
      {fields.map((f) => (
        <Checkbox
          key={f.fieldName}
          label={f.label}
          checked={hidden.indexOf(f.fieldName) < 0}
          onChange={(_e, d) => setHidden(d.checked ? hidden.filter((n) => n !== f.fieldName) : hidden.concat(f.fieldName))}
        />
      ))}
      <div><Button appearance="primary" disabled={saving} onClick={() => void save()}>{saving ? 'Saving…' : 'Save'}</Button></div>
    </div>
  );
};
