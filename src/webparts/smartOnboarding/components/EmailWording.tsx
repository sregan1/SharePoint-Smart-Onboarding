import * as React from 'react';
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Badge,
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Tab,
  TabList,
  Text,
  Textarea,
  makeStyles,
  tokens,
} from '@fluentui/react-components';
import { ProcessType } from '../models/types';
import { OnboardingService } from '../services/OnboardingService';
import { DEFAULT_EMAILS, EMAIL_TYPES, EmailType, IEmailTypeInfo, IEmailWording, ANSWER_PREFIX, ANSWER_TYPES, renderEmail, sampleValues, validateWording } from '../utils/emailTemplates';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalM, marginTop: tokens.spacingVerticalXL, maxWidth: '760px' },
  muted: { color: tokens.colorNeutralForeground3 },
  chips: { display: 'flex', flexWrap: 'wrap', gap: tokens.spacingHorizontalXS },
  row: { display: 'flex', columnGap: tokens.spacingHorizontalM, alignItems: 'center', flexWrap: 'wrap' },
  preview: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: tokens.spacingHorizontalM,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  panel: { display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalS, paddingBottom: tokens.spacingVerticalM },
});

type Note = { kind: 'success' | 'error'; text: string };

const EmailEditor: React.FC<{ service: OnboardingService; info: IEmailTypeInfo; process: ProcessType; onCustom: (custom: boolean) => void }> = ({ service, info, process, onCustom }) => {
  const styles = useStyles();
  const [loaded, setLoaded] = React.useState(false);
  const [custom, setCustom] = React.useState(false);
  const [subject, setSubject] = React.useState('');
  const [body, setBody] = React.useState('');
  const [busy, setBusy] = React.useState('');
  const [note, setNote] = React.useState<Note | null>(null);
  const [showPreview, setShowPreview] = React.useState(false);
  const [answers, setAnswers] = React.useState<{ fieldName: string; label: string }[]>([]);
  const bodyRef = React.useRef<HTMLTextAreaElement | null>(null);

  const apply = (w: IEmailWording, isCustom: boolean): void => { setSubject(w.subject); setBody(w.body); setCustom(isCustom); onCustom(isCustom); };

  React.useEffect(() => {
    setLoaded(false);
    setNote(null);
    service.getEmailWording(info.key, process).then(
      (r) => { apply(r.wording, r.custom); setLoaded(true); },
      () => { apply(DEFAULT_EMAILS[info.key][process], false); setLoaded(true); }
    );
  }, [service, info.key, process]);

  React.useEffect(() => {
    if (ANSWER_TYPES.indexOf(info.key) < 0) { setAnswers([]); return; }
    service.getAnswerFields(process).then((f) => setAnswers(f.map((x) => ({ fieldName: x.fieldName, label: x.label }))), () => setAnswers([]));
  }, [service, info.key, process]);

  const insert = (name: string): void => {
    const el = bodyRef.current;
    const token = '{' + name + '}';
    if (!el) { setBody(body + token); return; }
    const start = el.selectionStart ?? body.length;
    const end = el.selectionEnd ?? body.length;
    const next = body.substring(0, start) + token + body.substring(end);
    setBody(next);
    window.setTimeout(() => { el.focus(); el.setSelectionRange(start + token.length, start + token.length); }, 0);
  };

  const run = async (kind: string, fn: () => Promise<string>): Promise<void> => {
    setBusy(kind);
    setNote(null);
    try {
      setNote({ kind: 'success', text: await fn() });
    } catch (e) {
      setNote({ kind: 'error', text: (e as Error).message });
    } finally {
      setBusy('');
    }
  };

  const wording: IEmailWording = { subject, body };
  const same = (a: IEmailWording, b: IEmailWording): boolean => a.subject === b.subject && a.body === b.body;
  const isDefault = same(wording, DEFAULT_EMAILS[info.key][process]);

  const save = (): Promise<void> => run('save', async () => {
    // Wording identical to the built-in text is stored as "not customized".
    if (isDefault) { await service.resetEmailWording(info.key, process); onCustom(false); setCustom(false); return 'Saved.  This email uses the built-in wording.'; }
    await service.saveEmailWording(info.key, process, wording);
    setCustom(true);
    onCustom(true);
    return 'Saved.';
  });
  const reset = (): Promise<void> => run('reset', async () => {
    await service.resetEmailWording(info.key, process);
    apply(DEFAULT_EMAILS[info.key][process], false);
    return 'Back to the built-in wording.';
  });
  const test = (): Promise<void> => run('test', async () => {
    const r = await service.sendSampleEmail(info.key, process, wording);
    return `A test email with example values was sent to ${r.to}.`;
  });

  if (!loaded) return <Text className={styles.muted}>Loading…</Text>;

  const problem = validateWording(info.key, wording, answers.length > 0 ? answers.map((a) => a.fieldName) : undefined);
  const sample = sampleValues(info.key, process, answers);
  const preview = problem ? null : renderEmail(wording, sample.text, sample.blocks);

  return (
    <div className={styles.panel}>
      <Text className={styles.muted}>{info.when}</Text>
      {note && <MessageBar intent={note.kind}><MessageBarBody>{note.text}</MessageBarBody></MessageBar>}
      <Field label="Subject">
        <Input value={subject} onChange={(_e, d) => setSubject(d.value)} />
      </Field>
      <Field label="Message" hint="A blank line starts a new paragraph.  Choose a placeholder to insert it where your cursor is.">
        <Textarea ref={bodyRef} rows={9} value={body} onChange={(_e, d) => setBody(d.value)} />
      </Field>
      <div className={styles.chips} aria-label="Placeholders">
        {info.placeholders.map((p) => (
          <Button key={p.name} size="small" appearance="outline" title={p.help} onClick={() => insert(p.name)}>{`{${p.name}}`}</Button>
        ))}
      </div>
      {answers.length > 0 && (
        <>
          <Text size={200} className={styles.muted}>Answers from the form.  Each is filled in with what was entered for that question.{info.key !== 'announcement' ? '  Questions hidden from task assignees come out empty.' : ''}</Text>
          <div className={styles.chips} aria-label="Form answers">
            {answers.map((a) => (
              <Button key={a.fieldName} size="small" appearance="outline" title={`The answer to "${a.label}"`} onClick={() => insert(ANSWER_PREFIX + a.fieldName)}>{a.label}</Button>
            ))}
          </div>
        </>
      )}
      {problem && <Text className={styles.muted}>{problem}</Text>}
      <div className={styles.row}>
        <Button appearance="primary" disabled={busy !== '' || !!problem} onClick={() => void save()}>{busy === 'save' ? 'Saving…' : 'Save'}</Button>
        <Button disabled={busy !== '' || !!problem} onClick={() => void test()}>{busy === 'test' ? 'Sending…' : 'Send a test to me'}</Button>
        <Button appearance="subtle" onClick={() => setShowPreview(!showPreview)}>{showPreview ? 'Hide preview' : 'Preview'}</Button>
        <Button appearance="subtle" disabled={busy !== '' || (!custom && isDefault)} onClick={() => void reset()}>Reset to built-in wording</Button>
      </div>
      {showPreview && preview && (
        <div className={styles.preview} aria-label="Email preview">
          <Text weight="semibold" block>Subject: {preview.subject}</Text>
          <div dangerouslySetInnerHTML={{ __html: preview.html }} />
          <Text size={200} className={styles.muted} block>Shown with example values.</Text>
        </div>
      )}
    </div>
  );
};

/** Admin: edit the subject and message of every email the app sends, separately for each process. */
export const EmailWording: React.FC<{ service: OnboardingService }> = ({ service }) => {
  const styles = useStyles();
  const [process, setProcess] = React.useState<ProcessType>('Onboarding');
  const [customized, setCustomized] = React.useState<Record<string, boolean>>({});

  React.useEffect(() => {
    let live = true;
    Promise.all(EMAIL_TYPES.map((t) => service.getEmailWording(t.key as EmailType, process).then((r) => [t.key, r.custom] as [string, boolean], () => [t.key, false] as [string, boolean])))
      .then((pairs) => { if (live) { const m: Record<string, boolean> = {}; pairs.forEach(([k, v]) => { m[k] = v; }); setCustomized(m); } });
    return () => { live = false; };
  }, [service, process]);

  return (
    <div className={styles.root}>
      <Text as="h3" size={400} weight="semibold">Email wording</Text>
      <Text className={styles.muted}>
        Change what each email says.  Onboarding and Offboarding have their own wording.  Placeholders like {'{name}'} are filled in when the email is sent.
      </Text>
      <TabList size="small" appearance="subtle" selectedValue={process} onTabSelect={(_e, d) => setProcess(d.value as ProcessType)} aria-label="Which process to edit">
        <Tab value="Onboarding">Onboarding</Tab>
        <Tab value="Offboarding">Offboarding</Tab>
      </TabList>
      <Accordion collapsible>
        {EMAIL_TYPES.map((info) => (
          <AccordionItem key={info.key} value={info.key}>
            <AccordionHeader>
              {info.label}{customized[info.key] && <Badge appearance="tint" color="informative" size="small" style={{ marginLeft: 8 }}>Customized</Badge>}
            </AccordionHeader>
            <AccordionPanel>
              <EmailEditor service={service} info={info} process={process} onCustom={(c) => setCustomized((m) => (m[info.key] === c ? m : { ...m, [info.key]: c }))} />
            </AccordionPanel>
          </AccordionItem>
        ))}
      </Accordion>
    </div>
  );
};
