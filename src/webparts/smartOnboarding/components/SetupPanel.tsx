import * as React from 'react';
import {
  Button,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Spinner,
  Text,
  makeStyles,
  shorthands,
  tokens,
} from '@fluentui/react-components';
import { CheckmarkCircle20Filled, ErrorCircle20Filled, Warning20Filled } from '@fluentui/react-icons';
import { ISetupStatus } from '../models/types';
import { GROUP_SUBMITTERS, GROUP_TASK_OWNERS, OnboardingService } from '../services/OnboardingService';

const useStyles = makeStyles({
  card: {
    display: 'flex',
    flexDirection: 'column',
    rowGap: tokens.spacingVerticalM,
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.padding(tokens.spacingVerticalL, tokens.spacingHorizontalXL),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    boxShadow: tokens.shadow4,
  },
  list: { listStyleType: 'none', ...shorthands.margin('0'), ...shorthands.padding('0'), display: 'flex', flexDirection: 'column', rowGap: tokens.spacingVerticalXS },
  item: { display: 'flex', alignItems: 'center', columnGap: tokens.spacingHorizontalS },
  ok: { color: tokens.colorPaletteGreenForeground1 },
  bad: { color: tokens.colorPaletteRedForeground1 },
  warn: { color: tokens.colorPaletteDarkOrangeForeground1 },
  muted: { color: tokens.colorNeutralForeground3 },
  log: { ...shorthands.margin('0'), ...shorthands.padding('0'), listStyleType: 'none', maxHeight: '160px', overflowY: 'auto', color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  actions: { display: 'flex', alignItems: 'center', columnGap: tokens.spacingHorizontalM },
});

export interface ISetupPanelProps {
  service: OnboardingService;
  status: ISetupStatus;
  onDone: () => void;
  firstRun?: boolean;
}

export const SetupPanel: React.FC<ISetupPanelProps> = ({ service, status, onDone, firstRun }) => {
  const styles = useStyles();
  const [running, setRunning] = React.useState(false);
  const [steps, setSteps] = React.useState<string[]>([]);
  const [error, setError] = React.useState('');

  const run = async (): Promise<void> => {
    setRunning(true);
    setError('');
    setSteps([]);
    try {
      await service.runSetup((m) => setSteps((s) => s.concat([m])));
      onDone();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setRunning(false);
    }
  };

  return (
    <div className={styles.card}>
      <Text as="h3" size={500} weight="semibold">{firstRun ? 'Set up Smart Onboarding' : 'Setup status'}</Text>
      {firstRun && (
        <Text>
          Smart Onboarding keeps everything in four lists on this site.  Setup creates them, adds starter new hire and departure forms and creates
          two permission groups ("{GROUP_SUBMITTERS}" and "{GROUP_TASK_OWNERS}").  It only needs to run once, and is safe to run again.
        </Text>
      )}
      {!firstRun && (status.ready ? (
        <MessageBar intent="success">
          <MessageBarBody>
            <MessageBarTitle>Everything looks good</MessageBarTitle>
            All four lists and their columns are in place.  No update is needed, so you don't need to run setup again.
          </MessageBarBody>
        </MessageBar>
      ) : (
        <MessageBar intent="warning">
          <MessageBarBody>
            <MessageBarTitle>An update is needed</MessageBarTitle>
            Some lists or columns are missing.  Choose <b>Finish setup</b> below to add them.
          </MessageBarBody>
        </MessageBar>
      ))}
      <ul className={styles.list}>
        {status.lists.map((l) => (
          <li key={l.key} className={styles.item}>
            {!l.exists ? <ErrorCircle20Filled className={styles.bad} /> : l.missingColumns.length > 0 ? <Warning20Filled className={styles.warn} /> : <CheckmarkCircle20Filled className={styles.ok} />}
            <Text>{l.title}</Text>
            <Text size={200} className={styles.muted}>
              {!l.exists ? 'Not created' : l.missingColumns.length > 0 ? `Missing columns: ${l.missingColumns.join(', ')}` : 'Ready'}
            </Text>
          </li>
        ))}
      </ul>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>
            <MessageBarTitle>Setup stopped</MessageBarTitle>
            {error}  Running setup again continues where it left off.
          </MessageBarBody>
        </MessageBar>
      )}
      {steps.length > 0 && (
        <ul className={styles.log} aria-live="polite">
          {steps.map((s, i) => <li key={i}>{s}</li>)}
        </ul>
      )}
      <div className={styles.actions}>
        <Button appearance="primary" disabled={running} icon={running ? <Spinner size="tiny" /> : undefined} onClick={() => void run()}>
          {status.ready ? 'Repair setup' : firstRun ? 'Set up now' : 'Finish setup'}
        </Button>
        {!firstRun && status.ready && <Text size={200} className={styles.muted}>Only needed if something above is missing.  It re-creates anything that is missing and leaves existing data and permissions alone.</Text>}
      </div>
    </div>
  );
};
