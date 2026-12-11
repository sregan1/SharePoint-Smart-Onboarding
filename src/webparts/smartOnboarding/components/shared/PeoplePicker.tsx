import * as React from 'react';
import {
  Avatar,
  Button,
  Input,
  Spinner,
  Text,
  makeStyles,
  tokens,
  shorthands,
} from '@fluentui/react-components';
import { Dismiss16Regular } from '@fluentui/react-icons';
import { IPerson } from '../../models/types';
import { OnboardingService } from '../../services/OnboardingService';

const useStyles = makeStyles({
  root: { position: 'relative', width: '100%' },
  chip: {
    display: 'flex',
    alignItems: 'center',
    columnGap: tokens.spacingHorizontalS,
    ...shorthands.padding('4px', '4px', '4px', '8px'),
    ...shorthands.border('1px', 'solid', tokens.colorNeutralStroke1),
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    backgroundColor: tokens.colorNeutralBackground1,
    minHeight: '32px',
  },
  chipText: { flexGrow: 1, minWidth: 0 },
  list: {
    position: 'absolute',
    zIndex: 10,
    left: 0,
    right: 0,
    top: '100%',
    marginTop: '2px',
    maxHeight: '260px',
    overflowY: 'auto',
    backgroundColor: tokens.colorNeutralBackground1,
    ...shorthands.border('1px', 'solid', tokens.colorNeutralStroke1),
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    boxShadow: tokens.shadow16,
  },
  option: {
    display: 'flex',
    alignItems: 'center',
    columnGap: tokens.spacingHorizontalS,
    width: '100%',
    ...shorthands.padding('6px', '10px'),
    ...shorthands.border('0'),
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground1,
    textAlign: 'left',
    cursor: 'pointer',
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
    ':focus-visible': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  secondary: { color: tokens.colorNeutralForeground3 },
  hint: { ...shorthands.padding('8px', '10px'), color: tokens.colorNeutralForeground3 },
});

export interface IPeoplePickerProps {
  service: OnboardingService;
  value: IPerson | null;
  onChange: (person: IPerson | null) => void;
  placeholder?: string;
  disabled?: boolean;
  ariaLabel?: string;
  id?: string;
}

/** Search-as-you-type picker for one person.  The chosen person carries a login name until saved. */
export const PeoplePicker: React.FC<IPeoplePickerProps> = ({ service, value, onChange, placeholder, disabled, ariaLabel, id }) => {
  const styles = useStyles();
  const [query, setQuery] = React.useState('');
  const [results, setResults] = React.useState<IPerson[]>([]);
  const [busy, setBusy] = React.useState(false);
  const [open, setOpen] = React.useState(false);
  const [error, setError] = React.useState('');
  const seq = React.useRef(0);
  const rootRef = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    const trimmed = query.trim();
    if (trimmed.length < 2) {
      setResults([]);
      setBusy(false);
      return;
    }
    const mine = ++seq.current;
    setBusy(true);
    const timer = window.setTimeout(() => {
      service.searchPeople(trimmed).then(
        (found) => {
          if (mine !== seq.current) return;
          setResults(found);
          setError('');
          setBusy(false);
        },
        (e: Error) => {
          if (mine !== seq.current) return;
          setError(e.message);
          setBusy(false);
        }
      );
    }, 250);
    return () => window.clearTimeout(timer);
  }, [query, service]);

  React.useEffect(() => {
    const onDown = (e: MouseEvent): void => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, []);

  if (value) {
    return (
      <div className={styles.root}>
        <div className={styles.chip}>
          <Avatar name={value.title} size={24} />
          <Text className={styles.chipText} truncate wrap={false}>{value.title}</Text>
          {!disabled && (
            <Button
              appearance="subtle"
              size="small"
              icon={<Dismiss16Regular />}
              aria-label={`Remove ${value.title}`}
              onClick={() => { onChange(null); setQuery(''); }}
            />
          )}
        </div>
      </div>
    );
  }

  return (
    <div className={styles.root} ref={rootRef}>
      <Input
        id={id}
        style={{ width: '100%' }}
        value={query}
        disabled={disabled}
        placeholder={placeholder || 'Search by name or email'}
        aria-label={ariaLabel}
        contentAfter={busy ? <Spinner size="extra-tiny" /> : undefined}
        onChange={(_e, d) => { setQuery(d.value); setOpen(true); }}
        onFocus={() => setOpen(true)}
        onKeyDown={(e) => { if (e.key === 'Escape') setOpen(false); }}
      />
      {open && query.trim().length >= 2 && !busy && (
        <div className={styles.list} role="listbox">
          {error && <div className={styles.hint}>{error}</div>}
          {!error && results.length === 0 && <div className={styles.hint}>No matching people.</div>}
          {results.map((p, i) => (
            <button
              key={i}
              type="button"
              role="option"
              aria-selected={false}
              className={styles.option}
              onClick={() => { onChange(p); setOpen(false); setQuery(''); }}
            >
              <Avatar name={p.title} size={24} />
              <span>
                <Text block>{p.title}</Text>
                {p.email && <Text block size={200} className={styles.secondary}>{p.email}</Text>}
              </span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
};
