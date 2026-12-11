import * as React from 'react';
import {
  Checkbox,
  Field,
  Input,
  Select,
  Switch,
  Textarea,
  makeStyles,
  tokens,
} from '@fluentui/react-components';
import { FieldValue, IFormField, IPerson } from '../../models/types';
import { OnboardingService } from '../../services/OnboardingService';
import { PeoplePicker } from './PeoplePicker';

const useStyles = makeStyles({
  checks: { display: 'flex', flexWrap: 'wrap', columnGap: tokens.spacingHorizontalL },
});

export interface IFieldInputProps {
  service: OnboardingService;
  field: IFormField;
  value: FieldValue;
  error?: string;
  onChange: (value: FieldValue) => void;
}

/** One question on the intake form, rendered from its definition. */
export const FieldInput: React.FC<IFieldInputProps> = ({ service, field, value, error, onChange }) => {
  const styles = useStyles();
  const id = 'onb-field-' + field.fieldName;
  let control: React.ReactElement;
  switch (field.type) {
    case 'Note':
      control = (
        <Textarea id={id} resize="vertical" rows={4} value={(value as string) || ''} onChange={(_e, d) => onChange(d.value)} />
      );
      break;
    case 'Choice':
      control = (
        <Select id={id} value={(value as string) || ''} onChange={(_e, d) => onChange(d.value)}>
          <option value="">Select…</option>
          {field.choices.map((c) => <option key={c} value={c}>{c}</option>)}
        </Select>
      );
      break;
    case 'MultiChoice': {
      const chosen = Array.isArray(value) ? (value as string[]) : [];
      control = (
        <div className={styles.checks} role="group" aria-labelledby={id + '-label'}>
          {field.choices.map((c) => (
            <Checkbox
              key={c}
              label={c}
              checked={chosen.indexOf(c) >= 0}
              onChange={(_e, d) => onChange(d.checked ? chosen.concat([c]) : chosen.filter((x) => x !== c))}
            />
          ))}
        </div>
      );
      break;
    }
    case 'Date':
      control = <Input id={id} type="date" value={(value as string) || ''} onChange={(_e, d) => onChange(d.value)} />;
      break;
    case 'Person':
      control = (
        <PeoplePicker
          id={id}
          service={service}
          value={(value as IPerson) || null}
          ariaLabel={field.label}
          onChange={(p) => onChange(p)}
        />
      );
      break;
    case 'YesNo':
      control = <Switch id={id} checked={!!value} label={value ? 'Yes' : 'No'} onChange={(_e, d) => onChange(!!d.checked)} />;
      break;
    case 'Number':
      control = <Input id={id} type="number" value={value === null || value === undefined ? '' : String(value)} onChange={(_e, d) => onChange(d.value === '' ? null : Number(d.value))} />;
      break;
    default:
      control = <Input id={id} value={(value as string) || ''} onChange={(_e, d) => onChange(d.value)} />;
  }

  return (
    <Field
      label={{ children: field.label, id: id + '-label' }}
      required={field.required}
      hint={field.helpText || undefined}
      validationState={error ? 'error' : 'none'}
      validationMessage={error}
    >
      {control}
    </Field>
  );
};

export function isEmptyValue(v: FieldValue): boolean {
  if (v === null || v === undefined) return true;
  if (typeof v === 'string') return v.trim() === '';
  if (Array.isArray(v)) return v.length === 0;
  return false;
}
