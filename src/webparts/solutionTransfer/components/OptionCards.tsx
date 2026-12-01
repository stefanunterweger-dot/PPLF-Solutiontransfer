import * as React from 'react';
import { Icon } from '@fluentui/react';
import styles from './SolutionTransfer.module.scss';

export interface IOptionCard {
  key: string;
  icon: string;
  title: string;
  text: string;
  badge?: string;
  disabled?: boolean;
}

export interface IOptionCardsProps {
  label: string;
  options: IOptionCard[];
  selectedKey: string;
  disabled?: boolean;
  onChange: (key: string) => void;
}

/** Auswahl als Karten (z. B. bearbeitbare Kopie vs. schreibgeschützte Version) – technisch echte Radio-Buttons. */
export const OptionCards: React.FC<IOptionCardsProps> = ({ label, options, selectedKey, disabled, onChange }) => {
  const name = React.useId();
  const labelId = `${name}-label`;
  return (
    <div role="radiogroup" aria-labelledby={labelId} className={styles.optionGroup}>
      <span id={labelId} className={styles.optionGroupLabel}>{label}</span>
      <div className={styles.optionCards}>
        {options.map(o => {
          const selected = o.key === selectedKey;
          const off = disabled || o.disabled;
          return (
            <label
              key={o.key}
              className={[styles.optionCard, selected ? styles.optionSelected : '', off ? styles.optionDisabled : ''].join(' ')}
            >
              <input
                type="radio"
                name={name}
                value={o.key}
                checked={selected}
                disabled={off}
                onChange={() => onChange(o.key)}
                className={styles.optionRadio}
              />
              <span className={styles.optionIcon} aria-hidden="true"><Icon iconName={o.icon} /></span>
              <span className={styles.optionBody}>
                <span className={styles.optionTitle}>
                  {o.title}
                  {o.badge && <span className={styles.optionBadge}>{o.badge}</span>}
                </span>
                <span className={styles.optionText}>
                  {o.disabled && <Icon iconName="Lock" aria-hidden="true" style={{ marginRight: 4 }} />}
                  {o.text}
                </span>
              </span>
            </label>
          );
        })}
      </div>
    </div>
  );
};
