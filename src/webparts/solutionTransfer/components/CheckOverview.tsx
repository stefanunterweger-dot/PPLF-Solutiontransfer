import * as React from 'react';
import { Icon, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './SolutionTransfer.module.scss';

export type CheckState = 'ok' | 'warning' | 'error' | 'pending' | 'idle';

export interface ICheckTile {
  key: string;
  icon: string;
  label: string;
  state: CheckState;
  /** Kurzer Befund, z. B. "3 Teile" oder "1 Verbindung fehlt" */
  value: string;
  targetId?: string;
}

const STATE_TEXT: Record<CheckState, string> = {
  ok: 'in Ordnung',
  warning: 'bitte ansehen',
  error: 'muss gelöst werden',
  pending: 'wird geprüft',
  idle: 'noch offen'
};

const STATE_ICON: Record<CheckState, string> = {
  ok: 'CompletedSolid',
  warning: 'WarningSolid',
  error: 'StatusErrorFull',
  pending: '',
  idle: 'CircleRing'
};

/**
 * Ampel-Übersicht oben in der Prüfung: Inhalt, Vollständigkeit, Rechte, Verbindungen.
 * Status steht immer auch als Text da (nicht nur Farbe). Klick springt zum Detail.
 */
export const CheckOverview: React.FC<{ tiles: ICheckTile[] }> = ({ tiles }) => {
  const stateClass: Record<CheckState, string> = {
    ok: styles.checkOk,
    warning: styles.checkWarning,
    error: styles.checkError,
    pending: styles.checkPending,
    idle: styles.checkIdle
  };
  const jump = (id?: string): void => {
    const el = id ? document.getElementById(id) : undefined;
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  };
  return (
    <ul className={styles.checkGrid}>
      {tiles.map(t => (
        <li key={t.key}>
          <button type="button" className={`${styles.checkTile} ${stateClass[t.state]}`} onClick={() => jump(t.targetId)}>
            <span className={styles.checkTileIcon} aria-hidden="true"><Icon iconName={t.icon} /></span>
            <span className={styles.checkTileBody}>
              <span className={styles.checkTileLabel}>{t.label}</span>
              <span className={styles.checkTileValue}>{t.value}</span>
            </span>
            <span className={styles.checkTileState}>
              {t.state === 'pending'
                ? <Spinner size={SpinnerSize.xSmall} ariaLive="off" />
                : <Icon iconName={STATE_ICON[t.state]} aria-hidden="true" />}
              <span>{STATE_TEXT[t.state]}</span>
            </span>
          </button>
        </li>
      ))}
    </ul>
  );
};
