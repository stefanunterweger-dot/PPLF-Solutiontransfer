import * as React from 'react';
import { ActionButton, Icon } from '@fluentui/react';
import { IEnvironment } from '../models/types';
import { skuLabel } from './EnvironmentPicker';
import styles from './SolutionTransfer.module.scss';

export type StationStatus = 'done' | 'current' | 'todo' | 'warning' | 'error';

export interface IStation {
  key: string;
  label: string;
  status: StationStatus;
  /** Kurzer Zusatz unter der Station, z. B. "läuft …" */
  note?: string;
  /** Ziel-Element (id) zum Hinspringen */
  targetId?: string;
}

export interface IJourneyBarProps {
  kindLabel: string;
  kindIcon: string;
  backDisabled: boolean;
  onBack: () => void;
  source?: IEnvironment;
  target?: IEnvironment;
  objectName?: string;
  stations: IStation[];
  showStepper: boolean;
}

const STATUS_TEXT: Record<StationStatus, string> = {
  done: 'erledigt',
  current: 'aktueller Schritt',
  todo: 'noch offen',
  warning: 'mit Hinweisen',
  error: 'Problem'
};

const STATUS_ICON: Partial<Record<StationStatus, string>> = {
  done: 'CheckMark',
  warning: 'Warning',
  error: 'Cancel'
};

const STATION_CLASS: Record<StationStatus, string> = {
  done: styles.stationDone,
  current: styles.stationCurrent,
  todo: styles.stationTodo,
  warning: styles.stationWarning,
  error: styles.stationError
};

function isProd(env: IEnvironment): boolean {
  return env.sku === 'Production' || env.sku === 'Unbekannt' || !env.sku;
}

const EnvStop: React.FC<{ role: string; env?: IEnvironment }> = ({ role, env }) => (
  <div className={styles.routeStop}>
    <span className={styles.routeRole}>{role}</span>
    {env ? (
      <span className={styles.routeName}>
        {env.displayName}
        <span className={isProd(env) ? `${styles.skuBadge} ${styles.skuProd}` : styles.skuBadge}>{skuLabel(env.sku)}</span>
      </span>
    ) : (
      <span className={styles.routeEmpty}>noch nicht gewählt</span>
    )}
  </div>
);

/**
 * Kopfzeile eines Transfers: zurück, was wird übertragen, Route Quelle → Ziel und die
 * Fortschritts-Anzeige als "Gleis" mit Stationen (klickbar → springt zum Abschnitt).
 */
export const JourneyBar: React.FC<IJourneyBarProps> = (props) => {
  const { kindLabel, kindIcon, backDisabled, onBack, source, target, objectName, stations, showStepper } = props;

  let currentIndex = -1;
  for (let i = 0; i < stations.length; i++) {
    if (stations[i].status === 'current') {
      currentIndex = i;
      break;
    }
  }

  const jump = (id?: string): void => {
    if (!id) {
      return;
    }
    const el = document.getElementById(id);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'start' });
      const focusable = el.querySelector('h3') as HTMLElement | null;
      if (focusable) {
        focusable.setAttribute('tabindex', '-1');
        focusable.focus({ preventScroll: true });
      }
    }
  };

  return (
    <div className={styles.journey}>
      <div className={styles.journeyTop}>
        <ActionButton className={styles.backButton} iconProps={{ iconName: 'Back' }} disabled={backDisabled} onClick={onBack}>
          Andere Auswahl
        </ActionButton>
        <span className={styles.kindChip}><Icon iconName={kindIcon} aria-hidden="true" /> {kindLabel} übertragen</span>
        {objectName && <span className={styles.journeyObject} title={objectName}>„{objectName}“</span>}
      </div>

      <div className={styles.route} aria-label="Route">
        <EnvStop role="Von" env={source} />
        <div className={styles.routeTrack} aria-hidden="true">
          <span className={styles.routeLine} />
          <span className={styles.routeTrain}><Icon iconName="Train" /></span>
          <span className={styles.routeArrow}><Icon iconName="ChevronRightSmall" /></span>
        </div>
        <EnvStop role="Nach" env={target} />
      </div>

      {showStepper && (
        <nav className={styles.track} aria-label="Fortschritt">
          {currentIndex >= 0 && (
            <p className={styles.trackCurrent} aria-hidden="true">
              Schritt {currentIndex + 1} von {stations.length}: <strong>{stations[currentIndex].label}</strong>
              {stations[currentIndex].note ? ` – ${stations[currentIndex].note}` : ''}
            </p>
          )}
          <ol className={styles.trackList}>
            {stations.map((s, i) => (
              <li key={s.key} className={`${styles.station} ${STATION_CLASS[s.status]}`}>
                <button
                  type="button"
                  className={styles.stationButton}
                  onClick={() => jump(s.targetId)}
                  aria-current={s.status === 'current' ? 'step' : undefined}
                  aria-label={`Schritt ${i + 1}: ${s.label} – ${STATUS_TEXT[s.status]}${s.note ? `, ${s.note}` : ''}`}
                >
                  <span className={styles.stationDot} aria-hidden="true">
                    {STATUS_ICON[s.status] ? <Icon iconName={STATUS_ICON[s.status]} /> : i + 1}
                  </span>
                  <span className={styles.stationLabel} aria-hidden="true">
                    {s.label}
                    {s.note && <span className={styles.stationNote}>{s.note}</span>}
                  </span>
                </button>
              </li>
            ))}
          </ol>
        </nav>
      )}
    </div>
  );
};
