import * as React from 'react';
import { Icon } from '@fluentui/react';
import styles from './SolutionTransfer.module.scss';

export type SectionStatus = 'done' | 'warning' | 'error' | undefined;

const SECTION_STATUS: Record<Exclude<SectionStatus, undefined>, { icon: string; text: string }> = {
  done: { icon: 'CheckMark', text: 'Erledigt' },
  warning: { icon: 'Warning', text: 'Bitte ansehen' },
  error: { icon: 'Cancel', text: 'Bitte lösen' }
};

/** Nummerierte Karte eines Arbeitsschritts mit Status-Kennzeichen. */
export const Section: React.FC<{ n: number; title: string; id?: string; status?: SectionStatus; active?: boolean; extra?: React.ReactNode; children?: React.ReactNode }> =
  ({ n, title, id, status, active, extra, children }) => (
  <section id={id} className={active ? `${styles.card} ${styles.cardActive}` : styles.card} aria-labelledby={id ? `${id}-t` : undefined}>
    <div className={styles.cardHead}>
      <h3 className={styles.cardTitle} id={id ? `${id}-t` : undefined}>
        <span className={styles.stepNumber} aria-hidden="true">{n}</span>
        <span>{title}</span>
      </h3>
      <div className={styles.cardHeadRight}>
        {extra}
        {status && (
          <span className={`${styles.statusPill} ${status === 'done' ? styles.pillOk : status === 'warning' ? styles.pillWarning : styles.pillError}`}>
            <Icon iconName={SECTION_STATUS[status].icon} aria-hidden="true" /> {SECTION_STATUS[status].text}
          </span>
        )}
      </div>
    </div>
    {children}
  </section>
);
