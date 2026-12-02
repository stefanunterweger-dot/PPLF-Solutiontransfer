import * as React from 'react';
import { Icon } from '@fluentui/react';
import { TransferKind } from '../models/types';
import styles from './SolutionTransfer.module.scss';
import { TileArt } from './TileArt';

export interface IStartPageProps {
  title: string;
  intro: string;
  illustrations: boolean;
  onSelect: (kind: TransferKind) => void;
}

const TILES: { kind: TransferKind; icon: string; title: string; text: string; hint: string }[] = [
  {
    kind: 'solution', icon: 'Package', title: 'Solution',
    text: 'Ein ganzes Paket aus Apps, Flows, Tabellen und mehr.',
    hint: 'Für Projekte, die schon in einer Solution liegen.'
  },
  {
    kind: 'flow', icon: 'Flow', title: 'Cloud-Flow',
    text: 'Einen einzelnen Power-Automate-Flow.',
    hint: 'Verbindungen und benötigte Teile kommen mit.'
  },
  {
    kind: 'app', icon: 'AppIconDefault', title: 'Canvas-App',
    text: 'Eine einzelne Power App.',
    hint: 'Verbindungen und benötigte Teile kommen mit.'
  },
  {
    kind: 'agent', icon: 'Robot', title: 'Agent',
    text: 'Einen Copilot-Studio-Agent.',
    hint: 'Wird im Ziel automatisch veröffentlicht.'
  }
];

const HOW: { icon: string; title: string; text: string }[] = [
  { icon: 'TouchPointer', title: 'Auswählen', text: 'Quelle, Inhalt und Ziel-Umgebung wählen.' },
  { icon: 'ProcessMetaTask', title: 'Prüfen lassen', text: 'Rechte, Verbindungen und fehlende Teile werden automatisch geprüft.' },
  { icon: 'Train', title: 'Übertragen', text: 'Mit einem Klick kopieren – danach zeigt dir eine Checkliste, was noch zu tun ist.' }
];

/** Startseite: "Was möchtest du übertragen?" – Texte aus den Design-Einstellungen */
const TRUST: { icon: string; text: string }[] = [
  { icon: 'Shield', text: 'Übertragen wird eine Kopie – das Original bleibt' },
  { icon: 'CheckList', text: 'Rechte, Verbindungen und fehlende Teile werden vorab geprüft' },
  { icon: 'History', text: 'Abgeschlossene Transfers stehen im Verlauf' }
];

export const StartPage: React.FC<IStartPageProps> = ({ title, intro, illustrations, onSelect }) => (
  <div className={styles.startPage}>
    <div className={styles.startIntro}>
      <h3 className={styles.startTitle}>{title}</h3>
      {intro && <p className={styles.startText}>{intro}</p>}
    </div>
    <ul className={styles.tiles}>
      {TILES.map(t => (
        <li key={t.kind}>
          <button type="button" className={illustrations ? `${styles.tile} ${styles.tileWithArt}` : styles.tile} onClick={() => onSelect(t.kind)}>
            {illustrations ? <TileArt kind={t.kind} /> : (
              <>
                <span className={styles.tileWatermark} aria-hidden="true"><Icon iconName={t.icon} /></span>
                <span className={styles.tileIcon} aria-hidden="true"><Icon iconName={t.icon} /></span>
              </>
            )}
            <span className={styles.tileTitle}>{t.title}</span>
            <span className={styles.tileText}>{t.text}</span>
            <span className={styles.tileHint}>{t.hint}</span>
            <span className={styles.tileGo} aria-hidden="true">
              {t.title} übertragen <Icon iconName="Forward" />
            </span>
          </button>
        </li>
      ))}
    </ul>
    <ul className={styles.trustBar}>
      {TRUST.map(t => <li key={t.icon}><Icon iconName={t.icon} aria-hidden="true" />{t.text}</li>)}
    </ul>
    <div className={styles.howTo}>
      <span className={styles.howToLabel}>
        So läuft ein Transfer ab
        <span className={styles.howToSub}>Rechte, Verbindungen und Vollständigkeit prüft das Webpart automatisch, bevor etwas passiert.</span>
      </span>
      <ol className={styles.howToList}>
        {HOW.map((h, i) => (
          <li key={h.title}>
            <span className={styles.howToIcon} aria-hidden="true"><Icon iconName={h.icon} /></span>
            <span>
              <strong>{i + 1}. {h.title}</strong>
              <span className={styles.howToText}>{h.text}</span>
            </span>
          </li>
        ))}
      </ol>
    </div>
  </div>
);
