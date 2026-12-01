import * as React from 'react';
import { Icon, Text } from '@fluentui/react';
import { TransferKind } from '../models/types';
import styles from './SolutionTransfer.module.scss';

export interface IStartPageProps {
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

/** Startseite: "Was möchtest du übertragen?" */
export const StartPage: React.FC<IStartPageProps> = ({ onSelect }) => (
  <div className={styles.startPage}>
    <h3 className={styles.startTitle}>Was möchtest du übertragen?</h3>
    <Text block className={styles.muted} styles={{ root: { fontSize: 14, marginBottom: 16 } }}>
      Wähle aus, was du von einer Umgebung in eine andere kopieren möchtest. Das Webpart führt dich danach Schritt für
      Schritt durch – und prüft vorher, ob alles Nötige vorhanden ist.
    </Text>
    <div className={styles.tiles}>
      {TILES.map(t => (
        <button key={t.kind} type="button" className={styles.tile} onClick={() => onSelect(t.kind)}>
          <span className={styles.tileIcon} aria-hidden="true"><Icon iconName={t.icon} /></span>
          <span className={styles.tileTitle}>{t.title}</span>
          <span className={styles.tileText}>{t.text}</span>
          <span className={styles.tileHint}>{t.hint}</span>
          <span className={styles.tileGo} aria-hidden="true"><Icon iconName="ChevronRight" /></span>
        </button>
      ))}
    </div>
  </div>
);
