import * as React from 'react';
import { TransferKind } from '../models/types';
import styles from './SolutionTransfer.module.scss';

/**
 * Illustrationen für die Startseiten-Kacheln (inline SVG, keine Dateien). Farben kommen aus den
 * Design-Einstellungen (Haupt- und Zweitfarbe) – nach einem Entwurf der Design-Runde ("Premium hell & klar").
 */
const SolutionArt: React.FC = () => (
  <svg viewBox="0 0 240 128" preserveAspectRatio="xMidYMid slice" focusable="false">
  <g opacity=".9">
  <path className={styles.fAt} d="M28 44 l10 5 -10 5 -10 -5z"/><path className={styles.fAs} d="M28 54 l10 -5 v4 l-10 5z"/>
  <path className={styles.fPt} d="M206 90 l8 4 -8 4 -8 -4z"/>
  <circle className={styles.fAt} cx="200" cy="34" r="3"/><circle className={styles.fAt} cx="44" cy="98" r="2.5"/>
  </g>
  <path className={styles.fAt} d="M120 66 L164 88 L120 110 L76 88Z"/>
  <path className={styles.fA} opacity=".35" d="M76 88 L120 110 L120 118 L76 96Z"/>
  <path className={styles.fA} opacity=".22" d="M120 110 L164 88 L164 96 L120 118Z"/>
  <path className={`${styles.fW} ${styles.sA}`} strokeWidth="1.5" d="M120 46 L164 68 L120 90 L76 68Z"/>
  <path className={`${styles.fAs} ${styles.sA}`} strokeWidth="1.5" d="M76 68 L120 90 L120 98 L76 76Z"/>
  <path className={`${styles.fAt} ${styles.sA}`} strokeWidth="1.5" d="M120 90 L164 68 L164 76 L120 98Z"/>
  <path className={styles.sAt} strokeWidth="3" strokeLinecap="round" d="M104 66 l14 7 M114 61 l14 7"/>
  <path className={styles.fA} d="M120 24 L164 46 L120 68 L76 46Z"/>
  <path className={styles.fA} opacity=".78" d="M76 46 L120 68 L120 76 L76 54Z"/>
  <path className={styles.fA} opacity=".6" d="M120 68 L164 46 L164 54 L120 76Z"/>
  <path className={styles.fP} d="M120 36 L134 43 L120 50 L106 43Z"/>
  <path className={styles.sW} strokeWidth="2" strokeLinecap="round" opacity=".55" d="M96 50 l10 5 M136 50 l-10 5"/>
  </svg>
);

const FlowArt: React.FC = () => (
  <svg viewBox="0 0 240 128" preserveAspectRatio="xMidYMid slice" focusable="false">
  <path className={styles.sAt} strokeWidth="2" d="M8 112 H232"/>
  <path className={styles.sA} strokeWidth="2" d="M86 86 C102 86 98 44 106 44"/>
  <path className={styles.sA} strokeWidth="2" strokeDasharray="4 5" d="M134 44 C150 44 142 84 154 84"/>
  <circle className={styles.fP} cx="96" cy="64" r="3.5"/>
  <circle className={styles.fP} cx="147" cy="66" r="3.5" opacity=".5"/>
  <rect className={styles.fA} x="58" y="72" width="28" height="28" rx="8"/>
  <path className={styles.fW} d="M74 77 l-7 10 h5 l-2 8 8 -11 h-5 l3 -7z"/>
  <rect className={`${styles.fW} ${styles.sA}`} strokeWidth="2" x="106" y="30" width="28" height="28" rx="8"/>
  <path className={styles.sA} strokeWidth="2" strokeLinecap="round" d="M113 40 h14 M113 46 h9"/>
  <rect className={styles.fP} x="154" y="70" width="28" height="28" rx="8"/>
  <path className={styles.sW} strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" d="M161 84 l5 5 9 -10"/>
  <circle className={styles.fAt} cx="34" cy="40" r="3"/><circle className={styles.fAt} cx="208" cy="36" r="3"/>
  </svg>
);

const AppArt: React.FC = () => (
  <svg viewBox="0 0 240 128" preserveAspectRatio="xMidYMid slice" focusable="false">
  <rect className={styles.fAt} x="62" y="34" width="70" height="54" rx="8"/>
  <rect className={styles.fW} x="68" y="40" width="58" height="8" rx="3" opacity=".8"/>
  <rect className={styles.fW} x="68" y="54" width="26" height="26" rx="4" opacity=".6"/>
  <circle className={styles.fAs} cx="174" cy="36" r="14"/>
  <path className={styles.sP} strokeWidth="2.4" strokeLinecap="round" d="M174 29 v14 M167 36 h14"/>
  <rect className={`${styles.fW} ${styles.sA}`} strokeWidth="2" x="104" y="14" width="56" height="104" rx="11"/>
  <rect className={styles.fA} x="111" y="26" width="42" height="10" rx="3"/>
  <rect className={styles.fAs} x="111" y="42" width="42" height="20" rx="4"/>
  <rect className={styles.fAt} x="111" y="66" width="19" height="19" rx="4"/>
  <rect className={styles.fAt} x="134" y="66" width="19" height="19" rx="4"/>
  <rect className={styles.fP} x="111" y="92" width="42" height="12" rx="6"/>
  <rect className={styles.fA} x="126" y="19" width="12" height="2" rx="1" opacity=".3"/>
  <circle className={styles.fAt} cx="34" cy="92" r="3"/><circle className={styles.fAt} cx="214" cy="96" r="2.5"/>
  </svg>
);

const AgentArt: React.FC = () => (
  <svg viewBox="0 0 240 128" preserveAspectRatio="xMidYMid slice" focusable="false">
  <rect className={styles.fA} x="62" y="22" width="86" height="56" rx="16"/>
  <path className={styles.fA} d="M82 74 l-8 18 l24 -18z"/>
  <circle className={styles.fW} cx="89" cy="50" r="5"/><circle className={styles.fW} cx="105" cy="50" r="5"/><circle className={styles.fW} cx="121" cy="50" r="5" opacity=".55"/>
  <rect className={`${styles.fW} ${styles.sAt}`} strokeWidth="2" x="118" y="70" width="62" height="40" rx="12"/>
  <path className={`${styles.fW} ${styles.sAt}`} strokeWidth="2" strokeLinejoin="round" d="M162 109 l10 11 l-1 -11"/>
  <rect className={styles.fAt} x="128" y="81" width="42" height="6" rx="3"/>
  <rect className={styles.fAt} x="128" y="93" width="26" height="6" rx="3"/>
  <path className={styles.fP} d="M166 12 C167 21 169 23 178 24 C169 25 167 27 166 36 C165 27 163 25 154 24 C163 23 165 21 166 12Z"/>
  <path className={styles.fP} opacity=".55" d="M186 40 C186.6 44 187.4 45 191 45.5 C187.4 46 186.6 47 186 51 C185.4 47 184.6 46 181 45.5 C184.6 45 185.4 44 186 40Z"/>
  <circle className={styles.fAt} cx="36" cy="44" r="3"/><circle className={styles.fAt} cx="44" cy="100" r="2.5"/>
  </svg>
);

const ART: Record<TransferKind, React.FC> = { solution: SolutionArt, flow: FlowArt, app: AppArt, agent: AgentArt };

export const TileArt: React.FC<{ kind: TransferKind }> = ({ kind }) => {
  const Art = ART[kind];
  return <span className={styles.tileArt} aria-hidden="true"><Art /></span>;
};
