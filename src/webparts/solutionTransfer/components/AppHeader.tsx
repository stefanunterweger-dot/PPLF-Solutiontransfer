import * as React from 'react';
import { ActionButton, Icon, IconButton, TooltipHost } from '@fluentui/react';
import { OebbLogo } from '../design/OebbLogo';
import { backgroundStyle, isCustomImage, isSafeImageUrl } from '../design/backgrounds';
import { useDesign } from '../design/DesignScope';
import { greetingText, OEBB_RED } from '../design/designSettings';
import { APP_NAME } from '../appName';
import styles from './SolutionTransfer.module.scss';

export interface IAppHeaderProps {
  title: string;
  firstName?: string;
  environmentCount?: number;
  /** Woher die Umgebungen kommen (Tooltip an der Anzahl) */
  environmentHint?: string;
  refreshDisabled: boolean;
  onShowRights: () => void;
  onRefresh: () => void;
  children?: React.ReactNode;
}

/**
 * Kopfbereich: Logo, Titel, Untertitel, Hilfe-Aktionen – Aussehen komplett aus den Design-Einstellungen
 * (Stil Bild/Farbe/hell, Motiv oder eigenes Foto, Abdunkelung, Höhe). Unten sitzen die Reiter (children).
 */
export const AppHeader: React.FC<IAppHeaderProps> = ({ title, firstName, environmentCount, environmentHint, refreshDisabled, onShowRights, onRefresh, children }) => {
  const ctx = useDesign();
  if (!ctx) {
    return null;
  }
  const { design } = ctx;
  const s = design.settings;
  const light = s.headerStyle === 'hell';
  const photo = !light && isCustomImage(s.headerImage);
  const bg = light ? undefined : backgroundStyle(s.headerImage, {
    base: design.headerBase,
    line: '#FFFFFF',
    accent: s.primaryColor
  });
  // Eigene Fotos: immer ein Verlauf von links, damit Titel und Logo lesbar bleiben (plus eingestellte Abdunkelung)
  const shade = s.headerShade / 100;
  // Mindest-Abdunkelung bei eigenen Fotos (helle Fotos würden sonst Titel und Knöpfe unlesbar machen)
  const overlay = photo
    ? `linear-gradient(90deg, rgba(0,0,0,${Math.min(0.88, Math.max(0.66, 0.45 + shade))}) 0%, ` +
      `rgba(0,0,0,${Math.min(0.85, Math.max(0.58, 0.12 + shade))}) 60%, rgba(0,0,0,${Math.min(0.85, Math.max(0.55, shade))}) 100%)`
    : shade > 0 ? `rgba(0,0,0,${shade})` : undefined;
  // Offizielles Logo nur in ÖBB-Rot (hell) oder Weiß (dunkel/Foto) – nie in einer frei gewählten Farbe
  const logoColor = !light && (design.darkHeader || photo) ? '#FFFFFF' : OEBB_RED;
  const logoHeight = s.headerSize === 'gross' ? 40 : s.headerSize === 'kompakt' ? 26 : 32;

  const greeting = s.greeting ? greetingText(s.greeting, firstName) : '';
  const customLogo = s.logoMode === 'eigenes' && isSafeImageUrl(s.logoUrl) ? s.logoUrl : undefined;

  return (
    <header
      className={[
        styles.appHeader,
        light ? styles.appHeaderLight : styles.appHeaderDark,
        s.headerSize === 'gross' ? styles.appHeaderLarge : s.headerSize === 'kompakt' ? styles.appHeaderCompact : '',
        children ? styles.appHeaderWithTabs : ''
      ].join(' ')}
      style={photo ? {
        color: '#FFFFFF',
        ['--pplf-on-header' as string]: '#FFFFFF',
        ['--pplf-on-header-muted' as string]: '#FFFFFF',
        ['--pplf-header-chip-bg' as string]: 'rgba(0, 0, 0, 0.34)',
        ['--pplf-header-chip-border' as string]: 'rgba(255, 255, 255, 0.4)',
        ['--pplf-header-text-shadow' as string]: '0 1px 3px rgba(0, 0, 0, 0.45)'
      } as React.CSSProperties : undefined}
    >
      {bg && <div className={photo ? styles.headerArt : `${styles.headerArt} ${styles.headerArtMotif}`} style={bg} aria-hidden="true" />}
      {overlay && <div className={styles.headerShade} style={{ background: overlay }} aria-hidden="true" />}
      <div className={styles.headerInner}>
        <div className={styles.headerBrand}>
          {s.logoMode === 'oebb' && (
            <span className={styles.headerLogo}><OebbLogo color={logoColor} height={logoHeight} /></span>
          )}
          {customLogo && (
            <span className={styles.headerLogo}><img src={customLogo} alt="" style={{ maxHeight: logoHeight, height: logoHeight, width: 'auto', display: 'block' }} /></span>
          )}
          {s.logoMode !== 'aus' && (s.logoMode === 'oebb' || customLogo) && <span className={styles.headerDivider} aria-hidden="true" />}
          <div className={styles.headerText}>
            {greeting && <p className={styles.headerGreeting}><span className={styles.greetDash} aria-hidden="true" />{greeting}</p>}
            <h2 className={styles.headerTitle}>{title || APP_NAME}</h2>
            {s.subtitle && <p className={styles.headerSubtitle}>{s.subtitle}</p>}
          </div>
        </div>
        <div className={styles.headerActions}>
          <ActionButton className={styles.headerAction} iconProps={{ iconName: 'Permissions' }} onClick={onShowRights}>
            Welche Rechte brauche ich?
          </ActionButton>
          {environmentCount !== undefined && (
            <TooltipHost content={environmentHint}>
              <span className={styles.headerCount} tabIndex={environmentHint ? 0 : undefined}>
                <Icon iconName="Globe" aria-hidden="true" /> {environmentCount} Umgebungen
              </span>
            </TooltipHost>
          )}
          <TooltipHost content="Liste der Umgebungen neu laden (wird sonst bis zu 4 Stunden im Browser zwischengespeichert)">
            <IconButton
              className={`${styles.headerAction} ${styles.headerIconAction}`}
              iconProps={{ iconName: 'Refresh' }}
              onClick={onRefresh}
              disabled={refreshDisabled}
              ariaLabel="Umgebungen neu laden"
            />
          </TooltipHost>
        </div>
      </div>
      {children && <div className={styles.headerTabs}>{children}</div>}
    </header>
  );
};
