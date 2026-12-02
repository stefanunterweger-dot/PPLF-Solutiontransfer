import * as React from 'react';
import { DefaultButton, Icon, Link, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { IConnection, IConnectionOwner, IConnectionReference } from '../models/types';
import { ICurrentUser, isOwnConnection, ownerLabel, ownerMismatches, runAccount, sourceOwnerLabel } from '../services/connectionOwner';
import { PowerPlatformService } from '../services/PowerPlatformService';
import styles from './SolutionTransfer.module.scss';

export interface IConnectionsCheckProps {
  loading: boolean;
  connRefs: IConnectionReference[];
  /** undefined = noch kein Ziel gewählt */
  targetEnvironmentId?: string;
  targetName?: string;
  connections: IConnection[];
  connectionSelection: Record<string, string>;
  connectionsError?: string;
  /** Der Benutzer hat "Verbindung anlegen" geklickt – das Webpart prüft automatisch erneut */
  waitingForConnection: boolean;
  refreshing: boolean;
  disabled: boolean;
  onCreateClicked: (apiName: string) => void;
  onRefresh: () => void;
  /** Flow: Connectoren, deren Verbindung direkt im Flow steckt (ohne Verbindungsreferenz) */
  embeddedConnectors?: string[];
  /** Flow: Ob Verbindungen direkt eingebettet sind, konnte nicht geprüft werden */
  embeddedError?: boolean;
  /** Angemeldete Person – zeigt, ob eine Verbindung die eigene ist */
  currentUser?: ICurrentUser;
}

/** Hinweis: Diese Verbindungen setzt das Webpart im Ziel nicht automatisch. */
const EmbeddedHint: React.FC<{ apis: string[] }> = ({ apis }) => (
  <MessageBar messageBarType={MessageBarType.warning} isMultiline>
    <strong>Direkt eingebettete {apis.length === 1 ? 'Verbindung' : 'Verbindungen'}:</strong>{' '}
    {apis.map(a => PowerPlatformService.connectorLabel(a)).join(', ')}. Der Flow nutzt {apis.length === 1 ? 'diese Verbindung' : 'diese Verbindungen'} ohne
    Verbindungsreferenz. Der Transfer funktioniert trotzdem – danach im Ziel den Flow öffnen, die Verbindung{apis.length === 1 ? '' : 'en'} neu
    auswählen und den Flow einschalten.
  </MessageBar>
);

type GroupStatus = 'ok' | 'assign' | 'missing' | 'unknown';

/** Konten in Worten: eines → nur das Konto; verschiedene → je Verbindungsreferenz („SPService: svc@… · SPUS: dein Konto“) */
function perRef(items: { ref: string; label: string }[]): string {
  const labels = items.map(i => i.label).filter((l, i, all) => all.indexOf(l) === i);
  return labels.length <= 1 ? labels.join('') : items.map(i => `${i.ref}: ${i.label}`).join(' · ');
}

interface IConnectorGroup {
  apiName: string;
  label: string;
  refs: IConnectionReference[];
  usable: IConnection[];
  unresolved: number;
  status: GroupStatus;
}

/** Gruppiert die Verbindungsreferenzen nach Connector und bewertet den Zustand im Ziel. */
export function buildConnectorGroups(
  connRefs: IConnectionReference[],
  connections: IConnection[],
  selection: Record<string, string>,
  hasTarget: boolean
): IConnectorGroup[] {
  const byApi = new Map<string, IConnectionReference[]>();
  connRefs.forEach(r => {
    const api = PowerPlatformService.apiNameFromConnectorId(r.connectorId).toLowerCase();
    const list = byApi.get(api) || [];
    list.push(r);
    byApi.set(api, list);
  });
  const groups: IConnectorGroup[] = [];
  byApi.forEach((refs, apiName) => {
    const usable = connections.filter(c => c.apiName.toLowerCase() === apiName && PowerPlatformService.isUsable(c));
    const unresolved = refs.filter(r => !selection[r.logicalName.toLowerCase()] && !r.targetConnectionId).length;
    let status: GroupStatus = 'unknown';
    if (hasTarget) {
      status = unresolved === 0 ? 'ok' : usable.length > 0 ? 'assign' : 'missing';
    }
    groups.push({ apiName, label: PowerPlatformService.connectorLabel(apiName), refs, usable, unresolved, status });
  });
  return groups.sort((a, b) => a.label.localeCompare(b.label, 'de'));
}

/** Erkennungsfarbe je Connector (angelehnt an die Produktfarben), sonst neutral */
const CONNECTOR_COLORS: Record<string, string> = {
  shared_teams: '#5B5FC7',
  shared_office365: '#0F6CBD',
  shared_office365users: '#0F6CBD',
  shared_outlook: '#0F6CBD',
  shared_sharepointonline: '#038387',
  shared_onedriveforbusiness: '#0364B8',
  shared_commondataserviceforapps: '#6B2C91',
  shared_sql: '#B4009E',
  shared_excelonlinebusiness: '#107C41',
  shared_approvals: '#0F6CBD',
  shared_planner: '#31752F',
  shared_azureblob: '#0078D4'
};

export function connectorAvatar(apiName: string, label: string): { letter: string; color: string } {
  const color = CONNECTOR_COLORS[apiName.toLowerCase()] || '#4F5666';
  const clean = label.replace(/^(Microsoft|Office 365)\s+/i, '');
  return { letter: (clean.charAt(0) || '?').toUpperCase(), color };
}

const STATUS_ICON: Record<GroupStatus, { icon: string; className: string; label: string }> = {
  ok: { icon: 'CompletedSolid', className: styles.done, label: 'in Ordnung' },
  assign: { icon: 'WarningSolid', className: styles.warning, label: 'zuordnen' },
  missing: { icon: 'StatusErrorFull', className: styles.error, label: 'fehlt' },
  unknown: { icon: 'PlugConnected', className: styles.info, label: 'benötigt' }
};

/**
 * Check "Benötigte Verbindungen": welche Connectoren die Solution braucht und ob es im Ziel
 * passende Verbindungen gibt. Fehlende Verbindungen legt der Benutzer über den Direktlink im
 * Maker-Portal an; danach erkennt das Webpart sie automatisch.
 */
export const ConnectionsCheck: React.FC<IConnectionsCheckProps> = (props) => {
  const {
    loading, connRefs, targetEnvironmentId, targetName, connections, connectionSelection, connectionsError,
    waitingForConnection, refreshing, disabled, onCreateClicked, onRefresh
  } = props;
  const hasTarget = !!targetEnvironmentId;

  if (loading) {
    return <Spinner label="Verbindungen werden geprüft …" />;
  }
  const embedded = props.embeddedConnectors || [];
  if (connRefs.length === 0) {
    if (props.embeddedError && embedded.length === 0) {
      return (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          Ob der Flow Verbindungen direkt (ohne Verbindungsreferenz) nutzt, konnte nicht geprüft werden. Nach dem Transfer im Ziel
          kontrollieren, ob der Flow eingeschaltet ist und seine Verbindungen passen.
        </MessageBar>
      );
    }
    return embedded.length > 0 ? <EmbeddedHint apis={embedded} /> : (
      <Text className={styles.muted} block>
        <Icon iconName="CompletedSolid" className={styles.done} ariaLabel="in Ordnung" /> Es werden keine Verbindungsreferenzen
        benötigt.
      </Text>
    );
  }

  const groups = buildConnectorGroups(connRefs, connections, connectionSelection, hasTarget);
  const missing = groups.filter(g => g.status === 'missing').length;
  const assign = groups.filter(g => g.status === 'assign').length;

  return (
    <Stack tokens={{ childrenGap: 10 }}>
      {embedded.length > 0 && <EmbeddedHint apis={embedded} />}
      <Text block>
        Benötigt {groups.length === 1 ? 'wird eine Verbindung' : `werden Verbindungen`} für{' '}
        <strong>{groups.map(g => g.label).join(', ')}</strong>.
        {hasTarget
          ? <> Für jeden Connector muss es in <strong>{targetName}</strong> eine Verbindung geben, die dir gehört oder mit dir geteilt ist.</>
          : <> Nach Auswahl des Ziels wird geprüft, ob dort passende Verbindungen vorhanden sind.</>}
      </Text>

      {connectionsError && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          Verbindungen im Ziel konnten nicht geladen werden: {connectionsError}
        </MessageBar>
      )}

      <table className={styles.paramTable}>
        <thead>
          <tr>
            <th style={{ width: '34%' }}>Connector</th>
            <th style={{ width: '30%' }}>Status im Ziel</th>
            <th>Aktion</th>
          </tr>
        </thead>
        <tbody>
          {groups.map(g => {
            const mismatch = hasTarget ? ownerMismatches(g.refs, connections, connectionSelection, props.currentUser) : [];
            const st = g.status === 'ok' && mismatch.length > 0 ? STATUS_ICON.assign : STATUS_ICON[g.status];
            // Konten in der Quelle (je Referenz, wenn sie sich unterscheiden)
            const srcOwners = perRef(g.refs.filter(r => !!r.sourceOwner)
              .map(r => ({ ref: r.displayName, label: sourceOwnerLabel(r.sourceOwner as IConnectionOwner, props.currentUser) })));
            return (
              <tr key={g.apiName}>
                <td>
                  <div className={styles.connName}>
                    <span className={styles.connAvatar} style={{ background: connectorAvatar(g.apiName, g.label).color }} aria-hidden="true">
                      {connectorAvatar(g.apiName, g.label).letter}
                    </span>
                    <span>
                      <Text block><strong>{g.label}</strong></Text>
                      <Text variant="small" className={styles.muted} block>
                        {g.refs.map(r => r.displayName).join(', ')}
                      </Text>
                    </span>
                  </div>
                </td>
                <td data-label="Status im Ziel">
                  <Text block>
                    <Icon iconName={st.icon} className={st.className} ariaLabel={st.label} />{' '}
                    {g.status === 'ok' && (mismatch.length > 0 ? 'Verbindung vorhanden – anderes Konto als in der Quelle' : 'Verbindung vorhanden')}
                    {g.status === 'assign' && `Verbindung vorhanden – ${g.unresolved} Referenz${g.unresolved === 1 ? '' : 'en'} unten zuordnen`}
                    {g.status === 'missing' && 'Keine Verbindung im Ziel'}
                    {g.status === 'unknown' && 'Ziel noch nicht gewählt'}
                  </Text>
                  {hasTarget && (() => {
                    // Welches Konto steckt hinter den zugeordneten Verbindungen? (Aktionen laufen mit diesem Konto)
                    const owners = perRef(g.refs.map(r => {
                      const id = props.connectionSelection[r.logicalName.toLowerCase()] || r.targetConnectionId;
                      const c = id ? props.connections.filter(x => x.id === id)[0] : undefined;
                      return c ? { ref: r.displayName, label: ownerLabel(c, props.currentUser) } : undefined;
                    }).filter((x): x is { ref: string; label: string } => !!x));
                    const own = g.usable.filter(c => isOwnConnection(c, props.currentUser)).length;
                    const unknownAcc = g.usable.filter(c => !runAccount(c)).length;
                    const parts = [own > 0 ? `${own} mit deinem Konto` : '', g.usable.length - own - unknownAcc > 0 ? `${g.usable.length - own - unknownAcc} mit anderen Konten` : '',
                      unknownAcc > 0 ? `${unknownAcc} Konto unbekannt` : ''].filter(x => !!x);
                    return (
                      <>
                        {owners && (
                          <Text variant="small" block>
                            Läuft als: <strong>{owners}</strong>
                          </Text>
                        )}
                        {srcOwners && (
                          <Text variant="small" className={mismatch.length > 0 ? styles.warning : styles.muted} block>
                            In der Quelle: {srcOwners}
                          </Text>
                        )}
                        {g.usable.length > 0 && (
                          <Text variant="small" className={styles.muted} block>
                            {g.usable.length} verwendbare Verbindung{g.usable.length === 1 ? '' : 'en'}
                            {own === g.usable.length ? ` (${own === 1 ? 'mit deinem Konto' : 'alle mit deinem Konto'})` : ` (${parts.join(', ')})`}
                          </Text>
                        )}
                      </>
                    );
                  })()}
                </td>
                <td data-label="Aktion">
                  {hasTarget && targetEnvironmentId && (
                    g.status === 'missing' ? (
                      <DefaultButton
                        iconProps={{ iconName: 'Add' }}
                        text="Verbindung anlegen"
                        href={PowerPlatformService.makerNewConnectionUrl(targetEnvironmentId, g.apiName)}
                        target="_blank"
                        rel="noreferrer"
                        disabled={disabled}
                        onClick={() => onCreateClicked(g.apiName)}
                      />
                    ) : (
                      <Link
                        href={PowerPlatformService.makerNewConnectionUrl(targetEnvironmentId, g.apiName)}
                        target="_blank"
                        rel="noreferrer"
                        underline
                        disabled={disabled}
                        onClick={() => onCreateClicked(g.apiName)}
                      >
                        Weitere Verbindung anlegen
                      </Link>
                    )
                  )}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>

      {hasTarget && (
        <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 12 }}>
          {(waitingForConnection || refreshing) && (
            <Spinner size={SpinnerSize.small} label={refreshing ? 'Verbindungen werden geprüft …' : 'Warte auf neue Verbindung – wird automatisch erkannt, sobald du zurückkehrst.'} labelPosition="right" />
          )}
          <Link onClick={onRefresh} disabled={disabled || refreshing} underline>Jetzt erneut prüfen</Link>
          <Link href={targetEnvironmentId ? PowerPlatformService.makerConnectionsUrl(targetEnvironmentId) : undefined} target="_blank" rel="noreferrer" underline>
            Alle Verbindungen im Ziel öffnen
          </Link>
        </Stack>
      )}

      {hasTarget && (() => {
        const all = ownerMismatches(connRefs, connections, connectionSelection, props.currentUser);
        return all.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            <strong>Achtung, anderes Konto als in der Quelle:</strong>{' '}
            {all.map(m => `„${m.ref.displayName}“ läuft in der Quelle als ${m.source}, im Ziel als ${m.target}`).join('; ')}.
            Die Flows laufen im Ziel dann mit diesem anderen Konto. Soll es dasselbe Konto bleiben (z. B. ein Service-Konto): über
            „Weitere Verbindung anlegen“ eine Verbindung anlegen und dabei <strong>mit diesem Konto anmelden</strong> – oder die
            Verbindung vom Besitzer mit dir teilen lassen. Danach wird sie automatisch erkannt und zugeordnet.
          </MessageBar>
        );
      })()}

      {hasTarget && (missing > 0 || assign > 0) && (
        <MessageBar messageBarType={missing > 0 ? MessageBarType.warning : MessageBarType.info} isMultiline>
          {missing > 0
            ? <>Für {missing} Connector{missing === 1 ? '' : 'en'} fehlt im Ziel eine Verbindung. Klicke auf <strong>„Verbindung anlegen“</strong>, melde dich im neuen Tab an und komm hierher zurück – die Verbindung wird automatisch erkannt und zugeordnet. Ohne Verbindung bleiben betroffene Flows nach dem Import ausgeschaltet.</>
            : <>Ordne die vorhandenen Verbindungen unten bei den Verbindungsreferenzen zu.</>}
        </MessageBar>
      )}

      <Text variant="small" className={styles.muted} block>
        Hinweis: Flows laufen mit dem Konto, mit dem in der Verbindung angemeldet wurde – das kann ein anderes sein als
        das der Person, die sie angelegt hat (für Produktion ggf. ein Service-Konto verwenden: beim Anlegen mit diesem Konto
        anmelden). Microsoft-365-Verbindungen wie SharePoint oder Outlook lassen sich nicht mit anderen Benutzern teilen.
      </Text>
    </Stack>
  );
};
