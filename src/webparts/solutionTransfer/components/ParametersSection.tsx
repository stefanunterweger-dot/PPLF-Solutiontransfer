import * as React from 'react';
import {
  Dropdown, IDropdownOption, Link, MessageBar, MessageBarType, Spinner, Stack, Text, TextField, Icon, TooltipHost
} from '@fluentui/react';
import { EnvVarType, IConnection, IConnectionReference, IEnvironmentVariable } from '../models/types';
import { ICurrentUser, ownerLabel, ownerMismatches, sourceOwnerLabel } from '../services/connectionOwner';
import { PowerPlatformService } from '../services/PowerPlatformService';
import styles from './SolutionTransfer.module.scss';

export interface IParametersSectionProps {
  loading: boolean;
  error?: string;
  connectionsError?: string;
  targetEnvironmentId: string;
  envVars: IEnvironmentVariable[];
  connRefs: IConnectionReference[];
  connections: IConnection[];
  envVarValues: Record<string, string>;
  connectionSelection: Record<string, string>;
  disabled: boolean;
  onEnvVarChange: (schemaName: string, value: string) => void;
  onConnectionChange: (logicalName: string, connectionId: string) => void;
  onReloadConnections: () => void;
  onCreateClicked: () => void;
  /** Angemeldete Person – eigene Verbindungen werden als „deine“ gekennzeichnet */
  currentUser?: ICurrentUser;
}

const TYPE_LABELS: Record<number, string> = {
  [EnvVarType.String]: 'Text',
  [EnvVarType.Number]: 'Zahl',
  [EnvVarType.Boolean]: 'Ja/Nein',
  [EnvVarType.Json]: 'JSON',
  [EnvVarType.DataSource]: 'Datenquelle',
  [EnvVarType.Secret]: 'Geheimnis (Key Vault)'
};

export const ParametersSection: React.FC<IParametersSectionProps> = (props) => {
  const {
    loading, error, connectionsError, envVars, connRefs, connections, envVarValues, connectionSelection,
    disabled, onEnvVarChange, onConnectionChange, onReloadConnections, onCreateClicked, targetEnvironmentId
  } = props;

  if (loading) {
    return <Spinner label="Umgebungsvariablen und Verbindungsreferenzen werden analysiert …" />;
  }
  if (error) {
    return <MessageBar messageBarType={MessageBarType.warning}>{error}</MessageBar>;
  }
  if (envVars.length === 0 && connRefs.length === 0) {
    return <Text className={styles.muted}>Die Solution enthält keine Umgebungsvariablen und keine Verbindungsreferenzen.</Text>;
  }

  return (
    <Stack tokens={{ childrenGap: 16 }}>
      {envVars.length > 0 && (
        <div>
          <Text block className={styles.sectionLabel}>
            Umgebungsvariablen ({envVars.length})
          </Text>
          <Text variant="small" className={styles.muted} block>
            Leeres Feld = Wert im Ziel bleibt unverändert bzw. der Standardwert wird verwendet.
          </Text>
          <table className={styles.paramTable}>
            <thead>
              <tr>
                <th style={{ width: '30%' }}>Variable</th>
                <th style={{ width: '25%' }}>Quelle (aktuell)</th>
                <th>Wert im Ziel</th>
              </tr>
            </thead>
            <tbody>
              {envVars.map(v => {
                const key = v.schemaname.toLowerCase();
                const value = envVarValues[key] ?? '';
                const missing = !value && !v.targetValue && !v.defaultValue;
                return (
                  <tr key={v.schemaname}>
                    <td>
                      <Text block>{v.displayname}</Text>
                      <Text variant="small" className={styles.muted} block>{v.schemaname} · {TYPE_LABELS[v.type] || v.type}</Text>
                    </td>
                    <td data-label="Quelle (aktuell)">
                      <Text variant="small" className={styles.muted} block>
                        {v.sourceValue !== undefined ? v.sourceValue : <em>kein Wert</em>}
                      </Text>
                      {v.defaultValue && (
                        <Text variant="small" className={styles.muted} block>Standard: {v.defaultValue}</Text>
                      )}
                    </td>
                    <td data-label="Wert im Ziel">
                      {v.type === EnvVarType.Boolean ? (
                        <Dropdown
                          options={[
                            { key: '', text: '(unverändert)' },
                            { key: 'yes', text: 'Ja' },
                            { key: 'no', text: 'Nein' }
                          ]}
                          selectedKey={value}
                          disabled={disabled}
                          ariaLabel={`Wert im Ziel für ${v.displayname}`}
                          onChange={(_, o) => onEnvVarChange(key, (o?.key as string) || '')}
                        />
                      ) : (
                        <TextField
                          value={value}
                          disabled={disabled}
                          ariaLabel={`Wert im Ziel für ${v.displayname}`}
                          multiline={v.type === EnvVarType.Json}
                          autoAdjustHeight={v.type === EnvVarType.Json}
                          type={v.type === EnvVarType.Number ? 'number' : 'text'}
                          placeholder={v.targetValue !== undefined ? '' : v.defaultValue ? `Standard: ${v.defaultValue}` : 'Wert eingeben'}
                          onChange={(_, val) => onEnvVarChange(key, val || '')}
                        />
                      )}
                      {v.targetValue !== undefined && (
                        <Text variant="small" className={styles.muted} block>Aktuell im Ziel: {v.targetValue}</Text>
                      )}
                      {missing && (
                        <Text variant="small" className={styles.warning} block>
                          <Icon iconName="Warning" /> Kein Wert im Ziel und kein Standardwert
                        </Text>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {connRefs.length > 0 && (
        <div>
          <div className={styles.paramHeader}>
            <Text className={styles.sectionLabel}>
              Verbindungsreferenzen ({connRefs.length})
            </Text>
            <div className={styles.paramLinks}>
              <Link onClick={onReloadConnections} disabled={disabled} underline>Verbindungen neu laden</Link>
              <Link href={PowerPlatformService.makerConnectionsUrl(targetEnvironmentId)} target="_blank" rel="noreferrer" underline onClick={onCreateClicked}>
                Verbindungen im Ziel öffnen
              </Link>
            </div>
          </div>
          {connectionsError && (
            <MessageBar messageBarType={MessageBarType.warning}>
              Verbindungen im Ziel konnten nicht geladen werden: {connectionsError}
            </MessageBar>
          )}
          <table className={styles.paramTable}>
            <thead>
              <tr>
                <th style={{ width: '35%' }}>Verbindungsreferenz</th>
                <th>Verbindung im Ziel</th>
              </tr>
            </thead>
            <tbody>
              {connRefs.map(r => {
                const key = r.logicalName.toLowerCase();
                const apiName = PowerPlatformService.apiNameFromConnectorId(r.connectorId);
                const matching = connections.filter(c => c.apiName.toLowerCase() === apiName.toLowerCase());
                const options: IDropdownOption[] = [
                  { key: '', text: r.targetConnectionId ? '(bestehende Zuordnung beibehalten)' : '(nicht zuordnen)' },
                  ...matching.map(c => ({
                    key: c.id,
                    disabled: !PowerPlatformService.isUsable(c),
                    text: `${c.displayName} – läuft als ${ownerLabel(c, props.currentUser)}${c.status && c.status !== 'Connected' ? ` (${c.status})` : ''}`
                  }))
                ];
                const selected = connectionSelection[key] || '';
                const unresolved = !selected && !r.targetConnectionId;
                const mismatch = ownerMismatches([r], connections, connectionSelection, props.currentUser)[0];
                return (
                  <tr key={r.logicalName}>
                    <td>
                      <Text block>{r.displayName}</Text>
                      <Text variant="small" className={styles.muted} block>{PowerPlatformService.connectorLabel(apiName)} · {r.logicalName}</Text>
                      {r.sourceOwner && (
                        <Text variant="small" className={styles.muted} block>In der Quelle: {sourceOwnerLabel(r.sourceOwner, props.currentUser)}</Text>
                      )}
                    </td>
                    <td data-label="Verbindung im Ziel">
                      <Dropdown
                        options={options}
                        ariaLabel={`Verbindung im Ziel für ${r.displayName}`}
                        selectedKey={selected}
                        disabled={disabled}
                        onChange={(_, o) => onConnectionChange(key, (o?.key as string) || '')}
                      />
                      {matching.length === 0 && (
                        <Text variant="small" className={styles.warning} block>
                          <Icon iconName="Warning" /> Keine Verbindung für diesen Connector im Ziel vorhanden (oder nicht mit dir geteilt).{' '}
                          <Link href={PowerPlatformService.makerNewConnectionUrl(targetEnvironmentId, apiName)} target="_blank" rel="noreferrer" underline onClick={onCreateClicked}>
                            Verbindung anlegen
                          </Link>
                        </Text>
                      )}
                      {mismatch && (
                        <Text variant="small" className={styles.warning} block>
                          <Icon iconName="Warning" /> Anderes Konto als in der Quelle: dort läuft sie als {mismatch.source}, im Ziel als {mismatch.target}.
                          Soll es dasselbe Konto bleiben: Verbindung mit diesem Konto anlegen (dabei mit ihm anmelden) oder teilen lassen.{' '}
                          <Link href={PowerPlatformService.makerNewConnectionUrl(targetEnvironmentId, apiName)} target="_blank" rel="noreferrer" underline onClick={onCreateClicked}>
                            Verbindung anlegen
                          </Link>
                        </Text>
                      )}
                      {unresolved && matching.length > 0 && (
                        <TooltipHost content="Flows, die diese Referenz verwenden, werden nach dem Import nicht aktiviert.">
                          <Text variant="small" className={styles.warning} block>
                            <Icon iconName="Warning" /> Ohne Zuordnung bleiben betroffene Flows aus.
                          </Text>
                        </TooltipHost>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </Stack>
  );
};
