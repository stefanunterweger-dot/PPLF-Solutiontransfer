import * as React from 'react';
import { Link, Panel, PanelType, Stack, Text } from '@fluentui/react';
import styles from './SolutionTransfer.module.scss';

export interface IRightsHelpPanelProps {
  isOpen: boolean;
  helpUrl?: string;
  onDismiss: () => void;
}

/** Erklärt Endbenutzern, welche Rollen sie in Quelle und Ziel brauchen. */
export const RightsHelpPanel: React.FC<IRightsHelpPanelProps> = ({ isOpen, helpUrl, onDismiss }) => (
  <Panel
    isOpen={isOpen}
    onDismiss={onDismiss}
    type={PanelType.medium}
    headerText="Welche Rechte brauche ich?"
    closeButtonAriaLabel="Schließen"
    isLightDismiss
  >
    <Stack tokens={{ childrenGap: 16 }} styles={{ root: { paddingTop: 8 } }}>
      <Text block>
        Das Webpart arbeitet immer mit <strong>deinem</strong> Konto. Es kann nur, was du selbst in den
        Environments darfst. Die wichtigsten Rechte prüft das Webpart vorab, sobald du Quelle und Ziel auswählst
        (Abschnitt „Prüfung → Deine Rechte“). Die Prüfung ist keine Garantie: Rechte für einzelne Bausteine
        (z. B. Key Vault, Verbindungen) zeigen sich ggf. erst beim Import.
      </Text>

      <div>
        <h4 className={styles.sectionLabel}>Quell-Environment</h4>
        <ul className={styles.helpList}>
          <li>Rolle <strong>System Customizer</strong> (oder System Administrator).</li>
          <li>Damit darfst du Solutions lesen und exportieren und optional die Version erhöhen.</li>
        </ul>
      </div>

      <div>
        <h4 className={styles.sectionLabel}>Ziel-Environment</h4>
        <ul className={styles.helpList}>
          <li>Rolle <strong>System Customizer</strong> (oder System Administrator) – Solutions importieren.</li>
          <li>
            <strong>System Administrator</strong> ist nötig, wenn die Solution <strong>Plug-ins</strong> oder{' '}
            <strong>Sicherheitsrollen</strong> enthält.
          </li>
          <li>Für Verbindungen: Du legst im Ziel eigene Verbindungen an (oder nutzt mit dir geteilte).</li>
          <li>Umgebungsvariablen vom Typ „Geheimnis“: zusätzlich Rolle „Key Vault Secrets User“ im Azure Key Vault.</li>
        </ul>
      </div>

      <div>
        <h4 className={styles.sectionLabel}>Damit ein Environment in der Auswahl erscheint</h4>
        <ul className={styles.helpList}>
          <li>
            Zusätzlich die Rolle <strong>Environment Maker</strong> (oder System Administrator) – dann erscheint das
            Environment sicher in der Liste. Bist du nur System Customizer, fehlt es dort unter Umständen.
          </li>
          <li>
            Fehlt ein Environment, nutze <strong>„Environment fehlt?“</strong> unter der Auswahl und gib die
            Environment-URL ein (z. B. https://contoso.crm4.dynamics.com).
          </li>
        </ul>
      </div>

      <div>
        <h4 className={styles.sectionLabel}>Hinweise für Admins</h4>
        <ul className={styles.helpList}>
          <li>Rollen können direkt oder über <strong>Entra-Gruppen-Teams</strong> vergeben werden (Owner-Teams zählen für die Environment-Liste nicht).</li>
          <li>Empfehlung: eine Entra-Gruppe je Environment mit den Rollen <em>System Customizer</em> + <em>Environment Maker</em>.</li>
          <li>Benutzer brauchen eine gültige Power-Apps-/Power-Automate-Lizenz, sonst werden Rechte eingeschränkt.</li>
          <li>Ist im Ziel „Nicht verwaltete Anpassungen blockieren“ aktiv, sind nur verwaltete Solutions möglich.</li>
        </ul>
      </div>

      {helpUrl && (
        <Text block>
          Rechte fehlen? <Link href={helpUrl} target="_blank" rel="noreferrer" underline>Zugriff anfragen</Link>
        </Text>
      )}
    </Stack>
  </Panel>
);
