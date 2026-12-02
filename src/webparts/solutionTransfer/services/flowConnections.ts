/**
 * Auswertung der Flow-Definition (workflow.clientdata): Welche Verbindungen nutzt ein Cloud-Flow
 * direkt („eingebettet“) statt über eine Verbindungsreferenz?
 * Eingebettete Verbindungen werden beim Transfer nicht umgestellt – der Flow ist im Ziel danach
 * meist ausgeschaltet, bis die Verbindungen im Flow neu ausgewählt werden.
 * Reine Funktion ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

export interface IFlowConnectionInfo {
  /** Connectoren mit Verbindungsreferenz (z. B. shared_sharepointonline) */
  viaReference: string[];
  /** Connectoren mit direkt eingebetteter Verbindung */
  embedded: string[];
}

interface IRawConnRef {
  api?: { name?: string };
  id?: string;
  connection?: { connectionReferenceLogicalName?: string; name?: string };
  connectionReferenceLogicalName?: string;
}

function apiNameOf(key: string, ref: IRawConnRef): string {
  if (ref.api && typeof ref.api.name === 'string' && ref.api.name) {
    return ref.api.name;
  }
  if (typeof ref.id === 'string' && ref.id) {
    const parts = ref.id.split('/');
    return parts[parts.length - 1] || key;
  }
  return key;
}

/** Liest die Verbindungen aus clientdata. Unlesbare Daten → leere Listen (keine Warnung). */
export function parseFlowConnections(clientdata: unknown): IFlowConnectionInfo {
  const info: IFlowConnectionInfo = { viaReference: [], embedded: [] };
  if (!clientdata || typeof clientdata !== 'string') {
    return info;
  }
  let parsed: { properties?: { connectionReferences?: Record<string, IRawConnRef> } };
  try {
    parsed = JSON.parse(clientdata);
  } catch {
    return info;
  }
  const refs = parsed && parsed.properties && parsed.properties.connectionReferences;
  if (!refs || typeof refs !== 'object') {
    return info;
  }
  Object.keys(refs).forEach(key => {
    const ref = refs[key] || {};
    const logical = (ref.connection && ref.connection.connectionReferenceLogicalName) || ref.connectionReferenceLogicalName;
    const api = apiNameOf(key, ref);
    const list = logical ? info.viaReference : info.embedded;
    if (list.indexOf(api) < 0) {
      list.push(api);
    }
  });
  return info;
}
