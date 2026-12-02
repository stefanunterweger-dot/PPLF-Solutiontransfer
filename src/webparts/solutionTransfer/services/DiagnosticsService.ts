import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IDiagnosticResult, IEnvironment } from '../models/types';
import { DataverseService } from './DataverseService';
import { PowerPlatformService } from './PowerPlatformService';
import { transferVersion } from './ObjectTransferService';
import { errorMessage } from './utils';

const FLOW_API = 'https://api.flow.microsoft.com/providers/Microsoft.ProcessSimple';
const POWERAPPS = 'https://api.powerapps.com/providers/Microsoft.PowerApps';
const BAP = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';

function snippet(text: string, max: number = 300): string {
  const t = (text || '').replace(/\s+/g, ' ').trim();
  return t.length > max ? `${t.substring(0, max)} …` : t;
}

/**
 * Lesetests für den Tenant (keine Änderungen): klärt, welche Microsoft-Schnittstellen aus SharePoint
 * im Benutzerkontext funktionieren – Grundlage für die nächsten Ausbaustufen (Meine Flows, Apps ohne Solution).
 */
export async function runReadDiagnostics(
  factory: AadHttpClientFactory,
  pp: PowerPlatformService,
  env: IEnvironment,
  onResult: (r: IDiagnosticResult) => void
): Promise<void> {
  const dv = DataverseService.get(factory, env.instanceUrl);
  const envId = encodeURIComponent(env.id);

  // 1) Zugriff & Rechte im Environment
  try {
    dv.clearAccessCache();
    const privs = ['prvReadSolution', 'prvCreateSolution', 'prvWriteSolution', 'prvDeleteSolution', 'prvExportCustomization', 'prvImportCustomization'];
    const check = await dv.checkAccess(privs);
    const list = privs.map(p => `${p}: ${check.privileges[p] === true ? 'ja' : check.privileges[p] === false ? 'NEIN' : '?'}`).join(', ');
    onResult({
      key: 'access', title: 'Zugriff und Solution-Rechte (Dataverse)',
      status: check.status === 'ok' ? (privs.some(p => check.privileges[p] === false) ? 'warning' : 'ok') : 'error',
      summary: check.status === 'ok' ? `Zugriff ok, accessmode=${check.accessMode}` : `${check.status}: ${check.message || ''}`,
      details: list
    });
  } catch (e) {
    onResult({ key: 'access', title: 'Zugriff und Solution-Rechte (Dataverse)', status: 'error', summary: errorMessage(e) });
  }

  // 2) Umgebungs-Einstellungen "standardmäßig in Solutions"
  try {
    const flags = await dv.getOrganizationFlags();
    onResult({
      key: 'orgflags', title: 'Einstellung „Flows/Apps standardmäßig in Solutions“',
      status: 'info', summary: `Flows: ${String(flags.enableflowsinsolutionbydefault)} · Canvas-Apps: ${String(flags.enablecanvasappsinsolutionsbydefault)}`
    });
  } catch (e) {
    onResult({ key: 'orgflags', title: 'Einstellung „Flows/Apps standardmäßig in Solutions“', status: 'warning', summary: `Nicht lesbar: ${errorMessage(e)}` });
  }

  // 3) Objekte in Dataverse (Etappe 1)
  for (const kind of ['flow', 'app', 'agent'] as const) {
    try {
      const r = await dv.listObjects(kind, '', false);
      onResult({
        key: `dv-${kind}`, title: `Dataverse: ${kind === 'flow' ? 'Cloud-Flows' : kind === 'app' ? 'Canvas-Apps' : 'Agents'} lesbar`,
        status: 'ok', summary: `${r.items.length}${r.more ? '+' : ''} gefunden`
      });
    } catch (e) {
      onResult({ key: `dv-${kind}`, title: `Dataverse: ${kind} lesbar`, status: 'error', summary: errorMessage(e) });
    }
  }
  try {
    const botType = await dv.getEntityTypeCode('bot');
    onResult({ key: 'bottype', title: 'Komponententyp „Agent“ (bot)', status: botType ? 'ok' : 'warning', summary: botType ? `componenttype = ${botType}` : 'nicht gefunden' });
  } catch (e) {
    onResult({ key: 'bottype', title: 'Komponententyp „Agent“ (bot)', status: 'warning', summary: errorMessage(e) });
  }

  // 3b) Dataverse Global Discovery (Vorfilter der Umgebungsliste)
  try {
    const d = await pp.probeDiscovery();
    onResult({
      key: 'discovery', title: 'Dataverse Global Discovery (Vorfilter der Umgebungsliste)',
      status: d.ok ? 'ok' : 'warning',
      summary: d.ok ? `Funktioniert – ${d.count} Umgebungen, in denen du als Dataverse-Benutzer eingetragen bist`
        : 'Nicht erreichbar – die Umgebungsliste prüft dann nur Umgebungen aus make.powerapps.com einzeln (mehr Aufrufe), Umgebungen nur als Admin werden nicht angezeigt',
      details: d.error ? snippet(d.error) : undefined
    });
  } catch (e) {
    onResult({ key: 'discovery', title: 'Dataverse Global Discovery (Vorfilter der Umgebungsliste)', status: 'warning', summary: errorMessage(e) });
  }

  // 4) Power-Automate-API mit dem vorhandenen PowerApps-Token (entscheidet über neue Freigabe für "Meine Flows")
  try {
    const r = await pp.probe('GET', `${FLOW_API}/environments/${envId}/flows?api-version=2016-11-01&$top=5`);
    let detail = snippet(r.text);
    if (r.status === 200) {
      try {
        const body = JSON.parse(r.text) as { value?: { properties?: { workflowEntityId?: string; displayName?: string } }[] };
        const v = body.value || [];
        detail = `${v.length} Flows; mit workflowEntityId: ${v.filter(f => !!f.properties?.workflowEntityId).length}`;
      } catch {
        // Text anzeigen
      }
    }
    onResult({
      key: 'flowapi', title: 'Power-Automate-API mit vorhandenem Token (Meine Flows)',
      status: r.status === 200 ? 'ok' : 'warning',
      summary: r.status === 200 ? 'Funktioniert – keine neue Freigabe nötig' : `HTTP ${r.status} – Freigabe „Microsoft Flow Service / Flows.Read.All“ voraussichtlich nötig`,
      details: detail
    });
  } catch (e) {
    onResult({ key: 'flowapi', title: 'Power-Automate-API mit vorhandenem Token (Meine Flows)', status: 'warning', summary: `Kein Zugriff (CORS/Netzwerk/Token): ${errorMessage(e)}` });
  }

  // 5) PowerApps-API: Apps und almMode (Erkennung "in Dataverse oder nicht")
  let firstAppName: string | undefined;
  try {
    const r = await pp.probe('GET', `${POWERAPPS}/apps?api-version=2016-11-01&$top=10&$filter=${encodeURIComponent(`environment eq '${env.id}'`)}`);
    let summary = `HTTP ${r.status}`;
    if (r.status === 200) {
      const body = JSON.parse(r.text) as { value?: { name: string; properties?: { almMode?: string; displayName?: string } }[] };
      const v = body.value || [];
      firstAppName = v.length > 0 ? v[0].name : undefined;
      const modes: Record<string, number> = {};
      v.forEach(a => { const m = a.properties?.almMode || '(leer)'; modes[m] = (modes[m] || 0) + 1; });
      summary = `${v.length} Apps; almMode: ${Object.keys(modes).map(k => `${k}=${modes[k]}`).join(', ') || '–'}`;
    }
    onResult({ key: 'appsapi', title: 'PowerApps-API: Apps und „almMode“', status: r.status === 200 ? 'ok' : 'warning', summary, details: r.status === 200 ? undefined : snippet(r.text) });
  } catch (e) {
    onResult({ key: 'appsapi', title: 'PowerApps-API: Apps und „almMode“', status: 'warning', summary: errorMessage(e) });
  }

  // 6) BAP-Paket-Abhängigkeiten (Legacy-Paketweg für Apps ohne Solution)
  if (firstAppName) {
    try {
      const r = await pp.probe('POST', `${BAP}/environments/${envId}/listPackageResources?api-version=2016-11-01`,
        { baseResourceIds: [`/providers/Microsoft.PowerApps/apps/${firstAppName}`] });
      let summary = `HTTP ${r.status}`;
      if (r.status === 200) {
        try {
          const body = JSON.parse(r.text) as { resources?: Record<string, unknown> };
          summary = `Funktioniert – ${Object.keys(body.resources || {}).length} Ressourcen im Abhängigkeitsgraph`;
        } catch {
          summary = 'HTTP 200';
        }
      }
      onResult({
        key: 'bap', title: 'Paket-Abhängigkeiten (listPackageResources) aus SharePoint',
        status: r.status === 200 ? 'ok' : 'warning', summary, details: r.status === 200 ? undefined : snippet(r.text)
      });
    } catch (e) {
      onResult({ key: 'bap', title: 'Paket-Abhängigkeiten (listPackageResources) aus SharePoint', status: 'warning', summary: `Kein Zugriff (CORS/Netzwerk): ${errorMessage(e)}` });
    }
  } else {
    onResult({ key: 'bap', title: 'Paket-Abhängigkeiten (listPackageResources) aus SharePoint', status: 'info', summary: 'Übersprungen – keine App im Environment gefunden' });
  }
}

/**
 * Schreibtest (nur auf ausdrücklichen Klick): legt ein Test-Transfer-Paket an, nimmt – falls vorhanden – einen
 * eigenen Flow auf und löscht das Paket sofort wieder. Die Komponenten selbst bleiben unverändert.
 */
export async function runWriteDiagnostics(
  factory: AadHttpClientFactory,
  env: IEnvironment,
  onResult: (r: IDiagnosticResult) => void
): Promise<void> {
  const dv = DataverseService.get(factory, env.instanceUrl);
  const uniqueName = 'pplf_xfer_diagnosetest';
  let solutionId = '';
  try {
    const sol = await dv.ensureTransferSolution(uniqueName, 'Transfer: Diagnosetest', transferVersion(new Date()));
    solutionId = sol.solution.solutionid;
    onResult({ key: 'w-create', title: 'Transfer-Paket anlegen', status: 'ok', summary: 'Angelegt' });
  } catch (e) {
    onResult({ key: 'w-create', title: 'Transfer-Paket anlegen', status: 'error', summary: errorMessage(e) });
    return;
  }
  try {
    const mine = await dv.listObjects('flow', '', true);
    if (mine.items.length > 0) {
      await dv.addSolutionComponent(uniqueName, mine.items[0].id, 29, true);
      onResult({ key: 'w-add', title: 'Komponente aufnehmen (AddSolutionComponent)', status: 'ok', summary: `Flow „${mine.items[0].name}“ aufgenommen` });
    } else {
      onResult({ key: 'w-add', title: 'Komponente aufnehmen (AddSolutionComponent)', status: 'info', summary: 'Übersprungen – kein eigener Flow in Dataverse' });
    }
  } catch (e) {
    onResult({ key: 'w-add', title: 'Komponente aufnehmen (AddSolutionComponent)', status: 'error', summary: errorMessage(e) });
  }
  try {
    await dv.deleteSolution(solutionId);
    onResult({ key: 'w-delete', title: 'Transfer-Paket wieder löschen', status: 'ok', summary: 'Gelöscht (Komponenten unverändert)' });
  } catch (e) {
    onResult({ key: 'w-delete', title: 'Transfer-Paket wieder löschen', status: 'error', summary: `${errorMessage(e)} – bitte „${uniqueName}“ manuell löschen` });
  }
}
