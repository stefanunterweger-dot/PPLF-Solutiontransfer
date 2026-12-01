/** Erhöht die letzte Stelle einer Versionsnummer (1.2.3.4 -> 1.2.3.5). */
export function incrementVersion(version: string): string {
  const parts = (version || '1.0.0.0').split('.').map(p => parseInt(p, 10) || 0);
  while (parts.length < 4) {
    parts.push(0);
  }
  parts[parts.length - 1]++;
  return parts.join('.');
}

/** Vergleicht zwei Versionsnummern: <0 wenn a<b, 0 gleich, >0 wenn a>b. */
export function compareVersions(a: string, b: string): number {
  const pa = (a || '0').split('.').map(p => parseInt(p, 10) || 0);
  const pb = (b || '0').split('.').map(p => parseInt(p, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const d = (pa[i] || 0) - (pb[i] || 0);
    if (d !== 0) {
      return d;
    }
  }
  return 0;
}

export function isValidVersion(version: string): boolean {
  return /^\d+\.\d+(\.\d+){0,2}$/.test((version || '').trim());
}

/** Startet den Download einer base64-kodierten Datei im Browser. */
export function downloadBase64(fileName: string, base64: string): void {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  const blob = new Blob([bytes], { type: 'application/zip' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

export function solutionFileName(uniqueName: string, version: string, managed: boolean, suffix: string = ''): string {
  return `${uniqueName}_${(version || '').replace(/\./g, '_')}${managed ? '_managed' : ''}${suffix}.zip`;
}

export function formatDate(iso?: string): string {
  if (!iso) {
    return '';
  }
  const d = new Date(iso);
  return isNaN(d.getTime()) ? '' : d.toLocaleString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
}

export function formatDuration(seconds: number): string {
  const m = Math.floor(seconds / 60);
  const s = Math.round(seconds % 60);
  return m > 0 ? `${m} min ${s} s` : `${s} s`;
}

export function fileSizeFromBase64(base64: string): string {
  const bytes = Math.floor(base64.length * 3 / 4);
  if (bytes > 1024 * 1024) {
    return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  }
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

export function errorMessage(e: unknown): string {
  if (e instanceof Error) {
    return e.message;
  }
  return String(e);
}
