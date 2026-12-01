import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';

/**
 * Lädt Bilder für das Design (Logo, Kopfbereich, Hintergrund) in die "Website-Ressourcen" der aktuellen
 * SharePoint-Website (Ordner "PPLF-SolutionTransfer"). Läuft im Kontext des angemeldeten Benutzers –
 * wer die Seite bearbeiten darf, darf dort in der Regel auch hochladen. Leser der Seite haben Lesezugriff.
 */
export class AssetService {
  private static readonly FOLDER = 'PPLF-SolutionTransfer';

  constructor(private readonly _http: SPHttpClient, private readonly _webUrl: string) {}

  public async uploadImage(file: File, purpose: string): Promise<string> {
    const originalExt = (/\.([a-z0-9]+)$/i.exec(file.name) || ['', ''])[1].toLowerCase();
    if (['png', 'jpg', 'jpeg', 'webp', 'gif'].indexOf(originalExt) < 0) {
      throw new Error('Nur Bilder im Format PNG, JPG, WEBP oder GIF sind erlaubt.');
    }
    const libRoot = await this._ensureSiteAssets();
    const folder = `${libRoot}/${AssetService.FOLDER}`;
    await this._ensureFolder(folder);

    const prepared = await this._prepareImage(file, purpose);
    const ext = prepared.ext;
    const base = file.name.replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9äöüÄÖÜß_-]+/g, '-').replace(/^-+|-+$/g, '').substr(0, 40) || 'bild';
    const d = new Date();
    const pad = (n: number): string => (n < 10 ? '0' : '') + n;
    const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
    // Vorhandene Dateien nie überschreiben – bei Namensgleichheit mit Zusatz -2, -3 … erneut versuchen
    let res: SPHttpClientResponse | undefined;
    for (let attempt = 1; attempt <= 5; attempt++) {
      const name = `${purpose}-${base}-${stamp}${attempt > 1 ? '-' + attempt : ''}.${ext}`;
      res = await this._http.post(
        `${this._webUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${this._q(folder)}')/Files/AddUsingPath(decodedurl='${this._q(name)}',overwrite=false)`,
        SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' }, body: prepared.blob }
      );
      if (res.ok || (res.status !== 409 && res.status !== 400)) {
        break;
      }
    }
    const json = await this._json<{ ServerRelativeUrl: string }>(res as SPHttpClientResponse);
    return new URL(this._webUrl).origin + json.ServerRelativeUrl;
  }

  /**
   * Verkleinert große Bilder vor dem Upload (jeder Seitenaufruf lädt das Bild): Fotos auf max. 2400 px Breite als JPEG,
   * Logos auf max. 256 px Höhe als PNG (Transparenz bleibt). Kleine Dateien bleiben unverändert.
   */
  private async _prepareImage(file: File, purpose: string): Promise<{ blob: Blob; ext: string }> {
    const isLogo = purpose === 'logo';
    let img: HTMLImageElement;
    const objectUrl = URL.createObjectURL(file);
    try {
      img = await new Promise<HTMLImageElement>((resolve, reject) => {
        const i = new Image();
        i.onload = () => resolve(i);
        i.onerror = () => reject(new Error('Die Datei konnte nicht als Bild gelesen werden.'));
        i.src = objectUrl;
      });
    } finally {
      URL.revokeObjectURL(objectUrl);
    }
    const w = img.naturalWidth;
    const h = img.naturalHeight;
    // Immer neu kodieren: entfernt Metadaten wie GPS-Position, Kamera und Aufnahmezeit (die Bilder sieht jeder Leser)
    const scale = isLogo ? Math.min(1, 256 / h) : Math.min(1, 2400 / w);
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(w * scale));
    canvas.height = Math.max(1, Math.round(h * scale));
    const ctx2d = canvas.getContext('2d');
    if (!ctx2d) {
      throw new Error('Das Bild konnte nicht verarbeitet werden.');
    }
    ctx2d.drawImage(img, 0, 0, canvas.width, canvas.height);
    const type = isLogo ? 'image/png' : 'image/jpeg';
    const blob = await new Promise<Blob | null>(resolve => canvas.toBlob(b => resolve(b), type, 0.85));
    if (!blob) {
      throw new Error('Das Bild konnte nicht verarbeitet werden.');
    }
    return { blob, ext: isLogo ? 'png' : 'jpg' };
  }

  /**
   * Vorname aus dem SharePoint-Benutzerprofil. Fallback nur bei eindeutigem Format "Nachname, Vorname" –
   * sonst lieber keine Anrede als eine falsche (Anzeigenamen sind oft "Nachname Vorname").
   */
  public async getMyFirstName(loginName: string, displayName: string): Promise<string | undefined> {
    try {
      // Datensparsam: nur die Eigenschaft "FirstName" statt des ganzen Profils
      const account = ('i:0#.f|membership|' + (loginName || '')).replace(/'/g, "''");
      const res = await this._http.get(
        `${this._webUrl}/_api/SP.UserProfiles.PeopleManager/GetUserProfilePropertyFor(accountName=@v,propertyName='FirstName')?@v='${encodeURIComponent(account)}'`,
        SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' } }
      );
      if (res.ok) {
        const data = await res.json() as { value?: string };
        if (data.value && data.value.trim()) {
          return data.value.trim();
        }
      }
    } catch {
      // Profil nicht erreichbar → Fallback
    }
    const m = /^[^,]+,\s*([^\s,]+)/.exec(displayName || '');
    return m ? m[1] : undefined;
  }

  private async _ensureSiteAssets(): Promise<string> {
    const res = await this._http.post(
      `${this._webUrl}/_api/web/lists/EnsureSiteAssetsLibrary?$select=Id`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    const list = await this._json<{ Id: string }>(res);
    const rootRes = await this._http.get(
      `${this._webUrl}/_api/web/lists(guid'${list.Id}')/RootFolder?$select=ServerRelativeUrl`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    return (await this._json<{ ServerRelativeUrl: string }>(rootRes)).ServerRelativeUrl;
  }

  private async _ensureFolder(serverRelativeUrl: string): Promise<void> {
    const check = await this._http.get(
      `${this._webUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${this._q(serverRelativeUrl)}')?$select=Exists`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    if (check.ok) {
      const f = await check.json() as { Exists?: boolean };
      if (f.Exists) {
        return;
      }
    }
    const res = await this._http.post(
      `${this._webUrl}/_api/web/folders/AddUsingPath(decodedurl='${this._q(serverRelativeUrl)}')`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    await this._json<unknown>(res);
  }

  /** Einfache Anführungszeichen in OData-Literalen verdoppeln, Rest URL-kodieren */
  private _q(value: string): string {
    return encodeURIComponent(value.replace(/'/g, "''"));
  }

  private async _json<T>(res: SPHttpClientResponse): Promise<T> {
    if (!res.ok) {
      let msg = `${res.status} ${res.statusText}`;
      try {
        const body = await res.json() as { 'odata.error'?: { message?: { value?: string } }; error?: { message?: string } };
        msg = (body['odata.error'] && body['odata.error'].message && body['odata.error'].message.value) ||
          (body.error && body.error.message) || msg;
      } catch {
        // Antwort ohne JSON – Statuszeile reicht
      }
      if (res.status === 403) {
        msg = 'Keine Berechtigung, in die Website-Ressourcen hochzuladen. ' + msg;
      }
      throw new Error(msg);
    }
    return await res.json() as T;
  }
}
