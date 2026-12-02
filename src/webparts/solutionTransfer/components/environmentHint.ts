/** Erklärung an der Umgebungsanzahl im Kopfbereich (Rollenfilter der Umgebungsliste). */
export interface IEnvFilterInfo { candidates: number; unknown: number; unchecked: number; discoveryFailed: boolean }

export function environmentHint(total: number, info: IEnvFilterInfo): string {
  let text = `${total} Umgebungen, in denen du System Administrator oder System Customizer bist (aus ${info.candidates} Umgebungen mit Dataverse, auf die du Zugriff hast).`;
  if (info.unknown > 0) {
    text += ` Bei ${info.unknown} war die Prüfung gerade nicht möglich – sie werden vorsichtshalber angezeigt.`;
  }
  if (info.unchecked > 0) {
    text += ` ${info.unchecked} weitere sind noch nicht geprüft – du findest sie unter „Umgebung fehlt?“.`;
  }
  if (info.discoveryFailed) {
    text += ' Hinweis: Die Vorabprüfung (Global Discovery) war nicht erreichbar.';
  }
  return `${text} Neue Rolle bekommen? Oben rechts „Umgebungen neu laden“.`;
}
