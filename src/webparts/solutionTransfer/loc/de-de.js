define([], function () {
  return {
    PropertyPaneDescription: 'Einstellungen für „Power Platform Transfer“. Farben, Logo, Hintergrundbilder und Texte findest du auf der Seite „Design“ – unten auf „Weiter“ klicken.',
    GeneralGroupName: 'Allgemein',
    SafetyGroupName: 'Sicherheit',
    LogGroupName: 'Protokoll',
    TitleFieldLabel: 'Titel',
    LogListFieldLabel: 'Protokoll-Liste',
    LogListNone: '(kein Protokoll)',
    LogListHint: 'Liste mit dem Skript scripts/New-PowerPlatformTransferLogList.ps1 anlegen.',
    DefaultManagedLabel: 'Standardmäßig als verwaltet (managed) exportieren',
    AllowProductionLabel: 'Import in Produktions-Environments erlauben',
    AllowUnmanagedToProductionLabel: 'Nicht verwaltete Solutions in Produktion erlauben',
    OwnOnlyInDefaultLabel: 'In der Standardumgebung nur eigene Solutions, Flows, Apps und Agents',
    HiddenSolutionsLabel: 'Ausgeblendete Solutions',
    HiddenSolutionsDescription: 'Eindeutige Namen, eine Zeile je Muster. * = beliebig viele Zeichen, ? = genau ein Zeichen. Standard: Solutions, die Microsoft für Microsoft-Lists- und SharePoint-Bibliotheksvorlagen automatisch anlegt. Wiederkehrende Namen findest du im Diagnose-Reiter.',
    HiddenSolutionsInvalid: 'Erlaubt sind nur Buchstaben, Ziffern, _, * und ? (ein Muster je Zeile).',
    HelpUrlLabel: 'Link für Rechte-Anfrage (optional)',
    HelpUrlDescription: 'Wird Benutzern angezeigt, denen Rechte fehlen – z. B. ein Formular, Ticket-Link oder eine Teams-Seite.',
    HelpUrlInvalid: 'Bitte einen Link beginnend mit https:// eingeben.',
    DiagnosticsModeLabel: 'Diagnosemodus (für Admins)',
    DiagnosticsModeHint: 'Zeigt den Tab „Diagnose“: prüft, welche Microsoft-Schnittstellen im Tenant funktionieren. Nur auf Admin-Seiten einschalten.'
  };
});
