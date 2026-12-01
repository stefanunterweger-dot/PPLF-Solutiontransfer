define([], function () {
  return {
    PropertyPaneDescription: 'Settings for Solution Transfer. Colours, logo, background images and texts are on the "Design" page – click "Next" at the bottom.',
    GeneralGroupName: 'General',
    SafetyGroupName: 'Safety',
    LogGroupName: 'Log',
    TitleFieldLabel: 'Title',
    LogListFieldLabel: 'Log list',
    LogListNone: '(no log)',
    LogListHint: 'Create the list with scripts/New-SolutionTransferLogList.ps1.',
    DefaultManagedLabel: 'Export as managed by default',
    AllowProductionLabel: 'Allow import into production environments',
    AllowUnmanagedToProductionLabel: 'Allow unmanaged solutions in production',
    HelpUrlLabel: 'Link for permission requests (optional)',
    HelpUrlDescription: 'Shown to users who lack permissions – e.g. a form, ticket link or Teams page.',
    HelpUrlInvalid: 'Please enter a link starting with https://.',
    DiagnosticsModeLabel: 'Diagnostics mode (admins)',
    DiagnosticsModeHint: 'Shows the "Diagnostics" tab to test which Microsoft APIs work in the tenant. Enable on admin pages only.'
  };
});
