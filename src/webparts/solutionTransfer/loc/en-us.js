define([], function () {
  return {
    PropertyPaneDescription: 'Settings for Power Platform Transfer. Colours, logo, background images and texts are on the "Design" page – click "Next" at the bottom.',
    GeneralGroupName: 'General',
    SafetyGroupName: 'Safety',
    LogGroupName: 'Log',
    TitleFieldLabel: 'Title',
    LogListFieldLabel: 'Log list',
    LogListNone: '(no log)',
    LogListHint: 'Create the list with scripts/New-PowerPlatformTransferLogList.ps1.',
    DefaultManagedLabel: 'Export as managed by default',
    AllowProductionLabel: 'Allow import into production environments',
    AllowUnmanagedToProductionLabel: 'Allow unmanaged solutions in production',
    OwnOnlyInDefaultLabel: 'Default environment: only own solutions, flows, apps and agents',
    HiddenSolutionsLabel: 'Hidden solutions',
    HiddenSolutionsDescription: 'Unique names, one pattern per line. * = any characters, ? = exactly one character. Default: solutions created automatically by Microsoft Lists and SharePoint library templates. Recurring names are listed on the Diagnostics tab.',
    HiddenSolutionsInvalid: 'Only letters, digits, _, * and ? are allowed (one pattern per line).',
    HelpUrlLabel: 'Link for permission requests (optional)',
    HelpUrlDescription: 'Shown to users who lack permissions – e.g. a form, ticket link or Teams page.',
    HelpUrlInvalid: 'Please enter a link starting with https://.',
    DiagnosticsModeLabel: 'Diagnostics mode (admins)',
    DiagnosticsModeHint: 'Shows the "Diagnostics" tab to test which Microsoft APIs work in the tenant. Enable on admin pages only.'
  };
});
