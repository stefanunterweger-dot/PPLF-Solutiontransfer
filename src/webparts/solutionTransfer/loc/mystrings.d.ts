declare interface ISolutionTransferWebPartStrings {
  PropertyPaneDescription: string;
  GeneralGroupName: string;
  SafetyGroupName: string;
  LogGroupName: string;
  TitleFieldLabel: string;
  LogListFieldLabel: string;
  LogListNone: string;
  LogListHint: string;
  DefaultManagedLabel: string;
  AllowProductionLabel: string;
  AllowUnmanagedToProductionLabel: string;
  HelpUrlLabel: string;
  HelpUrlDescription: string;
  HelpUrlInvalid: string;
  DiagnosticsModeLabel: string;
  DiagnosticsModeHint: string;
  HiddenSolutionsLabel: string;
  HiddenSolutionsDescription: string;
  HiddenSolutionsInvalid: string;
  OwnOnlyInDefaultLabel: string;
}

declare module 'SolutionTransferWebPartStrings' {
  const strings: ISolutionTransferWebPartStrings;
  export = strings;
}
