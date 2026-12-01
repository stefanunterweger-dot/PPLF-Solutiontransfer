// Vorschau-Ersatz für @microsoft/sp-property-pane: erzeugt dieselben Feld-Beschreibungen wie SPFx,
// damit preview/PreviewPropertyPane.tsx die echte Design-Seite der Webpart-Einstellungen darstellen kann.
export enum PropertyPaneFieldType {
  Custom = 1, CheckBox = 2, TextField = 3, Toggle = 5, Dropdown = 6, Label = 7, Slider = 8, Heading = 9,
  ChoiceGroup = 10, Button = 11, HorizontalRule = 12, Link = 13
}

/* eslint-disable @typescript-eslint/no-explicit-any */
const f = (type: PropertyPaneFieldType) => (targetProperty: string, properties: any): any => ({ type, targetProperty, properties });

export const PropertyPaneTextField = f(PropertyPaneFieldType.TextField);
export const PropertyPaneToggle = f(PropertyPaneFieldType.Toggle);
export const PropertyPaneDropdown = f(PropertyPaneFieldType.Dropdown);
export const PropertyPaneLabel = f(PropertyPaneFieldType.Label);
export const PropertyPaneSlider = f(PropertyPaneFieldType.Slider);
export const PropertyPaneChoiceGroup = f(PropertyPaneFieldType.ChoiceGroup);
export const PropertyPaneCheckbox = f(PropertyPaneFieldType.CheckBox);
export const PropertyPaneLink = f(PropertyPaneFieldType.Link);
export const PropertyPaneHorizontalRule = (): any => ({ type: PropertyPaneFieldType.HorizontalRule, targetProperty: '', properties: {} });
export type IPropertyPaneField<T> = { type: PropertyPaneFieldType; targetProperty: string; properties: T };
export type IPropertyPaneCustomFieldProps = any;
export type IPropertyPaneConfiguration = any;
export type IPropertyPanePage = any;
export type IPropertyPaneGroup = any;
export type IPropertyPaneDropdownOption = { key: string | number; text: string };
export type IPropertyPaneChoiceGroupOption = { key: string | number; text: string; iconProps?: { officeFabricIconFontName?: string } };
