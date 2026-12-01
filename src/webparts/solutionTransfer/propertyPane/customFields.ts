import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import {
  type IPropertyPaneCustomFieldProps,
  type IPropertyPaneField,
  PropertyPaneFieldType
} from '@microsoft/sp-property-pane';
import { ColorFieldControl, type IColorFieldControlProps } from './ColorFieldControl';
import { ImageFieldControl, type IImageFieldControlProps } from './ImageFieldControl';
import { PresetGalleryControl, type IPresetGalleryControlProps } from './PresetGalleryControl';

/**
 * Eigene Felder für die SharePoint-Property-Pane (Farbe, Bild).
 * Bewusst ohne @pnp/spfx-property-controls: die aktuelle Version ist an eine ältere SPFx-/React-Version
 * gebunden und würde das Paket stark vergrößern.
 */

const roots = new WeakMap<HTMLElement, Root>();

function renderInto(elem: HTMLElement, element: React.ReactElement): void {
  let root = roots.get(elem);
  if (!root) {
    root = createRoot(elem);
    roots.set(elem, root);
  }
  root.render(element);
}

function dispose(elem: HTMLElement): void {
  const root = roots.get(elem);
  if (root) {
    root.unmount();
    roots.delete(elem);
  }
}

type ChangeCallback = (targetProperty?: string, newValue?: unknown) => void;

function customField<P extends object>(
  targetProperty: string,
  component: React.FC<P>,
  props: Omit<P, 'onChange' | 'onChangeProperty'>
): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return {
    type: PropertyPaneFieldType.Custom,
    targetProperty,
    properties: {
      key: `pplf-${targetProperty}`,
      onRender: (elem: HTMLElement, _ctx?: unknown, changeCallback?: ChangeCallback) => {
        const full = {
          ...(props as unknown as P),
          onChange: (value: string) => { if (changeCallback) { changeCallback(targetProperty, value); } },
          // für Felder, die mehrere Eigenschaften setzen (z. B. Vorlagen-Verwaltung)
          onChangeProperty: (property: string, value: unknown) => { if (changeCallback) { changeCallback(property, value); } }
        } as P;
        renderInto(elem, React.createElement(component as React.FC<P>, full));
      },
      onDispose: (elem: HTMLElement) => dispose(elem)
    }
  };
}

const HintText: React.FC<{ text: string }> = ({ text }) =>
  React.createElement('div', { style: { fontSize: 12, lineHeight: '16px', color: '#605e5c', margin: '-4px 0 8px 0' } }, text);

/** Kleiner grauer Hinweistext (PropertyPaneLabel erscheint in SharePoint fett wie eine Feldbeschriftung) */
export function PropertyPaneHint(key: string, text: string): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return {
    type: PropertyPaneFieldType.Custom,
    targetProperty: key,
    properties: {
      key: `pplf-hint-${key}`,
      onRender: (elem: HTMLElement) => renderInto(elem, React.createElement(HintText, { text })),
      onDispose: (elem: HTMLElement) => dispose(elem)
    }
  };
}

export function PropertyPaneColorField(
  targetProperty: string,
  props: Omit<IColorFieldControlProps, 'onChange'>
): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return customField<IColorFieldControlProps>(targetProperty, ColorFieldControl, props);
}

export function PropertyPaneImageField(
  targetProperty: string,
  props: Omit<IImageFieldControlProps, 'onChange'>
): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return customField<IImageFieldControlProps>(targetProperty, ImageFieldControl, props);
}

export function PropertyPanePresetGallery(
  targetProperty: string,
  props: Omit<IPresetGalleryControlProps, 'onChange' | 'onChangeProperty'>
): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return customField<IPresetGalleryControlProps>(targetProperty, PresetGalleryControl, props);
}
