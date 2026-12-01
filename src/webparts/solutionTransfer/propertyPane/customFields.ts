import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import {
  type IPropertyPaneCustomFieldProps,
  type IPropertyPaneField,
  PropertyPaneFieldType
} from '@microsoft/sp-property-pane';
import { ColorFieldControl, type IColorFieldControlProps } from './ColorFieldControl';
import { ImageFieldControl, type IImageFieldControlProps } from './ImageFieldControl';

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
  props: Omit<P, 'onChange'>
): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return {
    type: PropertyPaneFieldType.Custom,
    targetProperty,
    properties: {
      key: `pplf-${targetProperty}`,
      onRender: (elem: HTMLElement, _ctx?: unknown, changeCallback?: ChangeCallback) => {
        const full = {
          ...(props as unknown as P),
          onChange: (value: string) => { if (changeCallback) { changeCallback(targetProperty, value); } }
        } as P;
        renderInto(elem, React.createElement(component as React.FC<P>, full));
      },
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
