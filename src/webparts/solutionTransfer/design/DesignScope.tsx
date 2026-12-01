import * as React from 'react';
import type { ILayerProps } from '@fluentui/react';
import type { IResolvedDesign } from './designSettings';

/**
 * Stellt die Design-Variablen (--pplf-…) bereit.
 *
 * Fluent-Dialoge, Panels und Callouts werden in eigenen "Layern" direkt unter <body> gerendert – also AUSSERHALB
 * des Webpart-Elements. Damit unsere CSS-Variablen dort trotzdem ankommen, schreiben wir sie in eine Klasse
 * (.pplf-scope-<instanz>), die das Root-Element UND jeder unserer Layer trägt (layerProps.className).
 * So funktionieren auch mehrere Webparts mit unterschiedlichem Design auf derselben Seite.
 */
export interface IDesignContext {
  design: IResolvedDesign;
  scopeClass: string;
}

export const DesignContext = React.createContext<IDesignContext | undefined>(undefined);

export function useDesign(): IDesignContext | undefined {
  return React.useContext(DesignContext);
}

/** layerProps für Panel/Dialog, damit die Design-Variablen im Portal gelten */
export function useLayerProps(extra?: ILayerProps): ILayerProps {
  const ctx = useDesign();
  return {
    ...(extra || {}),
    className: [extra && extra.className, ctx ? ctx.scopeClass : undefined].filter(Boolean).join(' ') || undefined
  };
}

export function scopeClassFor(instanceId: string | undefined): string {
  return 'pplf-scope-' + (instanceId || 'default').replace(/[^a-zA-Z0-9_-]/g, '');
}

/** CSS-Text für die Variablen-Klasse. Werte stammen aus resolveDesign (Farben normalisiert, Schrift bereinigt). */
export function scopeCss(scopeClass: string, vars: Record<string, string>): string {
  const body = Object.keys(vars).map(k => `${k}:${vars[k]};`).join('');
  return `.${scopeClass}{${body}}`;
}

export const DesignStyle: React.FC<{ scopeClass: string; vars: Record<string, string> }> = ({ scopeClass, vars }) => (
  <style>{scopeCss(scopeClass, vars)}</style>
);
