// Vorschau: stellt eine Seite der Webpart-Einstellungen (Property Pane) mit Fluent-Steuerelementen dar –
// aus derselben Konfiguration, die SharePoint verwendet. Nur für preview/index.html.
import * as React from 'react';
import { ChoiceGroup, Dropdown, IconButton, Link, Slider, Text, TextField, Toggle } from '@fluentui/react';
import { PropertyPaneFieldType } from './mock/sp-property-pane';

/* eslint-disable @typescript-eslint/no-explicit-any */
interface IPaneProps {
  page: any;
  properties: Record<string, any>;
  onChange: (prop: string, value: any) => void;
  onClose: () => void;
}

const CustomField: React.FC<{ field: any; onChange: (p: string, v: any) => void }> = ({ field, onChange }) => {
  const ref = React.useRef<HTMLDivElement>(null);
  const fieldRef = React.useRef(field);
  fieldRef.current = field;
  React.useEffect(() => {
    if (ref.current) {
      field.properties.onRender(ref.current, undefined, (p: string, v: any) => onChange(p, v));
    }
  });
  React.useEffect(() => () => { if (ref.current && fieldRef.current.properties.onDispose) { fieldRef.current.properties.onDispose(ref.current); } }, []);
  return <div ref={ref} />;
};

function renderField(field: any, props: Record<string, any>, onChange: (p: string, v: any) => void, i: number): JSX.Element | null {
  const p = field.properties || {};
  const t = field.targetProperty;
  const checkedOption = (p.options || []).filter((o: any) => o.checked)[0];
  const fallback = p.value !== undefined ? p.value : p.selectedKey !== undefined ? p.selectedKey : p.checked !== undefined ? p.checked : checkedOption ? checkedOption.key : undefined;
  const v = props[t] !== undefined ? props[t] : fallback;
  const wrap = (el: JSX.Element): JSX.Element => <div key={t || i} style={{ marginBottom: 14 }}>{el}</div>;
  switch (field.type) {
    case PropertyPaneFieldType.TextField:
      return wrap(<TextField label={p.label} description={p.description} placeholder={p.placeholder} multiline={p.multiline}
        rows={p.rows} value={v || ''} onChange={(_, x) => onChange(t, x || '')} />);
    case PropertyPaneFieldType.Toggle:
      return wrap(<Toggle label={p.label} onText={p.onText} offText={p.offText} checked={!!v} onChange={(_, c) => onChange(t, !!c)} />);
    case PropertyPaneFieldType.Dropdown:
      return wrap(<Dropdown label={p.label} options={p.options} selectedKey={v} disabled={p.disabled} onChange={(_, o) => o && onChange(t, o.key)} />);
    case PropertyPaneFieldType.Slider:
      return wrap(<Slider label={p.label} min={p.min} max={p.max} step={p.step} value={typeof v === 'number' ? v : p.min}
        showValue={p.showValue !== false} valueFormat={p.valueFormat} onChange={x => onChange(t, x)} />);
    case PropertyPaneFieldType.ChoiceGroup:
      return wrap(<ChoiceGroup label={p.label} selectedKey={v}
        options={(p.options || []).map((o: any) => ({ key: o.key, text: o.text, iconProps: o.iconProps ? { iconName: o.iconProps.officeFabricIconFontName } : undefined }))}
        onChange={(_, o) => o && onChange(t, o.key)} />);
    case PropertyPaneFieldType.Label:
      return wrap(<Text variant="small" block style={{ color: '#605e5c' }}>{p.text}</Text>);
    case PropertyPaneFieldType.Link:
      return wrap(<Link href={p.href} target={p.target}>{p.text}</Link>);
    case PropertyPaneFieldType.HorizontalRule:
      return <hr key={`hr${i}`} style={{ border: 0, borderTop: '1px solid #edebe9', margin: '12px 0' }} />;
    case PropertyPaneFieldType.Custom:
      return wrap(<CustomField field={field} onChange={onChange} />);
    default:
      return null;
  }
}

export const PreviewPropertyPane: React.FC<IPaneProps> = ({ page, properties, onChange, onClose }) => {
  const [closed, setClosed] = React.useState<Record<number, boolean>>({});
  return (
    <aside aria-label="Webpart-Einstellungen (Vorschau)" style={{
      position: 'fixed', top: 0, right: 0, bottom: 0, width: 340, background: '#fff', zIndex: 1000000,
      boxShadow: '0 0 24px rgba(0,0,0,.25)', overflowY: 'auto', fontFamily: '"Segoe UI", Arial, sans-serif'
    }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '14px 16px', borderBottom: '1px solid #edebe9' }}>
        <Text variant="large" style={{ fontWeight: 600 }}>Power Platform Transfer</Text>
        <IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel="Schließen" onClick={onClose} />
      </div>
      {page.header && page.header.description && (
        <Text block style={{ padding: '12px 16px 0', color: '#605e5c' }}>{page.header.description}</Text>
      )}
      {(page.groups || []).map((g: any, gi: number) => (
        <section key={gi} style={{ borderBottom: '1px solid #edebe9' }}>
          <button type="button" onClick={() => setClosed(c => ({ ...c, [gi]: !c[gi] }))} aria-expanded={!closed[gi]}
            style={{ width: '100%', textAlign: 'left', padding: '14px 16px', background: 'none', border: 0, fontSize: 14, fontWeight: 600, cursor: 'pointer' }}>
            {closed[gi] ? '▸' : '▾'} {g.groupName}
          </button>
          {!closed[gi] && (
            <div style={{ padding: '0 16px 8px' }}>
              {(g.groupFields || []).map((field: any, i: number) => renderField(field, properties, onChange, i))}
            </div>
          )}
        </section>
      ))}
    </aside>
  );
};
