import * as React from 'react';
import {
  Callout, ColorPicker, DirectionalHint, IColor, Icon, Label, Link, Stack, SwatchColorPicker, Text, TextField, getColorFromString
} from '@fluentui/react';
import { contrast, isValidHex, normalizeHex } from '../design/color';

export interface IColorSwatch {
  color: string;
  label: string;
}

export interface IColorFieldControlProps {
  label: string;
  value: string | undefined;
  defaultValue: string;
  description?: string;
  swatches?: IColorSwatch[];
  /** Hinweis anzeigen, wenn die Farbe auf diesem Hintergrund als Text zu schwach wäre */
  textOn?: string;
  disabled?: boolean;
  onChange: (value: string) => void;
}

/** Farbwahl für die Webpart-Einstellungen: Farbfeld mit Picker, Hex-Eingabe, Markenfarben und Kontrast-Hinweis. */
export const ColorFieldControl: React.FC<IColorFieldControlProps> = (props) => {
  const { label, value, defaultValue, description, swatches, textOn, disabled, onChange } = props;
  const current = normalizeHex(value, defaultValue);
  const [open, setOpen] = React.useState(false);
  const [draft, setDraft] = React.useState(current);
  const buttonRef = React.useRef<HTMLButtonElement>(null);
  const labelId = React.useId();
  const hintId = React.useId();

  const timer = React.useRef<number>();

  React.useEffect(() => { setDraft(current); }, [current]);
  React.useEffect(() => () => window.clearTimeout(timer.current), []);

  const commit = (v: string): void => {
    if (isValidHex(v)) {
      const n = normalizeHex(v, defaultValue);
      if (n !== current) {
        onChange(n);
      }
    }
  };

  /** Beim Ziehen im Farbfeld nicht bei jedem Pixel neu rendern */
  const commitLater = (v: string): void => {
    setDraft(v.toUpperCase());
    window.clearTimeout(timer.current);
    timer.current = window.setTimeout(() => commit(v), 180);
  };

  const ratio = textOn ? contrast(current, textOn) : undefined;

  return (
    <Stack tokens={{ childrenGap: 6 }} styles={{ root: { marginBottom: 12 } }}>
      <Label id={labelId} disabled={disabled} styles={{ root: { paddingBottom: 0 } }}>{label}</Label>
      <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 8 }}>
        <button
          ref={buttonRef}
          type="button"
          disabled={disabled}
          aria-labelledby={labelId}
          aria-describedby={hintId}
          aria-expanded={open}
          title="Farbe wählen"
          onClick={() => setOpen(o => !o)}
          style={{
            width: 36, height: 32, padding: 0, cursor: disabled ? 'default' : 'pointer',
            border: '1px solid #8a8886', borderRadius: 2, background: current,
            boxShadow: 'inset 0 0 0 2px #fff'
          }}
        />
        <TextField
          value={draft}
          disabled={disabled}
          ariaLabel={`${label} als Hex-Wert`}
          styles={{ root: { width: 110 }, field: { fontFamily: 'Consolas, monospace' } }}
          onChange={(_, v) => setDraft((v || '').toUpperCase())}
          onBlur={() => { if (isValidHex(draft)) { commit(draft); } else { setDraft(current); } }}
          onKeyDown={e => { if (e.key === 'Enter') { commit(draft); } }}
          errorMessage={draft && !isValidHex(draft) ? 'z. B. #E2002A' : undefined}
        />
        {current !== normalizeHex(defaultValue, defaultValue) && !disabled && (
          <Link onClick={() => onChange(normalizeHex(defaultValue, defaultValue))}>Standard</Link>
        )}
      </Stack>
      {swatches && swatches.length > 0 && (
        <SwatchColorPicker
          columnCount={8}
          cellShape="square"
          cellHeight={22}
          cellWidth={22}
          cellMargin={6}
          aria-label={`${label}: Vorschläge`}
          disabled={disabled}
          selectedId={swatches.some(s => normalizeHex(s.color, '') === current) ? current : undefined}
          colorCells={swatches.map(s => ({ id: normalizeHex(s.color, s.color), color: s.color, label: s.label }))}
          onChange={(_, id) => { if (id) { onChange(id); } }}
        />
      )}
      <Text id={hintId} variant="small" styles={{ root: { color: '#605e5c' } }} block>
        {description}
        {ratio !== undefined && ratio < 4.5 && (
          <span style={{ display: 'block', marginTop: 2 }}>
            <Icon iconName="Info" aria-hidden="true" /> Helle Farbe – für Texte und Links wird automatisch eine dunklere,
            gut lesbare Variante verwendet.
          </span>
        )}
      </Text>
      {open && (
        <Callout
          target={buttonRef}
          onDismiss={() => setOpen(false)}
          directionalHint={DirectionalHint.bottomLeftEdge}
          setInitialFocus
          role="dialog"
          ariaLabel={`${label} wählen`}
        >
          <ColorPicker
            color={getColorFromString(isValidHex(draft) ? normalizeHex(draft, current) : current) || current}
            alphaType="none"
            showPreview
            strings={{ hex: 'Hex', red: 'Rot', green: 'Grün', blue: 'Blau', hue: 'Farbton', svAriaLabel: 'Sättigung und Helligkeit' }}
            onChange={(_, c: IColor) => commitLater('#' + c.hex)}
          />
        </Callout>
      )}
    </Stack>
  );
};
