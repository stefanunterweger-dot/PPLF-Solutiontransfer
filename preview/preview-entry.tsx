import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { initializeIcons, PrimaryButton } from '@fluentui/react';
import SolutionTransfer from '../src/webparts/solutionTransfer/components/SolutionTransfer';
import { applyDesignChange, buildDesignPage } from '../src/webparts/solutionTransfer/propertyPane/designPage';
import type { IDesignSettings } from '../src/webparts/solutionTransfer/design/designSettings';
import { PowerPlatformService } from './mock/PowerPlatformService';
import { LogService } from './mock/LogService';
import { PreviewPropertyPane } from './PreviewPropertyPane';

initializeIcons();

/** Design-Startwerte aus der Adresse: index.html#design={"designPreset":"oebbNacht",…} (für Screenshots) */
function initialDesign(): IDesignSettings {
  const m = /design=([^&]+)/.exec(decodeURIComponent(location.hash || ''));
  if (!m) {
    return {};
  }
  try {
    const d = JSON.parse(m[1]) as IDesignSettings;
    if (d.designPreset && Object.keys(d).length === 1) {
      applyDesignChange(d, 'designPreset', undefined, d.designPreset);
    }
    return d;
  } catch {
    return {};
  }
}

const powerPlatform = new PowerPlatformService();
const logService = new LogService();

const App: React.FC = () => {
  const [design, setDesign] = React.useState<IDesignSettings>(initialDesign);
  const [paneOpen, setPaneOpen] = React.useState(/pane=1/.test(location.hash));
  const props = {
    title: 'Power Platform Transfer', logListId: 'demo', defaultManaged: false, allowProductionTarget: true,
    allowUnmanagedToProduction: false, hiddenSolutions: ['Work_progress_tracker_*', 'Content_scheduler_*', 'Recruitment_tracker_*', 'Media_library_?????', 'Invoices_?????'], diagnosticsMode: true, userDisplayName: 'Vorschau', userLogin: 'vorschau@contoso.com', userSpId: 7, canManageSite: true,
    aadHttpClientFactory: {}, powerPlatform, logService, design, instanceId: 'vorschau', firstName: 'Stefan'
  } as unknown as React.ComponentProps<typeof SolutionTransfer>;

  const onChange = (prop: string, value: unknown): void => {
    setDesign(prev => {
      const next = { ...prev } as Record<string, unknown>;
      const old = next[prop];
      next[prop] = value;
      applyDesignChange(next as IDesignSettings, prop, old, value);
      return next as IDesignSettings;
    });
  };

  return (
    <>
      <div style={{ marginRight: paneOpen ? 340 : 0 }}>
        <SolutionTransfer {...props} />
      </div>
      {!paneOpen && !/clean=1/.test(location.hash) && (
        <PrimaryButton
          iconProps={{ iconName: 'Color' }}
          text="Design bearbeiten"
          onClick={() => setPaneOpen(true)}
          styles={{ root: { position: 'fixed', right: 20, bottom: 20, zIndex: 999999, boxShadow: '0 6px 20px rgba(0,0,0,.25)' } }}
        />
      )}
      {paneOpen && (
        <PreviewPropertyPane page={buildDesignPage(design, {})} properties={design} onChange={onChange} onClose={() => setPaneOpen(false)} />
      )}
    </>
  );
};

createRoot(document.getElementById('root') as HTMLElement).render(<App />);
