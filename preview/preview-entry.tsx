import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { initializeIcons } from '@fluentui/react';
import SolutionTransfer from '../src/webparts/solutionTransfer/components/SolutionTransfer';
import { PowerPlatformService } from './mock/PowerPlatformService';
import { LogService } from './mock/LogService';

initializeIcons();
const props = {
  title: 'Solution Transfer', logListId: 'demo', defaultManaged: true, allowProductionTarget: true,
  allowUnmanagedToProduction: false, diagnosticsMode: true, userDisplayName: 'Vorschau',
  aadHttpClientFactory: {}, powerPlatform: new PowerPlatformService(), logService: new LogService()
} as unknown as React.ComponentProps<typeof SolutionTransfer>;
createRoot(document.getElementById('root') as HTMLElement).render(<SolutionTransfer {...props} />);
