import '@office-zero/design-system/base.css';
import { App } from '@office-zero/app-shell';
import { applyTheme, systemPrefersDark } from '@office-zero/design-system';
import { createBrowserPlatform, type Platform } from '@office-zero/platform';
import { loadPreferences, resolveTheme } from '@office-zero/shared-services';
import { isTauri } from '@tauri-apps/api/core';
import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';

async function createPlatform(): Promise<Platform> {
  if (isTauri()) {
    const { createTauriPlatform } = await import('@office-zero/platform/tauri');
    return createTauriPlatform();
  }
  // Outside the desktop app this is a preview for development and tests only.
  return createBrowserPlatform();
}

async function start() {
  const platform = await createPlatform();
  const preferences = await loadPreferences(platform.storage);
  // Set the theme before the first paint so the window never flashes the wrong one.
  applyTheme(resolveTheme(preferences.theme, systemPrefersDark()));

  const root = document.getElementById('root');
  if (!root) throw new Error('The page has no #root element.');
  createRoot(root).render(
    <StrictMode>
      <App platform={platform} initialPreferences={preferences} version={__APP_VERSION__} />
    </StrictMode>,
  );
}

void start();
