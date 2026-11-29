import type { Storage } from '@office-zero/platform';

export type ThemePreference = 'system' | 'light' | 'dark';

export interface Preferences {
  theme: ThemePreference;
  /** Seconds between recovery saves. */
  autosaveSeconds: number;
  /**
   * Whether crash reports may be sent. Off unless the user turns it on.
   * No reporting code exists yet, so nothing reads this to send anything.
   */
  crashReports: boolean;
}

export const AUTOSAVE_CHOICES: readonly number[] = [30, 60, 120, 300];

export const DEFAULT_PREFERENCES: Preferences = {
  theme: 'system',
  autosaveSeconds: 60,
  crashReports: false,
};

const KEY = 'preferences';

/** Keeps only values that are valid, falling back to the defaults for the rest. */
export function sanitisePreferences(raw: unknown): Preferences {
  const input = typeof raw === 'object' && raw !== null ? (raw as Record<string, unknown>) : {};
  const theme =
    input.theme === 'light' || input.theme === 'dark' || input.theme === 'system'
      ? input.theme
      : DEFAULT_PREFERENCES.theme;
  const autosaveSeconds =
    typeof input.autosaveSeconds === 'number' && AUTOSAVE_CHOICES.includes(input.autosaveSeconds)
      ? input.autosaveSeconds
      : DEFAULT_PREFERENCES.autosaveSeconds;
  return { theme, autosaveSeconds, crashReports: input.crashReports === true };
}

export async function loadPreferences(storage: Storage): Promise<Preferences> {
  try {
    const stored = await storage.read(KEY);
    return sanitisePreferences(stored ? JSON.parse(stored) : null);
  } catch {
    return { ...DEFAULT_PREFERENCES };
  }
}

export async function savePreferences(storage: Storage, preferences: Preferences): Promise<void> {
  await storage.write(KEY, JSON.stringify(sanitisePreferences(preferences)));
}

/** The theme to show, given the preference and what the system asks for. */
export function resolveTheme(
  preference: ThemePreference,
  systemPrefersDark: boolean,
): 'light' | 'dark' {
  if (preference === 'system') return systemPrefersDark ? 'dark' : 'light';
  return preference;
}
