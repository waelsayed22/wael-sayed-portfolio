import {
  LAST_SEEN_VERSION_KEY,
  STORAGE_KEY,
  STORAGE_SCHEMA_VERSION,
} from '../config/version';
import {
  ThemeMode,
  UserPreferences,
  UserPreferencesSchema,
} from '../types/resume';

export function detectInitialTheme(): ThemeMode {
  if (typeof window !== 'undefined' && window.matchMedia) {
    return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
  }
  return 'light';
}

export function getDefaultPreferences(): UserPreferences {
  return {
    schemaVersion: STORAGE_SCHEMA_VERSION,
    theme: detectInitialTheme(),
    style: 'tech',
    track: 'alignerr',
    showPhonePublicly: false,
    linkedinUrl: '',
    githubUrl: '',
    customHeadline: '',
  };
}

export function loadPreferences(): UserPreferences {
  const defaults = getDefaultPreferences();
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return defaults;
    const parsed: unknown = JSON.parse(raw);
    const result = UserPreferencesSchema.safeParse(parsed);
    if (result.success) {
      return { ...defaults, ...result.data, schemaVersion: STORAGE_SCHEMA_VERSION };
    }
    return defaults;
  } catch {
    return defaults;
  }
}

export function savePreferences(prefs: UserPreferences): boolean {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(prefs));
    return true;
  } catch {
    return false;
  }
}

export function parseImportedPreferences(rawJson: string): {
  ok: true;
  data: UserPreferences;
} | {
  ok: false;
  error: string;
} {
  try {
    const parsed: unknown = JSON.parse(rawJson);
    const result = UserPreferencesSchema.safeParse(parsed);
    if (!result.success) {
      return {
        ok: false,
        error: 'Invalid backup schema. Please import a valid JSON backup exported from this app.',
      };
    }
    return {
      ok: true,
      data: { ...result.data, schemaVersion: STORAGE_SCHEMA_VERSION },
    };
  } catch {
    return {
      ok: false,
      error: 'Could not parse JSON file. Please verify the file is valid JSON.',
    };
  }
}

export function sanitizeExternalUrl(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  try {
    const url = new URL(trimmed.startsWith('http') ? trimmed : `https://${trimmed}`);
    if (url.protocol === 'http:' || url.protocol === 'https:') {
      return url.toString();
    }
    return '';
  } catch {
    return '';
  }
}

export function getLastSeenVersion(): string {
  try {
    return window.localStorage.getItem(LAST_SEEN_VERSION_KEY) ?? '';
  } catch {
    return '';
  }
}

export function setLastSeenVersion(version: string): void {
  try {
    window.localStorage.setItem(LAST_SEEN_VERSION_KEY, version);
  } catch {
    // Ignore storage quota errors cleanly
  }
}
