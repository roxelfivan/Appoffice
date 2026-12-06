import {
  createDefaultSettings,
  defaultProviderConfig,
  isLocale,
  isProvider,
  PROVIDERS,
  type AppSettings,
  type Provider,
  type ProviderConfig,
} from "./providers.js";

export type SettingsPersistence = {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
};

const SETTINGS_KEY = "apeoffice.settings";
const KEYS_KEY = "apeoffice.providerKeys";
const EPHEMERAL_KEYS_KEY = "apeoffice.providerKeys.session";

function readJson<T>(store: SettingsPersistence, key: string, fallback: T): T {
  try {
    const raw = store.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function sanitizeConfig(
  provider: Provider,
  entry: Partial<ProviderConfig> | undefined,
): ProviderConfig {
  const fallback = defaultProviderConfig(provider);
  return {
    apiKey: typeof entry?.apiKey === "string" ? entry.apiKey : "",
    apiEndpoint:
      typeof entry?.apiEndpoint === "string" && entry.apiEndpoint.trim()
        ? entry.apiEndpoint.trim()
        : fallback.apiEndpoint,
    model:
      typeof entry?.model === "string" && entry.model.trim()
        ? entry.model.trim()
        : fallback.model,
  };
}

/** Load settings from a local persistence adapter (localStorage or Electron store). */
export function loadSettings(
  persistent: SettingsPersistence,
  session: SettingsPersistence = persistent,
): AppSettings {
  const base = createDefaultSettings();
  const stored = readJson<Partial<AppSettings>>(persistent, SETTINGS_KEY, {});
  const provider = isProvider(stored.provider) ? stored.provider : base.provider;
  const locale = isLocale(stored.locale) ? stored.locale : base.locale;
  const ephemeralKey = Boolean(stored.ephemeralKey);

  const providers = { ...base.providers };
  for (const id of PROVIDERS) {
    providers[id] = sanitizeConfig(id, stored.providers?.[id]);
  }

  // Migrate the previous MiniMax default (M2.1) to MiniMax-M3.
  if (
    !stored.providers?.minimax?.model ||
    stored.providers.minimax.model === "MiniMax-M2.1"
  ) {
    providers.minimax.model = "MiniMax-M3";
  }

  const keyStore = ephemeralKey ? session : persistent;
  const otherStore = ephemeralKey ? persistent : session;
  const keys = readJson<Partial<Record<Provider, string>>>(
    keyStore,
    ephemeralKey ? EPHEMERAL_KEYS_KEY : KEYS_KEY,
    {},
  );
  // Prefer active store; fall back to the other so switching ephemeral does not lose keys.
  const fallbackKeys = readJson<Partial<Record<Provider, string>>>(
    otherStore,
    ephemeralKey ? KEYS_KEY : EPHEMERAL_KEYS_KEY,
    {},
  );

  for (const id of PROVIDERS) {
    const fromActive = typeof keys[id] === "string" ? keys[id] : "";
    const fromFallback =
      typeof fallbackKeys[id] === "string" ? fallbackKeys[id] : "";
    providers[id].apiKey = (fromActive || fromFallback || "").trim();
  }

  // Dev seed: only when MiniMax key is empty (Node / Vite define).
  if (!providers.minimax.apiKey) {
    const envKey =
      (typeof process !== "undefined" && process.env?.MINIMAX_API_KEY?.trim()) ||
      "";
    if (envKey) providers.minimax.apiKey = envKey;
  }

  return { provider, providers, ephemeralKey, locale };
}

export function saveSettings(
  settings: AppSettings,
  persistent: SettingsPersistence,
  session: SettingsPersistence = persistent,
): AppSettings {
  const providers: AppSettings["providers"] = {
    minimax: sanitizeConfig("minimax", {
      ...settings.providers.minimax,
      apiKey: "",
    }),
    custom: sanitizeConfig("custom", {
      ...settings.providers.custom,
      apiKey: "",
    }),
  };

  const payload: Omit<AppSettings, "providers"> & {
    providers: typeof providers;
  } = {
    provider: settings.provider,
    providers,
    ephemeralKey: settings.ephemeralKey,
    locale: settings.locale,
  };
  persistent.setItem(SETTINGS_KEY, JSON.stringify(payload));

  const keys = Object.fromEntries(
    PROVIDERS.map((id) => [
      id,
      settings.providers[id]?.apiKey.trim() ?? "",
    ]),
  ) as Record<Provider, string>;

  if (settings.ephemeralKey) {
    persistent.removeItem(KEYS_KEY);
    session.setItem(EPHEMERAL_KEYS_KEY, JSON.stringify(keys));
  } else {
    session.removeItem(EPHEMERAL_KEYS_KEY);
    persistent.setItem(KEYS_KEY, JSON.stringify(keys));
  }

  return loadSettings(persistent, session);
}
