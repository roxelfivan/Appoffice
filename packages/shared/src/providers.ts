/** AI providers the user can plug their own API key into. */
export const PROVIDERS = ["minimax", "custom"] as const;

export type Provider = (typeof PROVIDERS)[number];

/** MiniMax is the default for apeoffice. */
export const DEFAULT_PROVIDER: Provider = "minimax";

export type ProviderDefinition = {
  label: string;
  endpoint: string;
  model: string;
  models: string[];
  keyUrl: string;
  keyUrlLabel: string;
};

export const PROVIDER_DEFS: Record<Provider, ProviderDefinition> = {
  minimax: {
    label: "MiniMax",
    endpoint: "https://api.minimax.io/v1",
    model: "MiniMax-M3",
    models: ["MiniMax-M3", "MiniMax-M2.1", "MiniMax-M2", "MiniMax-Text-01"],
    keyUrl:
      "https://platform.minimax.io/user-center/basic-information/interface-key",
    keyUrlLabel: "platform.minimax.io",
  },
  custom: {
    label: "Custom (OpenAI-compatible)",
    endpoint: "http://127.0.0.1:11434/v1",
    model: "gpt-4o-mini",
    models: ["gpt-4o-mini", "gpt-4o", "llama3.2"],
    keyUrl: "https://platform.openai.com/api-keys",
    keyUrlLabel: "your provider docs",
  },
};

export function isProvider(value: unknown): value is Provider {
  return (
    typeof value === "string" &&
    (PROVIDERS as readonly string[]).includes(value)
  );
}

export function defaultProviderConfig(provider: Provider): ProviderConfig {
  const def = PROVIDER_DEFS[provider];
  return { apiKey: "", apiEndpoint: def.endpoint, model: def.model };
}

export function modelPresets(provider: Provider): string[] {
  return PROVIDER_DEFS[provider].models;
}

export type ProviderConfig = {
  apiKey: string;
  apiEndpoint: string;
  model: string;
};

export type AppSettings = {
  provider: Provider;
  providers: Record<Provider, ProviderConfig>;
  ephemeralKey: boolean;
  locale: Locale;
};

export const LOCALES = ["en", "zh-Hant"] as const;
export type Locale = (typeof LOCALES)[number];
export const DEFAULT_LOCALE: Locale = "en";

export const LOCALE_NAMES: Record<Locale, string> = {
  en: "English",
  "zh-Hant": "繁體中文",
};

export function isLocale(value: unknown): value is Locale {
  return (
    typeof value === "string" && (LOCALES as readonly string[]).includes(value)
  );
}

export function matchLocale(languages: readonly string[]): Locale | null {
  for (const raw of languages) {
    const lower = raw.toLowerCase();
    if (lower.startsWith("zh")) return "zh-Hant";
    if (lower.startsWith("en")) return "en";
  }
  return null;
}

export function createDefaultSettings(): AppSettings {
  return {
    provider: DEFAULT_PROVIDER,
    providers: {
      minimax: defaultProviderConfig("minimax"),
      custom: defaultProviderConfig("custom"),
    },
    ephemeralKey: false,
    locale: DEFAULT_LOCALE,
  };
}

export function hasApiKey(settings: AppSettings): boolean {
  const config = settings.providers[settings.provider];
  return (config?.apiKey ?? "").trim().length > 0;
}

export function activeProviderConfig(settings: AppSettings): ProviderConfig {
  return (
    settings.providers[settings.provider] ??
    defaultProviderConfig(settings.provider)
  );
}
