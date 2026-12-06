import { useEffect, useId, useRef, useState } from "react";
import {
  defaultProviderConfig,
  LOCALES,
  LOCALE_NAMES,
  modelPresets,
  PROVIDER_DEFS,
  PROVIDERS,
  t,
  type AppSettings,
  type Locale,
  type Provider,
  type ProviderConfig,
} from "@apeoffice/shared";
import { ChevronIcon, CloseIcon, EyeIcon, EyeOffIcon } from "../icons";

type Props = {
  open: boolean;
  initial: AppSettings;
  onClose: () => void;
  onSave: (settings: AppSettings) => void;
};

export function SettingsModal({ open, initial, onClose, onSave }: Props) {
  const titleId = useId();
  const formRef = useRef<HTMLFormElement>(null);
  const closeRef = useRef<HTMLButtonElement>(null);
  const previouslyFocused = useRef<HTMLElement | null>(null);
  const [draft, setDraft] = useState<AppSettings>(initial);
  const [showKey, setShowKey] = useState(false);
  const [advanced, setAdvanced] = useState(false);

  useEffect(() => {
    if (!open) return;
    setDraft(initial);
    setShowKey(false);
  }, [open, initial]);

  useEffect(() => {
    if (!open) return;
    previouslyFocused.current = document.activeElement as HTMLElement | null;
    const originalOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";
    closeRef.current?.focus();

    function onKey(event: KeyboardEvent) {
      if (event.key === "Escape") {
        event.preventDefault();
        onClose();
        return;
      }
      if (event.key !== "Tab" || !formRef.current) return;
      const focusable = Array.from(
        formRef.current.querySelectorAll<HTMLElement>(
          'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])',
        ),
      ).filter((node) => node.tabIndex !== -1);
      if (focusable.length === 0) return;
      const first = focusable[0];
      const last = focusable[focusable.length - 1];
      if (!first || !last) return;
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    }

    document.addEventListener("keydown", onKey);
    return () => {
      document.body.style.overflow = originalOverflow;
      document.removeEventListener("keydown", onKey);
      previouslyFocused.current?.focus();
    };
  }, [open, onClose]);

  if (!open) return null;

  const providerDef = PROVIDER_DEFS[draft.provider];
  const active = draft.providers[draft.provider];

  function selectProvider(provider: Provider) {
    setDraft((prev) => ({
      ...prev,
      provider,
      providers: {
        ...prev.providers,
        [provider]: prev.providers[provider] ?? defaultProviderConfig(provider),
      },
    }));
    setShowKey(false);
  }

  function updateActive(patch: Partial<ProviderConfig>) {
    setDraft((prev) => ({
      ...prev,
      providers: {
        ...prev.providers,
        [prev.provider]: { ...prev.providers[prev.provider], ...patch },
      },
    }));
  }

  return (
    <div
      role="presentation"
      style={{
        position: "fixed",
        inset: 0,
        zIndex: 50,
        background: "color-mix(in srgb, #000 40%, transparent)",
        display: "grid",
        placeItems: "center",
        padding: "1rem",
      }}
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <form
        ref={formRef}
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        onSubmit={(event) => {
          event.preventDefault();
          const providers = { ...draft.providers };
          for (const provider of PROVIDERS) {
            const config = providers[provider];
            const fallback = defaultProviderConfig(provider);
            providers[provider] = {
              apiKey: (config?.apiKey ?? "").trim(),
              apiEndpoint: config?.apiEndpoint.trim() || fallback.apiEndpoint,
              model: config?.model.trim() || fallback.model,
            };
          }
          onSave({ ...draft, providers });
        }}
        style={{
          width: "min(520px, 100%)",
          maxHeight: "90vh",
          overflow: "auto",
          background: "var(--card)",
          border: "1px solid var(--line)",
          borderRadius: "1.25rem",
          padding: "1.25rem",
          display: "grid",
          gap: "1rem",
        }}
      >
        <div
          style={{
            display: "flex",
            justifyContent: "space-between",
            alignItems: "flex-start",
            gap: "1rem",
          }}
        >
          <div>
            <p style={{ margin: 0, color: "var(--muted)", fontSize: "0.85rem" }}>
              {t(draft.locale, "settings.eyebrow")}
            </p>
            <h2 id={titleId} className="display" style={{ margin: "0.2rem 0 0" }}>
              {t(draft.locale, "settings.title")}
            </h2>
          </div>
          <button
            ref={closeRef}
            type="button"
            className="btn-icon"
            onClick={onClose}
            aria-label={t(draft.locale, "settings.close")}
          >
            <CloseIcon />
          </button>
        </div>

        <fieldset style={{ border: 0, margin: 0, padding: 0 }}>
          <legend style={{ fontWeight: 600, marginBottom: "0.5rem" }}>
            {t(draft.locale, "settings.language")}
          </legend>
          <div className="chip-row" role="group">
            {LOCALES.map((option: Locale) => (
              <button
                key={option}
                type="button"
                className="chip"
                aria-pressed={draft.locale === option}
                onClick={() => setDraft((prev) => ({ ...prev, locale: option }))}
              >
                {LOCALE_NAMES[option]}
              </button>
            ))}
          </div>
          <p style={{ margin: "0.5rem 0 0", color: "var(--muted)", fontSize: "0.9rem" }}>
            {t(draft.locale, "settings.languageHint")}
          </p>
        </fieldset>

        <fieldset style={{ border: 0, margin: 0, padding: 0 }}>
          <legend style={{ fontWeight: 600, marginBottom: "0.5rem" }}>
            {t(draft.locale, "settings.provider")}
          </legend>
          <div className="chip-row" role="group">
            {PROVIDERS.map((option: Provider) => (
              <button
                key={option}
                type="button"
                className="chip"
                aria-pressed={draft.provider === option}
                onClick={() => selectProvider(option)}
              >
                {PROVIDER_DEFS[option].label}
              </button>
            ))}
          </div>
          <p style={{ margin: "0.5rem 0 0", color: "var(--muted)", fontSize: "0.9rem" }}>
            {t(draft.locale, "settings.providerHint")}
          </p>
        </fieldset>

        <div>
          <label htmlFor="api-key" style={{ fontWeight: 600, display: "block", marginBottom: "0.4rem" }}>
            {t(draft.locale, "settings.apiKey", { provider: providerDef.label })}
          </label>
          <div style={{ display: "flex", gap: "0.5rem" }}>
            <input
              id="api-key"
              className="field"
              style={{ fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", fontSize: "0.9rem" }}
              type={showKey ? "text" : "password"}
              autoComplete="off"
              spellCheck={false}
              value={active.apiKey}
              onChange={(event) => updateActive({ apiKey: event.target.value })}
            />
            <button
              type="button"
              className="btn-icon"
              aria-pressed={showKey}
              aria-label={
                showKey
                  ? t(draft.locale, "settings.hideKey")
                  : t(draft.locale, "settings.showKey")
              }
              onClick={() => setShowKey((value) => !value)}
            >
              {showKey ? <EyeOffIcon /> : <EyeIcon />}
            </button>
          </div>
          <p style={{ margin: "0.5rem 0 0", color: "var(--muted)", fontSize: "0.9rem" }}>
            {t(draft.locale, "settings.apiKeyNote", {
              provider: providerDef.label,
              link: providerDef.keyUrlLabel,
            })}{" "}
            <a href={providerDef.keyUrl} target="_blank" rel="noreferrer">
              {providerDef.keyUrlLabel}
            </a>
          </p>
        </div>

        <label
          style={{
            display: "flex",
            gap: "0.75rem",
            alignItems: "flex-start",
            padding: "0.75rem 1rem",
            borderRadius: "1rem",
            background: "var(--chip)",
          }}
        >
          <input
            type="checkbox"
            checked={draft.ephemeralKey}
            onChange={(event) =>
              setDraft((prev) => ({ ...prev, ephemeralKey: event.target.checked }))
            }
            style={{ width: "1.15rem", height: "1.15rem", marginTop: "0.15rem" }}
          />
          <span>
            <strong style={{ display: "block" }}>
              {t(draft.locale, "settings.ephemeralKey")}
            </strong>
            <span style={{ color: "var(--muted)", fontSize: "0.9rem" }}>
              {t(draft.locale, "settings.ephemeralKeyHint")}
            </span>
          </span>
        </label>

        <button
          type="button"
          className="btn-secondary"
          aria-expanded={advanced}
          onClick={() => setAdvanced((value) => !value)}
          style={{ justifyContent: "space-between" }}
        >
          {t(draft.locale, "settings.advanced")}
          <ChevronIcon open={advanced} />
        </button>

        {advanced ? (
          <div style={{ display: "grid", gap: "0.85rem" }}>
            <div>
              <label htmlFor="api-endpoint" style={{ fontWeight: 600, display: "block", marginBottom: "0.4rem" }}>
                {t(draft.locale, "settings.apiEndpoint")}
              </label>
              <input
                id="api-endpoint"
                className="field"
                value={active.apiEndpoint}
                onChange={(event) => updateActive({ apiEndpoint: event.target.value })}
              />
            </div>
            <div>
              <label htmlFor="api-model" style={{ fontWeight: 600, display: "block", marginBottom: "0.4rem" }}>
                {t(draft.locale, "settings.model")}
              </label>
              <input
                id="api-model"
                className="field"
                list="model-presets"
                value={active.model}
                onChange={(event) => updateActive({ model: event.target.value })}
              />
              <datalist id="model-presets">
                {modelPresets(draft.provider).map((model) => (
                  <option key={model} value={model} />
                ))}
              </datalist>
            </div>
          </div>
        ) : null}

        <div style={{ display: "flex", justifyContent: "flex-end", gap: "0.75rem" }}>
          <button type="button" className="btn-secondary" onClick={onClose}>
            {t(draft.locale, "settings.cancel")}
          </button>
          <button type="submit" className="btn-primary">
            {t(draft.locale, "settings.save")}
          </button>
        </div>
      </form>
    </div>
  );
}
