import type { ReactNode } from "react";
import { APP_VERSION, t, type Locale } from "@apeoffice/shared";
import { GearIcon } from "../icons";

type Props = {
  locale: Locale;
  title: string;
  subtitle?: string;
  onOpenSettings: () => void;
  children: ReactNode;
};

export function AppShell({
  locale,
  title,
  subtitle,
  onOpenSettings,
  children,
}: Props) {
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "grid",
        gridTemplateRows: "auto 1fr",
      }}
    >
      <a className="skip-link" href="#main">
        {t(locale, "nav.skipToContent")}
      </a>

      <header
        style={{
          minHeight: "var(--header-height)",
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          gap: "1rem",
          padding: "0.85rem 1.25rem",
          borderBottom: "1px solid var(--line)",
          background: "color-mix(in srgb, var(--card) 88%, transparent)",
          backdropFilter: "blur(8px)",
          position: "sticky",
          top: 0,
          zIndex: 10,
        }}
      >
        <div
          style={{
            minWidth: 0,
            display: "flex",
            alignItems: "center",
            gap: "0.7rem",
          }}
        >
          <span className="app-version" title={`Apeoffice ${APP_VERSION}`}>
            v{APP_VERSION}
          </span>
          <div style={{ minWidth: 0 }}>
            <p
              className="display"
              style={{ margin: 0, fontSize: "1.35rem", lineHeight: 1.2 }}
            >
              {t(locale, "app.brand")}
            </p>
            {subtitle ? (
              <p
                style={{
                  margin: "0.15rem 0 0",
                  color: "var(--muted)",
                  fontSize: "0.95rem",
                }}
              >
                {subtitle}
              </p>
            ) : null}
          </div>
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: "0.5rem" }}>
          <p
            className="sr-only"
            id="header-title"
          >
            {title}
          </p>
          <button
            type="button"
            className="btn-icon"
            onClick={onOpenSettings}
            aria-label={t(locale, "nav.settings")}
          >
            <GearIcon />
          </button>
        </div>
      </header>

      <main id="main" style={{ padding: "1.25rem", minWidth: 0 }}>
        {children}
      </main>
    </div>
  );
}
