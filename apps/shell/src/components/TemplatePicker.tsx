import {
  DECK_TEMPLATES,
  t,
  templateSwatch,
  type Locale,
} from "@apeoffice/shared";

type Props = {
  locale: Locale;
  value: string;
  onChange: (templateId: string) => void;
};

export function TemplatePicker({ locale, value, onChange }: Props) {
  return (
    <div className="template-picker">
      <div className="template-picker__header">
        <span className="template-picker__label">
          {t(locale, "home.templates")}
        </span>
        <span className="template-picker__hint">
          {t(locale, "home.templatesHint")}
        </span>
      </div>
      <div
        className="template-picker__grid"
        role="listbox"
        aria-label={t(locale, "home.templates")}
      >
        {DECK_TEMPLATES.map((preset) => {
          const selected = value === preset.id;
          const swatch = templateSwatch(preset.themeId);
          return (
            <button
              key={preset.id}
              type="button"
              role="option"
              aria-selected={selected}
              className={
                selected
                  ? "template-picker__card is-selected"
                  : "template-picker__card"
              }
              onClick={() => onChange(preset.id)}
            >
              <span className="template-picker__swatch-row" aria-hidden="true">
                <span
                  className="template-picker__swatch"
                  style={{
                    background: `linear-gradient(135deg, #${swatch.primary} 0%, #${swatch.secondary} 55%, #${swatch.background} 100%)`,
                  }}
                />
                {preset.source === "presenton" ? (
                  <span className="template-picker__badge">
                    {t(locale, "home.templateFree")}
                  </span>
                ) : null}
              </span>
              <span className="template-picker__name">
                {preset.label[locale]}
              </span>
              <span className="template-picker__blurb">
                {preset.blurb[locale]}
              </span>
            </button>
          );
        })}
      </div>
    </div>
  );
}
