import { useState } from "react";
import {
  TEMPLATE_CATEGORIES,
  filterDeckTemplates,
  t,
  templateSwatch,
  type Locale,
  type TemplateCategory,
} from "@apeoffice/shared";

type Props = {
  locale: Locale;
  value: string;
  onChange: (templateId: string) => void;
};

export function TemplatePicker({ locale, value, onChange }: Props) {
  const [category, setCategory] = useState<TemplateCategory>("all");
  const presets = filterDeckTemplates(category);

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
        className="template-picker__cats"
        role="tablist"
        aria-label={t(locale, "home.templateCategories")}
      >
        {TEMPLATE_CATEGORIES.map((item) => {
          const selected = category === item.id;
          return (
            <button
              key={item.id}
              type="button"
              role="tab"
              aria-selected={selected}
              className={
                selected
                  ? "template-picker__cat is-selected"
                  : "template-picker__cat"
              }
              onClick={() => setCategory(item.id)}
            >
              {item.label[locale]}
            </button>
          );
        })}
      </div>
      <div
        className="template-picker__grid"
        role="listbox"
        aria-label={t(locale, "home.templates")}
      >
        {presets.map((preset) => {
          const selected = value === preset.id;
          const swatch = templateSwatch(preset.themeId);
          const badge =
            preset.source === "presenton"
              ? t(locale, "home.templateFree")
              : preset.source === "ppt-master"
                ? "MIT"
                : null;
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
                {badge ? (
                  <span className="template-picker__badge">{badge}</span>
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
