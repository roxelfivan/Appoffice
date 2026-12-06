import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import "@apeoffice/shared/styles.css";
import { App } from "./App";
import { loadSettings } from "./storage";

const settings = loadSettings();
document.documentElement.lang =
  settings.locale === "zh-Hant" ? "zh-Hant" : "en";

const root = document.getElementById("root");
if (!root) {
  throw new Error("Root element #root not found");
}

createRoot(root).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
