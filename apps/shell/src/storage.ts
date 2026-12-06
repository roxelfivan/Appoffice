import {
  loadSettings as loadSharedSettings,
  saveSettings as saveSharedSettings,
  type AppSettings,
  type SettingsPersistence,
} from "@apeoffice/shared";

function browserStore(storage: Storage): SettingsPersistence {
  return {
    getItem: (key) => storage.getItem(key),
    setItem: (key, value) => storage.setItem(key, value),
    removeItem: (key) => storage.removeItem(key),
  };
}

export function loadSettings(): AppSettings {
  return loadSharedSettings(
    browserStore(window.localStorage),
    browserStore(window.sessionStorage),
  );
}

export function saveSettings(settings: AppSettings): AppSettings {
  return saveSharedSettings(
    settings,
    browserStore(window.localStorage),
    browserStore(window.sessionStorage),
  );
}
