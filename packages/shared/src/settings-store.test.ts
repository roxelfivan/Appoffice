import assert from "node:assert/strict";
import { test } from "node:test";
import { hasApiKey } from "./providers.js";
import { loadSettings, saveSettings, type SettingsPersistence } from "./settings-store.js";

function memoryStore(): SettingsPersistence {
  const map = new Map<string, string>();
  return {
    getItem: (key) => map.get(key) ?? null,
    setItem: (key, value) => {
      map.set(key, value);
    },
    removeItem: (key) => {
      map.delete(key);
    },
  };
}

test("save and load keeps per-provider keys", () => {
  const persistent = memoryStore();
  const session = memoryStore();
  const saved = saveSettings(
    {
      provider: "minimax",
      providers: {
        minimax: {
          apiKey: "mm-key",
          apiEndpoint: "https://api.minimax.io/v1",
          model: "MiniMax-M3",
        },
        custom: {
          apiKey: "custom-key",
          apiEndpoint: "http://127.0.0.1:11434/v1",
          model: "llama3.2",
        },
      },
      ephemeralKey: false,
      locale: "en",
    },
    persistent,
    session,
  );

  assert.equal(saved.providers.minimax.apiKey, "mm-key");
  assert.equal(saved.providers.custom.apiKey, "custom-key");
  assert.equal(saved.providers.minimax.model, "MiniMax-M3");
  assert.equal(hasApiKey(saved), true);

  const loaded = loadSettings(persistent, session);
  assert.equal(loaded.providers.minimax.apiKey, "mm-key");
  assert.equal(loaded.provider, "minimax");
});

test("loadSettings migrates MiniMax-M2.1 default to MiniMax-M3", () => {
  const persistent = memoryStore();
  persistent.setItem(
    "apeoffice.settings",
    JSON.stringify({
      provider: "minimax",
      providers: {
        minimax: {
          apiKey: "",
          apiEndpoint: "https://api.minimax.io/v1",
          model: "MiniMax-M2.1",
        },
        custom: {
          apiKey: "",
          apiEndpoint: "http://127.0.0.1:11434/v1",
          model: "llama3.2",
        },
      },
      ephemeralKey: false,
      locale: "en",
    }),
  );

  const loaded = loadSettings(persistent);
  assert.equal(loaded.providers.minimax.model, "MiniMax-M3");
});

test("loadSettings keeps an explicitly chosen MiniMax-M2 model", () => {
  const persistent = memoryStore();
  persistent.setItem(
    "apeoffice.settings",
    JSON.stringify({
      provider: "minimax",
      providers: {
        minimax: {
          apiKey: "",
          apiEndpoint: "https://api.minimax.io/v1",
          model: "MiniMax-M2",
        },
      },
      ephemeralKey: false,
      locale: "en",
    }),
  );

  const loaded = loadSettings(persistent);
  assert.equal(loaded.providers.minimax.model, "MiniMax-M2");
});
