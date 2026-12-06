/// <reference types="vite/client" />

import type { ApeofficeApi } from "../electron/preload";

declare global {
  interface Window {
    apeoffice?: ApeofficeApi;
  }
}

export {};
