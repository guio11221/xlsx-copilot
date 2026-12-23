import type { DesktopApi } from "../shared/desktop-api.ts";

declare global {
  interface Window {
    /** Colocado pela ponte em `electron/preload.ts`. */
    readonly desktop: DesktopApi;
  }
}
