// The in-app updater of the desktop apps (src-tauri/src/updater.rs, its shared part in
// shared/visualtex-backend/src/updater_common.rs), for each platform's "@platform/appUpdate".
import { invoke, isTauri } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";
import type {
  NativeInstallStart,
  NativeUpdateCheck,
  NativeUpdateOutcome,
  NativeUpdater,
  NativeUpdateStatus,
} from "./nativeUpdate";

const STATUS_EVENT = "visualtex-update-status";

/** The updater, or null for the page outside the app (as in the browser tests); BEFORE_INSTALL runs before
 *  VisualTeX quits for the installation. */
export function tauriNativeUpdater(beforeInstall?: () => Promise<void>): NativeUpdater | null {
  if (!isTauri()) return null;
  return {
    check: () => invoke<NativeUpdateCheck>("check_for_update"),
    download: () => invoke<NativeUpdateStatus>("download_update"),
    cancel: () => invoke<NativeUpdateStatus>("cancel_update_download"),
    install: async (force) => {
      await beforeInstall?.();
      return invoke<NativeInstallStart>("install_update", { force });
    },
    status: () => invoke<NativeUpdateStatus>("get_update_status"),
    takeOutcome: () => invoke<NativeUpdateOutcome | null>("take_update_outcome"),
    onStatus: (listener) => {
      let stop: (() => void) | null = null;
      let stopped = false;
      void listen<NativeUpdateStatus>(STATUS_EVENT, (event) => listener(event.payload)).then((unlisten) => {
        if (stopped) unlisten();
        else stop = unlisten;
      });
      return () => {
        stopped = true;
        stop?.();
      };
    },
  };
}
