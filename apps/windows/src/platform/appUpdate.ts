// In-app updates on Windows: signed installers from VisualTeX's download server (src-tauri/src/updater.rs).
import { tauriNativeUpdater } from "../../../shared/visualtex-app/src/update/tauriUpdater";
import { saveSettingsSnapshotNow } from "../desktop/settingsSnapshot";

// (the settings copy is current when VisualTeX quits for the installer)
export const nativeUpdater = tauriNativeUpdater(saveSettingsSnapshotNow);
