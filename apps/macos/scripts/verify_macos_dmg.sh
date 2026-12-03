#!/usr/bin/env bash
set -euo pipefail

if [[ "$(uname -s)" != "Darwin" ]]; then
  echo "macOS DMG verification can only run on macOS." >&2
  exit 1
fi

PROJECT_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
EXPECTED_VERSION="${EXPECTED_VERSION:-}"
if [[ -z "$EXPECTED_VERSION" && -f "$PROJECT_ROOT/package.json" ]]; then
  EXPECTED_VERSION="$(node -p "require('$PROJECT_ROOT/package.json').version" 2>/dev/null || true)"
fi

DMG_PATH="${1:-}"
if [[ -z "$DMG_PATH" ]]; then
  DMG_PATH="$(find "$PROJECT_ROOT/src-tauri/target" -type f -path '*/bundle/dmg/VisualTeX_*.dmg' -print0 2>/dev/null \
    | xargs -0 ls -1t 2>/dev/null \
    | head -n 1 || true)"
fi

if [[ -z "$DMG_PATH" || ! -f "$DMG_PATH" ]]; then
  echo "VisualTeX DMG not found. Pass its path as the first argument." >&2
  exit 1
fi
DMG_PATH="$(cd "$(dirname "$DMG_PATH")" && pwd)/$(basename "$DMG_PATH")"

require_file() {
  local path="$1"
  local label="$2"
  if [[ ! -f "$path" || ! -s "$path" ]]; then
    echo "$label is missing or empty: $path" >&2
    exit 1
  fi
}

require_directory() {
  local path="$1"
  local label="$2"
  if [[ ! -d "$path" ]]; then
    echo "$label is missing: $path" >&2
    exit 1
  fi
}

hdiutil verify "$DMG_PATH" >/dev/null

MOUNT_POINT="$(mktemp -d "${TMPDIR:-/tmp}/visualtex-dmg-verify.XXXXXX")"
ICON_CHECK_DIR="$(mktemp -d "${TMPDIR:-/tmp}/visualtex-icon-verify.XXXXXX")"
MOUNT_ATTACHED=0
detach_mount() {
  if [[ "$MOUNT_ATTACHED" != "1" ]]; then
    return
  fi
  # hdiutil canonicalizes /var to /private/var, so checking the literal mount
  # string can miss a live image. Always attempt detach by mount point.
  hdiutil detach "$MOUNT_POINT" >/dev/null 2>&1 \
    || hdiutil detach -force "$MOUNT_POINT" >/dev/null 2>&1 \
    || true
  MOUNT_ATTACHED=0
}
cleanup() {
  detach_mount
  rm -rf "$MOUNT_POINT" "$ICON_CHECK_DIR"
}
trap cleanup EXIT

hdiutil attach -nobrowse -readonly -mountpoint "$MOUNT_POINT" "$DMG_PATH" >/dev/null
MOUNT_ATTACHED=1
APP_PATH="$MOUNT_POINT/VisualTeX.app"
INFO_PLIST="$APP_PATH/Contents/Info.plist"
CODE_RESOURCES="$APP_PATH/Contents/_CodeSignature/CodeResources"
EXECUTABLE="$APP_PATH/Contents/MacOS/visualtex"
RESOURCES="$APP_PATH/Contents/Resources"
APP_ICON="$RESOURCES/icon.icns"
STIX_LICENSE="$RESOURCES/licenses/STIXTwoMath-OFL-1.1.txt"
OFFICE_ROOT="$RESOURCES/office/macos-offline"
ONNX_RUNTIME="$APP_PATH/Contents/Frameworks/libonnxruntime.1.24.4.dylib"

require_directory "$APP_PATH" "VisualTeX.app"
require_file "$INFO_PLIST" "Info.plist"
require_file "$CODE_RESOURCES" "CodeResources"
if [[ ! -x "$EXECUTABLE" ]]; then
  echo "VisualTeX executable is missing or not executable: $EXECUTABLE" >&2
  exit 1
fi
require_directory "$RESOURCES" "Application Resources"
require_file "$APP_ICON" "macOS application icon"
require_file "$STIX_LICENSE" "STIX Two Math OFL license"
for marker in \
  'Copyright 2001-2021 The STIX Fonts Project Authors' \
  'SIL OPEN FONT LICENSE Version 1.1' \
  'Reserved Font Name "TM Math"'; do
  if ! grep -Fq "$marker" "$STIX_LICENSE"; then
    echo "STIX Two Math OFL license is missing required text: $marker" >&2
    exit 1
  fi
done
ICON_CHECK_PNG="$ICON_CHECK_DIR/icon-32.png"
sips -s format png -z 32 32 "$APP_ICON" --out "$ICON_CHECK_PNG" >/dev/null
python3 "$PROJECT_ROOT/scripts/verify_macos_app_icon.py" "$ICON_CHECK_PNG" \
  --expected-subject-rgb 31,99,142 \
  --subject-rgb-tolerance 24 \
  --minimum-subject-pixels 8 \
  --minimum-white-ratio 0.40

codesign --verify --deep --strict --verbose=2 "$APP_PATH"
SIGNATURE_DETAILS="$(codesign -dvvv "$APP_PATH" 2>&1)"
IDENTIFIER="$(plutil -extract CFBundleIdentifier raw -o - "$INFO_PLIST")"
BUNDLE_VERSION="$(plutil -extract CFBundleShortVersionString raw -o - "$INFO_PLIST")"

if [[ "$IDENTIFIER" != "com.visualtex.studio" ]]; then
  echo "Unexpected bundle identifier: $IDENTIFIER" >&2
  exit 1
fi
if [[ -n "$EXPECTED_VERSION" && "$BUNDLE_VERSION" != "$EXPECTED_VERSION" ]]; then
  echo "Unexpected bundle version: $BUNDLE_VERSION (expected $EXPECTED_VERSION)" >&2
  exit 1
fi

ARCHITECTURES="$(lipo -archs "$EXECUTABLE")"
if ! grep -Eq '(^|[[:space:]])arm64($|[[:space:]])' <<<"$ARCHITECTURES"; then
  echo "VisualTeX executable does not contain arm64: $ARCHITECTURES" >&2
  exit 1
fi

# macOS Office resources must contain only the native DOTM/PPAM integration.
for relative in \
  PROTOCOL.md \
  POWERPOINT_INSTALL.md \
  resources/VisualTeX.dotm \
  resources/VisualTeX.ppam \
  resources/addins.json \
  fonts/VisualTeXLatinModernMath.ttf \
  fonts/VisualTeXTeXGyreTermesMath.ttf \
  fonts/STIXTwoMath-Regular.ttf \
  fonts/GUST-FONT-LICENSE.txt \
  fonts/STIX-Two-Math-OFL.txt \
  word/VisualTeXWord.scpt \
  word/VTWordAdapter.bas \
  word/customUI14.xml \
  powerpoint/VisualTeXPowerPoint.scpt \
  powerpoint/VTPowerPointAdapter.bas \
  powerpoint/customUI14.xml; do
  require_file "$OFFICE_ROOT/$relative" "Native Office resource $relative"
done
xmllint --noout \
  "$OFFICE_ROOT/word/customUI14.xml" \
  "$OFFICE_ROOT/powerpoint/customUI14.xml"
node "$PROJECT_ROOT/scripts/verify_macos_offline_addins.mjs" --offline-root "$OFFICE_ROOT"

if [[ -e "$RESOURCES/office/bridge" || -e "$RESOURCES/office/dialog" || -e "$RESOURCES/office/vendor" || -e "$RESOURCES/office/manifests" ]]; then
  echo "The macOS bundle still contains the obsolete Office.js web integration." >&2
  exit 1
fi
if grep -R -I -n -E 'office\.js|SourceLocation|trusted catalog|localhost:43127' "$OFFICE_ROOT" >/tmp/visualtex-office-bundle-scan.txt 2>/dev/null; then
  cat /tmp/visualtex-office-bundle-scan.txt >&2
  rm -f /tmp/visualtex-office-bundle-scan.txt
  echo "Native Office resources contain an obsolete web integration marker." >&2
  exit 1
fi
rm -f /tmp/visualtex-office-bundle-scan.txt

# ONNX Runtime for the local OCR engine (scripts/prepare_onnxruntime.mjs; bundle.macOS.frameworks). Signing
# rewrites the library, so its pinned SHA-256 holds only for the source file; the bundled copy must be an arm64
# library with ONNX Runtime 1.24.4's install name and a valid signature.
require_file "$ONNX_RUNTIME" "ONNX Runtime"
if ! lipo -archs "$ONNX_RUNTIME" | grep -qw arm64; then
  echo "The bundled ONNX Runtime is not an arm64 library: $ONNX_RUNTIME" >&2
  exit 1
fi
if ! otool -D "$ONNX_RUNTIME" | grep -Fq '@rpath/libonnxruntime.1.24.4.dylib'; then
  echo "The bundled library is not ONNX Runtime 1.24.4: $ONNX_RUNTIME" >&2
  exit 1
fi
codesign --verify --strict --verbose=2 "$ONNX_RUNTIME"
SOURCE_ONNX_RUNTIME="$PROJECT_ROOT/src-tauri/resources/onnxruntime/libonnxruntime.1.24.4.dylib"
if [[ -f "$SOURCE_ONNX_RUNTIME" ]]; then
  SOURCE_ONNX_SHA256="$(shasum -a 256 "$SOURCE_ONNX_RUNTIME" | awk '{print $1}')"
  if [[ "$SOURCE_ONNX_SHA256" != "0db33e160224e480c17932799d1dfaea59853b8e722b57bf61932c87e03586f0" ]]; then
    echo "The ONNX Runtime the build bundled is not the pinned Microsoft build: $SOURCE_ONNX_RUNTIME" >&2
    exit 1
  fi
fi
for legacy in "$RESOURCES/ocr/worker.py" "$RESOURCES/ocr/offline"; do
  if [[ -e "$legacy" ]]; then
    echo "The app bundle still contains the old Python OCR payload: $legacy" >&2
    exit 1
  fi
done

# User-generated trust material and session state must never be shipped.
PRIVATE_MATCHES="$(find "$RESOURCES" \
  \( -type f \( \
    -name 'localhost-key.pem' -o \
    -name 'localhost-cert.pem' -o \
    -name 'certificate.json' -o \
    -name 'install.json' -o \
    -name 'session.json' \
  \) -o -type d \( \
    -name sessions -o \
    -name recovery -o \
    -name formulas \
  \) \) -print 2>/dev/null || true)"
if [[ -n "$PRIVATE_MATCHES" ]]; then
  echo "The app bundle contains private runtime state:" >&2
  echo "$PRIVATE_MATCHES" >&2
  exit 1
fi

# Debug fallbacks and local build paths must be compiled out of the release.
if grep -a -Fq '/Users/lpj/devspace/workspaces/visualtex' "$EXECUTABLE"; then
  echo "The release executable contains the developer workspace path." >&2
  exit 1
fi
LOCAL_PATH_MATCHES="$(grep -R -I -l -F '/Users/lpj/devspace/workspaces/visualtex' \
  "$OFFICE_ROOT" 2>/dev/null || true)"
if [[ -n "$LOCAL_PATH_MATCHES" ]]; then
  echo "Bundled text resources contain the developer workspace path:" >&2
  echo "$LOCAL_PATH_MATCHES" >&2
  exit 1
fi

# Confirm the background lifecycle made it into the built executable.
if ! grep -a -Fq -- '--office-background' "$EXECUTABLE"; then
  echo "The release executable has no Office background entry point." >&2
  exit 1
fi
if ! grep -a -Fq 'com.visualtex.studio.office' "$EXECUTABLE"; then
  echo "The release executable has no VisualTeX LaunchAgent label." >&2
  exit 1
fi
if ! grep -a -Fq -- '--install-macos-office-addins' "$EXECUTABLE"; then
  echo "The release executable has no clean-install native Office maintenance entry point." >&2
  exit 1
fi
if ! grep -a -Fq 'dock-icon-v5.refreshed' "$EXECUTABLE"; then
  echo "The release executable has no current one-time Dock icon migration refresh." >&2
  exit 1
fi

SIGNATURE_KIND="developer-id"
if grep -q '^Signature=adhoc$' <<<"$SIGNATURE_DETAILS"; then
  SIGNATURE_KIND="ad-hoc"
elif grep -q '^Authority=VisualTeX Code Signing$' <<<"$SIGNATURE_DETAILS"; then
  SIGNATURE_KIND="visualtex-self-signed"
fi
DESIGNATED_REQUIREMENT="$(codesign -d -r- "$APP_PATH" 2>&1 | sed -n 's/^designated => //p')"

# An ad-hoc release's designated requirement is its own build, so macOS denies
# every updating user the Office folders without asking.
if [[ "$SIGNATURE_KIND" == "ad-hoc" && "${VISUALTEX_MACOS_ADHOC_SIGNING:-0}" != "1" ]]; then
  echo "The app has only an ad-hoc signature; sign releases with the VisualTeX identity (scripts/tauri_build.mjs)." >&2
  exit 1
fi

if [[ "${REQUIRE_NOTARIZATION:-0}" == "1" ]]; then
  if [[ "$SIGNATURE_KIND" == "ad-hoc" ]]; then
    echo "A notarized release was required, but the app only has an ad-hoc signature." >&2
    exit 1
  fi
  spctl --assess --type execute --verbose=4 "$APP_PATH"
  xcrun stapler validate "$APP_PATH"
fi

RESOURCE_BYTES="$(du -sk "$RESOURCES" | awk '{print $1 * 1024}')"
ONNX_RUNTIME_BYTES="$(stat -f %z "$ONNX_RUNTIME")"
OFFICE_FILES="$(find "$OFFICE_ROOT" -type f | wc -l | tr -d ' ')"

# Some macOS versions update the DMG image while detaching it, even when it was
# attached read-only. Hash only the fully detached distributable image so the
# printed checksum matches the file users actually receive.
detach_mount
SHA256="$(shasum -a 256 "$DMG_PATH" | awk '{print $1}')"

echo "Verified DMG container: $DMG_PATH"
echo "Bundle identifier: $IDENTIFIER"
echo "Bundle version: $BUNDLE_VERSION"
echo "Executable architectures: $ARCHITECTURES"
echo "Signature: $SIGNATURE_KIND"
echo "Designated requirement: $DESIGNATED_REQUIREMENT"
echo "CodeResources: present"
echo "Dock icon visibility: verified at 32x32"
echo "Office files: $OFFICE_FILES"
echo "Resources bytes: $RESOURCE_BYTES"
echo "ONNX Runtime bytes: $ONNX_RUNTIME_BYTES"
echo "SHA-256: $SHA256"

if [[ "$SIGNATURE_KIND" != "developer-id" ]]; then
  echo "Warning: without Apple Developer ID signing and notarization, Gatekeeper asks users to open the app from Privacy & Security once." >&2
fi
