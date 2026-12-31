[CmdletBinding()]
param(
    [string]$ExpectedAppVersion = "1.3.4",
    [string]$ExpectedOfficeMsiVersion = "1.0.43.0",
    [string]$TargetRoot = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
& (Join-Path $PSScriptRoot 'verify_windows_native_render_package.ps1')
$resolvedTargetRoot = if ([string]::IsNullOrWhiteSpace($TargetRoot)) {
    Join-Path $root "src-tauri\target"
} else {
    [IO.Path]::GetFullPath((Join-Path $root $TargetRoot))
}
$installerPath = Join-Path $resolvedTargetRoot "release\bundle\nsis\VisualTeX_${ExpectedAppVersion}_x64-setup.exe"
$resourceX64 = Join-Path $root "src-tauri\resources\windows-office\VisualTeX-WindowsOffice-VSTO-x64.msi"
$resourceX86 = Join-Path $root "src-tauri\resources\windows-office\VisualTeX-WindowsOffice-VSTO-x86.msi"
$manifestX64 = Join-Path $root "src-tauri\resources\windows-office\VisualTeX-WindowsOffice-VSTO-x64.sha256.json"
$manifestX86 = Join-Path $root "src-tauri\resources\windows-office\VisualTeX-WindowsOffice-VSTO-x86.sha256.json"
$buildX64 = Join-Path $root "src-windows\VisualTeX.WindowsOffice.Installer\bin\x64\Release\VisualTeX-WindowsOffice-VSTO-x64.msi"
$buildX86 = Join-Path $root "src-windows\VisualTeX.WindowsOffice.Installer\bin\x86\Release\VisualTeX-WindowsOffice-VSTO-x86.msi"
$wordBuildX64 = Join-Path $root "src-windows\VisualTeX.WordVsto\bin\x64\Release\net472\VisualTeX.WordVsto.dll"
$wordBuildX86 = Join-Path $root "src-windows\VisualTeX.WordVsto\bin\x86\Release\net472\VisualTeX.WordVsto.dll"
$powerPointBuildX64 = Join-Path $root "src-windows\VisualTeX.PowerPointVsto\bin\x64\Release\net472\VisualTeX.PowerPointVsto.dll"
$powerPointBuildX86 = Join-Path $root "src-windows\VisualTeX.PowerPointVsto\bin\x86\Release\net472\VisualTeX.PowerPointVsto.dll"
$oleServerBuildX64 = Join-Path $root "src-windows\artifacts\formula-ole-server\x64\Release\VisualTeX.FormulaOleServer.exe"
$oleServerBuildX86 = Join-Path $root "src-windows\artifacts\formula-ole-server\Win32\Release\VisualTeX.FormulaOleServer.exe"
$onnxRuntimeRoot = Join-Path $root "src-tauri\resources\onnxruntime"
# ONNX Runtime for the local OCR engine (scripts/prepare_onnxruntime.mjs pins the same files):
# Microsoft.ML.OnnxRuntime.DirectML 1.24.4 and Microsoft.AI.DirectML 1.15.4.
$onnxRuntimeFiles = @(
    @{ name = "onnxruntime.dll"; size = 17328152; sha256 = "e7eedec6a6f26dc39dc948276a75ef6d2bee3fff944d874ceed0bbd3b97bff40" },
    @{ name = "onnxruntime_providers_shared.dll"; size = 22040; sha256 = "265c8daf29637cb259cac8be9f08f2cd45f3883f0f0e4949cbfddd5b4cbec3b6" },
    @{ name = "DirectML.dll"; size = 18527776; sha256 = "9c9e6d822561c6c41b90e6994b3e8857cf1d66dbfb1e0c4c799c7c89b4e92da1" }
)
# The Visual C++ runtime onnxruntime.dll needs, from the build machine's Visual Studio (no pinned hash: it follows
# Visual Studio's updates, so Microsoft's signature is checked instead).
$vcRuntimeFiles = @("msvcp140.dll", "msvcp140_1.dll", "vcruntime140.dll", "vcruntime140_1.dll")
$officeUiRoot = Join-Path $root "dist-office-windows-native"
$officeDialogIndex = Join-Path $officeUiRoot "dialog\index.html"
$paths = @(
    $installerPath,
    $resourceX64,
    $resourceX86,
    $manifestX64,
    $manifestX86,
    $buildX64,
    $buildX86,
    $wordBuildX64,
    $wordBuildX86,
    $powerPointBuildX64,
    $powerPointBuildX86,
    $oleServerBuildX64,
    $oleServerBuildX86,
    $officeDialogIndex
)

foreach ($path in $paths) {
    if (-not (Test-Path -LiteralPath $path)) { throw "Release artifact is missing: $path" }
    $item = Get-Item -LiteralPath $path
    $hash = Get-FileHash -LiteralPath $path -Algorithm SHA256
    Write-Host ("{0} | {1} bytes | SHA256 {2}" -f $item.FullName, $item.Length, $hash.Hash)
}

function Assert-ManifestFileRecord {
    param(
        [string]$Root,
        [object]$Record,
        [string]$Label
    )
    $path = Join-Path $Root ([string]$Record.name)
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "$Label is missing: $path"
    }
    $item = Get-Item -LiteralPath $path
    if ([int64]$item.Length -ne [int64]$Record.size) {
        throw "$Label has the wrong size: $path; expected $($Record.size), actual $($item.Length)."
    }
    $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    if (-not [string]::Equals($hash, [string]$Record.sha256, [StringComparison]::OrdinalIgnoreCase)) {
        throw "$Label has the wrong SHA256: $path; expected $($Record.sha256), actual $hash."
    }
}

foreach ($record in $onnxRuntimeFiles) {
    Assert-ManifestFileRecord $onnxRuntimeRoot ([pscustomobject]$record) "ONNX Runtime file"
}
foreach ($vcRuntimeFile in $vcRuntimeFiles) {
    $vcRuntimePath = Join-Path $onnxRuntimeRoot $vcRuntimeFile
    if (-not (Test-Path -LiteralPath $vcRuntimePath -PathType Leaf)) { throw "Visual C++ runtime file is missing: $vcRuntimePath" }
    $signature = Get-AuthenticodeSignature -LiteralPath $vcRuntimePath
    if ($signature.Status -ne "Valid" -or $signature.SignerCertificate.Subject -notmatch "O=Microsoft Corporation") {
        throw "Visual C++ runtime file is not signed by Microsoft: $vcRuntimePath ($($signature.Status))"
    }
}
$expectedOnnxRuntimeNames = @($onnxRuntimeFiles | ForEach-Object { $_.name }) + $vcRuntimeFiles
$unexpectedOnnxRuntimeFiles = @(Get-ChildItem -LiteralPath $onnxRuntimeRoot -File | Where-Object { $expectedOnnxRuntimeNames -notcontains $_.Name })
if ($unexpectedOnnxRuntimeFiles.Count -ne 0) {
    throw "The ONNX Runtime resource folder holds unexpected files: $($unexpectedOnnxRuntimeFiles.FullName -join ', ')"
}
Write-Host "ONNX Runtime 1.24.4 (DirectML) and DirectML 1.15.4 verified against their pinned SHA256."
# What the installer carries is what the Tauri configs list; old build machines may still hold git-ignored leftovers
# (resources\ocr-python, resources\ocr-models) that nothing bundles any more.
foreach ($tauriConfigName in @("tauri.conf.json", "tauri.windows.conf.json")) {
    $tauriConfigText = Get-Content -LiteralPath (Join-Path $root "src-tauri\$tauriConfigName") -Raw
    foreach ($legacyOcrResource in @("ocr-python", "ocr-models", "worker.py", "vtxocrmodel")) {
        if ($tauriConfigText.Contains($legacyOcrResource)) {
            throw "The old Python OCR payload must not be bundled any more: $tauriConfigName lists $legacyOcrResource"
        }
    }
}
# (-Include is ignored together with -LiteralPath in Windows PowerShell 5.1, so filter by extension)
$bundledModelPacks = @(Get-ChildItem -LiteralPath (Join-Path $root "src-tauri\resources") -Recurse -File |
    Where-Object { $_.Extension -in @(".vtxocrmodel", ".onnx") -and $_.FullName -notlike "*\resources\ocr-python\*" -and $_.FullName -notlike "*\resources\ocr-models\*" })
if ($bundledModelPacks.Count -ne 0) {
    throw "OCR models must not be embedded in the NSIS resources (users download them): $($bundledModelPacks.FullName -join ', ')"
}

# The desktop process refuses to start if the Windows Office companion UI is
# absent from the packaged resources. Validate the finalized Office bundle
# itself, not only the MSI/native integration payloads.
$officeDialogHtml = Get-Content -LiteralPath $officeDialogIndex -Raw -Encoding UTF8
$officeAssetMatches = [regex]::Matches(
    $officeDialogHtml,
    '(?i)(?:src|href)="(?:\.\./|/)?assets/([^"]+)"'
)
if ($officeAssetMatches.Count -lt 2) {
    throw "Finalized Windows Office UI does not reference the expected JS/CSS assets: $officeDialogIndex"
}
$officeAssetNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$officeJsCount = 0
$officeCssCount = 0
foreach ($match in $officeAssetMatches) {
    $assetName = [string]$match.Groups[1].Value
    if (-not $officeAssetNames.Add($assetName)) { continue }
    $assetPath = Join-Path (Join-Path $officeUiRoot "assets") $assetName
    if (-not (Test-Path -LiteralPath $assetPath -PathType Leaf)) {
        throw "Finalized Windows Office UI references a missing asset: $assetPath"
    }
    if ($assetName.EndsWith(".js", [StringComparison]::OrdinalIgnoreCase)) { $officeJsCount++ }
    if ($assetName.EndsWith(".css", [StringComparison]::OrdinalIgnoreCase)) { $officeCssCount++ }
}
if ($officeJsCount -lt 1 -or $officeCssCount -lt 1) {
    throw "Finalized Windows Office UI must contain at least one JavaScript and one CSS asset."
}
Write-Host ("Windows Office companion UI verified: dialog/index.html + {0} referenced assets" -f $officeAssetNames.Count)

function Assert-MsiComponentBitness {
    param(
        [object]$Installer,
        [string]$Path,
        [bool]$Expected64Bit
    )
    $requiredComponents = @(
        "VstoFiles",
        "NativeOleServerFiles",
        "NativeOleRegistration",
        "WordComRegistration",
        "PowerPointComRegistration",
        "WordOfficeRegistration",
        "PowerPointOfficeRegistration",
        "ModeRegistration"
    )
    $database = $null
    $view = $null
    try {
        $database = $Installer.OpenDatabase($Path, 0)
        $view = $database.OpenView('SELECT `Component`, `Attributes` FROM `Component`')
        $view.Execute()
        $found = @{}
        while ($true) {
            $record = $view.Fetch()
            if ($null -eq $record) { break }
            try {
                $name = [string]$record.StringData(1)
                $attributes = [int]$record.IntegerData(2)
                $found[$name] = $attributes
            } finally {
                if ([Runtime.InteropServices.Marshal]::IsComObject($record)) {
                    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($record)
                }
            }
        }
        foreach ($component in $requiredComponents) {
            if (-not $found.ContainsKey($component)) {
                throw "Office MSI is missing required component '$component': $Path"
            }
            $is64Bit = ([int]$found[$component] -band 256) -ne 0
            if ($is64Bit -ne $Expected64Bit) {
                throw "Office MSI component '$component' has the wrong registry/file bitness in $Path. Expected64Bit=$Expected64Bit; Attributes=$($found[$component])."
            }
        }
        Write-Host ("{0} | Component bitness {1} verified for {2} components" -f $Path, $(if ($Expected64Bit) { "x64" } else { "x86" }), $requiredComponents.Count)
    } finally {
        if ($null -ne $view -and [Runtime.InteropServices.Marshal]::IsComObject($view)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($view)
        }
        if ($null -ne $database -and [Runtime.InteropServices.Marshal]::IsComObject($database)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
        }
    }
}

$installer = New-Object -ComObject WindowsInstaller.Installer
foreach ($path in @($resourceX64, $resourceX86, $buildX64, $buildX86)) {
    $database = $installer.OpenDatabase($path, 0)
    $view = $database.OpenView("SELECT `Value` FROM `Property` WHERE `Property`='ProductVersion'")
    $view.Execute()
    $record = $view.Fetch()
    $version = $record.StringData(1)
    Write-Host ("{0} | ProductVersion {1}" -f $path, $version)
    if ($version -ne $ExpectedOfficeMsiVersion) {
        throw "Unexpected Office MSI version in $path. Expected $ExpectedOfficeMsiVersion, actual $version."
    }
    $scopeView = $database.OpenView("SELECT `Value` FROM `Property` WHERE `Property`='ALLUSERS'")
    $scopeView.Execute()
    $scopeRecord = $scopeView.Fetch()
    $allUsers = if ($null -eq $scopeRecord) { "" } else { [string]$scopeRecord.StringData(1) }
    if ($allUsers -ne "1") {
        throw "Office MSI is not machine-wide: $path; ALLUSERS='$allUsers'."
    }
    Write-Host ("{0} | ALLUSERS=1 machine-wide scope verified" -f $path)
    if ($null -ne $scopeRecord -and [Runtime.InteropServices.Marshal]::IsComObject($scopeRecord)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($scopeRecord)
    }
    if ([Runtime.InteropServices.Marshal]::IsComObject($scopeView)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($scopeView)
    }
}
Assert-MsiComponentBitness $installer $resourceX64 $true
Assert-MsiComponentBitness $installer $buildX64 $true
Assert-MsiComponentBitness $installer $resourceX86 $false
Assert-MsiComponentBitness $installer $buildX86 $false

if ((Get-FileHash $resourceX64 -Algorithm SHA256).Hash -ne (Get-FileHash $buildX64 -Algorithm SHA256).Hash) {
    throw "The x64 Office MSI bundled by Tauri is not the current x64 build."
}
if ((Get-FileHash $resourceX86 -Algorithm SHA256).Hash -ne (Get-FileHash $buildX86 -Algorithm SHA256).Hash) {
    throw "The x86 Office MSI bundled by Tauri is not the current x86 build."
}

foreach ($entry in @(
    @{
        Msi = $resourceX64
        Manifest = $manifestX64
        Architecture = "x64"
        Word = $wordBuildX64
        PowerPoint = $powerPointBuildX64
        OleServer = $oleServerBuildX64
    },
    @{
        Msi = $resourceX86
        Manifest = $manifestX86
        Architecture = "x86"
        Word = $wordBuildX86
        PowerPoint = $powerPointBuildX86
        OleServer = $oleServerBuildX86
    }
)) {
    $manifest = Get-Content -LiteralPath $entry.Manifest -Raw | ConvertFrom-Json
    $actualHash = (Get-FileHash -LiteralPath $entry.Msi -Algorithm SHA256).Hash
    if ($manifest.package.sha256 -ne $actualHash) {
        throw "Office MSI hash manifest does not match $($entry.Msi)."
    }

    # A resource MSI can match its own manifest but still be stale relative to
    # a later Word/PPT/OLE rebuild in this same working tree. Reject that state
    # before NSIS is accepted, so installed Office code cannot silently lag the
    # source/build that was just tested.
    $currentWordHash = (Get-FileHash -LiteralPath $entry.Word -Algorithm SHA256).Hash
    $currentPowerPointHash = (Get-FileHash -LiteralPath $entry.PowerPoint -Algorithm SHA256).Hash
    $currentOleServerHash = (Get-FileHash -LiteralPath $entry.OleServer -Algorithm SHA256).Hash
    if (-not [string]::Equals([string]$manifest.word.sha256, $currentWordHash, [StringComparison]::OrdinalIgnoreCase)) {
        throw "$($entry.Architecture) Office MSI is stale relative to the current Word VSTO build. Manifest=$($manifest.word.sha256); Current=$currentWordHash."
    }
    if (-not [string]::Equals([string]$manifest.powerPoint.sha256, $currentPowerPointHash, [StringComparison]::OrdinalIgnoreCase)) {
        throw "$($entry.Architecture) Office MSI is stale relative to the current PowerPoint VSTO build. Manifest=$($manifest.powerPoint.sha256); Current=$currentPowerPointHash."
    }
    if (-not [string]::Equals([string]$manifest.formulaOleServer.sha256, $currentOleServerHash, [StringComparison]::OrdinalIgnoreCase)) {
        throw "$($entry.Architecture) Office MSI is stale relative to the current Formula OLE server build. Manifest=$($manifest.formulaOleServer.sha256); Current=$currentOleServerHash."
    }
}

$customNsisTemplate = Join-Path $root "src-tauri\target\nsis-template\visualtex-installer.nsi"
if (-not (Test-Path -LiteralPath $customNsisTemplate -PathType Leaf)) {
    throw "Verified custom NSIS template is missing: $customNsisTemplate"
}
$customNsisSource = Get-Content -LiteralPath $customNsisTemplate -Raw
foreach ($requiredMarker in @(
    "Same-version maintenance defaults to the second option",
    'StrCpy $ReinstallPageCheck 2',
    'Same version: always remove the installed payload before reinstalling',
    '/VISUALTEXACCEPTANCE',
    'Page custom VisualTeXOfficePageCreate VisualTeXOfficePageLeave',
    'VisualTeXCreateBundledResourceDirectory',
    'VisualTeXInstallBundledResource'
)) {
    if (-not $customNsisSource.Contains($requiredMarker)) {
        throw "Custom NSIS template is missing verified release marker: $requiredMarker"
    }
}
$officePageMarker = 'Page custom VisualTeXOfficePageCreate VisualTeXOfficePageLeave'
$maintenancePageMarker = 'Page custom PageReinstall PageLeaveReinstall'
$directoryPageMarker = '!insertmacro MUI_PAGE_DIRECTORY'
$officePageIndex = $customNsisSource.IndexOf($officePageMarker, [System.StringComparison]::Ordinal)
$maintenancePageIndex = $customNsisSource.IndexOf($maintenancePageMarker, [System.StringComparison]::Ordinal)
$directoryPageIndex = $customNsisSource.IndexOf($directoryPageMarker, [System.StringComparison]::Ordinal)
if ($officePageIndex -lt 0 -or $maintenancePageIndex -lt 0 -or $officePageIndex -ge $maintenancePageIndex) {
    throw "The Office integration/process-guard page must run before Tauri's reinstall/uninstall maintenance page."
}
# OCR is always installed: no OCR page, no OCR box.
if ($directoryPageIndex -lt 0 -or $customNsisSource.Contains('VisualTeXOcrPageCreate') -or $customNsisSource.Contains('VisualTeXRemoveOcr')) {
    throw "The installer must have the directory page and no OCR choice."
}
$tauriConfig = Get-Content -LiteralPath (Join-Path $root "src-tauri\tauri.conf.json") -Raw -Encoding UTF8 | ConvertFrom-Json
if ([string]$tauriConfig.bundle.windows.nsis.template -ne "./target/nsis-template/visualtex-installer.nsi") {
    throw "Tauri is not configured to bundle with the verified custom NSIS template."
}

$nsisHooksPath = Join-Path $root "src-tauri\windows\hooks.nsh"
$nsisHooksSource = Get-Content -LiteralPath $nsisHooksPath -Raw -Encoding UTF8
# Apps & Features shows this version when the hooks repair the uninstall entry.
$hooksVersionMatch = [regex]::Match($nsisHooksSource, '!define VISUALTEX_INSTALLER_VERSION "([^"]+)"')
if (-not $hooksVersionMatch.Success -or $hooksVersionMatch.Groups[1].Value -ne [string]$tauriConfig.version) {
    throw "hooks.nsh VISUALTEX_INSTALLER_VERSION must equal the tauri.conf.json version ($($tauriConfig.version))."
}
if ($nsisHooksSource.Contains('$INSTDIR\VisualTeX.exe')) {
    throw "NSIS Office integration hooks must not hard-code VisualTeX.exe; use the Tauri MAINBINARYNAME macro."
}
foreach ($requiredHookMarker in @(
    'IfFileExists "$INSTDIR\${MAINBINARYNAME}.exe" 0 visualtex_main_binary_missing',
    '-VisualTeXPath "$INSTDIR\${MAINBINARYNAME}.exe"',
    'Behavior:Win32/Persistence.A!ml',
    'Remove only known legacy application payloads.',
    'preserve %APPDATA%\com.visualtex.studio.',
    'Function VisualTeXOfficePageCreate',
    'Pop $VisualTeXMsOfficeCheckbox',
    'Pop $VisualTeXWpsCheckbox',
    'Pop $VisualTeXImeCheckbox',
    'Function VisualTeXOfficePageLeave',
    '/VISUALTEXWPS=',
    '"Software\VisualTeX\OfficeIntegration" "Wps"',
    '!macro VisualTeXCreateBundledResourceDirectory DESTINATION',
    '!macro VisualTeXInstallBundledResource DESTINATION SOURCE',
    'Function VisualTeXEnsureNativeRendererStopped',
    'Function un.VisualTeXEnsureNativeRendererStopped',
    'VisualTeX native-render service',
    'no MathType.exe process enumeration',
    'visualtex-runtime-maintenance.ps1',
    'Call VisualTeXEnsureNativeRendererStopped',
    'Call un.VisualTeXEnsureNativeRendererStopped',
    '-InstallRoot "$INSTDIR" -Mode ${MODE}',
    'Standalone MathType is never enumerated or terminated'
)) {
    if (-not $nsisHooksSource.Contains($requiredHookMarker)) {
        throw "NSIS hooks are missing a verified executable or persistent-data marker: $requiredHookMarker"
    }
}
foreach ($forbiddenUninstallPattern in @(
    '(?im)^\s*RMDir\s+/r\s+"\$APPDATA\\VisualTeX"\s*$',
    '(?im)^\s*RMDir\s+/r\s+"\$APPDATA\\com\.visualtex\.studio"\s*$'
)) {
    if ($nsisHooksSource -match $forbiddenUninstallPattern) {
        throw "NSIS uninstall hooks must preserve the settings folders: $forbiddenUninstallPattern"
    }
}
foreach ($forbiddenOcrChoiceMarker in @('VISUALTEX_NO_OCR_BUNDLE', '/VISUALTEXOCR=', 'VisualTeXOcrChoice', 'VisualTeXRemoveOcr')) {
    if ($nsisHooksSource.Contains($forbiddenOcrChoiceMarker)) {
        throw "NSIS hooks still carry the removed OCR choice: $forbiddenOcrChoiceMarker"
    }
}

# Tauri's rendered target/release/nsis/.../installer.nsi is an ephemeral
# implementation detail and may be removed immediately after makensis exits.
# Verify the persistent template that was actually configured for bundling
# (checked above), and verify the Windows-only resource overlay that Tauri
# merges into that template instead of requiring the transient rendered file.
$windowsTauriConfigPath = Join-Path $root "src-tauri\tauri.windows.conf.json"
if (-not (Test-Path -LiteralPath $windowsTauriConfigPath -PathType Leaf)) {
    throw "Windows Tauri resource configuration is missing: $windowsTauriConfigPath"
}
$windowsTauriConfig = Get-Content -LiteralPath $windowsTauriConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$windowsResources = @($windowsTauriConfig.bundle.resources.PSObject.Properties)
foreach ($requiredResource in @(
    @{ Source = "../dist-office-windows-native/"; Destination = "office/" },
    @{ Source = "resources/windows-office/VisualTeX-WindowsOffice-VSTO-x64.msi"; Destination = "windows-office/VisualTeX-WindowsOffice-VSTO-x64.msi" },
    @{ Source = "resources/windows-office/VisualTeX-WindowsOffice-VSTO-x64.sha256.json"; Destination = "windows-office/VisualTeX-WindowsOffice-VSTO-x64.sha256.json" },
    @{ Source = "resources/windows-office/VisualTeX-WindowsOffice-VSTO-x86.msi"; Destination = "windows-office/VisualTeX-WindowsOffice-VSTO-x86.msi" },
    @{ Source = "resources/windows-office/VisualTeX-WindowsOffice-VSTO-x86.sha256.json"; Destination = "windows-office/VisualTeX-WindowsOffice-VSTO-x86.sha256.json" },
    # ONNX Runtime beside visualtex.exe (the install root): DirectML.dll must be found next to onnxruntime.dll
    @{ Source = "resources/onnxruntime/onnxruntime.dll"; Destination = "onnxruntime.dll" },
    @{ Source = "resources/onnxruntime/onnxruntime_providers_shared.dll"; Destination = "onnxruntime_providers_shared.dll" },
    @{ Source = "resources/onnxruntime/DirectML.dll"; Destination = "DirectML.dll" },
    @{ Source = "resources/onnxruntime/msvcp140.dll"; Destination = "msvcp140.dll" },
    @{ Source = "resources/onnxruntime/msvcp140_1.dll"; Destination = "msvcp140_1.dll" },
    @{ Source = "resources/onnxruntime/vcruntime140.dll"; Destination = "vcruntime140.dll" },
    @{ Source = "resources/onnxruntime/vcruntime140_1.dll"; Destination = "vcruntime140_1.dll" }
)) {
    $record = @($windowsResources | Where-Object { $_.Name -eq $requiredResource.Source })
    if ($record.Count -ne 1 -or [string]$record[0].Value -ne [string]$requiredResource.Destination) {
        throw "Windows Tauri resource mapping is missing or invalid: $($requiredResource.Source) -> $($requiredResource.Destination)"
    }
}

& node.exe (Join-Path $root "scripts\verify_embedded_frontend_assets.mjs") `
    --dist (Join-Path $root "dist") `
    --exe (Join-Path $resolvedTargetRoot "release\visualtex.exe")
if ($LASTEXITCODE -ne 0) {
    throw "The release VisualTeX.exe failed embedded frontend verification."
}

Write-Host "VisualTeX Windows release artifacts passed static verification, including ONNX Runtime, model exclusion, embedded main frontend and patched maintenance flow."
