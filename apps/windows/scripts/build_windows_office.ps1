[CmdletBinding()]
param(
    [string]$Configuration = "Release",
    [switch]$SkipTests
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$solution = Join-Path $root "src-windows\VisualTeX.WindowsOffice.sln"
$tests = Join-Path $root "src-windows\VisualTeX.WindowsOffice.Tests\VisualTeX.WindowsOffice.Tests.csproj"
$wordProject = Join-Path $root "src-windows\VisualTeX.WordVsto\VisualTeX.WordVsto.csproj"
$powerPointProject = Join-Path $root "src-windows\VisualTeX.PowerPointVsto\VisualTeX.PowerPointVsto.csproj"
$installerProject = Join-Path $root "src-windows\VisualTeX.WindowsOffice.Installer\VisualTeX.WindowsOffice.Installer.wixproj"
$oleServerProject = Join-Path $root "src-windows\VisualTeX.FormulaOleServer\VisualTeX.FormulaOleServer.vcxproj"
$resourceRoot = Join-Path $root "src-tauri\resources\windows-office"
$oleBuildRoot = Join-Path $root "src-windows\artifacts\formula-ole-server"
$vstoTargetFramework = "net472"

function Stop-BuildOleServerProcesses {
    $normalizedRoot = [IO.Path]::GetFullPath($oleBuildRoot).TrimEnd('\') + '\'
    foreach ($process in Get-CimInstance Win32_Process -Filter "Name='VisualTeX.FormulaOleServer.exe'" -ErrorAction SilentlyContinue) {
        $path = [string]$process.ExecutablePath
        if ([string]::IsNullOrWhiteSpace($path)) { continue }
        $normalizedPath = [IO.Path]::GetFullPath($path)
        if (-not $normalizedPath.StartsWith($normalizedRoot, [StringComparison]::OrdinalIgnoreCase)) { continue }
        Stop-Process -Id ([int]$process.ProcessId) -Force -ErrorAction SilentlyContinue
        Write-Host "Stopped acceptance-owned OLE Server PID=$($process.ProcessId) before rebuild: $normalizedPath"
    }
    Start-Sleep -Milliseconds 300
}

function Copy-FileWithRetry {
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][string]$Destination,
        [int]$MaximumAttempts = 20,
        [int]$DelayMilliseconds = 250
    )

    # MSBuild may materialize output/resource files as NTFS hard links. In that
    # case Source and Destination are two paths to the same file and Copy-Item
    # fails with a misleading sharing-violation error. A content match also means
    # an ordinary destination is already current, so no overwrite is necessary.
    if (Test-Path $Destination) {
        try {
            $sourceInfo = Get-Item $Source
            $destinationInfo = Get-Item $Destination
            if ($sourceInfo.Length -eq $destinationInfo.Length) {
                $sourceHash = (Get-FileHash $Source -Algorithm SHA256).Hash
                $destinationHash = (Get-FileHash $Destination -Algorithm SHA256).Hash
                if ([string]::Equals(
                        $sourceHash,
                        $destinationHash,
                        [StringComparison]::OrdinalIgnoreCase)) {
                    Write-Host "Resource package already matches build output; copy skipped: $Destination"
                    return
                }
            }
        }
        catch [System.IO.IOException] {
            # A transient scanner can hold either path while the package has just
            # been emitted. Fall through to the bounded copy retry below.
        }
    }

    for ($attempt = 1; $attempt -le $MaximumAttempts; $attempt++) {
        try {
            Copy-Item $Source $Destination -Force
            return
        }
        catch [System.IO.IOException] {
            if ($attempt -ge $MaximumAttempts) { throw }
            Write-Host "Copy attempt $attempt/$MaximumAttempts was temporarily blocked; retrying: $Destination"
            Start-Sleep -Milliseconds $DelayMilliseconds
        }
    }
}

$dotnet = $null
foreach ($candidate in @(
    (Join-Path $env:LOCALAPPDATA "Microsoft\dotnet\dotnet.exe"),
    (Join-Path $env:USERPROFILE ".dotnet\dotnet.exe"),
    (Join-Path $env:ProgramFiles "dotnet\dotnet.exe")
)) {
    if (Test-Path $candidate) { $dotnet = $candidate; break }
}
if (-not $dotnet) {
    $dotnet = Get-Command dotnet.exe -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Source
}
if (-not $dotnet) { throw ".NET 8 SDK is required to build and test Windows Office integration." }
$dotnetVersion = & $dotnet --version
if ($LASTEXITCODE -ne 0 -or -not $dotnetVersion.StartsWith("8.")) {
    throw ".NET 8 SDK is required; resolved dotnet reports '$dotnetVersion'."
}
Write-Host "Using dotnet $dotnetVersion from $dotnet"

if (-not $SkipTests) {
    & $dotnet test $tests --configuration $Configuration
    if ($LASTEXITCODE -ne 0) { throw "Windows Office tests failed." }
    & (Join-Path $PSScriptRoot "test_windows_formula_ole_server.ps1") -Configuration $Configuration
    if ($LASTEXITCODE -ne 0) { throw "Native Formula OLE tests failed." }
    Stop-BuildOleServerProcesses
}

& (Join-Path $PSScriptRoot "build_windows_native_render.ps1") -Configuration $Configuration

$msbuild = Get-Command msbuild.exe -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Source
if (-not $msbuild) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $installationPath = & $vswhere -latest -version "[17.0,18.0)" -products * -requires Microsoft.Component.MSBuild -property installationPath
        if ($installationPath) {
            $candidate = Join-Path $installationPath "MSBuild\Current\Bin\amd64\MSBuild.exe"
            if (Test-Path $candidate) { $msbuild = $candidate }
        }
    }
}
if (-not $msbuild) {
    throw "MSBuild from Visual Studio Build Tools is required for Word/PowerPoint native add-ins and WiX MSI."
}
$sdkRoot = Join-Path (Split-Path -Parent $dotnet) "sdk"
$sdk = Get-ChildItem $sdkRoot -Directory | Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
if (-not $sdk) { throw ".NET SDK directory was not found below $sdkRoot." }
$env:DOTNET_ROOT = Split-Path -Parent $dotnet
$env:DOTNET_HOST_PATH = $dotnet
$env:DOTNET_MSBUILD_SDK_RESOLVER_CLI_DIR = Split-Path -Parent $dotnet
$env:MSBuildSDKsPath = Join-Path $sdk.FullName "Sdks"
$env:MSBuildEnableWorkloadResolver = "false"
$referenceRoot = Join-Path $env:USERPROFILE ".nuget\packages\microsoft.netframework.referenceassemblies.$vstoTargetFramework\1.0.3\build"

New-Item $resourceRoot -ItemType Directory -Force | Out-Null

& (Join-Path $PSScriptRoot "prepare_windows_office_math_font.ps1")
if ($LASTEXITCODE -ne 0) {
    throw "Preparing the pinned Latin Modern Math Office font failed."
}

$architectures = @(
    [ordered]@{ PackagePlatform = "x64"; OlePlatform = "x64" },
    [ordered]@{ PackagePlatform = "x86"; OlePlatform = "Win32" }
)

foreach ($architecture in $architectures) {
    $packagePlatform = $architecture.PackagePlatform
    $olePlatform = $architecture.OlePlatform
    Write-Host "Building native Office integration for $packagePlatform Office."
    Stop-BuildOleServerProcesses

    & $msbuild $oleServerProject /m /p:Configuration=$Configuration /p:Platform=$olePlatform
    if ($LASTEXITCODE -ne 0) {
        throw "$packagePlatform native Formula OLE LocalServer build failed."
    }

    $runtimeIdentifier = "win7-$packagePlatform"
    foreach ($project in @($wordProject, $powerPointProject)) {
        & $dotnet restore $project --ignore-failed-sources -p:Platform=$packagePlatform -r $runtimeIdentifier
        if ($LASTEXITCODE -ne 0) { throw "NuGet restore failed: $project" }
        if (-not (Test-Path $referenceRoot)) {
            throw ".NET Framework 4.7.2 reference assemblies package is missing after restore: $referenceRoot"
        }
        & $msbuild $project /m /p:Configuration=$Configuration /p:Platform=$packagePlatform /p:TargetFrameworkRootPath=$referenceRoot
        if ($LASTEXITCODE -ne 0) { throw "$packagePlatform VSTO build failed: $project" }
    }

    & (Join-Path $PSScriptRoot "test_windows_vsto_ribbon_dispatch.ps1") `
        -Configuration $Configuration `
        -Platform $packagePlatform
    & (Join-Path $PSScriptRoot "test_windows_vsto_dependency_loading.ps1") `
        -Configuration $Configuration `
        -Platform $packagePlatform

    & $msbuild $installerProject `
        /m `
        /p:Configuration=$Configuration `
        /p:Platform=$packagePlatform `
        /p:BuildProjectReferences=false `
        /p:SuppressValidation=true
    if ($LASTEXITCODE -ne 0) { throw "$packagePlatform Windows Office MSI build failed." }

    $packageFileName = "VisualTeX-WindowsOffice-VSTO-$packagePlatform.msi"
    $msi = Join-Path $root "src-windows\VisualTeX.WindowsOffice.Installer\bin\$packagePlatform\$Configuration\$packageFileName"
    if (-not (Test-Path $msi)) { throw "$packagePlatform VisualTeX VSTO MSI was not produced: $msi" }
    Copy-FileWithRetry `
        -Source $msi `
        -Destination (Join-Path $resourceRoot $packageFileName)

    $wordOutput = Join-Path $root "src-windows\VisualTeX.WordVsto\bin\$packagePlatform\$Configuration\$vstoTargetFramework\VisualTeX.WordVsto.dll"
    $powerPointOutput = Join-Path $root "src-windows\VisualTeX.PowerPointVsto\bin\$packagePlatform\$Configuration\$vstoTargetFramework\VisualTeX.PowerPointVsto.dll"
    $oleServerOutput = Join-Path $root "src-windows\artifacts\formula-ole-server\$olePlatform\$Configuration\VisualTeX.FormulaOleServer.exe"
    if (-not (Test-Path $wordOutput) -or -not (Test-Path $powerPointOutput) -or -not (Test-Path $oleServerOutput)) {
        throw "The $packagePlatform VSTO and native OLE outputs required for SHA-256 verification are missing."
    }
    $dependencyFileNames = @(
        "VisualTeX.WindowsOffice.Contracts.dll",
        "System.Text.Json.dll",
        "System.Text.Encodings.Web.dll",
        "Microsoft.Bcl.AsyncInterfaces.dll",
        "System.Memory.dll",
        "System.Buffers.dll",
        "System.Numerics.Vectors.dll",
        "System.ValueTuple.dll",
        "System.Runtime.CompilerServices.Unsafe.dll",
        "System.Threading.Tasks.Extensions.dll",
        "Microsoft.Office.Interop.Word.dll",
        "office.dll",
        "Microsoft.Vbe.Interop.dll",
        "stdole.dll"
    )
    $wordOutputDirectory = Split-Path -Parent $wordOutput
    $dependencyEntries = @()
    foreach ($dependencyFileName in $dependencyFileNames) {
        $dependencyPath = Join-Path $wordOutputDirectory $dependencyFileName
        if (-not (Test-Path $dependencyPath)) {
            throw "The $packagePlatform VSTO dependency required for packaging is missing: $dependencyPath"
        }
        $dependencyEntries += [ordered]@{
            file = $dependencyFileName
            sha256 = (Get-FileHash $dependencyPath -Algorithm SHA256).Hash
        }
    }

    $hashManifest = [ordered]@{
        architecture = $packagePlatform
        package = [ordered]@{
            file = $packageFileName
            sha256 = (Get-FileHash $msi -Algorithm SHA256).Hash
        }
        word = [ordered]@{
            file = "VisualTeX.WordVsto.dll"
            sha256 = (Get-FileHash $wordOutput -Algorithm SHA256).Hash
        }
        powerPoint = [ordered]@{
            file = "VisualTeX.PowerPointVsto.dll"
            sha256 = (Get-FileHash $powerPointOutput -Algorithm SHA256).Hash
        }
        formulaOleServer = [ordered]@{
            file = "VisualTeX.FormulaOleServer.exe"
            sha256 = (Get-FileHash $oleServerOutput -Algorithm SHA256).Hash
        }
        dependencies = $dependencyEntries
        officeMathFont = [ordered]@{
            file = "latinmodern-math.otf"
            sha256 = (Get-FileHash (Join-Path $wordOutputDirectory "latinmodern-math.otf") -Algorithm SHA256).Hash
            licenseFile = "GUST-FONT-LICENSE.txt"
            licenseSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "GUST-FONT-LICENSE.txt") -Algorithm SHA256).Hash
            readmeFile = "README-Latin-Modern-Math.txt"
            readmeSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "README-Latin-Modern-Math.txt") -Algorithm SHA256).Hash
        }
        officeMathTrueTypeFont = [ordered]@{
            file = "VisualTeXLatinModernMath.ttf"
            sha256 = (Get-FileHash (Join-Path $wordOutputDirectory "VisualTeXLatinModernMath.ttf") -Algorithm SHA256).Hash
            readmeFile = "README-VisualTeX-Latin-Modern-Math.txt"
            readmeSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "README-VisualTeX-Latin-Modern-Math.txt") -Algorithm SHA256).Hash
        }
        # The OMML Font menu's other bundled faces (office-fonts/README-*.txt).
        officeMathBundledFonts = @(
            [ordered]@{
                family = "VisualTeX TeX Gyre Termes Math"
                file = "VisualTeXTeXGyreTermesMath.ttf"
                sha256 = (Get-FileHash (Join-Path $wordOutputDirectory "VisualTeXTeXGyreTermesMath.ttf") -Algorithm SHA256).Hash
                readmeFile = "README-VisualTeX-TeX-Gyre-Termes-Math.txt"
                readmeSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "README-VisualTeX-TeX-Gyre-Termes-Math.txt") -Algorithm SHA256).Hash
            },
            [ordered]@{
                family = "STIX Two Math"
                file = "STIXTwoMath-Regular.ttf"
                sha256 = (Get-FileHash (Join-Path $wordOutputDirectory "STIXTwoMath-Regular.ttf") -Algorithm SHA256).Hash
                readmeFile = "README-STIX-Two-Math.txt"
                readmeSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "README-STIX-Two-Math.txt") -Algorithm SHA256).Hash
                licenseFile = "STIX-Two-Math-OFL.txt"
                licenseSha256 = (Get-FileHash (Join-Path $wordOutputDirectory "STIX-Two-Math-OFL.txt") -Algorithm SHA256).Hash
            }
        )
    }
    $manifestFileName = "VisualTeX-WindowsOffice-VSTO-$packagePlatform.sha256.json"
    $hashManifest | ConvertTo-Json -Depth 4 | Set-Content `
        (Join-Path $resourceRoot $manifestFileName) `
        -Encoding UTF8
}

Write-Host "Windows Office x86 and x64 packages are ready for the Tauri/NSIS bundle."
