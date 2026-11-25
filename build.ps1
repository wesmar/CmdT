[CmdletBinding()]
param(
    # Target architecture(s): "all" builds x86, x64, and arm64; or pass one or more of x86, x64, arm64.
    [ValidateSet("all", "x86", "x64", "arm64")]
    [string[]]$Arch = @("all")
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$BinDir = Join-Path $ScriptDir "bin"

Write-Host "============================================" -ForegroundColor Cyan
Write-Host "Building CMDT - Run as TrustedInstaller" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan

function ConvertTo-SafeVersion {
    param([string]$Text)
    if ($Text -match '^(\d+(?:\.\d+){1,3})') {
        $v = $null
        if ([version]::TryParse($Matches[1], [ref]$v)) {
            return $v
        }
    }
    return $null
}

function Get-HostArchPreference {
    # Prefer Hostx64 first for cross-host /Brepro determinism (runs natively on x64
    # and under x64 emulation on ARM64), falling back to Hostx86 or Hostarm64 when
    # Hostx64\<target> is not shipped in the newest MSVC toolset (e.g. Hostx86\x86).
    $osArch = $null
    try {
        $osArch = [System.Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString().ToLowerInvariant()
    } catch {
        $osArch = ($env:PROCESSOR_ARCHITECTURE + "").ToLowerInvariant()
    }
    switch ($osArch) {
        "arm64" { return @("x64", "arm64", "x86") }
        "x64"   { return @("x64", "x86") }
        "amd64" { return @("x64", "x86") }
        default { return @("x86") }
    }
}

function Get-VSInstallations {
    $paths = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $addPath = {
        param([string]$p)
        if ([string]::IsNullOrWhiteSpace($p)) { return }
        $norm = $p.TrimEnd('\', '/')
        if ((Test-Path $norm) -and $seen.Add($norm)) {
            $paths.Add($norm)
        }
    }

    # 1. Active Developer Command Prompt / VS environment (if present)
    if ($env:VSINSTALLDIR) {
        & $addPath $env:VSINSTALLDIR
    }

    # 2. vswhere (all products including Preview/Insiders, newest first, no brittle -requires filter)
    $vswhereCandidates = @()
    if (${env:ProgramFiles(x86)}) {
        $vswhereCandidates += Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
    }
    if ($env:ProgramFiles) {
        $vswhereCandidates += Join-Path $env:ProgramFiles "Microsoft Visual Studio\Installer\vswhere.exe"
    }
    $vswhereCmd = Get-Command vswhere.exe -ErrorAction SilentlyContinue
    if ($vswhereCmd) {
        $vswhereCandidates += $vswhereCmd.Source
    }

    $vswhere = $vswhereCandidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
    if ($vswhere) {
        try {
            $raw = & $vswhere -all -products * -prerelease -sort -format json 2>$null
            if ($raw) {
                $installs = @($raw | ConvertFrom-Json)
                foreach ($inst in $installs) {
                    if ($inst.installationPath) {
                        & $addPath $inst.installationPath
                    }
                }
            }
        } catch {
            Write-Warning "vswhere query failed, falling back to directory scan: $_"
        }
    }

    # 3. Fallback scan of standard Visual Studio installation roots
    foreach ($rootBase in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $rootBase) { continue }
        $vsRoot = Join-Path $rootBase "Microsoft Visual Studio"
        if (-not (Test-Path $vsRoot)) { continue }
        Get-ChildItem $vsRoot -Directory -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending |
            ForEach-Object {
                Get-ChildItem $_.FullName -Directory -ErrorAction SilentlyContinue | ForEach-Object {
                    if (Test-Path (Join-Path $_.FullName "VC\Tools\MSVC")) {
                        & $addPath $_.FullName
                    }
                }
            }
    }

    return $paths.ToArray()
}

function Resolve-MsvcToolchain {
    param(
        [Parameter(Mandatory)][ValidateSet("x86", "x64", "arm64")][string]$TargetArch,
        [Parameter(Mandatory)][string[]]$VsInstallPaths
    )

    $assemblerName = switch ($TargetArch) {
        "x86"   { "ml.exe" }
        "x64"   { "ml64.exe" }
        "arm64" { "armasm64.exe" }
    }

    $hostPref = Get-HostArchPreference
    $candidates = [System.Collections.Generic.List[object]]::new()

    # Include direct VCToolsInstallDir if running inside a custom MSVC environment
    $msvcRoots = [System.Collections.Generic.List[object]]::new()
    if ($env:VCToolsInstallDir -and (Test-Path $env:VCToolsInstallDir)) {
        $verName = Split-Path -Leaf ($env:VCToolsInstallDir.TrimEnd('\', '/'))
        $verObj = ConvertTo-SafeVersion $verName
        if ($verObj) {
            $msvcRoots.Add([pscustomobject]@{
                VsIndex = -1
                VsPath  = $env:VCToolsInstallDir
                Version = $verObj
                VerDir  = $env:VCToolsInstallDir.TrimEnd('\', '/')
            })
        }
    }

    for ($i = 0; $i -lt $VsInstallPaths.Count; $i++) {
        $vsPath = $VsInstallPaths[$i]
        $msvcBase = Join-Path $vsPath "VC\Tools\MSVC"
        if (-not (Test-Path $msvcBase)) { continue }

        Get-ChildItem $msvcBase -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $verObj = ConvertTo-SafeVersion $_.Name
            if ($verObj) {
                $msvcRoots.Add([pscustomobject]@{
                    VsIndex = $i
                    VsPath  = $vsPath
                    Version = $verObj
                    VerDir  = $_.FullName
                })
            }
        }
    }

    foreach ($entry in $msvcRoots) {
        $binRoot = Join-Path $entry.VerDir "bin"
        if (-not (Test-Path $binRoot)) { continue }

        for ($h = 0; $h -lt $hostPref.Count; $h++) {
            $hostArch = $hostPref[$h]
            $hostFolder = "Host$hostArch"
            $toolDir = Join-Path $binRoot "$hostFolder\$TargetArch"
            if (-not (Test-Path $toolDir)) { continue }

            $asmPath  = Join-Path $toolDir $assemblerName
            $linkPath = Join-Path $toolDir "link.exe"
            if (-not ((Test-Path $asmPath) -and (Test-Path $linkPath))) { continue }

            $hostNativeDir = Join-Path $binRoot "$hostFolder\$hostArch"
            if (-not (Test-Path $hostNativeDir)) { $hostNativeDir = $toolDir }

            $dumpbinPath = Join-Path $toolDir "dumpbin.exe"
            if (-not (Test-Path $dumpbinPath)) {
                $dumpbinPath = Join-Path $hostNativeDir "dumpbin.exe"
            }
            if (-not (Test-Path $dumpbinPath)) {
                $anyDumpbin = Get-ChildItem $binRoot -Filter "dumpbin.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
                $dumpbinPath = if ($anyDumpbin) { $anyDumpbin.FullName } else { $null }
            }

            $candidates.Add([pscustomobject]@{
                TargetArch    = $TargetArch
                Version       = $entry.Version
                HostPrefIndex = $h
                VsIndex       = $entry.VsIndex
                HostArch      = $hostArch
                VsPath        = $entry.VsPath
                ToolDir       = $toolDir
                HostNativeDir = $hostNativeDir
                Assembler     = $asmPath
                Linker        = $linkPath
                Dumpbin       = $dumpbinPath
            })
        }
    }

    if ($candidates.Count -eq 0) {
        return $null
    }

    # Pick newest MSVC version first; within the same version prefer native host architecture, then newest VS install.
    return $candidates |
        Sort-Object @{ Expression = { $_.Version }; Descending = $true },
                    @{ Expression = { $_.HostPrefIndex }; Descending = $false },
                    @{ Expression = { $_.VsIndex }; Descending = $false } |
        Select-Object -First 1
}

function Get-WindowsSdkRoots {
    $roots = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $addRoot = {
        param([string]$p)
        if ([string]::IsNullOrWhiteSpace($p)) { return }
        $norm = $p.TrimEnd('\', '/')
        if ((Test-Path $norm) -and $seen.Add($norm)) {
            $roots.Add($norm)
        }
    }

    if ($env:WindowsSdkDir) { & $addRoot $env:WindowsSdkDir }

    foreach ($regPath in @(
        "HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows Kits\Installed Roots"
    )) {
        try {
            $kitsRoot = (Get-ItemProperty -Path $regPath -Name "KitsRoot10" -ErrorAction SilentlyContinue).KitsRoot10
            if ($kitsRoot) { & $addRoot $kitsRoot }
        } catch {}
    }

    if (${env:ProgramFiles(x86)}) { & $addRoot (Join-Path ${env:ProgramFiles(x86)} "Windows Kits\10") }
    if ($env:ProgramFiles)        { & $addRoot (Join-Path $env:ProgramFiles "Windows Kits\10") }

    return $roots.ToArray()
}

function Resolve-WinSDK {
    param(
        [Parameter(Mandatory)][string[]]$RequiredArches
    )

    $sdkRoots = Get-WindowsSdkRoots
    if ($sdkRoots.Count -eq 0) {
        throw "Windows 10/11 SDK not found (no Windows Kits\10 in registry or Program Files)."
    }

    $hostPref = Get-HostArchPreference
    $candidates = [System.Collections.Generic.List[object]]::new()

    foreach ($root in $sdkRoots) {
        $incBase = Join-Path $root "Include"
        $libBase = Join-Path $root "Lib"
        $binBase = Join-Path $root "bin"
        if (-not ((Test-Path $incBase) -and (Test-Path $libBase))) { continue }

        Get-ChildItem $incBase -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $verObj = ConvertTo-SafeVersion $_.Name
            if (-not $verObj) { return }
            $verStr = $_.Name

            $incUm     = Join-Path $incBase "$verStr\um"
            $incShared = Join-Path $incBase "$verStr\shared"
            $incUcrt   = Join-Path $incBase "$verStr\ucrt"
            if (-not ((Test-Path $incUm) -and (Test-Path $incShared))) { return }

            # Verify Lib\um\<arch> exists for every requested target architecture
            $allArchesOk = $true
            foreach ($a in $RequiredArches) {
                if (-not (Test-Path (Join-Path $libBase "$verStr\um\$a"))) {
                    $allArchesOk = $false
                    break
                }
            }
            if (-not $allArchesOk) { return }

            # Resolve rc.exe (prefer matching SDK version + native host arch; fall back to newest bin\<ver> or bin\<host>)
            $rcPath = $null
            $binDir = $null
            foreach ($h in $hostPref) {
                $p = Join-Path $binBase "$verStr\$h\rc.exe"
                if (Test-Path $p) {
                    $rcPath = $p
                    $binDir = Split-Path -Parent $p
                    break
                }
            }
            if (-not $rcPath -and (Test-Path $binBase)) {
                $binVers = Get-ChildItem $binBase -Directory -ErrorAction SilentlyContinue |
                    Where-Object { ConvertTo-SafeVersion $_.Name } |
                    Sort-Object { ConvertTo-SafeVersion $_.Name } -Descending
                foreach ($bv in $binVers) {
                    foreach ($h in $hostPref) {
                        $p = Join-Path $bv.FullName "$h\rc.exe"
                        if (Test-Path $p) {
                            $rcPath = $p
                            $binDir = Split-Path -Parent $p
                            break
                        }
                    }
                    if ($rcPath) { break }
                }
            }
            if (-not $rcPath -and (Test-Path $binBase)) {
                foreach ($h in $hostPref) {
                    $p = Join-Path $binBase "$h\rc.exe"
                    if (Test-Path $p) {
                        $rcPath = $p
                        $binDir = Split-Path -Parent $p
                        break
                    }
                }
            }
            if (-not $rcPath) { return }

            $candidates.Add([pscustomobject]@{
                Version    = $verObj
                VersionStr = $verStr
                Root       = $root
                IncludeDir = Join-Path $incBase $verStr
                IncludeUm  = $incUm
                IncludeSh  = $incShared
                IncludeCrt = $incUcrt
                LibDir     = Join-Path $libBase $verStr
                BinDir     = $binDir
                RcExe      = $rcPath
            })
        }
    }

    if ($candidates.Count -eq 0) {
        throw "No complete Windows SDK installation (Include + Lib + rc.exe) found for architectures: $($RequiredArches -join ', ')."
    }

    return $candidates | Sort-Object Version -Descending | Select-Object -First 1
}

# --- Discover Visual Studio installations ---
$vsInstalls = Get-VSInstallations
if ($vsInstalls.Count -eq 0) {
    throw "No Visual Studio installation with C++ build tools found."
}

# Expand "all" and filter requested architectures to those that have source directories
$requestedArches = if ($Arch -contains "all") { @("x86", "x64", "arm64") } else { @($Arch | Select-Object -Unique) }
$targetArches = @($requestedArches | Where-Object { Test-Path (Join-Path $ScriptDir $_) })
if ($targetArches.Count -eq 0) {
    throw "No source directories found for requested architecture(s): $($requestedArches -join ', ')."
}

# Resolve MSVC toolchain per target architecture
$toolchains = @{}
$activeArches = [System.Collections.Generic.List[string]]::new()
foreach ($a in $targetArches) {
    $tc = Resolve-MsvcToolchain -TargetArch $a -VsInstallPaths $vsInstalls
    if (-not $tc) {
        if ($a -eq "arm64") {
            Write-Warning "Skipping ARM64: C++ ARM64 build tools (armasm64.exe) are not installed."
            continue
        }
        throw "MSVC toolchain for architecture '$a' not found in VS installations: $($vsInstalls -join ', ')"
    }
    $toolchains[$a] = $tc
    $activeArches.Add($a)
}

if ($activeArches.Count -eq 0) {
    throw "No usable MSVC toolchain found for any requested architecture."
}

$sdk = Resolve-WinSDK -RequiredArches $activeArches.ToArray()

Write-Host ">>> Windows SDK : $($sdk.VersionStr) ($($sdk.Root))" -ForegroundColor DarkGray
Write-Host ">>> RC Compiler : $($sdk.RcExe)" -ForegroundColor DarkGray
foreach ($a in $activeArches) {
    $tc = $toolchains[$a]
    Write-Host ">>> MSVC [$($a.PadRight(5))]: $($tc.Version) (Host$($tc.HostArch) -> $a) [$($tc.ToolDir)]" -ForegroundColor DarkGray
}

if (-not (Test-Path $BinDir)) {
    New-Item -ItemType Directory -Path $BinDir | Out-Null
}

$LIBS = @(
    "kernel32.lib", "user32.lib", "advapi32.lib", "shlwapi.lib",
    "shell32.lib", "gdi32.lib", "comdlg32.lib", "userenv.lib",
    "ole32.lib", "dwmapi.lib", "uxtheme.lib", "OleAut32.lib"
)

# Canonical module order for /Brepro determinism; any additional *.asm files are appended sorted by name.
$CANONICAL_MODULES = @("main", "token", "process", "window", "tray", "strutil", "help", "install", "relay", "cli")

$ARCH_CONFIG = @{
    "x86" = @{
        OutName     = "cmdt_x86.exe"
        Entry       = "start@0"
        Subsystem   = "console"
        MachineFlag = $null
    }
    "x64" = @{
        OutName     = "cmdt_x64.exe"
        Entry       = "mainCRTStartup"
        Subsystem   = "console"
        MachineFlag = $null
    }
    "arm64" = @{
        OutName     = "cmdt_arm64.exe"
        Entry       = "mainCRTStartup"
        Subsystem   = "console"
        MachineFlag = "/machine:arm64"
    }
}

$origPath    = $env:PATH
$origInclude = $env:INCLUDE
$BuildSuccess = $true

Push-Location $ScriptDir
try {
    $incParts = @($sdk.IncludeUm, $sdk.IncludeSh)
    if (Test-Path $sdk.IncludeCrt) { $incParts += $sdk.IncludeCrt }
    $env:INCLUDE = $incParts -join ";"

    foreach ($a in $activeArches) {
        $tc  = $toolchains[$a]
        $cfg = $ARCH_CONFIG[$a]
        $archSuccess = $true

        Write-Host ""
        Write-Host ">>> Architecture: $a" -ForegroundColor Cyan

        # Ensure matching toolchain DLLs (mspdb*.dll) and SDK tools (rc.exe, mt.exe) come first on PATH
        $pathPrefix = @($tc.ToolDir, $tc.HostNativeDir, $sdk.BinDir) | Select-Object -Unique
        $env:PATH = ($pathPrefix -join ";") + ";" + $origPath

        $resFile = "cmdt_$a.res"
        & $sdk.RcExe /nologo /c65001 /fo $resFile cmdt.rc
        if ($LASTEXITCODE -ne 0) {
            Write-Host "ERROR: Resource compilation failed ($a)" -ForegroundColor Red
            $archSuccess = $false
        }

        $allAsmFiles = Get-ChildItem (Join-Path $ScriptDir $a) -Filter "*.asm"
        $orderedNames = [System.Collections.Generic.List[string]]::new()
        foreach ($m in $CANONICAL_MODULES) {
            if ($allAsmFiles | Where-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Name) -eq $m }) {
                $orderedNames.Add($m)
            }
        }
        foreach ($extra in ($allAsmFiles | Sort-Object Name)) {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($extra.Name)
            if (-not $orderedNames.Contains($base)) {
                $orderedNames.Add($base)
            }
        }

        $objFiles = [System.Collections.Generic.List[string]]::new()

        if ($archSuccess) {
            foreach ($baseName in $orderedNames) {
                $objRel = "$a\$baseName.obj"
                $asmRel = "$a\$baseName.asm"
                $objFiles.Add($objRel)

                if ($a -eq "arm64") {
                    & $tc.Assembler -nologo -machine ARM64 -g -I $a -o $objRel $asmRel
                } else {
                    & $tc.Assembler /nologo /c /Cp /Cx /Zi /I $a /Fo"$objRel" $asmRel
                }

                if ($LASTEXITCODE -ne 0) {
                    Write-Host "ERROR: Assembly of $asmRel failed" -ForegroundColor Red
                    $archSuccess = $false
                    break
                }
            }
        }

        if ($archSuccess) {
            $libUm   = Join-Path $sdk.LibDir "um\$a"
            $libUcrt = Join-Path $sdk.LibDir "ucrt\$a"
            $outRel  = "bin\$($cfg.OutName)"
            $outFull = Join-Path $BinDir $cfg.OutName

            $linkArgs = @()
            $linkArgs += $objFiles
            $linkArgs += @($resFile, "/nologo")
            if ($cfg.MachineFlag) {
                $linkArgs += $cfg.MachineFlag
            }
            $linkArgs += @(
                "/subsystem:$($cfg.Subsystem)",
                "/entry:$($cfg.Entry)",
                "/Brepro",
                "/out:$outRel",
                "/MANIFEST:EMBED",
                "/MANIFESTINPUT:cmdt.manifest",
                "/LIBPATH:$libUm"
            )
            if (Test-Path $libUcrt) {
                $linkArgs += "/LIBPATH:$libUcrt"
            }
            $linkArgs += $LIBS

            & $tc.Linker @linkArgs
            if ($LASTEXITCODE -ne 0) {
                Write-Host "ERROR: Linking failed ($a)" -ForegroundColor Red
                $archSuccess = $false
            } else {
                $sizeBytes = (Get-Item $outFull).Length
                $sizeKiB   = [math]::Round($sizeBytes / 1024.0, 2)
                Write-Host "Build successful: $outRel ($sizeKiB KiB / $sizeBytes bytes)" -ForegroundColor Green

                if ($tc.Dumpbin) {
                    Write-Host "Checking imports..." -ForegroundColor Cyan
                    $crtHits = & $tc.Dumpbin /nologo /imports $outFull | Select-String "msvcr|vcruntime|ucrtbase"
                    if ($crtHits) {
                        foreach ($hit in $crtHits) {
                            Write-Host "WARNING: CRT dependency found: $hit" -ForegroundColor Yellow
                        }
                        $archSuccess = $false
                    } else {
                        Write-Host "[PASS] No CRT imports detected" -ForegroundColor Green
                    }
                } else {
                    Write-Warning "dumpbin.exe not found; skipped CRT import check for $a."
                }

                if ($archSuccess) {
                    $futureDate = Get-Date "2030-01-01 00:00:00"
                    $item = Get-Item $outFull
                    $item.CreationTime  = $futureDate
                    $item.LastWriteTime = $futureDate
                    Write-Host "Timestamp set to 2030-01-01 00:00:00" -ForegroundColor Cyan
                }
            }
        }

        if (-not $archSuccess) {
            $BuildSuccess = $false
        }
    }
} finally {
    Pop-Location
    $env:PATH    = $origPath
    $env:INCLUDE = $origInclude

    Write-Host ""
    Write-Host "Cleaning up intermediate files..." -ForegroundColor Yellow
    foreach ($dir in @("x86", "x64", "arm64")) {
        $p = Join-Path $ScriptDir "$dir\*.obj"
        Remove-Item $p -ErrorAction SilentlyContinue
    }
    Remove-Item (Join-Path $ScriptDir "*.obj") -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $ScriptDir "*.res") -ErrorAction SilentlyContinue
}

Write-Host ""
if ($BuildSuccess) {
    Write-Host "============================================" -ForegroundColor Green
    Write-Host "STATUS: SUCCESS" -ForegroundColor Green
    Write-Host "============================================" -ForegroundColor Green
    exit 0
} else {
    Write-Host "============================================" -ForegroundColor Red
    Write-Host "STATUS: FAILED" -ForegroundColor Red
    Write-Host "============================================" -ForegroundColor Red
    exit 1
}
