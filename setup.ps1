param(
    [string]$PythonPath = "",
    [switch]$Install,
    [ValidateSet("antigravity-workspace", "antigravity-global", "codex", "all")]
    [string]$Target = "antigravity-workspace",
    [switch]$Force
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

if (-not $PythonPath) {
    $VisioEnvPy = "E:\anaconda3\envs\Visio\python.exe"
    if (Test-Path $VisioEnvPy) {
        $PythonPath = $VisioEnvPy
    } else {
        $PythonPath = (Get-Command python).Source
    }
}

Write-Host "Using Python: $PythonPath"
& $PythonPath -m pip install -r (Join-Path $RepoRoot "requirements.txt")
if ($LASTEXITCODE -ne 0) {
    throw "pip install failed with exit code $LASTEXITCODE"
}

$SeedScript = Join-Path $RepoRoot "plugins\visio-forge\skills\visio-forge\scripts\export_visio_seed.py"
$SeedFile = Join-Path $RepoRoot "plugins\visio-forge\skills\visio-forge\resources\base_template.vsdx"
if (-not (Test-Path $SeedFile)) {
    Write-Host "Exporting base_template.vsdx from local Visio Office16..."
    & $PythonPath $SeedScript
    if ($LASTEXITCODE -ne 0) {
        throw "export_visio_seed.py failed with exit code $LASTEXITCODE"
    }
}

$PptxSeedScript = Join-Path $RepoRoot "plugins\visio-forge\skills\visio-forge\scripts\export_pptx_seed.py"
$PptxSeedFile = Join-Path $RepoRoot "plugins\visio-forge\skills\visio-forge\resources\base_template.pptx"
if (-not (Test-Path $PptxSeedFile)) {
    Write-Host "Exporting base_template.pptx from local PowerPoint Office16..."
    & $PythonPath $PptxSeedScript
    if ($LASTEXITCODE -ne 0) {
        throw "export_pptx_seed.py failed with exit code $LASTEXITCODE"
    }
}

& $PythonPath (Join-Path $RepoRoot "doctor.py")
if ($LASTEXITCODE -ne 0) {
    throw "doctor.py reported errors"
}

if ($Install) {
    $InstallArgs = @((Join-Path $RepoRoot "install.py"), "--target", $Target)
    if ($Force) { $InstallArgs += "--force" }
    & $PythonPath @InstallArgs
    if ($LASTEXITCODE -ne 0) {
        throw "install.py failed with exit code $LASTEXITCODE"
    }
}

Write-Host "SETUP_OK"
