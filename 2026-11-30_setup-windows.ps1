<#
  2026-11-30_setup-windows.ps1
  ----------------------------
  Sets up the Goal-First Planning course project on Windows.

  What it does:
    1. Checks that Git, Node.js (with npm) and Python are installed.
    2. Downloads the project from GitHub into I:\PROJECTS\DIGITAL COURSES\goal-first-planning
       (or updates it, if it is already there) and switches to the working branch.
    3. Installs the libraries the build scripts need (docx for Node, openpyxl for Python).
    4. Runs a test build of section 1 into a temporary folder, to prove everything works.
    5. Opens the project folder in VS Code.

  How to run (in PowerShell):
    cd "I:\PROJECTS\DIGITAL COURSES"
    powershell -ExecutionPolicy Bypass -File .\2026-11-30_setup-windows.ps1

  Safe to run more than once. It never deletes your files.
  If the repository is private, Git will open a browser window to sign in to GitHub.
#>

param(
    [string]$Root    = 'I:\PROJECTS\DIGITAL COURSES',
    [string]$Folder  = 'goal-first-planning',
    [string]$RepoUrl = 'https://github.com/hweber01/ms1z.git',
    [string]$Branch  = 'claude/modest-fermi-gvw5vb'
)

$ErrorActionPreference = 'Stop'
$ProjectPath = Join-Path $Root $Folder

function Write-Step($text) { Write-Host "`n==> $text" -ForegroundColor Cyan }
function Write-Ok($text)   { Write-Host "    OK: $text" -ForegroundColor Green }
function Write-Warn($text) { Write-Host "    NOTE: $text" -ForegroundColor Yellow }
function Test-Command($name) { return [bool](Get-Command $name -ErrorAction SilentlyContinue) }

# ---------- 1. Check required tools ----------
Write-Step 'Checking required tools'
$missing = @()
if (-not (Test-Command 'git'))  { $missing += 'Git     (winget install Git.Git)' }
if (-not (Test-Command 'node')) { $missing += 'Node.js (winget install OpenJS.NodeJS.LTS)' }
if (-not (Test-Command 'npm'))  { $missing += 'npm     (comes with Node.js)' }

# Python can be called "python" or "py" on Windows
$Python = $null
if (Test-Command 'py') { $Python = @('py', '-3') }
elseif (Test-Command 'python') { $Python = @('python') }
else { $missing += 'Python  (winget install Python.Python.3.12)' }

if ($missing.Count -gt 0) {
    Write-Host "`nMissing tools. Install them, open a new PowerShell window, and run this script again:" -ForegroundColor Red
    $missing | ForEach-Object { Write-Host "  - $_" }
    exit 1
}
Write-Ok ("git " + (git --version))
Write-Ok ("node " + (node --version))
# Extra arguments for the Python launcher ("-3" for py), empty for python.exe
$pyArgs = @()
if ($Python.Length -gt 1) { $pyArgs = @($Python[1]) }
Write-Ok ("python " + (& $Python[0] @pyArgs --version 2>&1))

# ---------- 2. Get or update the project ----------
Write-Step "Getting the project into $ProjectPath"
if (-not (Test-Path $Root)) { New-Item -ItemType Directory -Path $Root | Out-Null }

if (Test-Path (Join-Path $ProjectPath '.git')) {
    Write-Ok 'Project already exists. Updating it.'
    git -C $ProjectPath fetch origin $Branch
    git -C $ProjectPath checkout $Branch
    git -C $ProjectPath pull --ff-only origin $Branch
}
elseif ((Test-Path $ProjectPath) -and -not (Get-ChildItem -Force $ProjectPath | Select-Object -First 1)) {
    # Folder exists and is empty: clone straight into it
    git clone --branch $Branch $RepoUrl $ProjectPath
}
elseif (Test-Path $ProjectPath) {
    Write-Host "The folder $ProjectPath exists, is not empty, and is not a Git project." -ForegroundColor Red
    Write-Host 'Rename or move it, or run the script with a different folder name, for example:'
    Write-Host '  powershell -ExecutionPolicy Bypass -File .\2026-11-30_setup-windows.ps1 -Folder course'
    exit 1
}
else {
    git clone --branch $Branch $RepoUrl $ProjectPath
}
Write-Ok 'Project files are in place.'

# ---------- 3. Install libraries ----------
Write-Step 'Installing libraries for the build scripts'
Push-Location (Join-Path $ProjectPath 'source')
try {
    npm install --no-fund --no-audit
    Write-Ok 'Node library installed (docx).'
}
finally { Pop-Location }

& $Python[0] @pyArgs -m pip install --user -r (Join-Path $ProjectPath 'source\requirements.txt')
Write-Ok 'Python library installed (openpyxl).'

# ---------- 4. Test build ----------
Write-Step 'Running a test build of section 1'
$TestDir = Join-Path $env:TEMP 'goal-first-planning-test'
if (-not (Test-Path $TestDir)) { New-Item -ItemType Directory -Path $TestDir | Out-Null }
Push-Location $ProjectPath
try {
    node source\build_section.js source\content\section-01.json (Join-Path $TestDir 'test.docx') (Join-Path $TestDir 'narration')
    Write-Ok "Test build worked. Test output is in $TestDir (not in your project)."
}
finally { Pop-Location }

if (-not (Test-Command 'soffice')) {
    Write-Warn 'LibreOffice was not found. Optional: it lets Claude Code check how documents look (winget install TheDocumentFoundation.LibreOffice).'
}

# ---------- 5. Open in VS Code ----------
Write-Step 'Opening the project in VS Code'
if (Test-Command 'code') {
    code $ProjectPath
    Write-Ok 'VS Code opened. Start Claude Code there. It reads CLAUDE.md automatically.'
}
else {
    Write-Warn "VS Code command line not found. Open this folder manually in VS Code: $ProjectPath"
}

Write-Host "`nDone. Project folder: $ProjectPath" -ForegroundColor Green
Write-Host 'Suggested first message to Claude Code: Read CLAUDE.md and tell me the project status.'
