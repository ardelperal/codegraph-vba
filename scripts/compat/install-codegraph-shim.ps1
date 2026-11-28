# Installs the canonical `codegraph` shim for the codegraph-vba fork (Windows).
#
# Tools that expect the canonical `codegraph` command (for example the
# gentle-ai installer) keep working: `codegraph` resolves to the
# @aroman22/codegraph-vba npm install through scripts/compat/codegraph-launcher.go.
#
#   pwsh scripts/compat/install-codegraph-shim.ps1
#
# Requires Go on PATH to build the launcher. Environment:
#   CODEGRAPH_SHIM_DIR  install location (default: %LOCALAPPDATA%\codegraph-vba-compat\bin)
#
# The launcher is built to a temp file next to codegraph.exe and then moved over
# it. If a running codegraph (an MCP server started by your agent) holds the
# file, the replace fails: stop that agent/MCP server first and re-run.
#
# The install dir is APPENDED to your user PATH (HKCU\Environment\Path) only if
# it is not already there. The value is read and written raw (REG_EXPAND_SZ), so
# existing %VAR% entries are preserved verbatim. Because it is appended, another
# `codegraph` earlier on PATH wins; check with `where.exe codegraph`.
#
# Removal:
#   1. Delete the install dir, e.g.
#        Remove-Item -Recurse "$env:LOCALAPPDATA\codegraph-vba-compat"
#   2. Remove its entry from your user PATH: Settings > System > About >
#      Advanced system settings > Environment Variables > (user) Path > select
#      the codegraph-vba-compat\bin entry > Delete. Then restart your terminal.

$ErrorActionPreference = 'Stop'

function Test-PathEntryEqual {
  param([string]$A, [string]$B)
  $norm = {
    param($p)
    [Environment]::ExpandEnvironmentVariables($p.Trim().Trim('"')).TrimEnd('\')
  }
  return [string]::Equals((& $norm $A), (& $norm $B), [StringComparison]::OrdinalIgnoreCase)
}

# Pure PATH merge. Returns the new raw PATH string, or $null when $Dir is already
# present. Existing entries are kept verbatim; no empty trailing entry is written.
function Merge-PathValue {
  param([AllowNull()][AllowEmptyString()][string]$Existing, [Parameter(Mandatory)][string]$Dir)
  if ([string]::IsNullOrEmpty($Existing)) { return $Dir }
  foreach ($entry in ($Existing -split ';')) {
    if ($entry.Trim() -and (Test-PathEntryEqual $entry $Dir)) { return $null }
  }
  return ($Existing.TrimEnd(';') + ';' + $Dir)
}

# Appends $Dir to <HKCU>\<KeyPath>\Path as REG_EXPAND_SZ without expanding
# existing entries. Returns $true when the value was changed.
function Add-UserPathEntry {
  param([Parameter(Mandatory)][string]$Dir, [string]$KeyPath = 'Environment')
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($KeyPath, $true)
  try {
    $existing = [string]$key.GetValue('Path', '', [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
    $merged = Merge-PathValue -Existing $existing -Dir $Dir
    if ($null -eq $merged) { return $false }
    $key.SetValue('Path', $merged, [Microsoft.Win32.RegistryValueKind]::ExpandString)
    return $true
  } finally {
    $key.Dispose()
  }
}

# Tells running programs (Explorer) that the environment changed. Best effort.
function Send-EnvironmentChange {
  try {
    if (-not ('CodegraphShim.NativeMethods' -as [type])) {
      Add-Type -Namespace CodegraphShim -Name NativeMethods -MemberDefinition @'
[DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, UIntPtr wParam, string lParam, uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);
'@
    }
    $result = [UIntPtr]::Zero
    # HWND_BROADCAST = 0xffff, WM_SETTINGCHANGE = 0x1A, SMTO_ABORTIFHUNG = 0x2
    [void][CodegraphShim.NativeMethods]::SendMessageTimeout([IntPtr]0xffff, 0x1A, [UIntPtr]::Zero, 'Environment', 2, 5000, [ref]$result)
  } catch {
    Write-Verbose "WM_SETTINGCHANGE broadcast skipped: $_"
  }
}

function Install-CodegraphShim {
  if (-not (Get-Command go -ErrorAction SilentlyContinue)) {
    throw 'codegraph shim: Go is required on PATH to build the launcher.'
  }

  $binDir = if ($env:CODEGRAPH_SHIM_DIR) { $env:CODEGRAPH_SHIM_DIR } else { Join-Path $env:LOCALAPPDATA 'codegraph-vba-compat\bin' }
  New-Item -ItemType Directory -Force -Path $binDir | Out-Null

  $target = Join-Path $binDir 'codegraph.exe'
  $temp = Join-Path $binDir ("codegraph.{0}.tmp.exe" -f [guid]::NewGuid().ToString('N'))
  Push-Location $PSScriptRoot
  try {
    & go build -o $temp .
    if ($LASTEXITCODE -ne 0) { throw 'codegraph shim: go build failed.' }
  } finally {
    Pop-Location
  }

  try {
    Move-Item -LiteralPath $temp -Destination $target -Force -ErrorAction Stop
  } catch {
    Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    throw ("codegraph shim: could not replace $target ($($_.Exception.Message)). " +
      'A running codegraph (an MCP server started by your agent) is probably holding it; stop it and re-run this script.')
  }
  Write-Host "Built $target"

  if (Add-UserPathEntry -Dir $binDir) {
    Send-EnvironmentChange
    Write-Host "Appended $binDir to your user PATH (restart your terminal to pick it up)."
  }

  Write-Host 'Check: codegraph --version   (and `where.exe codegraph` to confirm which one wins)'
}

# Dot-sourcing (`. ./install-codegraph-shim.ps1`) only loads the functions, for tests.
if ($MyInvocation.InvocationName -ne '.') {
  Install-CodegraphShim
}
