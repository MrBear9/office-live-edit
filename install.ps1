[CmdletBinding()]
param([string]$CodexCommand)

$ErrorActionPreference = 'Stop'
$pluginRoot = [IO.Path]::GetFullPath($PSScriptRoot)
$catalogPath = Join-Path $pluginRoot '.agents\plugins\marketplace.json'
$manifestPath = Join-Path $pluginRoot '.codex-plugin\plugin.json'

if (-not (Test-Path -LiteralPath $catalogPath)) { throw "Marketplace catalog not found: $catalogPath" }
if (-not (Test-Path -LiteralPath $manifestPath)) { throw "Plugin manifest not found: $manifestPath" }

$catalog = Get-Content -LiteralPath $catalogPath -Raw -Encoding UTF8 | ConvertFrom-Json
$manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$selector = $manifest.name + '@' + $catalog.name

if (-not @($catalog.plugins | Where-Object { $_.name -eq $manifest.name }).Count) {
    throw 'The marketplace does not contain this plugin.'
}

if ($CodexCommand) {
    $command = Get-Command -Name $CodexCommand -CommandType Application -ErrorAction Stop | Select-Object -First 1
} else {
    $command = Get-Command -Name codex.cmd,codex.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
}

if ($null -eq $command) {
    throw 'Codex CLI was not found. Install Codex CLI and ensure codex is on PATH.'
}

$cli = $command.Source
$null = & $cli plugin --help
if ($LASTEXITCODE -ne 0) { throw 'This Codex CLI does not support plugins. Update Codex CLI first.' }

# Do not silently replace another installation source with the same catalog name.
$raw = & $cli plugin marketplace list --json
if ($LASTEXITCODE -ne 0) { throw 'Unable to list configured plugin marketplaces.' }
$configured = ($raw -join "`n") | ConvertFrom-Json
foreach ($entry in @($configured.marketplaces)) {
    if ($entry.name -eq $catalog.name) {
        $existingRoot = [IO.Path]::GetFullPath(([string]$entry.root).Replace('\\?\','')).TrimEnd('\')
        if ($existingRoot -ine $pluginRoot.TrimEnd('\')) {
            throw "Marketplace '$($catalog.name)' already points to '$existingRoot'. Keep that installation or remove that marketplace explicitly before switching sources."
        }
    }
}

Write-Output ('Registering marketplace: ' + $catalog.name)
& $cli plugin marketplace add $pluginRoot
if ($LASTEXITCODE -ne 0) { throw 'Marketplace registration failed.' }

Write-Output ('Installing plugin: ' + $selector)
& $cli plugin add $selector
if ($LASTEXITCODE -ne 0) { throw 'Plugin installation failed.' }

Write-Output ''
Write-Output 'Installation complete.'
Write-Output 'Restart Codex, then use $office-live-edit in a new chat, or just ask to edit an open Office document.'
Write-Output ''
Write-Output 'Dependency note: this plugin drives Office through COM and needs pywin32 in the Python that Codex runs.'
Write-Output '  pip install --user pywin32'
