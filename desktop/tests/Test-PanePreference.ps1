# Run after desktop/build.ps1. This test does not install the COM component or start Excel.
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
$dll=(Resolve-Path -LiteralPath (Join-Path $root 'dist\CasePreview.Excel.dll')).Path
$type=[Reflection.Assembly]::LoadFrom($dll).GetType('CaseLens.PanePreference',$true)
$state=[Activator]::CreateInstance($type,$true)
function Assert-PanePreference([int]$id,[bool]$expected) {
    if ($state.Suppressed($id) -ne $expected) { throw "Unexpected preview state in window $id" }
}
Assert-PanePreference 11 $false
$state.Visibility(11,11,$false,$true)    # programmatic hide on an empty row
$state.Visibility(11,12,$false,$false)   # inactive window
Assert-PanePreference 11 $false
$state.Visibility(11,11,$false,$false)   # user closed the pane
foreach ($row in 6..105) { Assert-PanePreference 11 $true }
Assert-PanePreference 12 $false
$state.Visibility(12,12,$false,$false)
$state.Reopen(11)                        # explicit reopen on the case number
Assert-PanePreference 11 $false
Assert-PanePreference 12 $true
$state.Clear()
Assert-PanePreference 12 $false
Write-Output 'Pane state tests passed'
