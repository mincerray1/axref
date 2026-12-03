$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'AxReference.ps1')
function Assert-True([bool]$condition, [string]$message) { if (-not $condition) { throw $message } }
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('axref-snapshot-test-' + [guid]::NewGuid().ToString('N'))
$originalLocation = Get-Location
try {
    $top = Join-Path $testRoot 'top'; $cus = Join-Path $testRoot 'cus'
    $topSnapshot = Join-Path $testRoot 'sanitized-top'; $cusSnapshot = Join-Path $testRoot 'sanitized-cus'
    New-Item -ItemType Directory -Force -Path (Join-Path $top 'Classes'), (Join-Path $cus 'Classes') | Out-Null
    $script:AxRefDir = Join-Path $testRoot '.axref'
    $xpo = @'
; Microsoft Dynamics AX Class: Seed unloaded
SOURCE #run
#void run()
#{
#    // private comment
#    info("original");
#}
ENDSOURCE
'@
    $source = Join-Path $top 'Classes\Seed.xpo'
    [System.IO.File]::WriteAllText($source, $xpo)
    [System.IO.File]::WriteAllText((Join-Path $cus 'Classes\Seed.xpo'), $xpo)
    Export-AxRefSanitizedFolder -SourceFolder $top -OutputFolder $topSnapshot -Layer top
    Export-AxRefSanitizedFolder -SourceFolder $cus -OutputFolder $cusSnapshot -Layer cus
    Set-AxRefSanitizedFolders -TopFolder $topSnapshot -CusFolder $cusSnapshot
    $file = Join-Path $topSnapshot 'Classes\Seed.xpp'
    Assert-True (-not ([System.IO.File]::ReadAllText($file).Contains('private comment'))) 'Snapshot must be sanitized.'
    $before = (Get-Item -LiteralPath $file).LastWriteTimeUtc
    Export-AxRefSanitizedFolder -SourceFolder $top -OutputFolder $topSnapshot -Layer top
    Assert-True ((Get-Item -LiteralPath $file).LastWriteTimeUtc -eq $before) 'Unchanged snapshot files must be reused.'
    [System.IO.File]::WriteAllText($source, $xpo.Replace('original', 'changed'))
    $interrupted = Join-Path $testRoot 'interrupted'
    New-Item -ItemType Directory -Force -Path (Join-Path $interrupted 'Classes') | Out-Null
    $untracked = Join-Path $interrupted 'Classes\Seed.xpp'
    [System.IO.File]::WriteAllText($untracked, 'user file')
    $failed = $false
    try { Export-AxRefSanitizedFolder -SourceFolder $top -OutputFolder $interrupted -Layer top }
    catch { $failed = $true }
    Assert-True $failed 'A snapshot must not overwrite an untracked file.'
    Assert-True ([System.IO.File]::ReadAllText($untracked) -eq 'user file') 'Untracked data must be preserved.'
    $failed = $false
    try { AxRef-ReadSnapshot $interrupted | Out-Null } catch { $failed = $true }
    Assert-True $failed 'An incomplete snapshot must not be used.'
    Remove-Item -LiteralPath $untracked
    Export-AxRefSanitizedFolder -SourceFolder $top -OutputFolder $interrupted -Layer top
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $interrupted '.axref-snapshot-pending'))) 'A resumed snapshot must be complete.'

    function AxRef-Ask([string]$question, [string]$default) { return $default }
    $buildNameModel = ${function:AxRef-BuildNameModel}
    $buildIndex = ${function:AxRef-BuildIndex}
    function AxRef-BuildIndex { throw 'Direct snapshot extraction must not index XPOs.' }
    function AxRef-BuildNameModel { throw 'Direct snapshot extraction must not build an object model.' }
    Set-Location $testRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
    $output = Join-Path $testRoot 'reference\Classes'
    Assert-True (Test-Path -LiteralPath (Join-Path $output 'Seed_top.xpp')) 'Direct extraction must copy TOP.'
    Assert-True (Test-Path -LiteralPath (Join-Path $output 'Seed_cus.xpp')) 'Direct extraction must copy CUS.'
    Assert-True ([System.IO.File]::ReadAllText((Join-Path $output 'Seed_top.xpp')).Contains('original')) 'Direct extraction must use the existing snapshot.'

    Set-AxRefSanitizedFolders -CusFolder ''
    $partialRoot = Join-Path $testRoot 'partial'
    New-Item -ItemType Directory -Path $partialRoot | Out-Null
    Set-Location $partialRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
    Assert-True (Test-Path -LiteralPath (Join-Path $partialRoot 'reference\Classes\Seed.xpp')) 'A configured single-layer snapshot must be usable.'
    $agents = [System.IO.File]::ReadAllText((Join-Path $partialRoot 'reference\AGENTS.md'))
    Assert-True ($agents.Contains('Only configured layers were searched')) 'Partial snapshot coverage must be recorded for the assistant.'
    Set-AxRefSanitizedFolders -CusFolder $cusSnapshot
    Set-Location $testRoot

    $sample = Join-Path $testRoot 'sample.xpo'
    [System.IO.File]::WriteAllText($sample, "PROJECT #Sample`nBEGINNODE`nNAME #Seed`nENDNODE")
    function AxRef-SelectProjectObjects($elements) { return , $elements }
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0 -Project -ProjectName 'SnapshotProject' -ProjectSample $sample
    Assert-True (Test-Path -LiteralPath (Join-Path $testRoot 'reference\SnapshotProject.xpo')) 'Project template must be learned from the snapshot without XPO model building.'

    $offlineRoot = Join-Path $testRoot 'offline'
    New-Item -ItemType Directory -Path $offlineRoot | Out-Null
    Rename-Item -LiteralPath $top -NewName 'top-offline'
    Rename-Item -LiteralPath $cus -NewName 'cus-offline'
    try {
        Set-Location $offlineRoot
        Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
        Assert-True (Test-Path -LiteralPath (Join-Path $offlineRoot 'reference\Classes\Seed_top.xpp')) 'Direct extraction must work while XPO folders are unavailable.'
    }
    finally {
        Rename-Item -LiteralPath (Join-Path $testRoot 'top-offline') -NewName 'top'
        Rename-Item -LiteralPath (Join-Path $testRoot 'cus-offline') -NewName 'cus'
    }

    Set-Item -Path Function:\AxRef-BuildNameModel -Value $buildNameModel
    $freshRoot = Join-Path $testRoot 'fresh'
    New-Item -ItemType Directory -Path $freshRoot | Out-Null
    Set-Location $freshRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0 -UseXpoSanitization
    Assert-True ([System.IO.File]::ReadAllText((Join-Path $freshRoot 'reference\Classes\Seed_top.xpp')).Contains('changed')) 'XPO opt-out must sanitize the current source.'

    Set-Item -Path Function:\AxRef-BuildIndex -Value $buildIndex
    $keywordRoot = Join-Path $testRoot 'keyword'
    New-Item -ItemType Directory -Path $keywordRoot | Out-Null
    Set-Location $keywordRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -Keyword 'void run' -ObjectNameContains 'seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
    Assert-True ([System.IO.File]::ReadAllText((Join-Path $keywordRoot 'reference\Classes\Seed_top.xpp')).Contains('original')) 'Indexed extraction must reuse an available sanitized snapshot.'

    $script:AxRefDir = Join-Path $testRoot 'standalone-settings'
    $standalone = Join-Path $testRoot 'standalone-snapshot'
    Export-AxReference -TopFolder $top -SanitizeTop -SanitizedTopFolder $standalone
    Assert-True (Test-Path -LiteralPath (Join-Path $standalone 'Classes\Seed.xpp')) 'TOP sanitization must not require a CUS source folder.'
    $saved = Get-Content -Raw -LiteralPath (Join-Path $script:AxRefDir 'sanitized.json') | ConvertFrom-Json
    Assert-True ($saved.Top -eq $standalone) 'TOP snapshot setting must be saved.'

    $script:AxRefDir = Join-Path $testRoot 'interactive-settings'
    New-Item -ItemType Directory -Force -Path $script:AxRefDir | Out-Null
    @{ Top = $top; Cus = $cus } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $script:AxRefDir 'last.json')
    $interactiveSnapshot = Join-Path $testRoot 'interactive-snapshot'
    function AxRef-Ask([string]$question, [string]$default) {
        if ($question -like 'Action:*') { return 'sanitize-top' }
        if ($question -like 'Sanitized TOP output*') { return $interactiveSnapshot }
        return $default
    }
    Export-AxReference
    Assert-True (Test-Path -LiteralPath (Join-Path $interactiveSnapshot 'Classes\Seed.xpp')) 'Interactive menu must be able to sanitize TOP.'
    'Sanitized snapshot tests passed.'
}
finally {
    Set-Location $originalLocation
    if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
}
