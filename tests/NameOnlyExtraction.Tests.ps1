$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'AxReference.ps1')

function Assert-True([bool]$condition, [string]$message) {
    if (-not $condition) { throw $message }
}

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('axref-name-test-' + [guid]::NewGuid().ToString('N'))
$originalLocation = Get-Location
try {
    $top = Join-Path $testRoot 'top'
    $cus = Join-Path $testRoot 'cus'
    foreach ($path in @((Join-Path $top 'Classes'), (Join-Path $cus 'Classes'), (Join-Path $top 'Forms'))) {
        New-Item -ItemType Directory -Force -Path $path | Out-Null
    }
    $script:AxRefDir = Join-Path $testRoot '.axref'
    $class = @'
; Microsoft Dynamics AX Class: Seed unloaded
SOURCE #run
#public void run()
#{
#    // comment to remove
#    Unrelated other;
#}
ENDSOURCE
'@
    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\DifferentFilename.xpo'), $class)
    [System.IO.File]::WriteAllText((Join-Path $cus 'Classes\Seed.xpo'), $class)
    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\Unrelated.xpo'), $class.Replace('Class: Seed', 'Class: Unrelated'))
    [System.IO.File]::WriteAllText((Join-Path $top 'Forms\Seed.xpo'), $class.Replace('Class: Seed', 'Form: Seed'))
    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\NoHeader.xpo'), "SOURCE #run`n#void run() {}`nENDSOURCE")

    $filtered = AxRef-BuildNameModel $top $cus '' @('sEeD', 'noheader')
    Assert-True ($filtered.Entries.Count -eq 4) 'The filtered catalog must retain only matching files.'
    Assert-True ($filtered.Model.Elems.Count -eq 3) 'Objects with different types must remain separate.'
    $seed = $filtered.Model.ByKey['classes|seed']
    Assert-True ($seed.TopPath -and $seed.CusPath) 'TOP and CUS objects with matching header names must be paired.'
    Assert-True (-not $seed.SourcesLoaded) 'A zero-depth catalog must not load methods.'
    Assert-True ($filtered.Model.ByKey.ContainsKey('classes|noheader')) 'Headerless files must use their filename.'
    Assert-True (-not $filtered.Model.ByKey.ContainsKey('classes|unrelated')) 'Unmatched objects must not be retained.'

    $prefixed = AxRef-BuildNameModel $top $cus 'Seed' @('seed')
    Assert-True (-not $prefixed.Model.ByKey['classes|seed'].TopPath) 'CUS-only prefix must omit a paired TOP file.'
    Assert-True ([bool]$prefixed.Model.ByKey['forms|seed'].TopPath) 'A TOP-only prefixed object must be retained.'

    function AxRef-Ask([string]$question, [string]$default) { return $default }
    function AxRef-BuildIndex { throw 'Zero-depth name-only extraction must not build the index.' }
    $buildModel = ${function:AxRef-BuildModel}
    $script:modelEntryCounts = New-Object System.Collections.Generic.List[int]
    function AxRef-BuildModel {
        param($entries, [string]$cusObjectPrefix = '', [string[]]$indexPaths = @(), [bool]$lazyMethods = $false, [string]$activity = 'Building object model')
        $script:modelEntryCounts.Add($entries.Count)
        & $buildModel $entries $cusObjectPrefix $indexPaths $lazyMethods $activity
    }
    Set-Location $testRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'sEeD' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
    Assert-True ($script:modelEntryCounts.Count -eq 1 -and $script:modelEntryCounts[0] -eq 3) 'Only matching files should reach the model builder.'
    $output = Join-Path $testRoot 'reference'
    foreach ($path in @('Classes\Seed_top.xpp', 'Classes\Seed_cus.xpp', 'Forms\Seed.xpp')) {
        Assert-True (Test-Path -LiteralPath (Join-Path $output $path)) "Missing extracted file: $path"
    }
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $output 'Classes\Unrelated.xpp'))) 'Unmatched object was extracted.'
    Assert-True (-not ([System.IO.File]::ReadAllText((Join-Path $output 'Classes\Seed_top.xpp')).Contains('comment to remove'))) 'Source was not sanitized.'

    $sample = Join-Path $testRoot 'sample.xpo'
    [System.IO.File]::WriteAllText($sample, @'
PROJECT #Sample
BEGINNODE
NAME #Unrelated
ENDNODE
'@)
    function AxRef-SelectProjectObjects($elements) { return , $elements }
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'Seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0 -Project -ProjectName 'TestProject' -ProjectSample $sample
    Assert-True ($script:modelEntryCounts.Count -eq 3 -and $script:modelEntryCounts[1] -eq 3 -and $script:modelEntryCounts[2] -eq 5) 'Project template learning must catalog objects outside the filter.'
    Assert-True (Test-Path -LiteralPath (Join-Path $output 'TestProject.xpo')) 'Project template from an unmatched sample object was not learned.'

    $expandedRoot = Join-Path $testRoot 'expanded'
    New-Item -ItemType Directory -Path $expandedRoot | Out-Null
    Set-Location $expandedRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'Seed' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 1
    Assert-True ($script:modelEntryCounts[3] -eq 5) 'Called-object expansion must retain the full name catalog.'
    Assert-True (Test-Path -LiteralPath (Join-Path $expandedRoot 'reference\Classes\Unrelated.xpp')) 'Called-object expansion must include a referenced object outside the filter.'

    $noMatchRoot = Join-Path $testRoot 'no-match'
    New-Item -ItemType Directory -Path $noMatchRoot | Out-Null
    Set-Location $noMatchRoot
    Export-AxReference -TopFolder $top -CusFolder $cus -ObjectNameContains 'NoSuchObject' -CusObjectPrefix '' -CallerDepth 0 -CalledDepth 0
    Assert-True ($script:modelEntryCounts[4] -eq 0) 'A nonmatching search must not build unrelated objects.'
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $noMatchRoot 'reference'))) 'A nonmatching search must not create output.'
    'Name-only extraction tests passed.'
}
finally {
    Set-Location $originalLocation
    if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
}
