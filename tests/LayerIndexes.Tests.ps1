$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'AxReference.ps1')

function Assert-True([bool]$condition, [string]$message) {
    if (-not $condition) { throw $message }
}

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('axref-index-test-' + [guid]::NewGuid().ToString('N'))
try {
    $top = Join-Path $testRoot 'top'
    $cus = Join-Path $testRoot 'cus'
    foreach ($path in @((Join-Path $top 'Classes'), (Join-Path $cus 'Classes'))) {
        New-Item -ItemType Directory -Force -Path $path | Out-Null
    }
    $script:AxRefDir = Join-Path $testRoot '.axref'
    $target = @'
; Microsoft Dynamics AX Class: Target unloaded
SOURCE #run
#void run()
#{
#}
ENDSOURCE
'@
    $caller = @'
; Microsoft Dynamics AX Class: Caller unloaded
SOURCE #run
#void run()
#{
#    Target target;
#    target.run();
#}
ENDSOURCE
'@
    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\Target.xpo'), $target)
    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\Caller.xpo'), $caller)
    [System.IO.File]::WriteAllText((Join-Path $cus 'Classes\Caller.xpo'), $caller)
    $ix = AxRef-BuildIndex $top $cus @() $false
    Assert-True ($ix.IndexPaths.Count -eq 2 -and $ix.Parsed -eq 3) 'TOP and CUS must have separate initial indexes.'
    $model = AxRef-BuildModel $ix.Entries '' $ix.IndexPaths $true
    Assert-True ($model.Methods.Count -eq 0) 'Indexed methods must be loaded on demand.'
    $targetElem = $model.ByKey['classes|target']
    $frontier = @([pscustomobject]@{ Elem = $targetElem; Method = $null })
    $callers = AxRef-FindCallers $model $frontier
    Assert-True ($callers.Count -eq 1 -and $callers[0].Method.SourceLayer -eq 'cus') 'CUS must override the TOP caller.'
    $hitsIndex = AxRef-BuildIndex $top $cus @('target.run') $false
    $hitModel = AxRef-BuildModel $hitsIndex.Entries '' $hitsIndex.IndexPaths $true
    $hits = AxRef-FindHits $hitModel $hitsIndex.Hits @('target.run') $hitsIndex.HitTexts ''
    Assert-True ($hits.Methods.Count -eq 1 -and $hits.Methods[0].SourceLayer -eq 'cus') 'Keyword hits must use lazily loaded CUS methods.'

    [System.IO.File]::WriteAllText((Join-Path $top 'Classes\NewTop.xpo'), $target.Replace('Target', 'NewTop'))
    [System.IO.File]::WriteAllText((Join-Path $cus 'Classes\NewCus.xpo'), $target.Replace('Target', 'NewCus'))
    $ix = AxRef-BuildIndex $top $cus @() $false
    Assert-True ($ix.Parsed -eq 1 -and $ix.IndexedFiles -eq 4) 'CUS must refresh while TOP is reused.'
    $ix = AxRef-BuildIndex $top $cus @() $false $false $true
    Assert-True ($ix.IndexedFiles -eq 5) 'Explicit TOP rebuild must discover new TOP files.'
    'Layer index tests passed.'
}
finally {
    if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
}
