# ============================================================================
#  AX 2012 R3 reference extractor
#
#  Put this whole file in your $PROFILE (or save it and dot-source it from
#  $PROFILE:   . C:\tools\AxReference.ps1 ), then in any folder run:
#
#       axref                       (asks everything interactively)
#       axref -TopFolder top -CusFolder cus -Keyword SalesLineGrouping -CallerDepth 4
#       axref -Keyword validateWrite -ObjectNameContains PurchAgree,SalesLine -CusObjectPrefix Zzz
#       axref -ObjectNameContains PurchAgree -CusObjectPrefix Zzz
#       axref -BuildIndex
#
#  Works on Windows PowerShell 5.1 and PowerShell 7.
#  Uses the Windows-provided winsqlite3.dll; no external SQLite package is needed.
# ============================================================================

$script:AxRefDir = Join-Path $HOME '.axref'
$script:AxRefRg = (Get-Command rg -ErrorAction SilentlyContinue | Select-Object -First 1).Source

$script:AxRefTypes = @(
    'Classes', 'Forms', 'Reports', 'Queries', 'Macros', 'Jobs',
    'Data Dictionary\Tables', 'Data Dictionary\Maps', 'Data Dictionary\Views',
    'Data Dictionary\Extended Data Types', 'Data Dictionary\Base Enums',
    'Data Dictionary\Table Collections', 'Data Dictionary\Configuration Keys',
    'Data Dictionary\License Codes',
    'Menus', 'Menu Items\Display', 'Menu Items\Output', 'Menu Items\Action',
    'Services', 'Service Groups',
    'Security\Roles', 'Security\Duties', 'Security\Privileges'
)

# Objects that nearly every method touches. They are never followed as a link
# (otherwise "called" and "caller" levels explode). Edit freely.
$script:AxRefNoise = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($n in @('Global', 'Args', 'Common', 'Info', 'Map', 'List', 'Set', 'Struct', 'Object', 'FormRun', 'Form',
                 'Query', 'QueryRun', 'QueryBuildDataSource', 'QueryBuildRange', 'QueryBuildFieldList', 'Dialog',
                 'DialogField', 'TreeNode', 'DictTable', 'DictField', 'DictEnum', 'DictClass', 'SysDictTable',
                 'SysDictClass', 'SysDictEnum', 'Box', 'Debug', 'Random', 'Array', 'Counter', 'Session', 'Connection',
                 'Statement', 'ResultSet', 'DateTimeUtil', 'Exception', 'NoYes', 'RecordInsertList',
                 'RecordSortedList', 'ClassFactory', 'Types')) { [void]$script:AxRefNoise.Add($n) }

Remove-Variable n -ErrorAction SilentlyContinue

# Words that are never treated as object or method references
$script:AxRefStop = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($n in @('if', 'else', 'while', 'for', 'switch', 'case', 'default', 'break', 'continue', 'return', 'try',
                 'catch', 'finally', 'throw', 'retry', 'int', 'str', 'real', 'boolean', 'date', 'utcdatetime',
                 'container', 'anytype', 'int64', 'void', 'public', 'private', 'protected', 'static', 'client',
                 'server', 'abstract', 'final', 'display', 'edit', 'select', 'from', 'where', 'join', 'order',
                 'group', 'by', 'firstonly', 'forupdate', 'next', 'print', 'super', 'this', 'true', 'false',
                 'null', 'ttsbegin', 'ttscommit', 'ttsabort', 'changecompany', 'delete_from', 'update_recordset',
                 'insert_recordset', 'sizeof', 'typeof')) { [void]$script:AxRefStop.Add($n) }

Remove-Variable n -ErrorAction SilentlyContinue

# Properties kept in the outline of non-class objects (tables, forms, EDTs, ...)
$script:AxRefKeep = [System.Collections.Generic.HashSet[string]]::new()
foreach ($n in @('extends', 'extendeddatatype', 'enumtype', 'table', 'query', 'datasource', 'datafield', 'datamethod',
                 'relatedtable', 'field', 'relatedfield', 'mandatory', 'stringsize', 'replacementkey', 'primaryindex',
                 'clusterindex', 'tablegroup', 'savedatapercompany', 'allowduplicates', 'type', 'arraylength',
                 'object', 'objecttype', 'enumvalue', 'class', 'method', 'parentkey', 'configurationkey',
                 'referencetable', 'joinsource', 'linktype', 'relations')) { [void]$script:AxRefKeep.Add($n) }

Remove-Variable n -ErrorAction SilentlyContinue

# ---- regexes -------------------------------------------------------------
$script:AxRefCodeRx = [regex]::new('@"[^"]*"|@''[^'']*''|"(?:\\.|[^"\\\r\n])*"|''(?:\\.|[^''\\\r\n])*''|//[^\r\n]*|/\*[\s\S]*?\*/', [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:AxRefSrcRx  = [regex]::new('(?ms)^[ \t]*SOURCE[ \t]+#(?<n>[^\r\n]*)\r?\n(?<b>.*?)^[ \t]*ENDSOURCE', [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:AxRefHeadRx = [regex]::new('(?m)^;\s*Microsoft Dynamics AX\s+(?<k>[^:\r\n]+?)\s*:\s*(?<n>\S+)\s+unloaded')
$script:AxRefNameRx = [regex]::new('(?m)^[ \t]*Name[ \t]+#(?<n>[^\r\n]*)')
$script:AxRefPropRx = [regex]::new('(?ms)^(?<prev>[^\r\n]*)\r?\n(?<ind>[ \t]*)PROPERTIES[ \t]*\r?\n(?<b>.*?)^[ \t]*ENDPROPERTIES')
$script:AxRefRefRxs = @(
    [regex]::new('\b(?:new|extends|implements)\s+([A-Za-z_]\w*)'),
    [regex]::new('(?<![\w.])([A-Za-z_]\w*)\s*::'),
    [regex]::new('\b\w*(?:Num|Str)\s*\(\s*([A-Za-z_]\w*)'),
    [regex]::new('(?<![\w.])([A-Za-z_]\w*)[ \t]+[a-z_]\w*[ \t]*[;,=)]')
)
$script:AxRefCallRx = [regex]::new('\b([A-Za-z_]\w*)\s*\(')

$script:AxRefEvalKeep = [System.Text.RegularExpressions.MatchEvaluator]{
    param($m)
    $v = $m.Value
    if ($v.StartsWith('//')) { return '' }
    if ($v.StartsWith('/*')) { if ($v.Contains("`n")) { return "`n" } else { return ' ' } }
    return $v
}
$script:AxRefEvalBlank = [System.Text.RegularExpressions.MatchEvaluator]{
    param($m)
    $v = $m.Value
    if ($v.StartsWith('//')) { return '' }
    if ($v.StartsWith('/*')) { return ' ' }
    return '""'
}

# ===========================================================================
#  small helpers
# ===========================================================================
function AxRef-Ask([string]$question, [string]$default) {
    $prompt = $question
    if ($default) { $prompt = "$question [$default]" }
    $a = Read-Host $prompt
    if ([string]::IsNullOrWhiteSpace($a)) { return $default }
    return $a.Trim()
}

function AxRef-MKey([string]$owner, [string]$name) {
    if ($owner) { return ($owner + '.' + $name).ToLowerInvariant() }
    return $name.ToLowerInvariant()
}

# removes comments (and, for analysis, string contents)
function AxRef-Strip([string]$code, [bool]$blankStrings) {
    if ($blankStrings) { return $script:AxRefCodeRx.Replace($code, $script:AxRefEvalBlank) }
    return $script:AxRefCodeRx.Replace($code, $script:AxRefEvalKeep)
}

# XPO source body -> plain code (drops the leading '#' that XPO puts on every line)
function AxRef-SourceToCode([string]$body) {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($l in ($body -split "\r?\n")) {
        $i = $l.IndexOf('#')
        if ($i -ge 0 -and $l.Substring(0, $i).Trim().Length -eq 0) { $out.Add($l.Substring($i + 1)) }
    }
    return ($out -join "`r`n")
}

function AxRef-Tidy([string]$code) {
    $out = New-Object System.Collections.Generic.List[string]
    $blank = $true
    foreach ($l in ($code -split "\r?\n")) {
        $t = $l.TrimEnd()
        if ($t.Length -eq 0) {
            if (-not $blank) { $out.Add(''); $blank = $true }
        }
        else { $out.Add($t); $blank = $false }
    }
    while ($out.Count -gt 0 -and $out[$out.Count - 1].Length -eq 0) { $out.RemoveAt($out.Count - 1) }
    return ($out -join "`r`n")
}

function AxRef-TypeFromKind([string]$k) {
    $k = $k.ToLowerInvariant()
    if ($k -match 'table collection') { return 'Data Dictionary\Table Collections' }
    if ($k -match 'extended|user type') { return 'Data Dictionary\Extended Data Types' }
    if ($k -match 'enum')               { return 'Data Dictionary\Base Enums' }
    if ($k -match 'configuration')      { return 'Data Dictionary\Configuration Keys' }
    if ($k -match 'license')            { return 'Data Dictionary\License Codes' }
    if ($k -match 'class')              { return 'Classes' }
    if ($k -match 'table')              { return 'Data Dictionary\Tables' }
    if ($k -match 'view')               { return 'Data Dictionary\Views' }
    if ($k -match 'map')                { return 'Data Dictionary\Maps' }
    if ($k -match 'form')               { return 'Forms' }
    if ($k -match 'report')             { return 'Reports' }
    if ($k -match 'quer')               { return 'Queries' }
    if ($k -match 'macro')              { return 'Macros' }
    if ($k -match 'job')                { return 'Jobs' }
    if ($k -match 'display')            { return 'Menu Items\Display' }
    if ($k -match 'output')             { return 'Menu Items\Output' }
    if ($k -match 'action')             { return 'Menu Items\Action' }
    if ($k -match 'menu')               { return 'Menus' }
    if ($k -match 'service group')      { return 'Service Groups' }
    if ($k -match 'service')            { return 'Services' }
    if ($k -match 'role')               { return 'Security\Roles' }
    if ($k -match 'duty')               { return 'Security\Duties' }
    if ($k -match 'privilege')          { return 'Security\Privileges' }
    return 'Other'
}

function AxRef-ResolveType([string]$relDir, [string]$kind) {
    if ($relDir) {
        $d = $relDir.Replace('/', '\').Trim('\')
        foreach ($t in $script:AxRefTypes) { if ($t -ieq $d) { return $t } }
        return $d
    }
    return (AxRef-TypeFromKind $kind)
}

# ===========================================================================
#  XPO parsing
# ===========================================================================

# every SOURCE ... ENDSOURCE block (= one method / declaration)
function AxRef-GetSources([string]$text, [bool]$withOwner) {
    $list = New-Object System.Collections.Generic.List[object]
    $names = $null
    if ($withOwner) { $names = $script:AxRefNameRx.Matches($text) }
    $nameIndex = 0
    $owner = ''
    foreach ($m in $script:AxRefSrcRx.Matches($text)) {
        if ($withOwner) {
            while ($nameIndex -lt $names.Count -and $names[$nameIndex].Index -lt $m.Index) {
                $owner = $names[$nameIndex].Groups['n'].Value.Trim()
                $nameIndex++
            }
        }
        $list.Add([pscustomobject]@{
            Index = $m.Index
            Owner = $owner
            Name  = $m.Groups['n'].Value.Trim()
            Code  = (AxRef-SourceToCode $m.Groups['b'].Value)
        })
    }
    return , $list
}

# candidate object references and called method names of one method body
function AxRef-Extract([string]$analysisCode) {
    $refs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($rx in $script:AxRefRefRxs) {
        foreach ($m in $rx.Matches($analysisCode)) {
            $t = $m.Groups[1].Value
            if (-not $script:AxRefStop.Contains($t)) { [void]$refs.Add($t) }
        }
    }
    $calls = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($m in $script:AxRefCallRx.Matches($analysisCode)) {
        $t = $m.Groups[1].Value
        if (-not $script:AxRefStop.Contains($t)) { [void]$calls.Add($t.ToLowerInvariant()) }
    }
    $r = ','; $c = ','
    if ($refs.Count -gt 0)  { $r = ',' + [string]::Join(',', $refs) + ',' }
    if ($calls.Count -gt 0) { $c = ',' + [string]::Join(',', $calls) + ',' }
    return [pscustomobject]@{ Refs = $r; Calls = $c }
}

function AxRef-ParseText([string]$text, [string]$relDir, [string]$fileName) {
    $kind = ''
    $name = [System.IO.Path]::GetFileNameWithoutExtension($fileName)
    $hm = $script:AxRefHeadRx.Match($text)
    if ($hm.Success) { $kind = $hm.Groups['k'].Value; $name = $hm.Groups['n'].Value }
    $type = AxRef-ResolveType $relDir $kind
    $withOwner = ($type -eq 'Forms' -or $type -eq 'Reports')

    $methods = New-Object System.Collections.Generic.List[object]
    $declRefs = ','
    foreach ($s in (AxRef-GetSources $text $withOwner)) {
        $ana = AxRef-Strip $s.Code $true
        $x = AxRef-Extract $ana
        if ($s.Name -ieq 'classDeclaration') { $declRefs = $x.Refs; continue }
        $methods.Add([pscustomobject]@{ Owner = $s.Owner; Name = $s.Name; Calls = $x.Calls; Refs = $x.Refs })
    }
    return [pscustomobject]@{ Type = $type; Name = $name; DeclRefs = $declRefs; Methods = $methods }
}

# ===========================================================================
#  SQLite index cache (one database per top/cus pair)
# ===========================================================================
function AxRef-SqliteEnsureNative {
    if ('AxRefSqliteNative' -as [type]) { return }
    $dll = Join-Path $env:WINDIR 'System32\winsqlite3.dll'
    if (-not (Test-Path -LiteralPath $dll)) {
        throw "Windows SQLite library not found: $dll"
    }
    $source = @'
using System;
using System.Runtime.InteropServices;
public static class AxRefSqliteNative {
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, CharSet=CharSet.Unicode, EntryPoint="sqlite3_open16")]
    public static extern int Open(string path, out IntPtr db);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_close")]
    public static extern int Close(IntPtr db);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_busy_timeout")]
    public static extern int BusyTimeout(IntPtr db, int milliseconds);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, CharSet=CharSet.Ansi, EntryPoint="sqlite3_exec")]
    public static extern int Exec(IntPtr db, string sql, IntPtr callback, IntPtr arg, out IntPtr errorMessage);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_errmsg16")]
    public static extern IntPtr ErrorMessage(IntPtr db);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_free")]
    public static extern void Free(IntPtr value);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, CharSet=CharSet.Unicode, EntryPoint="sqlite3_prepare16_v2")]
    public static extern int Prepare(IntPtr db, string sql, int bytes, out IntPtr statement, IntPtr tail);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_finalize")]
    public static extern int Finalize(IntPtr statement);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, CharSet=CharSet.Unicode, EntryPoint="sqlite3_bind_text16")]
    public static extern int BindText(IntPtr statement, int index, string value, int bytes, IntPtr destructor);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_bind_int64")]
    public static extern int BindInt64(IntPtr statement, int index, long value);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_step")]
    public static extern int Step(IntPtr statement);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_reset")]
    public static extern int Reset(IntPtr statement);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_clear_bindings")]
    public static extern int ClearBindings(IntPtr statement);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_column_int64")]
    public static extern long ColumnInt64(IntPtr statement, int column);
    [DllImport("winsqlite3.dll", CallingConvention=CallingConvention.Cdecl, EntryPoint="sqlite3_column_text16")]
    public static extern IntPtr ColumnText(IntPtr statement, int column);
}
'@
    Add-Type -TypeDefinition $source -ErrorAction Stop | Out-Null
}

function AxRef-SqliteOpen([string]$file) {
    AxRef-SqliteEnsureNative
    $db = [IntPtr]::Zero
    $rc = [AxRefSqliteNative]::Open($file, [ref]$db)
    if ($rc -ne 0) {
        $message = 'SQLite open failed with code ' + $rc
        if ($db -ne [IntPtr]::Zero) {
            $p = [AxRefSqliteNative]::ErrorMessage($db)
            if ($p -ne [IntPtr]::Zero) { $message = [Runtime.InteropServices.Marshal]::PtrToStringUni($p) }
            [void][AxRefSqliteNative]::Close($db)
        }
        throw $message
    }
    [void][AxRefSqliteNative]::BusyTimeout($db, 30000)
    return $db
}

function AxRef-SqliteExec($db, [string]$sql) {
    $errorMessage = [IntPtr]::Zero
    $rc = [AxRefSqliteNative]::Exec($db, $sql, [IntPtr]::Zero, [IntPtr]::Zero, [ref]$errorMessage)
    if ($rc -ne 0) {
        $message = 'SQLite command failed with code ' + $rc
        if ($errorMessage -ne [IntPtr]::Zero) {
            $message = [Runtime.InteropServices.Marshal]::PtrToStringAnsi($errorMessage)
            [AxRefSqliteNative]::Free($errorMessage)
        }
        throw $message
    }
}

function AxRef-SqlitePrepare($db, [string]$sql) {
    $statement = [IntPtr]::Zero
    $rc = [AxRefSqliteNative]::Prepare($db, $sql, -1, [ref]$statement, [IntPtr]::Zero)
    if ($rc -ne 0) {
        $p = [AxRefSqliteNative]::ErrorMessage($db)
        $message = 'SQLite prepare failed with code ' + $rc
        if ($p -ne [IntPtr]::Zero) { $message = [Runtime.InteropServices.Marshal]::PtrToStringUni($p) }
        throw $message
    }
    return $statement
}

function AxRef-SqliteBindText($statement, [int]$index, [string]$value) {
    if ($null -eq $value) { $value = '' }
    $rc = [AxRefSqliteNative]::BindText($statement, $index, $value, -1, [IntPtr](-1))
    if ($rc -ne 0) { throw "SQLite text binding failed with code $rc" }
}

function AxRef-SqliteBindInt64($statement, [int]$index, [int64]$value) {
    $rc = [AxRefSqliteNative]::BindInt64($statement, $index, $value)
    if ($rc -ne 0) { throw "SQLite integer binding failed with code $rc" }
}

function AxRef-SqliteRun($statement) {
    $rc = [AxRefSqliteNative]::Step($statement)
    if ($rc -ne 101) { throw "SQLite write failed with code $rc" }
    [void][AxRefSqliteNative]::Reset($statement)
    [void][AxRefSqliteNative]::ClearBindings($statement)
}

function AxRef-FormatProgressStatus([string]$label, [int64]$current, [int64]$total, $stopwatch) {
    $elapsed = [System.TimeSpan]::FromMilliseconds($stopwatch.ElapsedMilliseconds)
    if ($current -gt 0 -and $total -gt $current) {
        $remaining = [System.TimeSpan]::FromMilliseconds($stopwatch.ElapsedMilliseconds / $current * ($total - $current))
        $remainingText = ('{0:00}:{1:00}:{2:00}' -f [Math]::Floor($remaining.TotalHours), $remaining.Minutes, $remaining.Seconds)
    }
    elseif ($total -gt 0 -and $current -ge $total) { $remainingText = '00:00:00' }
    else { $remainingText = 'estimating' }
    $elapsedText = '{0:00}:{1:00}:{2:00}' -f [Math]::Floor($elapsed.TotalHours), $elapsed.Minutes, $elapsed.Seconds
    return ('{0}   elapsed {1}   remaining ~{2}' -f $label, $elapsedText, $remainingText)
}

function AxRef-SqliteColumnText($statement, [int]$column) {
    $p = [AxRefSqliteNative]::ColumnText($statement, $column)
    if ($p -eq [IntPtr]::Zero) { return '' }
    return [Runtime.InteropServices.Marshal]::PtrToStringUni($p)
}

function AxRef-SqliteSchema($db) {
    AxRef-SqliteExec $db 'PRAGMA journal_mode=WAL; PRAGMA synchronous=NORMAL; PRAGMA foreign_keys=ON;
CREATE TABLE IF NOT EXISTS Meta (key TEXT PRIMARY KEY, value TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS Files (
  layer TEXT NOT NULL, rel TEXT NOT NULL, ticks INTEGER NOT NULL, len INTEGER NOT NULL,
  type TEXT NOT NULL, name TEXT NOT NULL, decl_refs TEXT NOT NULL,
  PRIMARY KEY (layer, rel));
CREATE TABLE IF NOT EXISTS Methods (
  layer TEXT NOT NULL, rel TEXT NOT NULL, owner TEXT NOT NULL, name TEXT NOT NULL,
  calls TEXT NOT NULL, refs TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS Edges (
  source_layer TEXT NOT NULL, source_rel TEXT NOT NULL, source_owner TEXT NOT NULL,
  source_method TEXT NOT NULL, kind TEXT NOT NULL, target TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS IX_Files_Name ON Files(name COLLATE NOCASE);
CREATE INDEX IF NOT EXISTS IX_Methods_File ON Methods(layer, rel);
CREATE INDEX IF NOT EXISTS IX_Edges_Target ON Edges(target COLLATE NOCASE, kind);
CREATE INDEX IF NOT EXISTS IX_Edges_Source ON Edges(source_layer, source_rel);'
}

function AxRef-SqliteCreateStatements($db) {
    return @{
        UpsertFile = (AxRef-SqlitePrepare $db 'INSERT INTO Files(layer,rel,ticks,len,type,name,decl_refs) VALUES(?1,?2,?3,?4,?5,?6,?7) ON CONFLICT(layer,rel) DO UPDATE SET ticks=excluded.ticks,len=excluded.len,type=excluded.type,name=excluded.name,decl_refs=excluded.decl_refs')
        DeleteMethods = (AxRef-SqlitePrepare $db 'DELETE FROM Methods WHERE layer=?1 AND rel=?2')
        DeleteEdges = (AxRef-SqlitePrepare $db 'DELETE FROM Edges WHERE source_layer=?1 AND source_rel=?2')
        InsertMethod = (AxRef-SqlitePrepare $db 'INSERT INTO Methods(layer,rel,owner,name,calls,refs) VALUES(?1,?2,?3,?4,?5,?6)')
        InsertEdge = (AxRef-SqlitePrepare $db 'INSERT INTO Edges(source_layer,source_rel,source_owner,source_method,kind,target) VALUES(?1,?2,?3,?4,?5,?6)')
        DeleteFile = (AxRef-SqlitePrepare $db 'DELETE FROM Files WHERE layer=?1 AND rel=?2')
    }
}

function AxRef-SqliteDisposeStatements($statements) {
    foreach ($statement in $statements.Values) {
        if ($statement -ne [IntPtr]::Zero) { [void][AxRefSqliteNative]::Finalize($statement) }
    }
}

function AxRef-SqliteStoreEntry($statements, $entry) {
    $layer = [string]$entry.Layer
    $rel = [string]$entry.Rel
    $deleteMethods = $statements.DeleteMethods
    AxRef-SqliteBindText $deleteMethods 1 $layer
    AxRef-SqliteBindText $deleteMethods 2 $rel
    AxRef-SqliteRun $deleteMethods
    $deleteEdges = $statements.DeleteEdges
    AxRef-SqliteBindText $deleteEdges 1 $layer
    AxRef-SqliteBindText $deleteEdges 2 $rel
    AxRef-SqliteRun $deleteEdges

    $file = $statements.UpsertFile
    AxRef-SqliteBindText $file 1 $layer
    AxRef-SqliteBindText $file 2 $rel
    AxRef-SqliteBindInt64 $file 3 $entry.Ticks
    AxRef-SqliteBindInt64 $file 4 $entry.Len
    AxRef-SqliteBindText $file 5 ([string]$entry.Type)
    AxRef-SqliteBindText $file 6 ([string]$entry.Name)
    AxRef-SqliteBindText $file 7 ([string]$entry.DeclRefs)
    AxRef-SqliteRun $file

    foreach ($method in $entry.Methods) {
        $insert = $statements.InsertMethod
        AxRef-SqliteBindText $insert 1 $layer
        AxRef-SqliteBindText $insert 2 $rel
        AxRef-SqliteBindText $insert 3 ([string]$method.Owner)
        AxRef-SqliteBindText $insert 4 ([string]$method.Name)
        AxRef-SqliteBindText $insert 5 ([string]$method.Calls)
        AxRef-SqliteBindText $insert 6 ([string]$method.Refs)
        AxRef-SqliteRun $insert
        foreach ($edgeSet in @(@('call', [string]$method.Calls), @('ref', [string]$method.Refs))) {
            foreach ($target in $edgeSet[1].Split(',')) {
                if (-not $target) { continue }
                $edge = $statements.InsertEdge
                AxRef-SqliteBindText $edge 1 $layer
                AxRef-SqliteBindText $edge 2 $rel
                AxRef-SqliteBindText $edge 3 ([string]$method.Owner)
                AxRef-SqliteBindText $edge 4 ([string]$method.Name)
                AxRef-SqliteBindText $edge 5 ([string]$edgeSet[0])
                AxRef-SqliteBindText $edge 6 $target
                AxRef-SqliteRun $edge
            }
        }
    }
    foreach ($target in ([string]$entry.DeclRefs).Split(',')) {
        if (-not $target) { continue }
        $edge = $statements.InsertEdge
        AxRef-SqliteBindText $edge 1 $layer
        AxRef-SqliteBindText $edge 2 $rel
        AxRef-SqliteBindText $edge 3 ''
        AxRef-SqliteBindText $edge 4 ''
        AxRef-SqliteBindText $edge 5 'decl'
        AxRef-SqliteBindText $edge 6 $target
        AxRef-SqliteRun $edge
    }
}

function AxRef-SqliteLoadEntries($db, [string]$topRoot, [string]$cusRoot, [bool]$includeMethods) {
    $entries = @{}
    $countStatement = AxRef-SqlitePrepare $db 'SELECT count(*) FROM Files'
    try {
        $countRc = [AxRefSqliteNative]::Step($countStatement)
        if ($countRc -ne 100) { throw "SQLite file count failed with code $countRc" }
        $fileTotal = [AxRefSqliteNative]::ColumnInt64($countStatement, 0)
    }
    finally { [void][AxRefSqliteNative]::Finalize($countStatement) }
    $statement = AxRef-SqlitePrepare $db 'SELECT layer,rel,ticks,len,type,name,decl_refs FROM Files'
    $fileLoadTimer = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $loaded = 0
        while (($rc = [AxRefSqliteNative]::Step($statement)) -eq 100) {
            $loaded++
            $layer = AxRef-SqliteColumnText $statement 0
            $rel = AxRef-SqliteColumnText $statement 1
            $root = if ($layer -eq 'top') { $topRoot } else { $cusRoot }
            $entry = [pscustomobject]@{
                Layer = $layer; Rel = $rel; Path = (Join-Path $root $rel)
                Ticks = [AxRefSqliteNative]::ColumnInt64($statement, 2)
                Len = [AxRefSqliteNative]::ColumnInt64($statement, 3)
                Type = (AxRef-SqliteColumnText $statement 4)
                Name = (AxRef-SqliteColumnText $statement 5)
                DeclRefs = (AxRef-SqliteColumnText $statement 6)
                Methods = (New-Object System.Collections.Generic.List[object])
            }
            $entries[($layer + '|' + $rel)] = $entry
            if (($loaded % 1000) -eq 0 -or $loaded -eq $fileTotal) {
                $pct = [int](100 * $loaded / [Math]::Max(1, $fileTotal))
                $status = AxRef-FormatProgressStatus ("Loading SQLite file index: {0} / {1}" -f $loaded, $fileTotal) $loaded $fileTotal $fileLoadTimer
                Write-Progress -Activity 'Indexing XPO files' -Status $status -PercentComplete $pct
            }
        }
        if ($rc -ne 101) { throw "SQLite file read failed with code $rc" }
    }
    finally { [void][AxRefSqliteNative]::Finalize($statement) }
    if (-not $includeMethods) { return $entries }
    $countStatement = AxRef-SqlitePrepare $db 'SELECT count(*) FROM Methods'
    try {
        $countRc = [AxRefSqliteNative]::Step($countStatement)
        if ($countRc -ne 100) { throw "SQLite method count failed with code $countRc" }
        $methodTotal = [AxRefSqliteNative]::ColumnInt64($countStatement, 0)
    }
    finally { [void][AxRefSqliteNative]::Finalize($countStatement) }
    $statement = AxRef-SqlitePrepare $db 'SELECT layer,rel,owner,name,calls,refs FROM Methods'
    $methodLoadTimer = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $loadedMethods = 0
        while (($rc = [AxRefSqliteNative]::Step($statement)) -eq 100) {
            $loadedMethods++
            $key = (AxRef-SqliteColumnText $statement 0) + '|' + (AxRef-SqliteColumnText $statement 1)
            if ($entries.ContainsKey($key)) {
                $entries[$key].Methods.Add([pscustomobject]@{
                    Owner = (AxRef-SqliteColumnText $statement 2)
                    Name = (AxRef-SqliteColumnText $statement 3)
                    Calls = (AxRef-SqliteColumnText $statement 4)
                    Refs = (AxRef-SqliteColumnText $statement 5)
                })
            }
            if (($loadedMethods % 5000) -eq 0 -or $loadedMethods -eq $methodTotal) {
                $pct = [int](100 * $loadedMethods / [Math]::Max(1, $methodTotal))
                $status = AxRef-FormatProgressStatus ("Loading SQLite method index: {0} / {1}" -f $loadedMethods, $methodTotal) $loadedMethods $methodTotal $methodLoadTimer
                Write-Progress -Activity 'Indexing XPO files' -Status $status -PercentComplete $pct
            }
        }
        if ($rc -ne 101) { throw "SQLite method read failed with code $rc" }
    }
    finally { [void][AxRefSqliteNative]::Finalize($statement) }
    return $entries
}

function AxRef-SqliteMetaValue($db, [string]$key) {
    $statement = AxRef-SqlitePrepare $db 'SELECT value FROM Meta WHERE key=?1'
    try {
        AxRef-SqliteBindText $statement 1 $key
        $rc = [AxRefSqliteNative]::Step($statement)
        if ($rc -eq 100) { return (AxRef-SqliteColumnText $statement 0) }
        if ($rc -ne 101) { throw "SQLite metadata read failed with code $rc" }
        return ''
    }
    finally { [void][AxRefSqliteNative]::Finalize($statement) }
}

function AxRef-SqliteReadEdgeSources($statement, [string]$target, [string]$kind) {
    $sources = New-Object System.Collections.Generic.List[object]
    AxRef-SqliteBindText $statement 1 $target
    AxRef-SqliteBindText $statement 2 $kind
    while (($rc = [AxRefSqliteNative]::Step($statement)) -eq 100) {
        $sources.Add([pscustomobject]@{
            Layer = (AxRef-SqliteColumnText $statement 0)
            Type = (AxRef-SqliteColumnText $statement 1)
            Name = (AxRef-SqliteColumnText $statement 2)
            Owner = (AxRef-SqliteColumnText $statement 3)
            Method = (AxRef-SqliteColumnText $statement 4)
        })
    }
    if ($rc -ne 101) { throw "SQLite reverse-reference lookup failed with code $rc" }
    [void][AxRefSqliteNative]::Reset($statement)
    [void][AxRefSqliteNative]::ClearBindings($statement)
    return , $sources
}

function AxRef-ReadCache([string]$file) {
    $map = @{}
    try {
        $cur = $null
        foreach ($line in [System.IO.File]::ReadLines($file)) {
            if ($line.Length -lt 2) { continue }
            $f = $line.Split("`t")
            if ($f[0] -eq 'E') {
                $cur = [pscustomobject]@{
                    Layer = $f[1]; Rel = $f[2]; Path = ''; Ticks = [int64]$f[3]; Len = [int64]$f[4]
                    Type = $f[5]; Name = $f[6]; DeclRefs = $f[7]
                    Methods = (New-Object System.Collections.Generic.List[object])
                }
                $map[($f[1] + '|' + $f[2])] = $cur
            }
            elseif ($f[0] -eq 'M' -and $cur) {
                $cur.Methods.Add([pscustomobject]@{ Owner = $f[1]; Name = $f[2]; Calls = $f[3]; Refs = $f[4] })
            }
        }
    }
    catch {
        Write-Warning ("Could not read the XPO index cache '{0}'; it will be rebuilt. {1}" -f $file, $_.Exception.Message)
        return @{}
    }
    return $map
}

function AxRef-GetKeywordHitPaths([string[]]$roots, [string[]]$keywords) {
    if ($keywords.Count -eq 0) {
        return , ([System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase))
    }
    if (-not $script:AxRefRg) { return $null }

    $rgArgs = @('--files-with-matches', '--null', '--ignore-case', '--fixed-strings',
        '--hidden', '--no-ignore', '--text', '--glob-case-insensitive', '--glob', '*.xpo')
    foreach ($keyword in $keywords) {
        $rgArgs += @('--regexp', $keyword)
    }
    $rgArgs += '--'
    $rgArgs += $roots

    $output = @(& $script:AxRefRg @rgArgs)
    $exitCode = $LASTEXITCODE
    if ($exitCode -gt 1) {
        Write-Warning ("ripgrep failed with exit code {0}; using the PowerShell keyword-search fallback." -f $exitCode)
        return $null
    }

    $paths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($exitCode -eq 0) {
        $separator = [char[]]@([char]0)
        foreach ($path in ([string]::Join('', $output).Split($separator, [System.StringSplitOptions]::RemoveEmptyEntries))) {
            [void]$paths.Add([System.IO.Path]::GetFullPath($path))
        }
    }
    return , $paths
}

# Builds or incrementally updates one layer's SQLite XPO and reverse-reference index.
function AxRef-BuildLayerIndex([string]$root, [string]$layer, [string[]]$keywords, [bool]$rebuild, [bool]$indexOnly, [bool]$reuse) {
    New-Item -ItemType Directory -Force -Path $script:AxRefDir | Out-Null
    $md5 = [System.Security.Cryptography.MD5]::Create()
    try { $hash = [System.BitConverter]::ToString($md5.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("$layer|$root"))).Replace('-', '') }
    finally { $md5.Dispose() }
    $dbFile = Join-Path $script:AxRefDir "index_${layer}_$hash.sqlite3"

    $act = 'Indexing XPO files'
    Write-Progress -Activity $act -Status 'Loading cache...' -PercentComplete 0
    $db = AxRef-SqliteOpen $dbFile
    $statements = $null
    $transactionOpen = $false
    $cancelled = $false
    $old = @{}
    $new = @{}
    $hits = New-Object System.Collections.Generic.List[object]
    $hitTexts = @{}
    $parsed = 0
    $buildTimer = [System.Diagnostics.Stopwatch]::StartNew()
    $i = 0
    $total = 0
    try {
        AxRef-SqliteSchema $db
        $statements = AxRef-SqliteCreateStatements $db

        $old = AxRef-SqliteLoadEntries $db $root $root $false
        if ($reuse -and -not $rebuild -and (AxRef-SqliteMetaValue $db 'complete') -eq '1') {
            Write-Host ("Reusing {0} index without checking for changes. Rebuild it after the export changes." -f $layer.ToUpperInvariant())
            $hitPaths = AxRef-GetKeywordHitPaths @($root) $keywords
            foreach ($e in $old.Values) {
                $new[($e.Layer + '|' + $e.Rel)] = $e
                if ($keywords.Count -gt 0) {
                    if ($null -ne $hitPaths -and -not $hitPaths.Contains([System.IO.Path]::GetFullPath($e.Path))) { continue }
                    $text = [System.IO.File]::ReadAllText($e.Path)
                    foreach ($k in $keywords) {
                        if ($text.IndexOf($k, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                            $hits.Add($e)
                            $hitTexts[($e.Layer + '|' + $e.Rel)] = $text
                            break
                        }
                    }
                }
            }
            return [pscustomobject]@{
                Entries = $new; Hits = $hits; HitTexts = $hitTexts; Parsed = 0
                Canceled = $false; IndexPath = $dbFile; IndexedFiles = $new.Count
                Elapsed = $buildTimer.Elapsed
            }
        }
        AxRef-SqliteExec $db "INSERT OR REPLACE INTO Meta(key,value) VALUES('complete','0')"

        # List files first so the progress bar can show percentage and ETA.
        Write-Progress -Activity $act -Status 'Counting XPO files...' -PercentComplete 0
        $work = New-Object System.Collections.Generic.List[object]
        $counted = 0
        $countTimer = [System.Diagnostics.Stopwatch]::StartNew()
        foreach ($pair in @(,@($layer, $root))) {
            $di = New-Object System.IO.DirectoryInfo($pair[1])
            foreach ($fi in $di.EnumerateFiles('*.xpo', [System.IO.SearchOption]::AllDirectories)) {
                $work.Add([pscustomobject]@{ Layer = $pair[0]; Root = $pair[1]; File = $fi })
                $counted++
                if (($counted % 1000) -eq 0) {
                    $status = AxRef-FormatProgressStatus ("Counting XPO files: {0} found..." -f $counted) $counted 0 $countTimer
                    Write-Progress -Activity $act -Status $status -PercentComplete 0
                }
            }
        }
        $total = $work.Count
        Write-Host ("Found {0} XPO files." -f $total)
        $status = AxRef-FormatProgressStatus ("Finished counting {0} XPO files" -f $total) $total $total $countTimer
        Write-Progress -Activity $act -Status $status -PercentComplete 0

        $hitPaths = AxRef-GetKeywordHitPaths @($root) $keywords
        if ($null -ne $hitPaths -and $keywords.Count -gt 0) {
            Write-Host ("ripgrep shortlisted {0} keyword-matching XPO files." -f $hitPaths.Count)
        }

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $lastUi = -1000
        $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        AxRef-SqliteExec $db 'BEGIN'
        $transactionOpen = $true
        try {
            foreach ($w in $work) {
                $i++
                $layer = $w.Layer; $root = $w.Root; $fi = $w.File

                if (($sw.ElapsedMilliseconds - $lastUi) -ge 250 -or $i -eq $total) {
                    $lastUi = $sw.ElapsedMilliseconds
                    $pct = [int](100 * $i / [Math]::Max(1, $total))
                    $status = AxRef-FormatProgressStatus ("{0} / {1} ({2}%)   re-parsed {3}   keyword hits {4}" -f `
                        $i, $total, $pct, $parsed, $hits.Count) $i $total $sw
                    Write-Progress -Activity $act -Status $status -PercentComplete $pct -CurrentOperation ($layer + ': ' + $fi.Name)
                }

                $rel = $fi.FullName.Substring($root.Length).TrimStart('\', '/')
                $ck = $layer + '|' + $rel
                [void]$seen.Add($ck)
                $e = $old[$ck]
                $unchanged = ($e -and -not $rebuild -and $e.Ticks -eq $fi.LastWriteTimeUtc.Ticks -and $e.Len -eq $fi.Length)
                $isHit = $false
                $text = $null
                if ($null -eq $hitPaths) {
                    $text = [System.IO.File]::ReadAllText($fi.FullName)
                    foreach ($k in $keywords) {
                        if ($text.IndexOf($k, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                            $isHit = $true
                            break
                        }
                    }
                }
                else {
                    $isHit = $hitPaths.Contains($fi.FullName)
                    if (-not $unchanged -or $isHit) { $text = [System.IO.File]::ReadAllText($fi.FullName) }
                }

                if (-not $unchanged) {
                    $relDir = [System.IO.Path]::GetDirectoryName($rel)
                    if ($null -eq $relDir) { $relDir = '' }
                    $p = AxRef-ParseText $text $relDir $fi.Name
                    $e = [pscustomobject]@{
                        Layer = $layer; Rel = $rel; Path = ''; Ticks = $fi.LastWriteTimeUtc.Ticks; Len = $fi.Length
                        Type = $p.Type; Name = $p.Name; DeclRefs = $p.DeclRefs; Methods = $p.Methods
                    }
                    AxRef-SqliteStoreEntry $statements $e
                    $parsed++
                }
                $e.Path = $fi.FullName
                $new[$ck] = $e
                if ($isHit) {
                    $hits.Add($e)
                    if ($null -ne $text) { $hitTexts[$ck] = $text }
                }

                if (($i % 250) -eq 0 -and $i -lt $total) {
                    AxRef-SqliteExec $db 'COMMIT'
                    $transactionOpen = $false
                    AxRef-SqliteExec $db 'BEGIN'
                    $transactionOpen = $true
                }
            }
        }
        catch {
            if ($_.Exception -is [System.Management.Automation.PipelineStoppedException] -or $_.FullyQualifiedErrorId -match 'PipelineStopped') {
                $cancelled = $true
            }
            else { throw }
        }

        if ($transactionOpen) {
            AxRef-SqliteExec $db 'COMMIT'
            $transactionOpen = $false
        }
        AxRef-SqliteExec $db "INSERT OR REPLACE INTO Meta(key,value) VALUES('complete','1')"

        if (-not $cancelled) {
            $deleteMethods = $statements.DeleteMethods
            $deleteEdges = $statements.DeleteEdges
            $deleteFile = $statements.DeleteFile
            $removed = 0
            AxRef-SqliteExec $db 'BEGIN'
            $transactionOpen = $true
            foreach ($key in $old.Keys) {
                if ($seen.Contains($key)) { continue }
                $entry = $old[$key]
                foreach ($stmt in @($deleteMethods, $deleteEdges, $deleteFile)) {
                    AxRef-SqliteBindText $stmt 1 ([string]$entry.Layer)
                    AxRef-SqliteBindText $stmt 2 ([string]$entry.Rel)
                    AxRef-SqliteRun $stmt
                }
                $removed++
                if (($removed % 500) -eq 0) {
                    AxRef-SqliteExec $db 'COMMIT'
                    $transactionOpen = $false
                    AxRef-SqliteExec $db 'BEGIN'
                    $transactionOpen = $true
                }
            }
            if ($transactionOpen) {
                AxRef-SqliteExec $db 'COMMIT'
                $transactionOpen = $false
            }
        }
    }
    catch {
        $isPipelineStop = ($_.Exception -is [System.Management.Automation.PipelineStoppedException] -or $_.FullyQualifiedErrorId -match 'PipelineStopped')
        if ($transactionOpen) {
            if ($isPipelineStop) { AxRef-SqliteExec $db 'COMMIT' }
            else { AxRef-SqliteExec $db 'ROLLBACK' }
            $transactionOpen = $false
        }
        if ($isPipelineStop) { $cancelled = $true }
        else { throw }
    }
    finally {
        if ($transactionOpen) {
            AxRef-SqliteExec $db 'COMMIT'
        }
        if ($statements) { AxRef-SqliteDisposeStatements $statements }
        [void][AxRefSqliteNative]::Close($db)
        Write-Progress -Activity $act -Completed
    }

    return [pscustomobject]@{
        Entries = $new; Hits = $hits; HitTexts = $hitTexts; Parsed = $parsed
        Canceled = $cancelled; IndexPath = $dbFile; IndexedFiles = $new.Count
        Elapsed = $buildTimer.Elapsed
    }
}

function AxRef-BuildIndex([string]$topRoot, [string]$cusRoot, [string[]]$keywords, [bool]$rebuild, [bool]$indexOnly = $false, [bool]$rebuildTop = $false, [bool]$rebuildCus = $false) {
    $entries = @{}; $hitTexts = @{}
    $hits = New-Object System.Collections.Generic.List[object]
    $paths = New-Object System.Collections.Generic.List[string]
    $parsed = 0; $cancelled = $false
    foreach ($pair in @(@('top', $topRoot), @('cus', $cusRoot))) {
        $layer = $pair[0]
        $force = ($rebuild -or ($layer -eq 'top' -and $rebuildTop) -or ($layer -eq 'cus' -and $rebuildCus))
        $ix = AxRef-BuildLayerIndex $pair[1] $layer $keywords $force $indexOnly ($layer -eq 'top')
        $paths.Add($ix.IndexPath)
        foreach ($key in $ix.Entries.Keys) { $entries[$key] = $ix.Entries[$key] }
        foreach ($key in $ix.HitTexts.Keys) { $hitTexts[$key] = $ix.HitTexts[$key] }
        foreach ($hit in $ix.Hits) { $hits.Add($hit) }
        $parsed += $ix.Parsed
        if ($ix.Canceled) { $cancelled = $true; break }
    }
    return [pscustomobject]@{
        Entries = $entries; Hits = $hits; HitTexts = $hitTexts; Parsed = $parsed
        Canceled = $cancelled; IndexPaths = $paths.ToArray(); IndexedFiles = $entries.Count
    }
}

# merges TOP and CUS entries into one model (CUS methods win)
function AxRef-BuildModel($entries, [string]$cusObjectPrefix = '', [string[]]$indexPaths = @(), [bool]$lazyMethods = $false, [string]$activity = 'Building object model') {
    $model = [pscustomobject]@{
        Elems   = (New-Object System.Collections.Generic.List[object])
        ByKey   = @{}
        ByName  = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Methods = (New-Object System.Collections.Generic.List[object])
        IndexPaths = $indexPaths
        CusObjectPrefix = $cusObjectPrefix
    }
    $cusKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($cusObjectPrefix) {
        foreach ($e in $entries.Values) {
            if ($e.Layer -eq 'cus') { [void]$cusKeys.Add(($e.Type + '|' + $e.Name)) }
        }
    }
    $topPrefixWithoutCus = New-Object System.Collections.Generic.List[string]
    $act = $activity
    $modelTimer = [System.Diagnostics.Stopwatch]::StartNew()
    $done = 0; $all = $entries.Count
    foreach ($layer in @('top', 'cus')) {
        foreach ($e in $entries.Values) {
            if ($e.Layer -ne $layer) { continue }
            $key = ($e.Type + '|' + $e.Name).ToLowerInvariant()
            if ($layer -eq 'top' -and $cusObjectPrefix -and $e.Name.StartsWith($cusObjectPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                if ($cusKeys.Contains(($e.Type + '|' + $e.Name))) { continue }
                $topPrefixWithoutCus.Add($e.Type + '\' + $e.Name)
            }
            $done++
            if (($done % 500) -eq 0) {
                $pct = [int](100 * $done / [Math]::Max(1, $all))
                $status = AxRef-FormatProgressStatus ('{0} / {1}' -f $done, $all) $done $all $modelTimer
                Write-Progress -Activity $act -Status $status -PercentComplete $pct
            }
            $el = $model.ByKey[$key]
            if (-not $el) {
                $el = [pscustomobject]@{
                    Key = $key; Type = $e.Type; Name = $e.Name; TopPath = $null; CusPath = $null
                    TopRel = $null; CusRel = $null
                    DeclRefs = ','; DeclRefsLayer = $null
                    Methods = @{}; MethodsByName = @{}; Noise = $script:AxRefNoise.Contains($e.Name)
                    SourcesLoaded = (-not $lazyMethods)
                }
                $model.ByKey[$key] = $el
                $model.Elems.Add($el)
                if ($model.ByName.ContainsKey($e.Name)) { $model.ByName[$e.Name].Add($el) }
                else {
                    $lst = New-Object System.Collections.Generic.List[object]
                    $lst.Add($el)
                    $model.ByName[$e.Name] = $lst
                }
            }
            if ($layer -eq 'top') { $el.TopPath = $e.Path; $el.TopRel = $e.Rel }
            else { $el.CusPath = $e.Path; $el.CusRel = $e.Rel }
            if ($e.DeclRefs.Length -gt 1) { $el.DeclRefs = $e.DeclRefs; $el.DeclRefsLayer = $layer }
            if ($lazyMethods) { continue }
            foreach ($m in $e.Methods) {
                $mk = AxRef-MKey $m.Owner $m.Name
                $mo = $el.Methods[$mk]
                if ($mo) { $mo.Calls = $m.Calls; $mo.Refs = $m.Refs; $mo.SourceLayer = $layer }
                else {
                    $mo = [pscustomobject]@{ Elem = $el; Owner = $m.Owner; Name = $m.Name; Key = $mk; Calls = $m.Calls; Refs = $m.Refs; SourceLayer = $layer }
                    $el.Methods[$mk] = $mo
                    $methodName = $m.Name.ToLowerInvariant()
                    if (-not $el.MethodsByName.ContainsKey($methodName)) {
                        $el.MethodsByName[$methodName] = New-Object System.Collections.Generic.List[object]
                    }
                    $el.MethodsByName[$methodName].Add($mo)
                    $model.Methods.Add($mo)
                }
            }
        }
    }
    Write-Progress -Activity $act -Completed
    if ($topPrefixWithoutCus.Count -gt 0) {
        Write-Warning ("CUS object prefix '{0}' matched TOP object(s) without a CUS counterpart; kept their existing TOP behavior: {1}" -f $cusObjectPrefix, (($topPrefixWithoutCus | Sort-Object -Unique) -join ', '))
    }
    return $model
}

function AxRef-BuildNameModel([string]$topRoot, [string]$cusRoot, [string]$cusObjectPrefix = '', [string[]]$nameFilters = @()) {
    $entries = @{}
    foreach ($pair in @(@('top', $topRoot), @('cus', $cusRoot))) {
        $layer = $pair[0]
        $root = $pair[1]
        foreach ($fi in ([System.IO.DirectoryInfo]::new($root)).EnumerateFiles('*.xpo', [System.IO.SearchOption]::AllDirectories)) {
            $rel = $fi.FullName.Substring($root.Length).TrimStart('\', '/')
            $relDir = [System.IO.Path]::GetDirectoryName($rel)
            if ($null -eq $relDir) { $relDir = '' }
            $name = [System.IO.Path]::GetFileNameWithoutExtension($fi.Name)
            $kind = ''

            $reader = [System.IO.StreamReader]::new($fi.FullName, $true)
            try {
                while ($true) {
                    $line = $reader.ReadLine()
                    if ($null -eq $line) { break }
                    $header = $script:AxRefHeadRx.Match($line)
                    if ($header.Success) {
                        $kind = $header.Groups['k'].Value
                        $name = $header.Groups['n'].Value
                        break
                    }
                    if ($line -match '^[ \t]*(SOURCE|PROPERTIES)\b') { break }
                }
            }
            finally { $reader.Dispose() }

            if ($nameFilters.Count -gt 0) {
                $matched = $false
                foreach ($fragment in $nameFilters) {
                    if ($name.IndexOf($fragment, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                        $matched = $true
                        break
                    }
                }
                if (-not $matched) { continue }
            }

            $entry = [pscustomobject]@{
                Layer = $layer; Rel = $rel; Path = $fi.FullName
                Type = (AxRef-ResolveType $relDir $kind); Name = $name
                DeclRefs = ','; Methods = (New-Object System.Collections.Generic.List[object])
            }
            $entries[($layer + '|' + $rel)] = $entry
        }
    }

    $activity = 'Building object model'
    if ($nameFilters.Count -gt 0) { $activity = 'Pairing matching objects' }
    $model = AxRef-BuildModel $entries $cusObjectPrefix @() $true $activity
    return [pscustomobject]@{ Entries = $entries; Model = $model }
}

function AxRef-LoadElementMethods($model, $el) {
    if ($el.SourcesLoaded) { return }

    foreach ($source in @(@('top', $el.TopPath, $el.TopRel, 0), @('cus', $el.CusPath, $el.CusRel, 1))) {
        if (-not $source[1]) { continue }
        if ($model.IndexPaths.Count -gt 0) {
            $methods = New-Object System.Collections.Generic.List[object]
            $db = AxRef-SqliteOpen $model.IndexPaths[$source[3]]
            $stmt = [IntPtr]::Zero
            try {
                $stmt = AxRef-SqlitePrepare $db 'SELECT owner,name,calls,refs FROM Methods WHERE layer=?1 AND rel=?2'
                AxRef-SqliteBindText $stmt 1 $source[0]
                AxRef-SqliteBindText $stmt 2 $source[2]
                while (($rc = [AxRefSqliteNative]::Step($stmt)) -eq 100) {
                    $methods.Add([pscustomobject]@{
                        Owner = (AxRef-SqliteColumnText $stmt 0); Name = (AxRef-SqliteColumnText $stmt 1)
                        Calls = (AxRef-SqliteColumnText $stmt 2); Refs = (AxRef-SqliteColumnText $stmt 3)
                    })
                }
                if ($rc -ne 101) { throw "SQLite method lookup failed with code $rc" }
            }
            finally {
                if ($stmt -ne [IntPtr]::Zero) { [void][AxRefSqliteNative]::Finalize($stmt) }
                [void][AxRefSqliteNative]::Close($db)
            }
        }
        else {
            $text = [System.IO.File]::ReadAllText($source[1])
            $parsed = AxRef-ParseText $text $el.Type ([System.IO.Path]::GetFileName($source[1]))
            $methods = $parsed.Methods
            if ($parsed.DeclRefs.Length -gt 1) {
                $el.DeclRefs = $parsed.DeclRefs
                $el.DeclRefsLayer = $source[0]
            }
        }
        foreach ($m in $methods) {
            $mk = AxRef-MKey $m.Owner $m.Name
            $mo = $el.Methods[$mk]
            if ($mo) {
                $mo.Calls = $m.Calls
                $mo.Refs = $m.Refs
                $mo.SourceLayer = $source[0]
            }
            else {
                $mo = [pscustomobject]@{
                    Elem = $el; Owner = $m.Owner; Name = $m.Name; Key = $mk
                    Calls = $m.Calls; Refs = $m.Refs; SourceLayer = $source[0]
                }
                $el.Methods[$mk] = $mo
                $methodName = $m.Name.ToLowerInvariant()
                if (-not $el.MethodsByName.ContainsKey($methodName)) {
                    $el.MethodsByName[$methodName] = New-Object System.Collections.Generic.List[object]
                }
                $el.MethodsByName[$methodName].Add($mo)
                $model.Methods.Add($mo)
            }
        }
    }
    $el.SourcesLoaded = $true
}

# ===========================================================================
#  keyword hits -> methods / elements
# ===========================================================================
function AxRef-FindHits($model, $entries, [string[]]$keywords, $hitTexts, [string]$cusObjectPrefix = '') {
    $hitMethods = New-Object System.Collections.Generic.List[object]
    $hitElems   = New-Object System.Collections.Generic.List[object]
    $seen = New-Object System.Collections.Generic.HashSet[string]

    $act = 'Locating keyword matches'
    $n = 0; $cnt = $entries.Count
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $lastUi = -1000
    foreach ($e in $entries) {
        $n++
        if (($sw.ElapsedMilliseconds - $lastUi) -ge 300 -or $n -eq $cnt) {
            $lastUi = $sw.ElapsedMilliseconds
            $pct = [Math]::Min(100, [Math]::Max(0, [int](100 * $n / [Math]::Max(1, $cnt))))
            Write-Progress -Activity $act -Status ('{0} / {1}   {2}' -f $n, $cnt, $e.Name) -PercentComplete $pct
        }
        $el = $model.ByKey[($e.Type + '|' + $e.Name).ToLowerInvariant()]
        if (-not $el) { continue }
        if ($e.Layer -eq 'top' -and $el.CusPath -and $cusObjectPrefix -and $e.Name.StartsWith($cusObjectPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        AxRef-LoadElementMethods $model $el
        $ck = $e.Layer + '|' + $e.Rel
        if ($hitTexts.ContainsKey($ck)) { $text = $hitTexts[$ck] }
        else { $text = [System.IO.File]::ReadAllText($e.Path) }
        $withOwner = ($e.Type -eq 'Forms' -or $e.Type -eq 'Reports')

        foreach ($s in (AxRef-GetSources $text $withOwner)) {
            $found = $false
            foreach ($k in $keywords) {
                if ($s.Code.IndexOf($k, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $found = $true; break }
            }
            if (-not $found) { continue }
            $mo = $el.Methods[(AxRef-MKey $s.Owner $s.Name)]
            if ($mo) { if ($seen.Add($el.Key + '|' + $mo.Key)) { $hitMethods.Add($mo) } }
            else     { if ($seen.Add($el.Key + '|')) { $hitElems.Add($el) } }
        }

        # keyword outside any method (properties, fields, declaration of a table...)
        $rest = $script:AxRefSrcRx.Replace($text, '')
        foreach ($k in $keywords) {
            if ($rest.IndexOf($k, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                if ($seen.Add($el.Key + '|')) { $hitElems.Add($el) }
                break
            }
        }
    }
    Write-Progress -Activity $act -Completed
    return [pscustomobject]@{ Methods = $hitMethods; Elems = $hitElems }
}

function AxRef-Include($sel, $roles, $el, [string]$role, $includedTypes) {
    if (-not $includedTypes.Contains($el.Type)) { return }
    if (-not $sel.ContainsKey($el.Key)) {
        $sel[$el.Key] = $el
        $roles[$el.Key] = New-Object System.Collections.Generic.List[string]
    }
    if (-not $roles[$el.Key].Contains($role)) { $roles[$el.Key].Add($role) }
}

# ===========================================================================
#  caller / called expansion
# ===========================================================================

# frontier items: [pscustomobject]@{ Elem; Method }  (Method $null = whole element)
function AxRef-FindCallers($model, $frontier) {
    $res  = New-Object System.Collections.Generic.List[object]
    $seen = New-Object System.Collections.Generic.HashSet[string]
    $byName = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $elemOnly = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($f in $frontier) {
        if ($null -ne $f.Method) {
            $ln = $f.Method.Name
            if (-not $byName.ContainsKey($ln)) { $byName[$ln] = New-Object System.Collections.Generic.List[object] }
            $byName[$ln].Add($f)
        }
        elseif (-not $f.Elem.Noise) { [void]$elemOnly.Add($f.Elem.Name) }
    }

    foreach ($indexPath in $model.IndexPaths) {
      $db = AxRef-SqliteOpen $indexPath
      $statement = [IntPtr]::Zero
      try {
        $statement = AxRef-SqlitePrepare $db 'SELECT e.source_layer,f.type,f.name,e.source_owner,e.source_method
FROM Edges e JOIN Files f ON f.layer=e.source_layer AND f.rel=e.source_rel
WHERE e.target=?1 COLLATE NOCASE AND e.kind=?2'

        foreach ($methodName in $byName.Keys) {
            $candidates = AxRef-SqliteReadEdgeSources $statement $methodName 'call'
            foreach ($source in $candidates) {
                $elemKey = ($source.Type + '|' + $source.Name).ToLowerInvariant()
                $elem = $model.ByKey[$elemKey]
                if (-not $elem) { continue }
                AxRef-LoadElementMethods $model $elem
                $methodKey = AxRef-MKey $source.Owner $source.Method
                $x = $elem.Methods[$methodKey]
                if (-not $x -or $x.SourceLayer -ne $source.Layer) { continue }
                foreach ($f in $byName[$methodName]) {
                    if ([object]::ReferenceEquals($x, $f.Method)) { continue }
                    $ok = [object]::ReferenceEquals($x.Elem, $f.Elem)
                    if (-not $ok -and -not $f.Elem.Noise) {
                        $probe = ',' + $f.Elem.Name + ','
                        $ok = ($x.Refs.Contains($probe) -or $x.Elem.DeclRefs.Contains($probe))
                    }
                    if ($ok -and $seen.Add($x.Elem.Key + '|' + $x.Key)) {
                        $res.Add([pscustomobject]@{ Elem = $x.Elem; Method = $x })
                    }
                }
            }
        }

        foreach ($elementName in $elemOnly) {
            $methodCandidates = AxRef-SqliteReadEdgeSources $statement $elementName 'ref'
            foreach ($source in $methodCandidates) {
                $elemKey = ($source.Type + '|' + $source.Name).ToLowerInvariant()
                $elem = $model.ByKey[$elemKey]
                if (-not $elem) { continue }
                AxRef-LoadElementMethods $model $elem
                $methodKey = AxRef-MKey $source.Owner $source.Method
                $x = $elem.Methods[$methodKey]
                if ($x -and $x.SourceLayer -eq $source.Layer -and $seen.Add($x.Elem.Key + '|' + $x.Key)) {
                    $res.Add([pscustomobject]@{ Elem = $x.Elem; Method = $x })
                }
            }

            $elementCandidates = AxRef-SqliteReadEdgeSources $statement $elementName 'decl'
            foreach ($source in $elementCandidates) {
                $elemKey = ($source.Type + '|' + $source.Name).ToLowerInvariant()
                $elem = $model.ByKey[$elemKey]
                if (-not $elem -or $elem.DeclRefsLayer -ne $source.Layer) { continue }
                if ($seen.Add($elem.Key + '|')) {
                    $res.Add([pscustomobject]@{ Elem = $elem; Method = $null })
                }
            }
        }
      }
      finally {
        if ($statement -ne [IntPtr]::Zero) { [void][AxRefSqliteNative]::Finalize($statement) }
        [void][AxRefSqliteNative]::Close($db)
      }
    }
    return , $res
}

function AxRef-ExpandCalled($model, $seeds, [int]$depth, $sel, $roles, [int]$maxObjects, $includedTypes) {
    if ($depth -le 0) { return }
    $seen = New-Object System.Collections.Generic.HashSet[string]
    $frontier = New-Object System.Collections.Generic.List[object]
    foreach ($s in $seeds) {
        if ($null -ne $s.Method -and $seen.Add($s.Elem.Key + '|' + $s.Method.Key)) { $frontier.Add($s) }
    }

    for ($lvl = 1; $lvl -le $depth; $lvl++) {
        if ($frontier.Count -eq 0) { break }
        Write-Host ("Called level {0}: following {1} methods ..." -f $lvl, $frontier.Count)
        $next = New-Object System.Collections.Generic.List[object]

        foreach ($f in $frontier) {
            $m = $f.Method

            # objects referenced by this method
            foreach ($tok in $m.Refs.Split(',')) {
                if ($tok.Length -eq 0 -or -not $model.ByName.ContainsKey($tok)) { continue }
                foreach ($r in $model.ByName[$tok]) {
                    if ($r.Noise -or [object]::ReferenceEquals($r, $f.Elem)) { continue }
                    if (-not $includedTypes.Contains($r.Type)) { continue }
                    AxRef-LoadElementMethods $model $r
                    if ($sel.Count -ge $maxObjects -and -not $sel.ContainsKey($r.Key)) {
                        Write-Warning "Object limit ($maxObjects) reached while following 'called' links."
                        return
                    }
                    AxRef-Include $sel $roles $r ('called L' + $lvl) $includedTypes

                    # specific methods of that object that this method calls
                    $matched = $false
                    foreach ($callName in $m.Calls.Split(',')) {
                        if (-not $callName -or -not $r.MethodsByName.ContainsKey($callName)) { continue }
                        foreach ($rm in $r.MethodsByName[$callName]) {
                            $matched = $true
                            if ($seen.Add($r.Key + '|' + $rm.Key)) { $next.Add([pscustomobject]@{ Elem = $r; Method = $rm }) }
                        }
                    }
                    # a class that is only instantiated: follow its constructor
                    if (-not $matched -and $r.Type -eq 'Classes') {
                        $ctor = $r.Methods['new']
                        if ($ctor -and $seen.Add($r.Key + '|' + $ctor.Key)) { $next.Add([pscustomobject]@{ Elem = $r; Method = $ctor }) }
                    }
                }
            }

            # other methods of the same object that this method calls
            foreach ($callName in $m.Calls.Split(',')) {
                if (-not $callName -or -not $f.Elem.MethodsByName.ContainsKey($callName)) { continue }
                foreach ($sm in $f.Elem.MethodsByName[$callName]) {
                    if ([object]::ReferenceEquals($sm, $m)) { continue }
                    if ($seen.Add($f.Elem.Key + '|' + $sm.Key)) {
                        $next.Add([pscustomobject]@{ Elem = $f.Elem; Method = $sm })
                    }
                }
            }
        }
        $frontier = $next
    }
}

# ===========================================================================
#  sanitizing
# ===========================================================================
function AxRef-Sanitize([string]$text, [string]$type, [string]$name, [string]$label) {
    $withOwner = ($type -eq 'Forms' -or $type -eq 'Reports')
    $items = New-Object System.Collections.Generic.List[object]

    foreach ($s in (AxRef-GetSources $text $withOwner)) {
        $code = AxRef-Tidy (AxRef-Strip $s.Code $false)
        $items.Add([pscustomobject]@{ Index = $s.Index; Kind = 'code'; Owner = $s.Owner; Text = $code })
    }

    if ($type -ne 'Classes') {
        foreach ($pm in $script:AxRefPropRx.Matches($text)) {
            $prev = $pm.Groups['prev'].Value.Trim()
            $kind = ($prev -split '\s+')[0]
            $depth = [Math]::Max(0, [int](($pm.Groups['ind'].Value.Length - 4) / 2))
            $pname = ''
            $kv = New-Object System.Collections.Generic.List[string]
            foreach ($pl in ($pm.Groups['b'].Value -split "\r?\n")) {
                if ($pl -match '^\s*(\w+)\s+#(.*)$') {
                    $k = $Matches[1]; $v = $Matches[2].Trim()
                    if ($k -ieq 'Name') { $pname = $v }
                    elseif ($v.Length -gt 0 -and $script:AxRefKeep.Contains($k.ToLower())) { $kv.Add($k + '=' + $v) }
                }
            }
            if ($pname) {
                $line = ('  ' * $depth) + $kind.ToLower() + ' ' + $pname
                if ($kv.Count -gt 0) { $line += '  [' + ($kv -join ', ') + ']' }
                $items.Add([pscustomobject]@{ Index = $pm.Index; Kind = 'prop'; Owner = ''; Text = $line })
            }
        }
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("// $type : $name  [$label]")
    $prevKind = ''
    $lastOwner = ''
    foreach ($it in ($items | Sort-Object Index)) {
        if ($it.Kind -eq 'prop') {
            if ($prevKind -eq 'code') { [void]$sb.AppendLine('') }
            [void]$sb.AppendLine($it.Text)
        }
        else {
            if ($it.Text.Length -eq 0) { continue }
            [void]$sb.AppendLine('')
            if ($withOwner -and $it.Owner -and $it.Owner -ne $name -and $it.Owner -ne $lastOwner) {
                [void]$sb.AppendLine('// [' + $it.Owner + ']')
                $lastOwner = $it.Owner
            }
            [void]$sb.AppendLine($it.Text)
        }
        $prevKind = $it.Kind
    }
    return $sb.ToString()
}

# ===========================================================================
#  project XPO (format is learned from a sample project exported from AX)
# ===========================================================================
function AxRef-WalkNodes($node, $model, $acc) {
    foreach ($c in $node.Children) {
        $name = ''
        foreach ($h in $c.Header) {
            if ($h -match '^\s*NAME\s+#(.+?)\s*$') { $name = $Matches[1]; break }
        }
        $hdr = New-Object System.Collections.Generic.List[string]
        foreach ($h in $c.Header) {
            $x = $h -replace '^(\s*UTILOBJECTID\s+)\d+', '${1}0'
            if ($name) { $x = $x -replace ('(?i)#' + [regex]::Escape($name) + '\s*$'), '#{{NAME}}' }
            $hdr.Add($x)
        }
        if ($c.Children.Count -gt 0) {
            if (-not $acc.Group) { $acc.Group = $hdr.ToArray() }
            AxRef-WalkNodes $c $model $acc
        }
        elseif ($name -and $model.ByName.ContainsKey($name)) {
            $t = $model.ByName[$name][0].Type
            if (-not $acc.Leaf.ContainsKey($t)) { $acc.Leaf[$t] = $hdr.ToArray() }
        }
        else { $acc.Unmatched.Add($name) }
    }
}

function AxRef-LearnTemplate([string]$samplePath, $model) {
    $bytes = [System.IO.File]::ReadAllBytes($samplePath)
    $enc = 'ansi'
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { $enc = 'utf16le' }
    elseif ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $enc = 'utf8bom' }

    $lines = [System.IO.File]::ReadAllText($samplePath) -split "\r?\n"
    $first = -1; $last = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $t = $lines[$i].Trim()
        if ($t -eq 'BEGINNODE' -and $first -lt 0) { $first = $i }
        if ($t -eq 'ENDNODE') { $last = $i }
    }
    if ($first -lt 0 -or $last -lt 0) { Write-Warning 'No BEGINNODE/ENDNODE found in the sample: is it a project xpo?'; return $null }

    $prefix = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $first; $i++) { $prefix.Add($lines[$i]) }
    $suffix = New-Object System.Collections.Generic.List[string]
    for ($i = $last + 1; $i -lt $lines.Count; $i++) { $suffix.Add($lines[$i]) }

    $pname = ''
    foreach ($l in $prefix) { if ($l -match '^\s*PROJECT\s+#(\S+)') { $pname = $Matches[1]; break } }
    $guidRx = '\{[0-9A-Fa-f]{8}(-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}'
    $norm = {
        param($arr)
        $o = New-Object System.Collections.Generic.List[string]
        foreach ($l in $arr) {
            $x = $l -replace $guidRx, '{{GUID}}'
            if ($pname) { $x = $x -replace ('\b' + [regex]::Escape($pname) + '\b'), '{{PROJECT}}' }
            $o.Add($x)
        }
        return , $o.ToArray()
    }
    $prefixN = & $norm $prefix
    $suffixN = & $norm $suffix

    # node tree
    $root = [pscustomobject]@{ Header = (New-Object System.Collections.Generic.List[string]); Children = (New-Object System.Collections.Generic.List[object]) }
    $stack = New-Object System.Collections.Stack
    $stack.Push($root)
    for ($i = $first; $i -le $last; $i++) {
        $t = $lines[$i].Trim()
        if ($t -eq 'BEGINNODE') {
            $n = [pscustomobject]@{ Header = (New-Object System.Collections.Generic.List[string]); Children = (New-Object System.Collections.Generic.List[object]) }
            $stack.Peek().Children.Add($n)
            $stack.Push($n)
        }
        elseif ($t -eq 'ENDNODE') { [void]$stack.Pop() }
        else {
            $cur = $stack.Peek()
            if ($cur.Children.Count -eq 0) { $cur.Header.Add($lines[$i]) }
        }
    }

    $acc = @{ Group = $null; Leaf = @{}; Unmatched = (New-Object System.Collections.Generic.List[string]) }
    AxRef-WalkNodes $root $model $acc

    if ($acc.Leaf.Count -eq 0) {
        Write-Warning 'No object nodes from your top/cus folders were found in the sample.'
        return $null
    }
    if ($acc.Unmatched.Count -gt 0) {
        Write-Warning ('Sample objects not found in your top/cus folders (skipped): ' + ($acc.Unmatched -join ', '))
    }

    $indent = ($lines[$first] -replace '\S.*$', '')
    $tpl = [pscustomobject]@{
        Encoding = $enc; Indent = $indent; Prefix = $prefixN; Suffix = $suffixN
        Leaf = $acc.Leaf
    }
    New-Item -ItemType Directory -Force -Path $script:AxRefDir | Out-Null
    $tpl | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path $script:AxRefDir 'project-template.json') -Encoding UTF8
    Write-Host ('Project template saved. Object types learned: ' + (($acc.Leaf.Keys | Sort-Object) -join ', '))
    return (Get-Content -Raw -Path (Join-Path $script:AxRefDir 'project-template.json') | ConvertFrom-Json)
}

function AxRef-LoadTemplate {
    $p = Join-Path $script:AxRefDir 'project-template.json'
    if (Test-Path $p) { return (Get-Content -Raw -Path $p | ConvertFrom-Json) }
    return $null
}

function AxRef-WriteProject($tpl, [string]$projectName, $elements, [string]$path) {
    $guid = '{' + [guid]::NewGuid().ToString().ToUpper() + '}'
    $ind = ''
    if ($tpl.Indent) { $ind = [string]$tpl.Indent }
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($l in @($tpl.Prefix)) { $lines.Add($l.Replace('{{PROJECT}}', $projectName).Replace('{{GUID}}', $guid)) }

    # one flat list, same types next to each other (classes, then forms, then tables, ...)
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($el in ($elements | Sort-Object Type, Name)) {
        $lt = $tpl.Leaf.PSObject.Properties[$el.Type]
        if (-not $lt) { $missing.Add($el.Type); continue }
        $lines.Add($ind + 'BEGINNODE')
        foreach ($h in @($lt.Value)) { $lines.Add($h.Replace('{{NAME}}', $el.Name)) }
        $lines.Add($ind + 'ENDNODE')
    }

    foreach ($l in @($tpl.Suffix)) { $lines.Add($l.Replace('{{PROJECT}}', $projectName).Replace('{{GUID}}', $guid)) }

    $enc = switch ($tpl.Encoding) {
        'utf16le' { New-Object System.Text.UnicodeEncoding($false, $true) }
        'utf8bom' { New-Object System.Text.UTF8Encoding($true) }
        default   { [System.Text.Encoding]::Default }
    }
    [System.IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), $enc)
    return , $missing
}

function AxRef-SelectProjectObjects($elements) {
    $selected = @{}
    foreach ($el in $elements) { $selected[$el.Key] = $true }
    $groups = @($elements | Group-Object Type | Sort-Object Name)
    Write-Host ''
    Write-Host 'Choose which extracted objects to include in the project XPO.'
    Write-Host 'All extracted objects start checked. Enter object numbers to toggle them; use all/none for a type.'
    Write-Host 'Press Enter to move to the next type, or done to finish selection.'
    foreach ($group in $groups) {
        $items = @($group.Group | Sort-Object Name)
        while ($true) {
            Write-Host ''
            Write-Host ("{0} ({1} objects)" -f $group.Name, $items.Count)
            for ($i = 0; $i -lt $items.Count; $i++) {
                $mark = '[ ]'
                if ($selected.ContainsKey($items[$i].Key)) { $mark = '[x]' }
                Write-Host ("  {0,3}. {1} {2}" -f ($i + 1), $mark, $items[$i].Name)
            }
            $answer = Read-Host 'Toggle number(s), all, none, Enter for next type, or done'
            if ([string]::IsNullOrWhiteSpace($answer)) { break }
            if ($answer.Trim() -match '^(done|finish)$') { break }
            if ($answer.Trim() -match '^(all|a)$') {
                foreach ($item in $items) { $selected[$item.Key] = $true }
                continue
            }
            if ($answer.Trim() -match '^(none|n)$') {
                foreach ($item in $items) { [void]$selected.Remove($item.Key) }
                continue
            }
            $valid = $true
            foreach ($token in ($answer -split '[,;\s]+')) {
                if (-not $token) { continue }
                $number = 0
                if (-not [int]::TryParse($token, [ref]$number) -or $number -lt 1 -or $number -gt $items.Count) {
                    Write-Warning ("'{0}' is not a valid object number for this type." -f $token)
                    $valid = $false
                    break
                }
                $key = $items[$number - 1].Key
                if ($selected.ContainsKey($key)) { [void]$selected.Remove($key) }
                else { $selected[$key] = $true }
            }
            if (-not $valid) { continue }
        }
        if ($answer -and $answer.Trim() -match '^(done|finish)$') { break }
    }
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($el in $elements) { if ($selected.ContainsKey($el.Key)) { $result.Add($el) } }
    return , $result.ToArray()
}

# ===========================================================================
#  AGENTS.md / MANIFEST.md
# ===========================================================================
function AxRef-WriteDocs([string]$out, $info, $sel, $roles, $fileMap) {
    $kw = ($info.Keywords | ForEach-Object { '`' + $_ + '`' }) -join ', '
    $nameFilters = ($info.ObjectNameContains | ForEach-Object { '`' + $_ + '`' }) -join ', '
    if (-not $nameFilters) { $nameFilters = '(none)' }
    $cusObjectPrefix = '(none)'
    if ($info.CusObjectPrefix) { $cusObjectPrefix = '`' + $info.CusObjectPrefix + '`' }
    $manifestRows = @{}
    $manifestPath = Join-Path $out 'MANIFEST.md'
    if (Test-Path $manifestPath) {
        foreach ($line in [System.IO.File]::ReadLines($manifestPath)) {
            if (-not $line.StartsWith('|')) { continue }
            $fields = $line.Trim().Trim('|').Split('|')
            if ($fields.Count -lt 4) { continue }
            $type = $fields[0].Trim()
            $name = $fields[1].Trim()
            if (-not $type -or $type -eq 'Type' -or $type -match '^-+$') { continue }
            $manifestRows[($type + '|' + $name).ToLowerInvariant()] = [pscustomobject]@{
                Type = $type; Name = $name; Files = $fields[2].Trim(); Roles = $fields[3].Trim()
            }
        }
    }

    # ---- manifest
    $mf = New-Object System.Text.StringBuilder
    [void]$mf.AppendLine('# Manifest')
    [void]$mf.AppendLine('')
    [void]$mf.AppendLine("Keywords: $kw  ")
    [void]$mf.AppendLine("Object-name fragments: $nameFilters  ")
    [void]$mf.AppendLine("CUS-only object prefix: $cusObjectPrefix  ")
    [void]$mf.AppendLine("Caller depth: $($info.CallerDepth), called depth: $($info.CalledDepth)  ")
    [void]$mf.AppendLine("Generated: $($info.When)")
    [void]$mf.AppendLine('')
    [void]$mf.AppendLine('Roles: `match` = keyword found in the object, `target` = object name contains a requested name fragment, `caller Ln` = n levels up (L1 = the method containing the keyword), `called Ln` = n levels down.')
    [void]$mf.AppendLine('')
    [void]$mf.AppendLine('| Type | Object | Files | Roles |')
    [void]$mf.AppendLine('|---|---|---|---|')
    foreach ($el in ($sel.Values | Sort-Object Type, Name)) {
        $files = ($fileMap[$el.Key] -join '<br>')
        $r = ($roles[$el.Key] -join '; ')
        $manifestRows[$el.Key] = [pscustomobject]@{
            Type = $el.Type; Name = $el.Name; Files = $files; Roles = $r
        }
    }
    foreach ($row in ($manifestRows.Values | Sort-Object Type, Name)) {
        [void]$mf.AppendLine("| $($row.Type) | $($row.Name) | $($row.Files) | $($row.Roles) |")
    }
    [System.IO.File]::WriteAllText((Join-Path $out 'MANIFEST.md'), $mf.ToString(), (New-Object System.Text.UTF8Encoding($false)))

    # ---- agents
    $projText = 'No project xpo was generated for this reference set.'
    if ($info.ProjectFile) {
        $projText = 'The file `' + $info.ProjectFile + '` is an importable AX project that lists every object in this folder, with objects of the same type next to each other. It only references objects by name and type; it contains no code. In the AX project window you can also switch to "Group by type".'
    }

    $doc = @'
# AGENTS.md

This folder is a **sanitized reference set** extracted from a Microsoft Dynamics AX 2012 R3 code base. It exists so an AI assistant (or a developer) can understand a specific area of the system and help fix bugs or build features, without exposing comments, names or other private information.

## What was searched

- Keywords: {{KEYWORDS}}
- Object-name fragments: {{OBJECTNAMEFRAGMENTS}}
- CUS-only object prefix: {{CUSOBJECTPREFIX}}
- Caller depth: {{CALLERDEPTH}}  /  called depth: {{CALLEDDEPTH}}
- Objects included: {{COUNT}} (see `MANIFEST.md` for every object and why it is here)

## Folder layout

The sub folders mirror the AOT:

`Classes`, `Forms`, `Reports`, `Queries`, `Macros`, `Jobs`, `Data Dictionary\Tables`, `Data Dictionary\Maps`, `Data Dictionary\Views`, `Data Dictionary\Extended Data Types`, `Data Dictionary\Base Enums`, `Data Dictionary\Table Collections`, `Data Dictionary\Configuration Keys`, `Data Dictionary\License Codes`, `Menus`, `Menu Items\Display|Output|Action`, `Services`, `Service Groups`, `Security\Roles|Duties|Privileges`.

Each object is one file `<ObjectName>.xpp`.

{{SOURCECOVERAGE}}

## `_top` and `_cus` suffixes

Two sources were used:

- **TOP**: the complete object as the AOT shows it. For standard objects with no customization this is the pure standard (SYS) code. For standard objects that were customized, it is the standard code **with the customizations merged in**.
- **CUS**: only the customizations: new objects, plus for modified objects only the methods and properties that were changed or added.

How to read the file names:

- `Name_top.xpp` + `Name_cus.xpp`: the object exists in both. `_top` is the full object, `_cus` shows just what was customized. If a method is in both, the `_cus` version is the customization.
- `Name.xpp` (no suffix) and the object is only in TOP: standard object, not customized.
- `Name.xpp` (no suffix) and the object is only in CUS: a purely custom object that has no standard version.

## What "sanitized" means

- All comments (`//` and `/* */`) were removed, because they can contain names or other private information.
- XPO metadata (ids, GUIDs, versions, `#` prefixes, layer information, UI properties) was removed. The files are not importable XPO.
- Classes contain declarations and methods only. Other objects contain a short outline (fields, indexes, relations, data sources, controls with the key properties) followed by their methods.
- String literals were kept as they are.

## How the objects were chosen

Static text analysis, so treat it as a good guide, not a guarantee:

- A method is a **keyword match** when the keyword appears in its source (comments included, before they were removed).
- **Callers**: methods that call a matched method (same object, or an object that references the method's object), repeated up to the caller depth.
- **Called**: objects, and the specific methods of those objects, that a matched method uses, repeated up to the called depth. Tables, EDTs and enums stop the chain unless one of their methods is called.
- Calls made through reflection, runtime class names, form control events and framework hooks may be missing. Very common framework objects (Global, Args, Common, Query...) are intentionally not followed.

## Project xpo

{{PROJECT}}

## How development in Dynamics AX 2012 R3 works (short primer)

- **AOT**: the Application Object Tree holds everything: classes, tables, forms, queries, reports, EDTs, base enums, menus, security, services. Developers work in the MorphX IDE and code in **X++** (C#-like, case insensitive, declarations at the top of a method, no `var`, containers are 1-based, `strFmt`, `info/warning/error` write to the infolog).
- **Layers**: code is stored in layers: SYS, SYP, GLS, GLP, FPK, FPP, SLN, SLP, ISV, ISP, VAR, VAP, CUS, CUP, USR, USP. A higher layer overrides the lower one. Customizations are stored as differences, per method and property. Changing a standard object in CUS is called **over-layering**: it works, but it makes upgrades harder, so keep changes small and put new logic in new classes where possible.
- **No extension methods or partial classes** in AX 2012. R2/R3 do support pre/post **event handlers** and **delegates**, which can avoid over-layering.
- **Data access**: `select`, `while select`, `firstOnly`, `forUpdate`, `join`, `exists join`, `update_recordset`, `delete_from`, `insert_recordset`. Table buffers derive from `Common`. Database changes happen inside `ttsBegin` / `ttsCommit` (`ttsAbort` rolls back).
- **Tables**: standard methods `find`, `exist`, `initValue`, `modifiedField`, `validateField`, `validateWrite`, `insert`, `update`, `delete`. Table relations, indexes, field groups and delete actions are metadata, not code.
- **Classes**: `classDeclaration` holds member variables; `new` is the constructor; the usual pattern is a `static construct()` plus `parm` methods. Batch/dialog frameworks: `RunBase`, `RunBaseBatch`, `SysOperation`. Pass data between forms and classes with `Args`.
- **Forms**: form methods, data source methods (`init`, `executeQuery`, `active`, field `modified`), and control methods (`clicked`, `modified`). Their methods are listed in the file with the owner in a `// [Owner]` line.
- **Types**: EDTs (extended data types) carry labels, lengths and relations. Base enums (such as `NoYes`) are accessed as `NoYes::Yes`. Labels look like `@SYS12345`.
- **Macros**: lines starting with `#` in code are macros (`#define`, `#localmacro`, included macro libraries). Those are real X++ and were kept.

## Suggestions for whoever uses this folder

- Prefer the smallest possible change and say which layer and object/method it goes in.
- When proposing code, give the complete method, in X++ 2012 style (no features newer than AX 2012 R3).
- If an object is missing from this folder, say so instead of guessing what it contains.
- For best-practice and coding-standard guidance, refer to Microsoft's [Dynamics AX development best practices](https://learn.microsoft.com/en-us/previous-versions/dynamicsax-2012/developer/best-practices-for-microsoft-dynamics-ax-development) and [X++ coding standards](https://learn.microsoft.com/en-us/previous-versions/dynamicsax-2012/developer/x-coding-standards).

## When asked for help with a feature or bug

- Create or update a root-level `recommendation.md` with the proposed code changes. Show the relevant before and after code, a syntax-highlighted `diff` block, and complete copy/pasteable X++ code.
- Explain the change and recommendation, list possible risks or assumptions, and provide logic checks or test scenarios to validate the behavior.
- Ask whether more context is needed. If an object's behavior or a keyword is unclear, name the specific object or keyword that needs a definition instead of guessing.
- If asked for a technical design document, create a separate root-level `TDD.md`. Keep both `recommendation.md` and `TDD.md` available to Git.
'@

    $doc = $doc.Replace('{{KEYWORDS}}', $kw).Replace('{{OBJECTNAMEFRAGMENTS}}', $nameFilters)
    $doc = $doc.Replace('{{CUSOBJECTPREFIX}}', $cusObjectPrefix)
    $doc = $doc.Replace('{{CALLERDEPTH}}', [string]$info.CallerDepth).Replace('{{CALLEDDEPTH}}', [string]$info.CalledDepth)
    $doc = $doc.Replace('{{COUNT}}', [string]$manifestRows.Count).Replace('{{PROJECT}}', $projText)
    $doc = $doc.Replace('{{SOURCECOVERAGE}}', [string]$info.SourceCoverage)
    [System.IO.File]::WriteAllText((Join-Path $out 'AGENTS.md'), $doc, (New-Object System.Text.UTF8Encoding($false)))

    $gitignore = @'
# Generated X++ reference files. Git omits their folders when they contain no other files.
*.xpp
# Keep recommendation.md, TDD.md, and other Markdown documents trackable.
'@
    [System.IO.File]::WriteAllText((Join-Path $out '.gitignore'), $gitignore, (New-Object System.Text.UTF8Encoding($false)))
}

# ===========================================================================
#  sanitized snapshots
# ===========================================================================
function AxRef-ReadSnapshot([string]$folder, [bool]$allowIncomplete = $false) {
    $pendingPath = Join-Path $folder '.axref-snapshot-pending'
    if (-not $allowIncomplete -and (Test-Path -LiteralPath $pendingPath)) {
        throw "Sanitized snapshot refresh is incomplete. Rerun the same sanitization command to resume: $folder"
    }
    $path = Join-Path $folder '.axref-snapshot.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "Sanitized snapshot metadata not found: $path"
    }
    $snapshot = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
    if ($snapshot.Version -ne 1 -or $snapshot.Layer -notin @('top', 'cus')) {
        throw "Unsupported sanitized snapshot: $path"
    }
    return $snapshot
}

function Export-AxRefSanitizedFolder {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$SourceFolder,
        [Parameter(Mandatory = $true)][string]$OutputFolder,
        [Parameter(Mandatory = $true)][ValidateSet('top', 'cus')][string]$Layer
    )
    $source = (Resolve-Path -LiteralPath $SourceFolder -ErrorAction Stop).ProviderPath
    if ($source.Length -gt [System.IO.Path]::GetPathRoot($source).Length) { $source = $source.TrimEnd('\') }
    if (-not (Test-Path -LiteralPath $source -PathType Container)) { throw "Not a source folder: $source" }
    $output = [System.IO.Path]::GetFullPath($OutputFolder)
    if ($output.Length -gt [System.IO.Path]::GetPathRoot($output).Length) { $output = $output.TrimEnd('\') }
    $sourcePrefix = $source.TrimEnd('\') + '\'
    $outputPrefix = $output.TrimEnd('\') + '\'
    if ($sourcePrefix.StartsWith($outputPrefix, [System.StringComparison]::OrdinalIgnoreCase) -or
        $outputPrefix.StartsWith($sourcePrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'The sanitized output and XPO source folders must not overlap.'
    }
    New-Item -ItemType Directory -Force -Path $output | Out-Null
    $ignorePath = Join-Path $output '.gitignore'
    if (-not (Test-Path -LiteralPath $ignorePath)) {
        [System.IO.File]::WriteAllText($ignorePath, "*.xpp`n.axref-snapshot.json`n.axref-snapshot-pending`n.axref-snapshot-*.tmp`n.axref-snapshot-*.bak`n", (New-Object System.Text.UTF8Encoding($false)))
    }
    $metaPath = Join-Path $output '.axref-snapshot.json'
    $old = @{}
    if (Test-Path -LiteralPath $metaPath) {
        $snapshot = AxRef-ReadSnapshot $output $true
        if ($snapshot.Layer -ne $Layer -or $snapshot.Source -ine $source) {
            throw 'The sanitized folder belongs to a different layer or source folder.'
        }
        foreach ($entry in $snapshot.Entries) { $old[$entry.RelativePath] = $entry }
    }
    $pendingPath = Join-Path $output '.axref-snapshot-pending'
    $pending = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if (Test-Path -LiteralPath $pendingPath) {
        $lines = [System.IO.File]::ReadAllLines($pendingPath)
        if ($lines.Count -eq 0) { throw "Invalid snapshot refresh state: $pendingPath" }
        $owner = $lines[0] | ConvertFrom-Json
        if ($owner.Source -ine $source -or $owner.Layer -ne $Layer) { throw "Snapshot refresh belongs to a different source or layer: $pendingPath" }
        for ($i = 1; $i -lt $lines.Count; $i++) {
            [void]$pending.Add([System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($lines[$i])))
        }
        Write-Warning "Resuming an incomplete sanitized snapshot refresh: $output"
    }
    else {
        $owner = [pscustomobject]@{ Source = $source; Layer = $Layer } | ConvertTo-Json -Compress
        [System.IO.File]::WriteAllText($pendingPath, ($owner + "`n"), (New-Object System.Text.UTF8Encoding($false)))
    }
    $entries = New-Object System.Collections.Generic.List[object]
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $written = 0; $scanned = 0
    $activity = 'Sanitizing ' + $Layer.ToUpperInvariant() + ' XPO files'
    try {
      foreach ($fi in ([System.IO.DirectoryInfo]::new($source)).EnumerateFiles('*.xpo', [System.IO.SearchOption]::AllDirectories)) {
        $scanned++
        if (($scanned % 250) -eq 0) { Write-Progress -Activity $activity -Status ("Scanned {0}; sanitized {1}." -f $scanned, $written) }
        $rel = $fi.FullName.Substring($source.Length).TrimStart('\', '/')
        $cached = $old[$rel]
        if ($cached -and -not $pending.Contains($cached.Output) -and $cached.Ticks -eq $fi.LastWriteTimeUtc.Ticks -and $cached.Length -eq $fi.Length -and
            (Test-Path -LiteralPath (Join-Path $output $cached.Output) -PathType Leaf)) {
            if (-not $seen.Add($cached.Output)) { throw "Duplicate sanitized output: $($cached.Output)" }
            $entries.Add($cached)
            continue
        }
        $text = [System.IO.File]::ReadAllText($fi.FullName)
        $name = [System.IO.Path]::GetFileNameWithoutExtension($fi.Name)
        $kind = ''
        $header = $script:AxRefHeadRx.Match($text)
        if ($header.Success) { $name = $header.Groups['n'].Value; $kind = $header.Groups['k'].Value }
        $relDir = [System.IO.Path]::GetDirectoryName($rel)
        if ($null -eq $relDir) { $relDir = '' }
        $type = AxRef-ResolveType $relDir $kind
        $outputRel = Join-Path $type ($name + '.xpp')
        $target = [System.IO.Path]::GetFullPath((Join-Path $output $outputRel))
        if (-not $target.StartsWith($outputPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Invalid sanitized output path: $outputRel"
        }
        if (-not $seen.Add($outputRel)) { throw "Duplicate sanitized output: $outputRel" }
        if ((Test-Path -LiteralPath $target) -and (-not $cached -or $cached.Output -ine $outputRel) -and -not $pending.Contains($outputRel)) {
            throw "Refusing to overwrite an untracked sanitized file: $target"
        }
        if ($pending.Add($outputRel)) {
            $encoded = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($outputRel))
            [System.IO.File]::AppendAllText($pendingPath, ($encoded + "`n"), (New-Object System.Text.UTF8Encoding($false)))
        }
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $target) | Out-Null
        [System.IO.File]::WriteAllText($target, (AxRef-Sanitize $text $type $name $Layer.ToUpperInvariant()), (New-Object System.Text.UTF8Encoding($false)))
        $entries.Add([pscustomobject]@{
            RelativePath = $rel; Type = $type; Name = $name; Output = $outputRel
            Ticks = $fi.LastWriteTimeUtc.Ticks; Length = $fi.Length
        })
        $written++
      }
    }
    finally {
        Write-Progress -Activity $activity -Completed
    }
    foreach ($entry in $old.Values) {
        if (-not $seen.Contains($entry.Output)) {
            Write-Warning ("Obsolete sanitized file is no longer in the snapshot; remove it manually if not needed: {0}" -f (Join-Path $output $entry.Output))
        }
    }
    $snapshot = [pscustomobject]@{ Version = 1; Layer = $Layer; Source = $source; Entries = @($entries.ToArray()) }
    $tempMeta = Join-Path $output ('.axref-snapshot-' + [guid]::NewGuid().ToString('N') + '.tmp')
    $backupMeta = Join-Path $output ('.axref-snapshot-' + [guid]::NewGuid().ToString('N') + '.bak')
    try {
        [System.IO.File]::WriteAllText($tempMeta, ($snapshot | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
        if (Test-Path -LiteralPath $metaPath) { [System.IO.File]::Replace($tempMeta, $metaPath, $backupMeta) }
        else { [System.IO.File]::Move($tempMeta, $metaPath) }
    }
    finally {
        if (Test-Path -LiteralPath $tempMeta) { Remove-Item -LiteralPath $tempMeta -Force -ErrorAction Stop }
        if (Test-Path -LiteralPath $backupMeta) { Remove-Item -LiteralPath $backupMeta -Force -ErrorAction Stop }
    }
    $agentsPath = Join-Path $output 'AGENTS.md'
    if (-not (Test-Path -LiteralPath $agentsPath)) {
        $agents = @'
# Sanitized AX reference library

These X++ files are sanitized reading copies of Microsoft Dynamics AX 2012 R3 objects, not importable XPOs. Search by object name or code and read only the files needed for the task.

The snapshot may be stale. TOP is the full exported layer; CUS contains customizations. When both are available, compare the TOP view with the CUS changes. Comments and some metadata are removed; object names and string literals remain.

Use the Microsoft guidance on [Dynamics AX development best practices](https://learn.microsoft.com/en-us/previous-versions/dynamicsax-2012/developer/best-practices-for-microsoft-dynamics-ax-development) and [X++ coding standards](https://learn.microsoft.com/en-us/previous-versions/dynamicsax-2012/developer/x-coding-standards).
'@
        [System.IO.File]::WriteAllText($agentsPath, $agents, (New-Object System.Text.UTF8Encoding($false)))
    }
    Remove-Item -LiteralPath $pendingPath -Force -ErrorAction Stop
    Write-Host ("Sanitized {0} {1} files; {2} reused." -f $written, $Layer.ToUpperInvariant(), ($entries.Count - $written))
}

function Set-AxRefSanitizedFolders {
    [CmdletBinding()]
    param([string]$TopFolder, [string]$CusFolder)
    $settingsPath = Join-Path $script:AxRefDir 'sanitized.json'
    $settings = @{ Top = ''; Cus = '' }
    if (Test-Path -LiteralPath $settingsPath) {
        $previous = Get-Content -LiteralPath $settingsPath -Raw | ConvertFrom-Json
        $settings.Top = [string]$previous.Top; $settings.Cus = [string]$previous.Cus
    }
    foreach ($item in @(@('Top', $TopFolder), @('Cus', $CusFolder))) {
        if (-not $PSBoundParameters.ContainsKey($item[0] + 'Folder')) { continue }
        $value = $item[1]
        if ($value) {
            $value = (Resolve-Path -LiteralPath $value -ErrorAction Stop).ProviderPath
            $snapshot = AxRef-ReadSnapshot $value
            if ($snapshot.Layer -ine $item[0]) { throw "The $value snapshot is not the $($item[0]) layer." }
        }
        $settings[$item[0]] = $value
    }
    New-Item -ItemType Directory -Force -Path $script:AxRefDir | Out-Null
    [System.IO.File]::WriteAllText($settingsPath, ($settings | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
}

function AxRef-SelectSnapshotObjects($snapshots, [string[]]$fragments, [string]$cusObjectPrefix) {
    $objects = @{}
    foreach ($layer in @('top', 'cus')) {
        if (-not $snapshots.ContainsKey($layer)) { continue }
        $snapshot = $snapshots[$layer]
        foreach ($entry in $snapshot.Data.Entries) {
            $match = $false
            foreach ($fragment in $fragments) {
                if ($entry.Name.IndexOf($fragment, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $match = $true; break }
            }
            if (-not $match) { continue }
            $key = ($entry.Type + '|' + $entry.Name).ToLowerInvariant()
            $path = [System.IO.Path]::GetFullPath((Join-Path $snapshot.Folder $entry.Output))
            if (-not $path.StartsWith($snapshot.Folder.TrimEnd('\') + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "Invalid snapshot file path: $($entry.Output)"
            }
            if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Sanitized snapshot file missing: $path" }
            if (-not $objects.ContainsKey($key)) {
                $objects[$key] = [pscustomobject]@{
                    Key = $key; Type = $entry.Type; Name = $entry.Name
                    TopPath = $null; CusPath = $null; Methods = @{}
                    Noise = $script:AxRefNoise.Contains($entry.Name)
                }
            }
            if ($layer -eq 'top') { $objects[$key].TopPath = $path } else { $objects[$key].CusPath = $path }
        }
    }
    if ($cusObjectPrefix) {
        foreach ($el in $objects.Values) {
            if ($el.CusPath -and $el.Name.StartsWith($cusObjectPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                $el.TopPath = $null
            }
        }
    }
    return $objects
}

function AxRef-GetSnapshotPath($snapshots, [string]$layer, $el) {
    if (-not $snapshots.ContainsKey($layer)) { return $null }
    foreach ($entry in $snapshots[$layer].Data.Entries) {
        if ($entry.Name -ine $el.Name -or $entry.Type -ine $el.Type) { continue }
        $folder = $snapshots[$layer].Folder.TrimEnd('\')
        $path = [System.IO.Path]::GetFullPath((Join-Path $folder $entry.Output))
        if (-not $path.StartsWith($folder + '\', [System.StringComparison]::OrdinalIgnoreCase)) { throw "Invalid snapshot file path: $($entry.Output)" }
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Sanitized snapshot file missing: $path" }
        return $path
    }
    return $null
}

function AxRef-SnapshotTemplateModel($snapshots) {
    $byName = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($layer in @('top', 'cus')) {
        if (-not $snapshots.ContainsKey($layer)) { continue }
        foreach ($entry in $snapshots[$layer].Data.Entries) {
            if (-not $byName.ContainsKey($entry.Name)) {
                $byName[$entry.Name] = @([pscustomobject]@{ Type = $entry.Type })
            }
        }
    }
    return [pscustomobject]@{ ByName = $byName }
}

# ===========================================================================
#  main
# ===========================================================================
function Export-AxReference {
    [CmdletBinding()]
    param(
        [string]$TopFolder,
        [string]$CusFolder,
        [string[]]$Keyword,
        [string[]]$ObjectNameContains,
        [string]$CusObjectPrefix,
        [switch]$BuildIndex,
        [int]$CallerDepth = -1,
        [int]$CalledDepth = -1,
        [int]$MaxObjects = 400,
        [switch]$Project,
        [string]$ProjectName,
        [string]$ProjectSample,
        [switch]$RebuildIndex,
        [switch]$RebuildTopIndex,
        [switch]$RebuildCusIndex,
        [string]$SanitizedTopFolder,
        [string]$SanitizedCusFolder,
        [switch]$SanitizeTop,
        [switch]$SanitizeCus,
        [switch]$UseXpoSanitization
    )

    $cwd = (Get-Location).Path
    $lastFile = Join-Path $script:AxRefDir 'last.json'
    $last = $null
    if (Test-Path $lastFile) { try { $last = Get-Content -Raw $lastFile | ConvertFrom-Json } catch { $last = $null } }
    $defTop = 'top'; $defCus = 'cus'
    if ($last) { $defTop = $last.Top; $defCus = $last.Cus }

    if ($PSBoundParameters.Count -eq 0) {
        $action = AxRef-Ask 'Action: extract, sanitize-top, sanitize-cus, sanitize-both, or configure-sanitized' 'extract'
        switch ($action.ToLowerInvariant()) {
            'extract' { }
            'sanitize-top' { $SanitizeTop = $true }
            'sanitize-cus' { $SanitizeCus = $true }
            'sanitize-both' { $SanitizeTop = $true; $SanitizeCus = $true }
            'configure-sanitized' {
                $settingsPath = Join-Path $script:AxRefDir 'sanitized.json'
                $previous = $null
                if (Test-Path -LiteralPath $settingsPath) { $previous = Get-Content -LiteralPath $settingsPath -Raw | ConvertFrom-Json }
                $topDefault = ''; $cusDefault = ''
                if ($previous) { $topDefault = [string]$previous.Top; $cusDefault = [string]$previous.Cus }
                $topSetting = AxRef-Ask 'Sanitized TOP folder (enter - to clear)' $topDefault
                $cusSetting = AxRef-Ask 'Sanitized CUS folder (enter - to clear)' $cusDefault
                if ($topSetting -eq '-') { $topSetting = '' }
                if ($cusSetting -eq '-') { $cusSetting = '' }
                Set-AxRefSanitizedFolders -TopFolder $topSetting -CusFolder $cusSetting
                return
            }
            default { throw "Unknown action: $action" }
        }
    }

    if (-not $TopFolder) {
        if ($SanitizeCus -and -not $SanitizeTop) { $TopFolder = $defTop }
        else { $TopFolder = AxRef-Ask 'Top folder name (top layer, with or without customizations)' $defTop }
    }
    if (-not $CusFolder) {
        if ($SanitizeTop -and -not $SanitizeCus) { $CusFolder = $defCus }
        else { $CusFolder = AxRef-Ask 'CUS folder name (customizations only)' $defCus }
    }

    $topRoot = $TopFolder; $cusRoot = $CusFolder
    if (-not [System.IO.Path]::IsPathRooted($topRoot)) { $topRoot = Join-Path $cwd $topRoot }
    if (-not [System.IO.Path]::IsPathRooted($cusRoot)) { $cusRoot = Join-Path $cwd $cusRoot }
    $topRoot = [System.IO.Path]::GetFullPath($topRoot)
    $cusRoot = [System.IO.Path]::GetFullPath($cusRoot)
    if ($topRoot.Length -gt [System.IO.Path]::GetPathRoot($topRoot).Length) { $topRoot = $topRoot.TrimEnd('\', '/') }
    if ($cusRoot.Length -gt [System.IO.Path]::GetPathRoot($cusRoot).Length) { $cusRoot = $cusRoot.TrimEnd('\', '/') }
    $requiredRoots = @($topRoot, $cusRoot)
    if ($SanitizeTop -and -not $SanitizeCus) { $requiredRoots = @($topRoot) }
    if ($SanitizeCus -and -not $SanitizeTop) { $requiredRoots = @($cusRoot) }
    if ($SanitizeTop -or $SanitizeCus -or $BuildIndex) {
        foreach ($p in $requiredRoots) {
            if (-not (Test-Path $p -PathType Container)) { Write-Error "Folder not found: $p"; return }
        }
    }
    New-Item -ItemType Directory -Force -Path $script:AxRefDir | Out-Null
    ([pscustomobject]@{ Top = $TopFolder; Cus = $CusFolder } | ConvertTo-Json) | Set-Content -Path $lastFile -Encoding UTF8

    if ($SanitizeTop -or $SanitizeCus) {
        if ($SanitizeTop) {
            if (-not $SanitizedTopFolder) { $SanitizedTopFolder = AxRef-Ask 'Sanitized TOP output folder' '' }
            if (-not $SanitizedTopFolder) { throw 'A sanitized TOP output folder is required.' }
            Export-AxRefSanitizedFolder -SourceFolder $topRoot -OutputFolder $SanitizedTopFolder -Layer top
            Set-AxRefSanitizedFolders -TopFolder $SanitizedTopFolder
        }
        if ($SanitizeCus) {
            if (-not $SanitizedCusFolder) { $SanitizedCusFolder = AxRef-Ask 'Sanitized CUS output folder' '' }
            if (-not $SanitizedCusFolder) { throw 'A sanitized CUS output folder is required.' }
            Export-AxRefSanitizedFolder -SourceFolder $cusRoot -OutputFolder $SanitizedCusFolder -Layer cus
            Set-AxRefSanitizedFolders -CusFolder $SanitizedCusFolder
        }
        return
    }

    $configuredFolders = @{}
    if ($PSBoundParameters.ContainsKey('SanitizedTopFolder')) { $configuredFolders.TopFolder = $SanitizedTopFolder }
    if ($PSBoundParameters.ContainsKey('SanitizedCusFolder')) { $configuredFolders.CusFolder = $SanitizedCusFolder }
    if ($configuredFolders.Count -gt 0) { Set-AxRefSanitizedFolders @configuredFolders }
    $snapshotSettingsPath = Join-Path $script:AxRefDir 'sanitized.json'
    $snapshotSettings = $null
    if (Test-Path -LiteralPath $snapshotSettingsPath) {
        $snapshotSettings = Get-Content -LiteralPath $snapshotSettingsPath -Raw | ConvertFrom-Json
    }
    if (-not $PSBoundParameters.ContainsKey('SanitizedTopFolder') -and $snapshotSettings) { $SanitizedTopFolder = $snapshotSettings.Top }
    if (-not $PSBoundParameters.ContainsKey('SanitizedCusFolder') -and $snapshotSettings) { $SanitizedCusFolder = $snapshotSettings.Cus }
    $snapshots = @{}
    if (-not $UseXpoSanitization -and -not $BuildIndex) {
        foreach ($item in @(@('top', $SanitizedTopFolder, $topRoot), @('cus', $SanitizedCusFolder, $cusRoot))) {
            if (-not $item[1]) { continue }
            $folder = (Resolve-Path -LiteralPath $item[1] -ErrorAction Stop).ProviderPath
            if ($folder.Length -gt [System.IO.Path]::GetPathRoot($folder).Length) { $folder = $folder.TrimEnd('\') }
            $snapshot = AxRef-ReadSnapshot $folder
            $source = [System.IO.Path]::GetFullPath($item[2])
            if (Test-Path -LiteralPath $item[2] -PathType Container) {
                $source = (Resolve-Path -LiteralPath $item[2] -ErrorAction Stop).ProviderPath
            }
            if ($source.Length -gt [System.IO.Path]::GetPathRoot($source).Length) { $source = $source.TrimEnd('\') }
            if ($snapshot.Layer -ne $item[0] -or $snapshot.Source -ine $source) {
                throw "Snapshot '$folder' does not correspond to the selected $($item[0]) XPO folder."
            }
            $snapshots[$item[0]] = [pscustomobject]@{ Folder = $folder; Data = $snapshot }
        }
        if ($snapshots.Count -gt 0 -and -not $BuildIndex) {
            Write-Warning 'Sanitized snapshots may be stale. Refresh them after changing the source XPOs.'
            $choice = AxRef-Ask 'Use sanitized snapshots where available? (Y/n; n sanitizes XPO files)' 'Y'
            if ($choice -match '^(n|no)$') { $snapshots.Clear() }
        }
    }

    if ($BuildIndex) {
        Write-Host 'Building/updating the SQLite reference index. Press Ctrl+C to stop; completed batches are retained.'
        $noKeywords = [string[]]@()
        $ix = AxRef-BuildIndex $topRoot $cusRoot $noKeywords ([bool]$RebuildIndex) $true ([bool]$RebuildTopIndex) ([bool]$RebuildCusIndex)
        if ($ix.Canceled) { Write-Warning 'Index build stopped. Completed work is saved and will resume on the next run.' }
        else {
            Write-Host ("Index ready: {0} files; parsed this run: {1}." -f $ix.IndexedFiles, $ix.Parsed)
            foreach ($path in $ix.IndexPaths) { Write-Host ("Stored at {0}" -f $path) }
        }
        return
    }

    # keywords
    $kws = New-Object System.Collections.Generic.List[string]
    if ($Keyword) { foreach ($k in $Keyword) { if ($k.Trim()) { $kws.Add($k.Trim()) } } }
    $nameFilters = New-Object System.Collections.Generic.List[string]
    if ($ObjectNameContains) {
        foreach ($name in $ObjectNameContains) {
            if (-not [string]::IsNullOrWhiteSpace($name)) { $nameFilters.Add($name.Trim()) }
        }
    }
    if ($kws.Count -eq 0 -and $nameFilters.Count -eq 0) {
        Write-Host 'Keywords are optional. Enter keywords to search code, or press Enter to skip and extract by object-name fragment only.'
        while ($true) {
            $k = Read-Host ('Keyword #' + ($kws.Count + 1))
            if ([string]::IsNullOrWhiteSpace($k)) { break }
            $kws.Add($k.Trim())
        }
    }

    # optional object-name fragments
    if ($nameFilters.Count -eq 0) {
        Write-Host 'Optional: enter object-name fragments to include matching objects (case-insensitive substring). Press Enter on an empty line to finish.'
        while ($true) {
            $name = Read-Host ('Object name fragment #' + ($nameFilters.Count + 1))
            if ([string]::IsNullOrWhiteSpace($name)) { break }
            $nameFilters.Add($name.Trim())
        }
    }
    if (-not $PSBoundParameters.ContainsKey('CusObjectPrefix')) {
        $CusObjectPrefix = Read-Host 'Optional CUS-only object prefix (blank keeps normal TOP/CUS handling)'
        if ($CusObjectPrefix) { $CusObjectPrefix = $CusObjectPrefix.Trim() }
    }
    if ($kws.Count -eq 0 -and $nameFilters.Count -eq 0) {
        Write-Warning 'Enter at least one keyword or object-name fragment.'
        return
    }

    $includeJobs = (AxRef-Ask 'Include jobs? (y/N)' 'N') -match '^(y|yes)$'
    $includeMenus = (AxRef-Ask 'Include menus? (y/N)' 'N') -match '^(y|yes)$'
    $includeMenuItems = (AxRef-Ask 'Include menu items? (y/N)' 'N') -match '^(y|yes)$'
    $includeExtendedDataTypes = (AxRef-Ask 'Include extended data types? (y/N)' 'N') -match '^(y|yes)$'
    $includeSecurity = (AxRef-Ask 'Include security (roles, duties, privileges)? (y/N)' 'N') -match '^(y|yes)$'
    $includedTypes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($type in $script:AxRefTypes) {
        if ($type -eq 'Jobs' -and -not $includeJobs) { continue }
        if ($type -eq 'Menus' -and -not $includeMenus) { continue }
        if ($type.StartsWith('Menu Items\', [System.StringComparison]::OrdinalIgnoreCase) -and -not $includeMenuItems) { continue }
        if ($type -eq 'Data Dictionary\Extended Data Types' -and -not $includeExtendedDataTypes) { continue }
        if ($type.StartsWith('Security\', [System.StringComparison]::OrdinalIgnoreCase) -and -not $includeSecurity) { continue }
        [void]$includedTypes.Add($type)
    }

    $defaultDepth = '4'
    if ($kws.Count -eq 0) { $defaultDepth = '0' }
    if ($CallerDepth -lt 0) { $CallerDepth = [int](AxRef-Ask 'Caller depth (levels up)' $defaultDepth) }
    if ($CalledDepth -lt 0) { $CalledDepth = [int](AxRef-Ask 'Called depth (levels down)' $defaultDepth) }

    # output folder
    $out = Join-Path $cwd 'reference'
    foreach ($snapshot in $snapshots.Values) {
        $snapshotRoot = [System.IO.Path]::GetFullPath($snapshot.Folder).TrimEnd('\')
        $outputRoot = [System.IO.Path]::GetFullPath($out).TrimEnd('\')
        if (($snapshotRoot + '\').StartsWith($outputRoot + '\', [System.StringComparison]::OrdinalIgnoreCase) -or
            ($outputRoot + '\').StartsWith($snapshotRoot + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            throw 'The reference output folder must not overlap a sanitized snapshot folder.'
        }
    }
    if (Test-Path $out) {
        Write-Host "Keeping existing reference folder '$out'. Existing objects will only be replaced after confirmation."
    }

    # Object-name-only searches need the object catalog, not a full method/reference index.
    # Caller expansion beyond the seed level still uses the SQLite index.
    $nameOnlyFastPath = ($kws.Count -eq 0 -and $nameFilters.Count -gt 0 -and $CallerDepth -le 1)
    $directNameOnly = ($nameOnlyFastPath -and $CallerDepth -eq 0 -and $CalledDepth -eq 0)
    $directSnapshots = ($directNameOnly -and $snapshots.Count -gt 0)
    if (-not $directSnapshots) {
        foreach ($p in @($topRoot, $cusRoot)) {
            if (-not (Test-Path -LiteralPath $p -PathType Container)) { throw "XPO folder not found: $p" }
        }
    }
    if ($directSnapshots) {
        if ($snapshots.Count -lt 2) { Write-Warning 'Only configured sanitized layers will be included in this direct extraction.' }
        Write-Host 'Selecting matching files directly from sanitized snapshots...'
        $snapshotObjects = AxRef-SelectSnapshotObjects $snapshots $nameFilters.ToArray() $CusObjectPrefix
        $model = [pscustomobject]@{ Elems = $snapshotObjects.Values }
        $hits = [pscustomobject]@{
            Methods = (New-Object System.Collections.Generic.List[object])
            Elems = (New-Object System.Collections.Generic.List[object])
        }
    }
    elseif ($nameOnlyFastPath) {
        if ($directNameOnly) {
            Write-Host 'Scanning object names and pairing matching TOP/CUS files...'
            $catalog = AxRef-BuildNameModel $topRoot $cusRoot $CusObjectPrefix $nameFilters.ToArray()
        }
        else {
            Write-Host 'Building a lightweight object-name catalog; method details are loaded only for called-object expansion...'
            $catalog = AxRef-BuildNameModel $topRoot $cusRoot $CusObjectPrefix
        }
        $model = $catalog.Model
        $hits = [pscustomobject]@{
            Methods = (New-Object System.Collections.Generic.List[object])
            Elems = (New-Object System.Collections.Generic.List[object])
        }
        if ($directNameOnly) { Write-Host ('Matching objects cataloged: ' + $model.Elems.Count) }
        else { Write-Host ('Objects cataloged: ' + $model.Elems.Count) }
    }
    else {
        Write-Host 'Reading and updating the SQLite XPO index (unchanged files reuse the cache)...'
        $ix = AxRef-BuildIndex $topRoot $cusRoot $kws.ToArray() ([bool]$RebuildIndex) $false ([bool]$RebuildTopIndex) ([bool]$RebuildCusIndex)
        if ($ix.Canceled) {
            Write-Warning 'Index update stopped. Completed work is saved. Rerun axref to resume.'
            return
        }
        foreach ($path in $ix.IndexPaths) { Write-Host ('SQLite index: ' + $path) }
        Write-Host ('Files: ' + $ix.Entries.Count + ', (re)parsed this run: ' + $ix.Parsed + ', files containing a keyword: ' + $ix.Hits.Count)
        $model = AxRef-BuildModel $ix.Entries $CusObjectPrefix $ix.IndexPaths $true
        Write-Host ('Objects: ' + $model.Elems.Count + '; methods loaded on demand.')
        $hits = AxRef-FindHits $model $ix.Hits $kws.ToArray() $ix.HitTexts $CusObjectPrefix
    }

    $targets = New-Object System.Collections.Generic.List[object]
    foreach ($el in $model.Elems) {
        foreach ($name in $nameFilters) {
            if ($el.Name.IndexOf($name, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                $targets.Add($el)
                break
            }
        }
    }
    if ($hits.Methods.Count -eq 0 -and $hits.Elems.Count -eq 0 -and $targets.Count -eq 0) {
        Write-Warning 'Nothing matched the keywords or object-name fragments.'
        return
    }
    Write-Host ('Keyword hits: ' + $hits.Methods.Count + ' methods, ' + $hits.Elems.Count + ' other places; object-name hits: ' + $targets.Count + ' objects')

    $sel = @{}; $roles = @{}
    foreach ($m in $hits.Methods) {
        AxRef-Include $sel $roles $m.Elem 'match' $includedTypes
        AxRef-Include $sel $roles $m.Elem 'caller L1' $includedTypes
    }
    foreach ($el in $hits.Elems) { AxRef-Include $sel $roles $el 'match' $includedTypes }
    foreach ($el in $targets)    { AxRef-Include $sel $roles $el 'target' $includedTypes }

    # ---- callers (up)
    $maxPerLevel = 300
    $cSeen = New-Object System.Collections.Generic.HashSet[string]
    $frontier = New-Object System.Collections.Generic.List[object]
    foreach ($m in $hits.Methods) {
        if (-not $includedTypes.Contains($m.Elem.Type)) { continue }
        if ($cSeen.Add($m.Elem.Key + '|' + $m.Key)) { $frontier.Add([pscustomobject]@{ Elem = $m.Elem; Method = $m }) }
    }
    # Add both collections explicitly. This avoids PowerShell 5.1's
    # ArgumentException when concatenating certain generic List instances.
    foreach ($el in $hits.Elems) {
        if (-not $includedTypes.Contains($el.Type)) { continue }
        if ($cSeen.Add($el.Key + '|')) { $frontier.Add([pscustomobject]@{ Elem = $el; Method = $null }) }
    }
    foreach ($el in $targets) {
        if (-not $includedTypes.Contains($el.Type)) { continue }
        if ($cSeen.Add($el.Key + '|')) { $frontier.Add([pscustomobject]@{ Elem = $el; Method = $null }) }
    }
    $seeds = New-Object System.Collections.Generic.List[object]
    foreach ($m in $hits.Methods) {
        if ($includedTypes.Contains($m.Elem.Type)) { $seeds.Add([pscustomobject]@{ Elem = $m.Elem; Method = $m }) }
    }
    foreach ($el in $targets) {
        if (-not $includedTypes.Contains($el.Type)) { continue }
        if ($CalledDepth -gt 0) { AxRef-LoadElementMethods $model $el }
        foreach ($tm in $el.Methods.Values) { $seeds.Add([pscustomobject]@{ Elem = $el; Method = $tm }) }
    }

    for ($lvl = 2; $lvl -le $CallerDepth; $lvl++) {
        if ($frontier.Count -eq 0) { break }
        if ($sel.Count -ge $MaxObjects) { Write-Warning "Object limit ($MaxObjects) reached while following callers."; break }
        $slice = $frontier
        if ($frontier.Count -gt $maxPerLevel) {
            Write-Warning "Caller level $lvl has $($frontier.Count) items, following only the first $maxPerLevel."
            $slice = $frontier.GetRange(0, $maxPerLevel)
        }
        Write-Host "Caller level $lvl ..."
        $found = AxRef-FindCallers $model $slice
        $frontier = New-Object System.Collections.Generic.List[object]
        foreach ($c in $found) {
            if (-not $includedTypes.Contains($c.Elem.Type)) { continue }
            $k = $c.Elem.Key + '|'
            if ($null -ne $c.Method) { $k = $c.Elem.Key + '|' + $c.Method.Key }
            if ($cSeen.Add($k)) {
                $frontier.Add($c)
                if ($sel.Count -lt $MaxObjects -or $sel.ContainsKey($c.Elem.Key)) { AxRef-Include $sel $roles $c.Elem ('caller L' + $lvl) $includedTypes }
            }
        }
    }

    # ---- called (down)
    Write-Host 'Following called objects ...'
    AxRef-ExpandCalled $model $seeds $CalledDepth $sel $roles $MaxObjects $includedTypes

    Write-Host ('Objects selected: ' + $sel.Count)

    # ---- write sanitized files
    New-Item -ItemType Directory -Force -Path $out | Out-Null
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $fileMap = @{}
    $wi = 0
    $replaceAll = $false
    $skipAll = $false
    foreach ($el in ($sel.Values | Sort-Object Type, Name)) {
        $wi++
        Write-Progress -Activity 'Writing sanitized files' -Status ('{0} / {1}   {2}' -f $wi, $sel.Count, $el.Name) -PercentComplete ([int](100 * $wi / [Math]::Max(1, $sel.Count)))
        $dir = Join-Path $out $el.Type
        $existingFiles = New-Object System.Collections.Generic.List[string]
        foreach ($suffix in @('', '_top', '_cus')) {
            $candidate = Join-Path $dir ($el.Name + $suffix + '.xpp')
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $existingFiles.Add($candidate) }
        }
        if ($existingFiles.Count -gt 0) {
            $replace = $replaceAll
            if (-not $replaceAll -and -not $skipAll) {
                $answer = AxRef-Ask ("Object '{0}\{1}' already exists. Replace? [y]es/[n]o/[a]ll/[s]kip all" -f $el.Type, $el.Name) 'n'
                if ($answer -match '^(a|all|replace all)$') { $replaceAll = $true; $replace = $true }
                elseif ($answer -match '^(s|skip all)$') { $skipAll = $true; $replace = $false }
                else { $replace = ($answer -match '^(y|yes)$') }
            }
            if (-not $replace) {
                $names = New-Object System.Collections.Generic.List[string]
                foreach ($path in $existingFiles) { $names.Add(($el.Type + '\' + [System.IO.Path]::GetFileName($path))) }
                $fileMap[$el.Key] = $names
                Write-Host ("Kept existing object: {0}\{1}" -f $el.Type, $el.Name)
                continue
            }
            foreach ($path in $existingFiles) { Remove-Item -LiteralPath $path -Force }
        }
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
        $both = ($el.TopPath -and $el.CusPath)
        $names = New-Object System.Collections.Generic.List[string]
        foreach ($src in @(@('top', $el.TopPath, '_top', 'TOP'), @('cus', $el.CusPath, '_cus', 'CUS'))) {
            if (-not $src[1]) { continue }
            $suffix = ''
            if ($both) { $suffix = $src[2] }
            $fn = $el.Name + $suffix + '.xpp'
            $cachedPath = $null
            if ($directSnapshots) { $cachedPath = $src[1] }
            elseif ($snapshots.Count -gt 0) { $cachedPath = AxRef-GetSnapshotPath $snapshots $src[0] $el }
            if ($cachedPath) {
                [System.IO.File]::Copy($cachedPath, (Join-Path $dir $fn), $true)
            }
            else {
                if ($snapshots.ContainsKey($src[0])) { Write-Warning ("No sanitized snapshot for {0}\{1} in {2}; sanitizing the XPO." -f $el.Type, $el.Name, $src[3]) }
                $text = [System.IO.File]::ReadAllText($src[1])
                $clean = AxRef-Sanitize $text $el.Type $el.Name $src[3]
                [System.IO.File]::WriteAllText((Join-Path $dir $fn), $clean, $utf8)
            }
            $names.Add(($el.Type + '\' + $fn))
        }
        $fileMap[$el.Key] = $names
    }
    Write-Progress -Activity 'Writing sanitized files' -Completed

    # ---- optional project xpo
    $projectFile = ''
    if (-not $Project) {
        $a = AxRef-Ask 'Generate a project XPO you can import into AX? (y/N)' 'N'
        $Project = [bool]($a -match '^(y|yes)$')
    }
    if ($Project) {
        $projectSeed = 'Objects'
        if ($kws.Count -gt 0) { $projectSeed = [string]$kws[0] }
        elseif ($nameFilters.Count -gt 0) { $projectSeed = [string]$nameFilters[0] }
        $defName = 'Reference_' + (($projectSeed -replace '[^A-Za-z0-9_]', ''))
        if (-not $ProjectName) { $ProjectName = AxRef-Ask 'Project name' $defName }
        $tpl = AxRef-LoadTemplate
        if ($ProjectSample) {
            $templateModel = $model
            if ($directSnapshots) {
                $templateModel = AxRef-SnapshotTemplateModel $snapshots
            }
            elseif ($directNameOnly) {
                Write-Host 'Cataloging all objects to learn the project template...'
                $templateModel = (AxRef-BuildNameModel $topRoot $cusRoot $CusObjectPrefix).Model
            }
            $tpl = AxRef-LearnTemplate $ProjectSample $templateModel
        }
        if (-not $tpl) {
            Write-Host ''
            Write-Host 'The project xpo layout is learned once from a small project exported from your own AX.'
            Write-Host 'In AX: create a project, add ONE object of each type you care about to it (class, table, form, ...;'
            Write-Host 'use objects that exist in your top/cus folders), then export the project to .xpo.'
            $sp = AxRef-Ask 'Path to that sample project .xpo (Enter to skip)' ''
            if ($sp) {
                $templateModel = $model
                if ($directSnapshots) {
                    $templateModel = AxRef-SnapshotTemplateModel $snapshots
                }
                elseif ($directNameOnly) {
                    Write-Host 'Cataloging all objects to learn the project template...'
                    $templateModel = (AxRef-BuildNameModel $topRoot $cusRoot $CusObjectPrefix).Model
                }
                $tpl = AxRef-LearnTemplate $sp $templateModel
            }
        }
        $projectElements = @()
        if ($tpl) {
            $projectElements = AxRef-SelectProjectObjects @($sel.Values)
            if ($projectElements.Count -eq 0) {
                Write-Warning 'No objects selected for the project XPO; project generation skipped.'
            }
        }
        if ($tpl -and $projectElements.Count -gt 0) {
            $pf = Join-Path $out ($ProjectName + '.xpo')
            $replaceProject = $true
            if (Test-Path -LiteralPath $pf -PathType Leaf) {
                $answer = AxRef-Ask ("Project '{0}' already exists. Replace it? (y/N)" -f $ProjectName) 'N'
                $replaceProject = ($answer -match '^(y|yes)$')
            }
            if ($replaceProject) {
                $missing = AxRef-WriteProject $tpl $ProjectName $projectElements $pf
                $projectFile = $ProjectName + '.xpo'
                if ($missing.Count -gt 0) {
                    Write-Warning ('No template for these object types, so those objects are NOT in the project: ' + (($missing | Sort-Object -Unique) -join '; '))
                }
            }
            else { $projectFile = $ProjectName + '.xpo'; Write-Host 'Kept existing project XPO.' }
        }
        elseif (-not $tpl) { Write-Warning 'Project xpo skipped (no template).' }
    }

    $sourceCoverage = ''
    if ($directSnapshots) {
        $sourceCoverage = '**Snapshot coverage:** This extraction used sanitized snapshots, which may be stale.'
        if ($snapshots.Count -lt 2) {
            $sourceCoverage += ' Only configured layers were searched; an absent TOP or CUS file does not establish that the object is absent from that layer.'
        }
    }
    elseif ($snapshots.Count -gt 0) {
        $sourceCoverage = '**Snapshot coverage:** Some output files may have been copied from sanitized snapshots, which may be stale.'
    }
    $info = [pscustomobject]@{
        Keywords = $kws.ToArray(); ObjectNameContains = $nameFilters.ToArray(); CusObjectPrefix = $CusObjectPrefix
        CallerDepth = $CallerDepth; CalledDepth = $CalledDepth
        When = (Get-Date).ToString('yyyy-MM-dd HH:mm'); ProjectFile = $projectFile; SourceCoverage = $sourceCoverage
    }
    AxRef-WriteDocs $out $info $sel $roles $fileMap

    Write-Host ''
    Write-Host "Done. $($sel.Count) objects written to: $out"
}

Set-Alias -Name axref -Value Export-AxReference

# forget the learned project layout (e.g. after an AX upgrade)
function Reset-AxRefProjectTemplate {
    $p = Join-Path $script:AxRefDir 'project-template.json'
    if (Test-Path $p) { Remove-Item $p; Write-Host 'Project template removed.' }
}
