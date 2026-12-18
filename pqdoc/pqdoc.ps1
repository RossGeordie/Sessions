<#
.SYNOPSIS
    pqdoc — Power BI dataflow export JSON / pasted Power Query M text -> Markdown
    documentation tool. Faithful PowerShell port of pqdoc.py (same algorithms, same
    output, byte-for-byte).

.USAGE
    pwsh pqdoc.ps1 file1.json [file2.json ...] [-o outdir] [--redact] [--name NAME]
    pwsh pqdoc.ps1 serve [--host HOST] [--port PORT]

.NOTES
    Requires PowerShell 5.1+ (Windows PowerShell) or 7+ (pwsh, cross-platform).
    Output is VERIFIED BYTE-IDENTICAL to pqdoc.py on all three test fixtures
    (tests/fixtures/advanced_editor_full.m, export_sample.json,
    pasted_single_query.m), including --redact and --name modes, and serve-mode
    GET / + POST /render payloads.

    Porting notes (deliberate fidelity choices):
    - Python dicts are case-sensitive + insertion-ordered: mirrored with
      [ordered] dictionary types (verified case-sensitive on 5.1 and 7) and
      ordinal StringComparer collections; sets use HashSet[string] (ordinal).
    - Sorting mirrors Python sorted(): ordinal/codepoint order (List[string].Sort()
      and [string]::Compare(..., Ordinal)), never culture-sensitive ordering.
    - Input files are read exactly like Python open(..., encoding="utf-8"): strict
      UTF-8 decode + universal-newline normalisation (\r\n and \r -> \n).
    - Generated .md files are written UTF-8 with NO BOM, LF newlines preserved
      (WriteAllText writes the string verbatim).
    - Python str.strip()/lower() vs .NET Trim()/ToLowerInvariant(): equivalent for
      all realistic input; the whitespace sets differ only for exotic Unicode.
    - json.dumps() semantics (insertion-ordered keys, ", " / ": " separators,
      ensure_ascii \uXXXX escaping incl. surrogate pairs) are reproduced by
      Py-Json-Dump for the section-6 Connection Overrides line and the serve
      /render JSON payload.
    - Known cosmetic divergences (never hit by the fixtures): argparse usage text
      and exception repr() strings in "!! failed:" lines differ; "{host}" in the
      serve banner shows the given --host value (Python shows the resolved bind
      address, e.g. 127.0.0.1 for --host localhost).
#>

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# Strict UTF-8 decoder: throws on invalid bytes, exactly like Python's utf-8 codec.
$script:Utf8Strict = New-Object System.Text.UTF8Encoding($false, $true)
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# ---------------------------------------------------------------------------
# Connector / source detection  (mirrors pqdoc.py _CONNECTORS, same order)
# ---------------------------------------------------------------------------
$script:Connectors = @(
    @("SharePoint.Files",    'SharePoint\.Files\(\s*"[^"]*"'),
    @("SharePoint.Tables",   'SharePoint\.Tables\(\s*"[^"]*"'),
    @("SharePoint.List",     'SharePoint\.List\(\s*"[^"]*"'),
    @("Web.Contents",        'Web\.Contents\(\s*"[^"]*"'),
    @("Web.Page",            'Web\.Page\(\s*"[^"]*"'),
    @("Excel.OnDataRange",   'Excel\.OnDataRange\(\s*"[^"]*"'),
    @("Excel.Workbook",      '\bExcel\.Workbook\b'),
    @("OData.Feed",          'OData\.Feed\(\s*"[^"]*"'),
    @("Sql.Database",        'Sql\.Database\(\s*"[^"]*"\s*,\s*"[^"]*"'),
    @("AzureSql.Database",   'AzureSql\.Database\(\s*"[^"]*"\s*,\s*"[^"]*"'),
    @("PostgreSQL.Database", 'PostgreSQL\.Database\(\s*"[^"]*"'),
    @("MySQL.Database",      'MySql\.Database\(\s*"[^"]*"'),
    @("Oracle.Database",     'Oracle\.Database\(\s*"[^"]*"'),
    @("Odbc",                'Odbc\(\s*"[^"]*"'),
    @("Csv.Document",        '\bCsv\.Document\b'),
    @("Json.Document",       '\bJson\.Document\b'),
    @("Xml.Document",        '\bXml\.Document\b'),
    @("Parquet.Document",    'Parquet\.Document\b'),
    @("GoogleSheets",        'GoogleSheets\b'),
    @("Kusto",               'Kusto\.FromCluster\(\s*"[^"]*"'),
    @("PowerBI.Dataflow",    'PowerBI\.\w+\b'),
    @("PowerPlatform.Dataflows", 'PowerPlatform\.Dataflows\b'),
    @("AzureBlob",           'AzureBlob\.\w+\(\s*"'),
    @("OneDrive",            'OneDrive\.Folders?\(\s*"'),
    @("Folder",              '\bFolder\.\w+\(\s*"'),
    @("File.Contents",       'File\.Contents\(\s*"[^"]*"')
)

# document-of-binary: read [Content] from an upstream query, not a direct conn
$script:InlineDocs = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($n in @("Csv.Document", "Json.Document", "Xml.Document",
                 "Excel.Workbook", "Parquet.Document")) {
    [void]$script:InlineDocs.Add($n)
}

# identifiers that should not be mistaken for upstream dataflow entities
$script:PQBuiltins = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($n in @(
    "Table", "Text", "List", "Excel", "SharePoint", "Json", "Csv", "Xml", "Web",
    "Type", "Date", "DateTime", "Duration", "Number", "Binary", "Time", "Record",
    "Value", "Function", "Section", "Int64", "Int32", "Int16", "Int8", "Splitter",
    "JoinKind", "QuoteStyle", "Replacer", "ValueFieldType", "Order", "TableShape",
    "null", "each", "in", "let", "type", "meta", "as", "if", "then", "else",
    "for", "and", "or", "true", "false", "null", "Source", "Error", "ExtraValues",
    "Value", "Binary", "Records", "Columns", "Data", "Item", "Content")) {
    [void]$script:PQBuiltins.Add($n)
}

# ---------------------------------------------------------------------------
# Lint heuristics
# ---------------------------------------------------------------------------
$script:LintDoc = New-Object System.Collections.Specialized.OrderedDictionary
$script:LintDoc.Add("PQ-O2N2", ("correlated per-row table scan — a row lambda scans or filters the whole " +
                "table for every row (O(rows^2)). Rewrite as one Table.Group pass, then join " +
                "the results back on the key."))
$script:LintDoc.Add("PQ-N1", ("per-row call into another query/source from inside a row lambda — N+1 source " +
              "round-trips, one per row. Hoist the call out of the lambda, or load both sides " +
              "and merge."))
$script:LintDoc.Add("PQ-RC", ("Table.RowCount(Table.SelectRows(...)) used as an existence test — use " +
              "Table.IsEmpty(...) so evaluation stops at the first match."))
$script:LintDoc.Add("PQ-ROWPARSE", ("row-by-row parse/convert inside a row lambda — move to column-level " +
                    "Table.TransformColumns where possible."))

$script:RowParseRx   = '\b(Date\.FromText|DateTime\.FromText|Date\.From|Number\.From|Json\.Document|Text\.Range|Text\.Middle)\s*\('
$script:LambdaRx     = '\(\s*([A-Za-z_]\w*)\s*(?:,[^()]*)?\)\s*=>'
$script:TableScanRx  = '\bTable\.(SelectRows|RowCount|Max|Min|Sort|Group|RemoveRows)\s*\('
$script:ScanFnNames  = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($n in @("SelectRows", "RemoveRows", "Sort")) { [void]$script:ScanFnNames.Add($n) }

# ---------------------------------------------------------------------------
# Opt-in redaction (--redact)
# ---------------------------------------------------------------------------
# (the credential class below contains a single quote; '' escapes it)
$script:RedactKwRx   = '(?i)(client[_\s-]?id|client[_\s-]?secret|secret|token|password|pwd|credential|accountkey|sharedaccesssignature|api[_\s-]?key|tenant)'
$script:RedactCredRx = '(?i)\b(client[_\s-]?id|client[_\s-]?secret|secret|password|pwd|token|api[_\s-]?key|accountkey|sharedaccesssignature|sig)(\s*=\s*)[^;''",\s)]+'
$script:RedactLongRx = '(?<![A-Za-z0-9+/])[A-Za-z0-9+/]{40,}={0,2}'
# Bare GUID-shaped parameter values (tenant/client GUIDs) are sensitive identifiers
$script:GuidValueRx  = '^\s*"?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}"?\s*$'

# ---------------------------------------------------------------------------
# Misc patterns (exact copies of the Python regexes)
# ---------------------------------------------------------------------------
$script:StepNameRx   = '^\s*(?:#"([^"]+)"|#?([A-Za-z_][\w ]*))\s*=\s*(.*)$'
$script:SharedHdrRx  = '(?m)^\s*shared\s+(#?"([^"\n]+)"|([A-Za-z_][\w]*))\s*='
$script:InRx          = '\r?\n[ \t]*\bin\b(?![\w])'
$script:MetaRx        = 'meta\s*\[(.*?)\]'
$script:MetaPairRx    = '([A-Za-z_]\w*)\s*=\s*([^,\[\]]+)'
$script:QuotedStrRx   = '"([^"]*)"'
$script:EntityRx      = '\[entity\s*=\s*"([^"]+)"'
$script:DataflowIdRx  = '\[dataflowId\s*=\s*"([^"]+)"'
$script:BareTokenRx   = '(?<![\w."])([A-Za-z_][\w]*)(?![\w(])'
$script:FullIdentRx   = '\A[A-Za-z_][\w]*\z'
$script:TypePrefixRx  = '^\s*type\s+'
$script:MetaSplitRx   = '\s*meta\s*\['
$script:FirstFnRx1    = '^(?:#\w+|[\w.]+)\s*\('
$script:FirstFnRx2    = '=\s*(?:each\s+)?#"?([\w.]+)\s*\('
$script:SlugRx         = '[^A-Za-z0-9]+'
$script:SplitLinesRx  = '\r\n|\r|\n|[\u000B\u000C\u001C-\u001E\u0085\u2028\u2029]'

# regex-pattern cache for the dynamically-built name patterns (ordinal keys)
$script:RxCache = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)

function Get-CachedRegex([string]$pattern) {
    if ($script:RxCache.ContainsKey($pattern)) { return $script:RxCache[$pattern] }
    $rx = New-Object System.Text.RegularExpressions.Regex($pattern)
    $script:RxCache[$pattern] = $rx
    return $rx
}

# Python str.strip(): .NET Trim() removes Char.IsWhiteSpace chars — same set for
# all realistic input (both treat 0x1C-0x1F, 0x85, NBSP and Unicode spaces).
function Py-Trim([string]$s) {
    if ($null -eq $s) { return '' }
    return $s.Trim()
}

# Python len(str) counts code points; StringInfo text elements == code points here.
function Py-Len([string]$s) {
    if ($null -eq $s) { return 0 }
    return (New-Object System.Globalization.StringInfo($s)).LengthInTextElements
}

# Python s[:n] by code points (astral-safe)
function Py-Left([string]$s, [int]$n) {
    if ($null -eq $s) { return '' }
    if ($n -lt 0) { $n = 0 }
    if ($s.Length -le $n) { return $s }
    $si = New-Object System.Globalization.StringInfo($s)
    if ($si.LengthInTextElements -le $n) { return $s }
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $n; $i++) { [void]$sb.Append($si.GetTextElement($i)) }
    return $sb.ToString()
}

# Python str.splitlines() line-boundary set, without the trailing-empty quirk
function Py-SplitLines([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return @() }
    return [regex]::Split($s, $script:SplitLinesRx)
}

# Python os.path.splitext(os.path.basename(p))[0]
function Py-SplitExt([string]$path) {
    if ($null -eq $path) { $path = '' }
    $base = [System.IO.Path]::GetFileName($path)
    $dot = $base.LastIndexOf('.')
    if ($dot -gt 0) { return $base.Substring(0, $dot) }
    return $base
}

# case-sensitive ordinal "in"/"==" helpers
function Py-Contains([string]$haystack, [string]$needle) {
    if ($null -eq $haystack) { return $false }
    return $haystack.IndexOf($needle, [System.StringComparison]::Ordinal) -ge 0
}
function Py-CEq([string]$a, [string]$b) {
    return [string]::Equals([string]$a, [string]$b, [System.StringComparison]::Ordinal)
}

# Python's sorted() on strings = codepoint order. List[string].Sort() with NO
# comparer uses Comparer<string>.Default (culture-sensitive) — must pass
# StringComparer.Ordinal explicitly (Ross fix, 2026-12-18).
function Sort-Ordinal([System.Collections.Generic.List[string]]$list) {
    $list.Sort([System.StringComparer]::Ordinal)
    return ,$list
}

# Python tuple-sort of (str, str) pairs: compare element 0, then element 1, ordinal.
function Sort-Pairs($pairs) {
    $arr = @($pairs)
    for ($i = 1; $i -lt $arr.Count; $i++) {
        $cur = $arr[$i]
        $j = $i - 1
        while ($j -ge 0) {
            $c = [string]::Compare([string]$arr[$j][0], [string]$cur[0], [System.StringComparison]::Ordinal)
            if ($c -eq 0) {
                $c = [string]::Compare([string]$arr[$j][1], [string]$cur[1], [System.StringComparison]::Ordinal)
            }
            if ($c -le 0) { break }
            $arr[$j + 1] = $arr[$j]
            $j--
        }
        $arr[$j + 1] = $cur
    }
    return ,$arr
}

# ---------------------------------------------------------------------------
# json.dumps() semantics: insertion-ordered keys, ", " / ": " separators,
# ensure_ascii=True (\uXXXX lowercase hex, surrogate pairs for astral chars).
# ---------------------------------------------------------------------------
function Py-Json-Encode-String([string]$s) {
    if ($null -eq $s) { return 'null' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    foreach ($ch in $s.ToCharArray()) {
        $code = [int][char]$ch
        if ($ch -eq '"') { [void]$sb.Append('\"') }
        elseif ($ch -eq '\') { [void]$sb.Append('\\') }
        elseif ($code -lt 0x20) {
            switch ($code) {
                8   { [void]$sb.Append('\b') }
                9   { [void]$sb.Append('\t') }
                10  { [void]$sb.Append('\n') }
                12  { [void]$sb.Append('\f') }
                13  { [void]$sb.Append('\r') }
                default { [void]$sb.Append('\u' + $code.ToString('x4')) }
            }
        }
        elseif ($code -lt 0x7F) { [void]$sb.Append([string]$ch) }
        else { [void]$sb.Append('\u' + $code.ToString('x4')) }
    }
    [void]$sb.Append('"')
    return $sb.ToString()
}

# Python float repr (str()): shortest round-trip, Python formatting rules
# (fixed when -4 <= exp10 < 16, else scientific with >=2 exponent digits).
function Py-Float-Repr([double]$v) {
    if ([double]::IsNaN($v)) { return 'nan' }
    if ([double]::IsPositiveInfinity($v)) { return 'inf' }
    if ([double]::IsNegativeInfinity($v)) { return '-inf' }
    if ($v -eq 0.0) {
        if ([double]::IsNegativeInfinity(1.0 / $v)) { return '-0.0' }
        return '0.0'
    }
    $neg = ($v -lt 0)
    $r = ([math]::Abs($v)).ToString('R', [System.Globalization.CultureInfo]::InvariantCulture)
    $mant = $r
    $exp10 = 0
    $eIdx = $r.IndexOfAny([char[]]@('e', 'E'))
    if ($eIdx -ge 0) {
        $mant = $r.Substring(0, $eIdx)
        $exp10 = [int]::Parse($r.Substring($eIdx + 1), [System.Globalization.NumberStyles.AllowLeadingSign])
    }
    $dotIdx = $mant.IndexOf('.')
    if ($dotIdx -ge 0) {
        $intPart = $mant.Substring(0, $dotIdx)
        $fracPart = $mant.Substring($dotIdx + 1)
    } else {
        $intPart = $mant
        $fracPart = ''
    }
    $digits = $intPart + $fracPart
    $firstSig = 0
    while ($firstSig -lt $digits.Length -and $digits[$firstSig] -eq '0') { $firstSig++ }
    if ($firstSig -ge $digits.Length) { return '0.0' }
    $sig = $digits.Substring($firstSig)          # significant digits, first != '0'
    # decimal exponent of the leading significant digit
    $E = ($intPart.Length - 1 - $firstSig) + $exp10
    $out = New-Object System.Text.StringBuilder
    if ($neg) { [void]$out.Append('-') }
    if ($E -ge -4 -and $E -lt 16) {
        # fixed notation, at least one fractional digit
        if ($E -ge 0) {
            if ($sig.Length -le ($E + 1)) {
                # FIX (Ross 2026-12-18): zeros belong AFTER significant digits
                [void]$out.Append($sig.PadRight($E + 1, '0'))
                [void]$out.Append('.0')
            } else {
                [void]$out.Append($sig.Substring(0, $E + 1))
                [void]$out.Append('.')
                [void]$out.Append($sig.Substring($E + 1))
            }
        } else {
            [void]$out.Append('0.')
            [void]$out.Append('0', (-$E - 1))
            [void]$out.Append($sig)
        }
    } else {
        # scientific: d[.ddd]e±dd
        [void]$out.Append($sig.Substring(0, 1))
        if ($sig.Length -gt 1) {
            [void]$out.Append('.')
            [void]$out.Append($sig.Substring(1))
        }
        [void]$out.Append('e')
        if ($E -lt 0) { [void]$out.Append('-') } else { [void]$out.Append('+') }
        $ae = [math]::Abs($E)
        if ($ae -lt 10) { [void]$out.Append('0') }
        [void]$out.Append($ae.ToString())
    }
    return $out.ToString()
}

function Py-Json-Dump($value) {
    if ($null -eq $value) { return 'null' }
    if ($value -is [bool]) { if ($value) { return 'true' } else { return 'false' } }
    if ($value -is [string]) { return (Py-Json-Encode-String $value) }
    if ($value -is [System.Management.Automation.PSCustomObject]) {
        $parts = @()
        foreach ($prop in $value.PSObject.Properties) {
            $parts += (Py-Json-Encode-String $prop.Name) + ': ' + (Py-Json-Dump $prop.Value)
        }
        return '{' + ($parts -join ', ') + '}'
    }
    if ($value -is [System.Collections.IDictionary]) {
        $parts = @()
        foreach ($key in $value.Keys) {
            $parts += (Py-Json-Encode-String ([string]$key)) + ': ' + (Py-Json-Dump $value[$key])
        }
        return '{' + ($parts -join ', ') + '}'
    }
    if ($value -is [System.Collections.IEnumerable]) {
        $parts = @()
        foreach ($item in $value) { $parts += (Py-Json-Dump $item) }
        return '[' + ($parts -join ', ') + ']'
    }
    if ($value -is [double] -or $value -is [float] -or $value -is [decimal]) {
        return (Py-Float-Repr [double]$value)
    }
    # ints and other scalars
    return ([string]$value)
}

# ---------------------------------------------------------------------------
# Core analysis (mirrors pqdoc.py functions 1:1)
# ---------------------------------------------------------------------------
function Find-Connectors([string]$expr) {
    # Return list of (connector_label, connection_string_or_None) found in expr.
    $found = New-Object System.Collections.ArrayList
    if ($null -eq $expr) { $expr = '' }
    foreach ($c in $script:Connectors) {
        $m = [regex]::Match($expr, $c[1])
        if ($m.Success) {
            $q = [regex]::Match($m.Value, $script:QuotedStrRx)
            if ($q.Success) {
                [void]$found.Add(@($c[0], $q.Groups[1].Value))
            } else {
                [void]$found.Add(@($c[0], $null))
            }
        }
    }
    # NOTE: no comma operator here — the List must enumerate into the pipeline
    # so callers' @() yields object[](N) of (label, cs) pairs, matching Python's
    # find_connectors() -> list-of-tuples. `return ,$found` would double-wrap.
    return $found
}

function Referenced-Queries([string]$expr, $knownNames) {
    # Identifies other local shared queries referenced inside an expression.
    $refs = New-Object 'System.Collections.Generic.HashSet[string]'
    if ($null -eq $expr) { $expr = '' }
    if ($null -eq $knownNames) { return ,$refs }
    foreach ($name in $knownNames) {
        $esc = [regex]::Escape($name)
        $bare = Get-CachedRegex('(?<![\w."])' + $esc + '(?![\w])')
        $quoted = Get-CachedRegex('#"' + $esc + '"')
        if ($bare.IsMatch($expr) -or $quoted.IsMatch($expr)) {
            [void]$refs.Add($name)
        }
    }
    return ,$refs
}

function First-Function([string]$expr) {
    # Best-effort: the PQ function a step's expression primarily calls.
    if ($null -eq $expr) { $expr = '' }
    $expr = $expr.Trim()
    $m = [regex]::Match($expr, $script:FirstFnRx1)   # re.match: anchored
    if ($m.Success) {
        return $m.Value.TrimEnd('(').Trim()
    }
    $m = [regex]::Match($expr, $script:FirstFnRx2)
    if ($m.Success) {
        return $m.Groups[1].Value
    }
    return ''
}

function Parse-MetaPairs([string]$expr) {
    # Parse 'meta [K = v, K = v, ...]' attribute pairs from an M expression.
    $out = New-Object System.Collections.Specialized.OrderedDictionary
    if ($null -eq $expr) { $expr = '' }
    foreach ($m in [regex]::Matches($expr, $script:MetaRx, [System.Text.RegularExpressions.RegexOptions]::Singleline)) {
        $content = $m.Groups[1].Value
        foreach ($pm in [regex]::Matches($content, $script:MetaPairRx)) {
            $k = $pm.Groups[1].Value.Trim()
            $v = $pm.Groups[2].Value.Trim()
            if (-not $out.Contains($k)) { $out[$k] = $v }
        }
    }
    return ,$out
}

function Get-DictValue($dict, [string]$key, $default) {
    if ($null -eq $dict) { return $default }
    if ($dict.Contains($key)) { return $dict[$key] }
    return $default
}

function Call-Region([string]$expr, [int]$start) {
    # Text of the call expression starting at the '(' at expr[start], balanced.
    if ($null -eq $expr) { $expr = '' }
    $depth = 0; $i = $start; $n = $expr.Length
    while ($i -lt $n) {
        $c = [string]$expr[$i]
        if ($c -eq '(') {
            $depth++
        } elseif ($c -eq ')') {
            $depth--
            if ($depth -eq 0) {
                return $expr.Substring($start, $i - $start + 1)
            }
        } elseif ($c -eq '"') {
            $i++
            while ($i -lt $n -and [string]$expr[$i] -ne '"') {
                if ([string]$expr[$i] -eq '\') { $i++ }
                $i++
            }
        }
        $i++
    }
    return $expr.Substring($start)
}

function Lint-Expression([string]$expr, $knownNames) {
    # Return sorted lint codes flagged for one step expression.
    $codes = New-Object 'System.Collections.Generic.HashSet[string]'
    if ($null -eq $expr) { $expr = '' }
    $params = New-Object 'System.Collections.Generic.List[string]'
    foreach ($m in [regex]::Matches($expr, $script:LambdaRx)) {
        $params.Add($m.Groups[1].Value)
    }
    foreach ($m in [regex]::Matches($expr, $script:TableScanRx)) {
        $region = Call-Region $expr ($m.Index + $m.Length - 1)
        $fname = $m.Groups[1].Value
        if ($script:ScanFnNames.Contains($fname) -and $params.Count -gt 0) {
            foreach ($p in $params) {
                $rx = Get-CachedRegex('\b' + [regex]::Escape($p) + '\s*\[')
                if ($rx.IsMatch($region)) { [void]$codes.Add('PQ-O2N2'); break }
            }
        }
        if (Py-CEq $fname 'RowCount') {
            $rx = Get-CachedRegex('\bTable\.SelectRows\s*\(')
            if ($rx.IsMatch($region)) { [void]$codes.Add('PQ-RC') }
        }
    }
    foreach ($m in [regex]::Matches($expr, $script:LambdaRx)) {
        $body = $expr.Substring($m.Index + $m.Length)
        $lambdaParam = $m.Groups[1].Value
        if ($null -ne $knownNames) {
            foreach ($name in $knownNames) {
                if (-not (Py-CEq $name $lambdaParam)) {
                    $rx = Get-CachedRegex('(?<![\w."])' + [regex]::Escape($name) + '\s*[([]')
                    if ($rx.IsMatch($body)) { [void]$codes.Add('PQ-N1'); break }
                }
            }
        }
        $rxp = Get-CachedRegex($script:RowParseRx)
        if ($rxp.IsMatch($body)) { [void]$codes.Add('PQ-ROWPARSE') }
    }
    $sorted = New-Object 'System.Collections.Generic.List[string]'
    foreach ($c in $codes) { $sorted.Add($c) }
    Sort-Ordinal $sorted | Out-Null
    return ,$sorted
}

function New-Query([string]$name) {
    $q = New-Object PSObject
    $q | Add-Member -NotePropertyName Name -NotePropertyValue $name
    $q | Add-Member -NotePropertyName Steps -NotePropertyValue (New-Object System.Collections.ArrayList)
    $q | Add-Member -NotePropertyName Expr -NotePropertyValue ''
    $q | Add-Member -NotePropertyName IsParameter -NotePropertyValue $false
    $q | Add-Member -NotePropertyName ParamMeta -NotePropertyValue (New-Object System.Collections.Specialized.OrderedDictionary)
    $q | Add-Member -NotePropertyName ParamValue -NotePropertyValue ''
    return $q
}

# Query.source_step property
function Get-SourceStep($q) {
    foreach ($s in $q.Steps) {
        if (Py-CEq $s.Name.ToLowerInvariant() 'source') { return $s.Expr }
    }
    if ($q.Steps.Count -gt 0) { return $q.Steps[0].Expr }
    return ''
}

function Parse-Document([string]$doc) {
    if ($null -eq $doc) { $doc = '' }
    $queries = New-Object System.Collections.Specialized.OrderedDictionary
    # shared declarations come in three shapes (plain, #"quoted", parameterised fn)
    $headers = [regex]::Matches($doc, $script:SharedHdrRx)
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $h = $headers[$i]
        if ($h.Groups[2].Success) { $name = $h.Groups[2].Value } else { $name = $h.Groups[3].Value }
        $name = $name.Trim()
        $start = $h.Index + $h.Length
        if ($i + 1 -lt $headers.Count) { $end = $headers[$i + 1].Index } else { $end = $doc.Length }
        $body = $doc.Substring($start, $end - $start)

        $q = New-Query $name
        if (Py-Contains $body 'IsParameterQuery') { $q.IsParameter = $true }

        # last line-initial "in" wins (Python loop keeps the final match)
        $inMatch = $null
        foreach ($m in [regex]::Matches($body, $script:InRx)) { $inMatch = $m }
        if ($null -ne $inMatch) {
            $stepsRegion = $body.Substring(0, $inMatch.Index)
        } else {
            $stepsRegion = $body
        }

        foreach ($line in (Py-SplitLines $stepsRegion)) {
            $stripped = $line.Trim()
            if ($stripped.Length -eq 0 -or $stripped.StartsWith('//', [System.StringComparison]::Ordinal)) { continue }
            $m = [regex]::Match($line, $script:StepNameRx)   # re.match: ^-anchored
            if ($m.Success) {
                if ($m.Groups[1].Success) { $sname = $m.Groups[1].Value } else { $sname = $m.Groups[2].Value }
                $sname = $sname.Trim()
                $sexpr = $m.Groups[3].Value.Trim().TrimEnd(',').Trim()
                $step = New-Object PSObject
                $step | Add-Member -NotePropertyName Name -NotePropertyValue $sname
                $step | Add-Member -NotePropertyName Expr -NotePropertyValue $sexpr
                [void]$q.Steps.Add($step)
            } elseif ($q.Steps.Count -gt 0) {
                $last = $q.Steps[$q.Steps.Count - 1]
                $last.Expr = $last.Expr.TrimEnd(',') + ' ' + $stripped.TrimEnd(',')
            }
        }
        $q.Expr = $body.Trim()
        if ($q.IsParameter) {
            foreach ($s in $q.Steps) {
                if (Py-Contains $s.Expr 'IsParameterQuery') {
                    $q.ParamMeta = Parse-MetaPairs $s.Expr
                    $mm = [regex]::Match($s.Expr, $script:MetaSplitRx)
                    if ($mm.Success) {
                        $q.ParamValue = $s.Expr.Substring(0, $mm.Index).Trim()
                    } else {
                        $q.ParamValue = $s.Expr.Trim()
                    }
                    break
                }
            }
            if (-not $q.ParamMeta -or $q.ParamMeta.Count -eq 0) {
                # Literal-value parameter declaration: `shared p = <value> meta [...];`
                # has no steps — take meta/value from the first declaration line.
                foreach ($line in (Py-SplitLines $body)) {
                    $stripped = $line.Trim()
                    if ($stripped.Length -eq 0 -or $stripped.StartsWith('//', [System.StringComparison]::Ordinal)) { continue }
                    $q.ParamMeta = Parse-MetaPairs $stripped
                    $mm = [regex]::Match($stripped, $script:MetaSplitRx)
                    if ($mm.Success) {
                        $q.ParamValue = $stripped.Substring(0, $mm.Index).Trim()
                    } else {
                        $q.ParamValue = $stripped.Trim()
                    }
                    break
                }
            }
        }
        $queries[$name] = $q
    }
    return ,$queries
}

function Dep-Graph($queries) {
    # {query_name: set(local names it references anywhere)}
    $g = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    $names = @($queries.Keys)
    foreach ($name in $names) {
        $others = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($n in $names) {
            if (-not (Py-CEq $n $name)) { [void]$others.Add($n) }
        }
        $g[$name] = Referenced-Queries $queries[$name].Expr $others
    }
    return ,$g
}

function Leaves-Of([string]$startName, $g, $queries) {
    # Walk the dependency graph DOWN to leaves.
    $leaves = New-Object System.Collections.ArrayList
    $exts = New-Object 'System.Collections.Generic.HashSet[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $stack = New-Object 'System.Collections.Generic.List[string]'
    $stack.Add($startName)
    while ($stack.Count -gt 0) {
        $cur = $stack[$stack.Count - 1]
        $stack.RemoveAt($stack.Count - 1)
        if ($seen.Contains($cur)) { continue }
        [void]$seen.Add($cur)
        $q = $null
        if ($queries.Contains($cur)) { $q = $queries[$cur] }
        if ($null -eq $q) {
            [void]$exts.Add($cur)
            continue
        }
        $deps = $null
        if ($g.ContainsKey($cur)) { $deps = $g[$cur] }
        $depCount = 0
        if ($null -ne $deps) { $depCount = $deps.Count }
        if ($depCount -eq 0) {
            if ($q.IsParameter) {
                [void]$leaves.Add(@('parameter', ('sample file — ' + $cur)))
            } else {
                $conns = @(Find-Connectors (Get-SourceStep $q))
                if ($conns.Count -gt 0) {
                    $label = $conns[0][0]
                    $cs = $conns[0][1]
                    if ($script:InlineDocs.Contains($label)) {
                        [void]$leaves.Add(@('embedded-binary', ('[Content] binary — ' + $cur)))
                    } elseif (Py-CEq $label 'PowerPlatform.Dataflows') {
                        $me = [regex]::Match($q.Expr, $script:EntityRx)
                        $mi = [regex]::Match($q.Expr, $script:DataflowIdRx)
                        if ($me.Success) { $ent = $me.Groups[1].Value } else { $ent = '?' }
                        if ($mi.Success) { $df8 = Py-Left $mi.Groups[1].Value 8 } else { $df8 = '?' }
                        [void]$leaves.Add(@('upstream-dataflow', ($ent + ' (dataflow ' + $df8 + '…)')))
                    } else {
                        if ($cs) { [void]$leaves.Add(@($label, $cs)) } else { [void]$leaves.Add(@($label, 'n/a')) }
                    }
                } else {
                    [void]$exts.Add($cur)
                }
            }
            continue
        }
        foreach ($d in $deps) {
            if (-not $seen.Contains($d)) { $stack.Add($d) }
        }
    }
    $res = New-Object PSObject
    $res | Add-Member -NotePropertyName Leaves -NotePropertyValue (Sort-Pairs $leaves)
    $extList = New-Object 'System.Collections.Generic.List[string]'
    foreach ($e in $exts) { $extList.Add($e) }
    Sort-Ordinal $extList | Out-Null
    $res | Add-Member -NotePropertyName Exts -NotePropertyValue $extList
    return $res
}

function Classify-Source($q, $queries, [bool]$upstream) {
    # (kind, detail) for the query's source step. Returns object[] @(kind, detail).
    if ($q.IsParameter) { return @('parameter', 'binary/parameter sample') }
    $src = Get-SourceStep $q
    $conns = @(Find-Connectors $src)
    if ($conns.Count -gt 0) {
        $label = $conns[0][0]
        $cs = $conns[0][1]
        if ($script:InlineDocs.Contains($label)) {
            return @('embedded-binary', 'document of [Content] from upstream query')
        }
        if (Py-CEq $label 'PowerPlatform.Dataflows') {
            $mEnt = [regex]::Match($q.Expr, $script:EntityRx)
            $mId = [regex]::Match($q.Expr, $script:DataflowIdRx)
            if ($mEnt.Success) { $ent = $mEnt.Groups[1].Value } else { $ent = '?' }
            if ($mId.Success) { $df = Py-Left $mId.Groups[1].Value 8 } else { $df = '?' }
            return @('upstream-dataflow', ($ent + '  (dataflow ' + $df + '…)'))
        }
        if ($cs) { return @($label, $cs) } else { return @($label, 'n/a') }
    }
    # references to other local queries
    $others = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($n in @($queries.Keys)) {
        if (-not (Py-CEq $n $q.Name)) { [void]$others.Add($n) }
    }
    $refs = Referenced-Queries $src $others
    if ($refs.Count -gt 0) {
        $refList = New-Object 'System.Collections.Generic.List[string]'
        foreach ($r in $refs) { $refList.Add($r) }
        Sort-Ordinal $refList | Out-Null
        return @('shared-query', [string]::Join(', ', @($refList)))
    }
    # otherwise: bare identifier = upstream dataflow entity (or external ref)
    foreach ($m in [regex]::Matches($src, $script:BareTokenRx)) {
        $tok = $m.Groups[1].Value
        if ($script:PQBuiltins.Contains($tok)) { continue }
        if ($queries.Contains($tok)) { continue }
        if ($upstream) { return @('upstream-dataflow', $tok) }
        return @('external-entity', $tok)
    }
    return @('unknown', $null)
}

function Slugify([string]$name) {
    if ($null -eq $name) { $name = '' }
    $s = [regex]::Replace($name, $script:SlugRx, '-')
    $s = $s.Trim('-')
    return $s.ToLowerInvariant()
}

function Query-Name-Token([string]$name) {
    # A pasted query name in the form it must take inside a shared declaration.
    $name = ([string]$name).Trim()
    if (-not $name) { return 'PastedQuery' }
    $rx = Get-CachedRegex($script:FullIdentRx)
    if ($rx.IsMatch($name)) { return $name }
    return '#"' + $name.Replace('"', '') + '"'
}

function Py-Json-Load([string]$text) {
    # Python json.loads() semantics: date-like strings stay STRINGS (Python never
    # coerces). PS 7.5+ ConvertFrom-Json coerces ISO-8601 to DateTime by default;
    # -DateKind String suppresses that. Older hosts (5.1, early 7.x) don't coerce,
    # so plain ConvertFrom-Json is the faithful fallback there.
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) {
        return (ConvertFrom-Json -InputObject $text -DateKind String)
    }
    return (ConvertFrom-Json -InputObject $text)
}

function Split-Input([string]$text) {
    # Per-file detection: a parsed object carrying 'pbi:mashup' is a dataflow
    # export; anything else is raw M text.
    if ($null -eq $text) { return $null }
    try {
        $d = Py-Json-Load $text
        if ($d -is [System.Management.Automation.PSCustomObject]) {
            if ($d.PSObject.Properties['pbi:mashup']) { return $d }
        }
        return $null
    } catch {
        return $null
    }
}

function Get-JsonProp($obj, [string]$name, $default) {
    if ($null -eq $obj) { return $default }
    $prop = $obj.PSObject.Properties[$name]
    if ($null -ne $prop) { return $prop.Value }
    return $default
}

function Report-FromExport($d, [string]$fileLabel) {
    $mashup = Get-JsonProp $d 'pbi:mashup' $null
    return (Assemble `
        -name (Get-JsonProp $d 'name' ([System.IO.Path]::GetFileName($fileLabel))) `
        -description (Get-JsonProp $d 'description' '') `
        -modified (Get-JsonProp $d 'modifiedTime' '') `
        -outfmt (Get-JsonProp $d 'ppdf:outputFileFormat' 'n/a') `
        -fileLabel $fileLabel `
        -doc (Get-JsonProp $mashup 'document' '') `
        -qmeta (Get-JsonProp $mashup 'queriesMetadata' $null) `
        -connOverrides (Get-JsonProp $mashup 'connectionOverrides' @()) `
        -entities (Get-JsonProp $d 'entities' @()))
}

function Report-FromMText([string]$text, [string]$name, [string]$fileLabel) {
    # Raw M text (paste mode): CRLF-safe for Windows pastes.
    if ($null -eq $fileLabel) { $fileLabel = '(pasted)' }
    if ($null -eq $text) { $text = '' }
    $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
    $stem = Py-SplitExt $fileLabel
    $rx = Get-CachedRegex($script:FullIdentRx)
    if (-not $rx.IsMatch($stem)) { $stem = '' }
    if ($text.Trim().Length -gt 0 -and -not (Parse-Document $text).Count) {
        $nameTrimmed = ([string]$name).Trim()
        if (-not $nameTrimmed) { $nameTrimmed = $stem }
        $token = Query-Name-Token $nameTrimmed
        $text = 'shared ' + $token + ' = ' + $text.Trim()
    }
    $title = ([string]$name).Trim()
    if (-not $title) { $title = $stem }
    if (-not $title) { $title = 'Pasted document' }
    if (-not $title) { $title = $fileLabel }
    return (Assemble -name $title -description '' -modified '' -outfmt 'n/a' `
        -fileLabel $fileLabel -doc $text -qmeta $null -connOverrides @() -entities @())
}

function Build-Report([string]$path, [string]$name) {
    $text = Read-InputText $path
    $d = Split-Input $text
    if ($null -ne $d) {
        return (Report-FromExport $d $path)
    }
    return (Report-FromMText $text $name $path)
}

function Build-ReportFromText([string]$text, [string]$name, [string]$fileLabel) {
    if ($null -eq $fileLabel) { $fileLabel = '(pasted)' }
    $d = Split-Input $text
    if ($null -ne $d) {
        return (Report-FromExport $d $fileLabel)
    }
    return (Report-FromMText $text $name $fileLabel)
}

# Python universal newlines: open(path, encoding="utf-8") converts \r\n and \r to \n
function Read-InputText([string]$path) {
    $bytes = [System.IO.File]::ReadAllBytes($path)
    $text = $script:Utf8Strict.GetString($bytes)
    return $text.Replace("`r`n", "`n").Replace("`r", "`n")
}

function Scrub-Secrets($text) {
    if (-not ($text -is [string])) { return $text }
    $text = [regex]::Replace($text, $script:RedactCredRx, '${1}${2}«redacted»')
    return [regex]::Replace($text, $script:RedactLongRx, '«redacted»')
}

function Scrub-Object($o) {
    if ($null -eq $o) { return $null }
    if ($o -is [System.Management.Automation.PSCustomObject]) {
        $new = New-Object PSObject
        foreach ($prop in $o.PSObject.Properties) {
            $new | Add-Member -NotePropertyName $prop.Name -NotePropertyValue (Scrub-Object $prop.Value)
        }
        return $new
    }
    if (($o -is [System.Collections.IEnumerable]) -and (-not ($o -is [string]))) {
        $arr = @($o)
        $out = New-Object System.Collections.ArrayList
        foreach ($item in $arr) { [void]$out.Add((Scrub-Object $item)) }
        return ,$out
    }
    return (Scrub-Secrets $o)
}

function Apply-Redaction($r) {
    # Mask secret-like values: secret-named params wholesale, GUID-shaped param
    # values wholesale, credential assignments and long opaque tokens elsewhere.
    foreach ($p in $r.Params) {
        $nm = [string]$p.Name
        if (-not $nm) { $nm = '' }
        $rx = Get-CachedRegex($script:RedactKwRx)
        $grx = Get-CachedRegex($script:GuidValueRx)
        if ($rx.IsMatch($nm) -or $grx.IsMatch([string]$p.Value)) {
            $p.Value = '«redacted»'
        } else {
            $p.Value = (Scrub-Secrets $p.Value)
        }
    }
    foreach ($key in @($r.Sources.Keys)) {
        $entry = $r.Sources[$key]
        $entry.Detail = (Scrub-Secrets $entry.Detail)
    }
    $r.ConnOverrides = (Scrub-Object $r.ConnOverrides)
}

function Assemble($name, $description, $modified, $outfmt, $fileLabel, $doc, $qmeta, $connOverrides, $entities) {
    # Shared report pipeline — both input paths end up here.
    $queries = Parse-Document $doc
    $g = Dep-Graph $queries

    $upstream = $false
    foreach ($c in @($connOverrides)) {
        $dumped = Py-Json-Dump $c
        if ($dumped.IndexOf('PowerPlatformDataflows', [System.StringComparison]::Ordinal) -ge 0) {
            $upstream = $true
            break
        }
    }

    # qmeta mirror: case-sensitive, insertion-ordered (Python dict semantics)
    $qmetaMap = New-Object System.Collections.Specialized.OrderedDictionary
    if ($null -ne $qmeta) {
        foreach ($prop in $qmeta.PSObject.Properties) { $qmetaMap[$prop.Name] = $prop.Value }
    }

    # --- sources (deduped by connector+connection or entity) ---
    $sources = New-Object System.Collections.Specialized.OrderedDictionary
    $querySources = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($qname in @($queries.Keys)) {
        $pair = Classify-Source $queries[$qname] $queries $upstream
        $kind = $pair[0]
        $detail = $pair[1]
        if ((Py-CEq $kind 'shared-query') -or (Py-CEq $kind 'unknown')) { continue }
        $detailEff = $detail
        if (-not $detailEff) { $detailEff = 'n/a' }
        $key = $kind + [char]0x1F + $detailEff
        if (-not $sources.Contains($key)) {
            $entry = New-Object PSObject
            $entry | Add-Member -NotePropertyName Kind -NotePropertyValue $kind
            $entry | Add-Member -NotePropertyName Detail -NotePropertyValue $detailEff
            $entry | Add-Member -NotePropertyName Queries -NotePropertyValue (New-Object 'System.Collections.Generic.List[string]')
            $sources[$key] = $entry
        }
        [void]$sources[$key].Queries.Add($qname)
        $querySources[$qname] = @($kind, $detail)
    }

    # --- steps ---
    $allNames = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($n in @($queries.Keys)) { [void]$allNames.Add($n) }
    $stepsReport = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($qname in @($queries.Keys)) {
        $q = $queries[$qname]
        $stepList = New-Object System.Collections.ArrayList
        foreach ($s in $q.Steps) {
            $stepObj = New-Object PSObject
            $stepObj | Add-Member -NotePropertyName Name -NotePropertyValue $s.Name
            $stepObj | Add-Member -NotePropertyName Fn -NotePropertyValue (First-Function $s.Expr)
            $stepObj | Add-Member -NotePropertyName Flags -NotePropertyValue (Lint-Expression $s.Expr $allNames)
            [void]$stepList.Add($stepObj)
        }
        $load = $null
        if ($qmetaMap.Contains($qname)) {
            $load = Get-JsonProp $qmetaMap[$qname] 'loadEnabled' $null
        }
        $srcPair = $null
        if ($querySources.Contains($qname)) { $srcPair = $querySources[$qname] }
        $info = New-Object PSObject
        $info | Add-Member -NotePropertyName Steps -NotePropertyValue $stepList
        $info | Add-Member -NotePropertyName LoadEnabled -NotePropertyValue $load
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $srcPair
        $stepsReport[$qname] = $info
    }

    # --- outputs ---
    $outputs = New-Object System.Collections.ArrayList
    foreach ($e in @($entities)) {
        $cols = New-Object System.Collections.ArrayList
        $attrs = Get-JsonProp $e 'attributes' $null
        if ($null -ne $attrs) {
            foreach ($a in @($attrs)) {
                [void]$cols.Add(@((Get-JsonProp $a 'name' $null), (Get-JsonProp $a 'dataType' '')))
            }
        }
        $refresh = ''
        $policy = Get-JsonProp $e 'pbi:refreshPolicy' $null
        if ($null -ne $policy) {
            $loc = Get-JsonProp $policy 'location' ''
            if ($null -ne $loc) { $refresh = [string]$loc }
        }
        $o = New-Object PSObject
        $o | Add-Member -NotePropertyName Name -NotePropertyValue (Get-JsonProp $e 'name' $null)
        $o | Add-Member -NotePropertyName Description -NotePropertyValue (Get-JsonProp $e 'description' '')
        $o | Add-Member -NotePropertyName Columns -NotePropertyValue $cols
        $o | Add-Member -NotePropertyName RefreshLocation -NotePropertyValue $refresh
        [void]$outputs.Add($o)
    }

    # --- parameters (PQ parameter queries) ---
    $params = New-Object System.Collections.ArrayList
    foreach ($qname in @($queries.Keys)) {
        $q = $queries[$qname]
        if (-not $q.IsParameter) { continue }
        $meta = $q.ParamMeta
        $typeRaw = [string](Get-DictValue $meta 'Type' '')
        $ptype = ([regex]::Replace($typeRaw, $script:TypePrefixRx, '')).Trim()
        if (-not $ptype) { $ptype = 'n/a' }
        $reqRaw = [string](Get-DictValue $meta 'IsParameterQueryRequired' '')
        $reqLower = $reqRaw.ToLowerInvariant()
        if (Py-CEq $reqLower 'true') { $required = 'yes' }
        elseif (Py-CEq $reqLower 'false') { $required = 'no' }
        else { $required = '—' }
        $val = [string]$q.ParamValue
        if (-not $val) { $val = '—' }
        if ((Py-Len $val) -gt 160) { $val = (Py-Left $val 157) + '…' }
        $usedBy = New-Object 'System.Collections.Generic.List[string]'
        $oneName = New-Object 'System.Collections.Generic.HashSet[string]'
        [void]$oneName.Add($qname)
        foreach ($n in @($queries.Keys)) {
            if (-not (Py-CEq $n $qname)) {
                $refs = Referenced-Queries $queries[$n].Expr $oneName
                if ($refs.Count -gt 0) { $usedBy.Add($n) }
            }
        }
        Sort-Ordinal $usedBy | Out-Null
        $p = New-Object PSObject
        $p | Add-Member -NotePropertyName Name -NotePropertyValue $qname
        $p | Add-Member -NotePropertyName Type -NotePropertyValue $ptype
        $p | Add-Member -NotePropertyName Required -NotePropertyValue $required
        $p | Add-Member -NotePropertyName Value -NotePropertyValue $val
        $p | Add-Member -NotePropertyName UsedBy -NotePropertyValue $usedBy
        [void]$params.Add($p)
    }

    # --- lineage: output -> leaves ---
    $outLineage = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($o in $outputs) {
        $oname = [string]$o.Name
        $leavesSorted = @()
        $extsSorted = @()
        if (-not [string]::IsNullOrEmpty($oname)) {
            if ($queries.Contains($oname)) {
                $res = Leaves-Of $oname $g $queries
                $leavesSorted = $res.Leaves
                $extsSorted = $res.Exts
            }
        }
        $lin = New-Object PSObject
        $lin | Add-Member -NotePropertyName Leaves -NotePropertyValue $leavesSorted
        $lin | Add-Member -NotePropertyName Exts -NotePropertyValue $extsSorted
        $outLineage[$oname] = $lin
    }

    $lintCounts = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
    foreach ($qname in @($stepsReport.Keys)) {
        foreach ($s in $stepsReport[$qname].Steps) {
            foreach ($c in $s.Flags) {
                if ($lintCounts.ContainsKey($c)) { $lintCounts[$c] = $lintCounts[$c] + 1 }
                else { $lintCounts[$c] = 1 }
            }
        }
    }
    $lintKeys = New-Object 'System.Collections.Generic.List[string]'
    foreach ($k in $lintCounts.Keys) { $lintKeys.Add($k) }
    Sort-Ordinal $lintKeys | Out-Null
    $lintSorted = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($k in $lintKeys) { $lintSorted[$k] = $lintCounts[$k] }

    $r = New-Object PSObject
    $r | Add-Member -NotePropertyName Lint -NotePropertyValue $lintSorted
    $r | Add-Member -NotePropertyName File -NotePropertyValue $fileLabel
    $r | Add-Member -NotePropertyName Name -NotePropertyValue $name
    $r | Add-Member -NotePropertyName Description -NotePropertyValue $description
    $r | Add-Member -NotePropertyName Modified -NotePropertyValue $modified
    $r | Add-Member -NotePropertyName Outfmt -NotePropertyValue $outfmt
    $r | Add-Member -NotePropertyName Sources -NotePropertyValue $sources
    $r | Add-Member -NotePropertyName StepsReport -NotePropertyValue $stepsReport
    $r | Add-Member -NotePropertyName Outputs -NotePropertyValue $outputs
    $r | Add-Member -NotePropertyName Params -NotePropertyValue $params
    $r | Add-Member -NotePropertyName OutLineage -NotePropertyValue $outLineage
    $r | Add-Member -NotePropertyName ConnOverrides -NotePropertyValue $connOverrides
    $r | Add-Member -NotePropertyName QueryCount -NotePropertyValue $queries.Count
    $r | Add-Member -NotePropertyName Upstream -NotePropertyValue $upstream
    return $r
}

# ---------------------------------------------------------------------------
# Rendering
# ---------------------------------------------------------------------------
function Render-Markdown($r) {
    $L = New-Object 'System.Collections.Generic.List[string]'
    $L.Add('# ' + $r.Name)
    $L.Add('')
    if ($r.Description) {
        $L.Add('> ' + $r.Description)
        $L.Add('')
    }
    $L.Add('- **File:** `' + $r.File + '`')
    if ($r.Modified) {
        $L.Add('- **Modified:** ' + $r.Modified)
    }
    $L.Add('- **Shared queries:** ' + $r.QueryCount)
    $L.Add('- **Parameters:** ' + $r.Params.Count)
    if ($r.Lint.Count -gt 0) {
        $items = @()
        foreach ($c in @($r.Lint.Keys)) { $items += ('`' + $c + '` ×' + $r.Lint[$c]) }
        $L.Add('- **Lint:** ' + ($items -join ', '))
    } else {
        $L.Add('- **Lint:** clean — no inefficient step patterns flagged')
    }
    if ($r.Upstream) {
        $L.Add('- **Consumes upstream dataflows** (PowerPlatformDataflows connection)')
    }
    $L.Add('')

    # parameters
    $L.Add('## 1. Parameters')
    $L.Add('')
    if ($r.Params.Count -eq 0) {
        $L.Add('_No parameters — this dataflow declares no parameter queries._')
        $L.Add('')
    } else {
        $L.Add('| Parameter | Type | Required | Value / source | Used by |')
        $L.Add('|-----------|------|----------|----------------|---------|')
        foreach ($p in $r.Params) {
            $ubParts = @()
            foreach ($q in $p.UsedBy) { $ubParts += ('`' + $q + '`') }
            $ub = $ubParts -join ', '
            if (-not $ub) { $ub = '—' }
            $L.Add('| `' + $p.Name + '` | ' + $p.Type + ' | ' + $p.Required + ' | `' + $p.Value + '` | ' + $ub + ' |')
        }
        $L.Add('')
        $L.Add('> PQ parameter queries — flagged `IsParameterQuery = true` in the mashup document. ' +
                'A `binary` parameter bound to a sample-file query holds the sample file the flow ' +
                'transforms; typed value parameters hold their literal value.')
        $L.Add('')
    }

    # sources
    $L.Add('## 2. Data Sources')
    $L.Add('')
    if ($r.Sources.Count -eq 0) {
        $L.Add('_No direct external connectors found._')
        $L.Add('')
    } else {
        $L.Add('| # | Type | Connection / Entity | Used by queries |')
        $L.Add('|---|------|---------------------|-----------------|')
        $i = 0
        foreach ($key in @($r.Sources.Keys)) {
            $i++
            $s = $r.Sources[$key]
            $dqParts = @()
            foreach ($q in $s.Queries) { $dqParts += ('`' + $q + '`') }
            $dq = $dqParts -join ', '
            $L.Add('| ' + $i + ' | **' + $s.Kind + '** | `' + $s.Detail + '` | ' + $dq + ' |')
        }
        $L.Add('')
        # NOTE: mirrors pqdoc.py exactly — there `kinds` is a set of (kind, detail)
        # tuple keys, so these membership checks are always false and the notes
        # below are dead code in BOTH tools. Reproduced for byte-identical output.
        $kinds = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($key in @($r.Sources.Keys)) { [void]$kinds.Add($key) }
        if ($kinds.Contains('parameter')) {
            $L.Add('> `parameter` = a sample-file binary parameter (PQ parameter query).')
            $L.Add('')
        }
        if ($kinds.Contains('upstream-dataflow') -or $kinds.Contains('external-entity')) {
            $L.Add('> Upstream-entity rows mean this flow reads a table published by ANOTHER dataflow — follow that name to the upstream flow that publishes it.')
            $L.Add('')
        }
    }

    # steps
    $L.Add('## 3. Transformation Steps (per query)')
    $L.Add('')
    if ($r.Lint.Count -gt 0) {
        $L.Add('> Lint flags (text heuristics on step expressions — review as hints, not gospel):')
        foreach ($c in @($r.Lint.Keys)) {
            $L.Add('> - `' + $c + '` — ' + $script:LintDoc[$c])
        }
        $L.Add('')
    }
    foreach ($qname in @($r.StepsReport.Keys)) {
        $info = $r.StepsReport[$qname]
        $src = $info.Source
        if ($null -ne $src) {
            $srcTxt = 'source: `' + $src[0] + '`'
            if ($src[1]) { $srcTxt += ' — `' + $src[1] + '`' }
        } else {
            $srcTxt = 'source: (references another query)'
        }
        $load = $info.LoadEnabled
        if ($load -is [bool]) {
            if ($load) { $loadTxt = '→ loads to output' } else { $loadTxt = '**not loaded** (disabled)' }
        } elseif ($null -eq $load) {
            $loadTxt = 'no load flag'
        } else {
            $loadTxt = ''
        }
        $L.Add('### `' + $qname + '`')
        $L.Add('')
        $L.Add('_' + $srcTxt + ' · ' + $loadTxt + '_')
        $L.Add('')
        if ($info.Steps.Count -eq 0) {
            $L.Add('_no steps found_')
            $L.Add('')
            continue
        }
        $L.Add('| # | Step name | Function | Lint |')
        $L.Add('|---|-----------|----------|------|')
        $i = 0
        foreach ($s in $info.Steps) {
            $i++
            if ($s.Fn) { $fn = '`' + $s.Fn + '`' } else { $fn = '—' }
            $flagParts = @()
            foreach ($c in $s.Flags) { $flagParts += ('`' + $c + '`') }
            $fl = $flagParts -join ' '
            $L.Add('| ' + $i + ' | ' + $s.Name + ' | ' + $fn + ' | ' + $fl + ' |')
        }
        $L.Add('')
    }

    # outputs
    $L.Add('## 4. Output Tables')
    $L.Add('')
    if ($r.Outputs.Count -eq 0) {
        $L.Add('_No output entities declared._')
        $L.Add('')
    }
    foreach ($o in $r.Outputs) {
        $L.Add('### `' + $o.Name + '`')
        $L.Add('')
        if ($o.Description) {
            $L.Add('> ' + $o.Description)
            $L.Add('')
        }
        if ($o.RefreshLocation) {
            $L.Add('- **Refresh location:** `' + $o.RefreshLocation + '`')
        }
        $L.Add('- **Columns: ' + $o.Columns.Count + '**')
        $L.Add('')
        $L.Add('| Column | Type |')
        $L.Add('|--------|------|')
        foreach ($col in $o.Columns) {
            $L.Add('| ' + $col[0] + ' | ' + $col[1] + ' |')
        }
        $L.Add('')
    }

    # lineage
    $L.Add('## 5. Lineage — output ← sources')
    $L.Add('')
    foreach ($o in $r.Outputs) {
        $lin = $null
        if ($r.OutLineage.Contains([string]$o.Name)) { $lin = $r.OutLineage[[string]$o.Name] }
        $parts = @()
        $parts += ('`' + $o.Name + '`')
        if ($null -ne $lin) {
            foreach ($pair in @($lin.Leaves)) {
                $leaf = [string]$pair[0]
                $detail = [string]$pair[1]
                if ($script:KindMap.Contains($leaf)) { $marker = $script:KindMap[$leaf] } else { $marker = $leaf }
                $parts += ($marker + ': `' + $detail + '`')
            }
            foreach ($ext in @($lin.Exts)) {
                $parts += ('⬆ upstream dataflow: `' + $ext + '`')
            }
        }
        $rev = @($parts)
        [Array]::Reverse($rev)
        $L.Add(($rev -join ' ← ') + '  ')
    }
    $L.Add('')

    # conn overrides
    $co = @($r.ConnOverrides)
    if (($null -ne $r.ConnOverrides) -and ($co.Count -gt 0)) {
        $L.Add('## 6. Connection Overrides')
        $L.Add('')
        foreach ($c in $co) {
            $L.Add('- ' + (Py-Json-Dump $c))
        }
        $L.Add('')
    }

    $L.Add('---')
    $L.Add('_Generated by pqdoc from `' + $r.File + '`_')
    $L.Add('')
    return [string]::Join("`n", @($L))
}

$script:KindMap = New-Object System.Collections.Specialized.OrderedDictionary
$script:KindMap.Add('parameter', '📁 sample-file param')
$script:KindMap.Add('embedded-binary', '📄 binary doc')
$script:KindMap.Add('upstream-dataflow', '⬆ upstream dataflow')
$script:KindMap.Add('external-entity', '⬆ external entity')

function Render-Summary($r) {
    $lines = @()
    $lines += ('== ' + $r.Name + ' (' + $r.File + ') ==')
    $lines += ('  sources ' + $r.Sources.Count + ' · params ' + $r.Params.Count + ' · queries ' + $r.QueryCount + ' · outputs ' + $r.Outputs.Count)
    if ($r.Lint.Count -gt 0) {
        $items = @()
        foreach ($c in @($r.Lint.Keys)) { $items += ($c + ' ×' + $r.Lint[$c]) }
        $lines += ('  LINT  ' + ($items -join ' · '))
    }
    foreach ($p in $r.Params) {
        $ub = @($p.UsedBy) -join ', '
        if (-not $ub) { $ub = '—' }
        $lines += ('    PAR  ' + $p.Name + ' (' + $p.Type + ', required=' + $p.Required + ')  used by: ' + $ub)
    }
    foreach ($key in @($r.Sources.Keys)) {
        $s = $r.Sources[$key]
        $lines += ('    SRC  ' + ([string]$s.Kind).PadRight(18) + ' ' + $s.Detail + '   ← ' + (@($s.Queries) -join ', '))
    }
    foreach ($o in $r.Outputs) {
        $lin = $null
        if ($r.OutLineage.Contains([string]$o.Name)) { $lin = $r.OutLineage[[string]$o.Name] }
        $parts = @()
        if ($null -ne $lin) {
            foreach ($pair in @($lin.Leaves)) {
                $parts += ([string]$pair[0] + ':' + [string]$pair[1])
            }
            foreach ($ext in @($lin.Exts)) {
                $parts += ('UPSTREAM:' + $ext)
            }
        }
        $joined = $parts -join ' + '
        if (-not $joined) { $joined = '?' }
        $lines += ('    OUT  ' + $o.Name + ' (' + $o.Columns.Count + ' cols)   ←  ' + $joined)
    }
    return [string]::Join("`n", @($lines))
}

# ---------------------------------------------------------------------------
# serve mode: paste page + JSON render endpoint
# ---------------------------------------------------------------------------
$script:Page = @'
<!doctype html>
<html lang="en-GB">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>pqdoc — Power Query M documentation</title>
<style>
:root{color-scheme:light dark}
body{font:15px/1.5 system-ui,sans-serif;margin:0;padding:1.5rem;max-width:60rem;margin-inline:auto}
h1{font-size:1.3rem;margin:0 0 1rem}
textarea{width:100%;min-height:14rem;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:.85rem;box-sizing:border-box}
.row{display:flex;flex-wrap:wrap;gap:.75rem;align-items:center;margin:.75rem 0}
.row label{display:flex;gap:.35rem;align-items:center}
input[type=text]{padding:.35rem .5rem;min-width:12rem}
button{padding:.45rem 1rem;cursor:pointer}
pre#summary{background:rgba(127,127,127,.12);padding:.75rem;overflow-x:auto;font-size:.8rem}
#out{border:1px solid rgba(127,127,127,.35);border-radius:.4rem;padding:1rem;margin-top:.75rem;overflow-x:auto}
#out table{border-collapse:collapse;margin:.5rem 0}
#out th,#out td{border:1px solid rgba(127,127,127,.4);padding:.2rem .5rem;font-size:.85rem}
#out code{font-size:.85em}
#out blockquote{border-left:3px solid rgba(127,127,127,.5);margin:.5rem 0;padding:.1rem .75rem;color:inherit;opacity:.85}
.err{color:#c0392b;font-weight:600}
</style>
</head>
<body>
<h1>pqdoc — document Power Query M</h1>
<div class="row">
  <label>Query name <input type="text" id="qname" placeholder="(optional — names a bare pasted query)"></label>
  <label><input type="checkbox" id="redact"> Redact secrets</label>
  <label>File <input type="file" id="file" accept=".json,.m,.txt,.pq"></label>
  <button id="go">Render</button>
  <button id="dl" disabled>Download .md</button>
</div>
<textarea id="mtext" placeholder="Paste M here — a whole Advanced Editor document, or a bare let ... in query. Or pick a .json / .m / .txt / .pq file."></textarea>
<pre id="summary" hidden></pre>
<div id="out" hidden></div>
<script>
"use strict";
const $ = id => document.getElementById(id);
const esc = s => s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
const inline = s => esc(s)
  .replace(/\*\*([^*]+)\*\*/g,"<strong>$1</strong>")
  .replace(/`([^`]+)`/g,"<code>$1</code>");
// Minimal markdown renderer: headings, pipe tables, bold, inline code,
// blockquotes, bullet lists, hr. No libraries.
function mdToHtml(md){
  const lines = md.split("\n");
  const out = [];
  let i = 0;
  while (i < lines.length){
    const line = lines[i];
    let m;
    if ((m = line.match(/^(#{1,6})\s+(.*)$/))){
      out.push(`<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`); i++; continue;
    }
    if (/^\s*(-{3,}|\*{3,})\s*$/.test(line)){ out.push("<hr>"); i++; continue; }
    if (/^\s*>/.test(line)){
      const buf = [];
      while (i < lines.length && /^\s*>/.test(lines[i])){
        buf.push(lines[i].replace(/^\s*>\s?/,"")); i++;
      }
      out.push("<blockquote>" + inline(buf.join(" ")) + "</blockquote>"); continue;
    }
    if (/^\s*[-*]\s+/.test(line)){
      const buf = [];
      while (i < lines.length && /^\s*[-*]\s+/.test(lines[i])){
        buf.push("<li>" + inline(lines[i].replace(/^\s*[-*]\s+/,"")) + "</li>"); i++;
      }
      out.push("<ul>" + buf.join("") + "</ul>"); continue;
    }
    if (/^\s*\|/.test(line)){
      const rows = [];
      while (i < lines.length && /^\s*\|/.test(lines[i])){ rows.push(lines[i].trim()); i++; }
      let t = "<table>";
      rows.forEach((r, idx) => {
        const cells = r.replace(/^\||\|$/g,"").split("|").map(c => inline(c.trim()));
        if (cells.every(c => /^:?-{2,}:?$/.test(c))) return;  // separator row
        const tag = idx === 0 ? "th" : "td";
        t += "<tr>" + cells.map(c => `<${tag}>${c}</${tag}>`).join("") + "</tr>";
      });
      out.push(t + "</table>"); continue;
    }
    if (line.trim() === ""){ i++; continue; }
    out.push("<p>" + inline(line) + "</p>"); i++;
  }
  return out.join("\n");
}
let lastMarkdown = "";
async function render(){
  const body = {text: $("mtext").value, name: $("qname").value.trim(), redact: $("redact").checked};
  const out = $("out"), sum = $("summary"), dl = $("dl");
  out.hidden = sum.hidden = true; dl.disabled = true;
  try{
    const res = await fetch("/render", {method:"POST",
      headers:{"Content-Type":"application/json"}, body:JSON.stringify(body)});
    const data = await res.json();
    if (data.error){ out.innerHTML = `<p class="err">${esc(data.error)}</p>`; out.hidden = false; return; }
    lastMarkdown = data.markdown;
    out.innerHTML = mdToHtml(data.markdown);
    sum.textContent = data.summary;
    out.hidden = sum.hidden = false;
    dl.disabled = false;
  }catch(e){
    out.innerHTML = `<p class="err">${esc(String(e))}</p>`; out.hidden = false;
  }
}
$("go").addEventListener("click", render);
$("mtext").addEventListener("keydown", e => { if ((e.ctrlKey||e.metaKey) && e.key === "Enter") render(); });
$("file").addEventListener("change", function(){
  const f = this.files[0];
  if (!f) return;
  const rd = new FileReader();
  rd.onload = () => { $("mtext").value = rd.result; };
  rd.readAsText(f);
});
$("dl").addEventListener("click", () => {
  const blob = new Blob([lastMarkdown], {type:"text/markdown"});
  const a = document.createElement("a");
  const m = lastMarkdown.match(/^#\s+(.+)$/m);
  a.download = ((m ? m[1] : "pqdoc").replace(/[^\w -]+/g,"").trim().replace(/\s+/g,"-").toLowerCase()) + ".pqdoc.md";
  a.href = URL.createObjectURL(blob);
  a.click();
  URL.revokeObjectURL(a.href);
});
</script>
</body>
</html>
'@
# The Python _PAGE ends with a trailing newline (its closing """ sits on the next
# line); normalise line endings so the served bytes match on any platform.
$script:Page = $script:Page.Replace("`r`n", "`n").Replace("`r", "`n") + "`n"

function Send-JsonBody {
    param($resp, [int]$code, [string]$json)
    $bytes = $script:Utf8NoBom.GetBytes($json)
    $resp.StatusCode = $code
    $resp.ContentType = 'application/json; charset=utf-8'
    $resp.ContentLength64 = $bytes.Length
    $resp.OutputStream.Write($bytes, 0, $bytes.Length)
    $resp.OutputStream.Flush()
}

function Handle-Request($ctx) {
    $req = $ctx.Request
    $resp = $ctx.Response
    try {
        $pathOnly = $req.RawUrl.Split('?')[0]
        if ($req.HttpMethod -eq 'GET') {
            if ((Py-CEq $pathOnly '/') -or (Py-CEq $pathOnly '')) {
                $bytes = $script:Utf8NoBom.GetBytes($script:Page)
                $resp.StatusCode = 200
                $resp.ContentType = 'text/html; charset=utf-8'
                $resp.ContentLength64 = $bytes.Length
                $resp.OutputStream.Write($bytes, 0, $bytes.Length)
                $resp.OutputStream.Flush()
            } else {
                Send-JsonBody $resp 404 '{"error": "not found"}'
            }
        } elseif ($req.HttpMethod -eq 'POST') {
            if (Py-CEq $pathOnly '/render') {
                # --- read body ---
                $payload = $null
                try {
                    $ms = New-Object System.IO.MemoryStream
                    $buf = New-Object byte[] 65536
                    while ($true) {
                        $n = $req.InputStream.Read($buf, 0, $buf.Length)
                        if ($n -le 0) { break }
                        $ms.Write($buf, 0, $n)
                    }
                    $bodyBytes = $ms.ToArray()
                    $ms.Dispose()
                    $bodyText = ''
                    if ($bodyBytes.Length -gt 0) { $bodyText = $script:Utf8Strict.GetString($bodyBytes) }
                    if (-not $bodyText) {
                        $payload = New-Object PSObject          # Python: b"{}"
                    } else {
                        $payload = Py-Json-Load $bodyText
                    }
                    if (-not ($payload -is [System.Management.Automation.PSCustomObject])) {
                        throw 'expected a JSON object'
                    }
                } catch {
                    Send-JsonBody $resp 400 ('{"error": "bad request: ' + ($_.Exception.Message.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n')) + '"}')
                    return
                }
                # --- render ---
                try {
                    $text = ''
                    $t = Get-JsonProp $payload 'text' $null
                    if ($t) { $text = [string]$t }
                    $nameArg = $null
                    $n2 = Get-JsonProp $payload 'name' $null
                    if ($n2) { $nameArg = [string]$n2 }
                    $r = Build-ReportFromText $text $nameArg '(pasted)'
                    $doRedact = $false
                    $rv = Get-JsonProp $payload 'redact' $null
                    if ($rv) { $doRedact = $true }
                    if ($doRedact) { Apply-Redaction $r }
                    $md = Render-Markdown $r
                    $sum = Render-Summary $r
                    $json = '{"markdown": ' + (Py-Json-Encode-String $md) + ', "summary": ' + (Py-Json-Encode-String $sum) + '}'
                    Send-JsonBody $resp 200 $json
                } catch {
                    Send-JsonBody $resp 400 ('{"error": "' + ($_.Exception.Message.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n')) + '"}')
                }
            } else {
                Send-JsonBody $resp 404 '{"error": "not found"}'
            }
        } else {
            # Python BaseHTTPRequestHandler answers 501 for unsupported methods
            $resp.StatusCode = 501
            $resp.ContentLength64 = 0
        }
    } catch {
        try { $resp.StatusCode = 500; $resp.ContentLength64 = 0 } catch { }
    } finally {
        try { $resp.Close() } catch { }
    }
}

function Serve-Main([string]$bindHost, [int]$bindPort) {
    $prefixHost = $bindHost
    if ((Py-CEq $prefixHost '0.0.0.0') -or (Py-CEq $prefixHost '*') -or (Py-CEq $prefixHost '+')) {
        $prefixHost = '+'
    }
    $prefix = 'http://' + $prefixHost + ':' + $bindPort + '/'
    $listener = New-Object System.Net.HttpListener
    try {
        $listener.Prefixes.Add($prefix)
    } catch {
        [Console]::Error.WriteLine('!! cannot bind ' + $bindHost + ':' + $bindPort + ': ' + $_.Exception.Message)
        exit 1
    }
    try {
        $listener.Start()
    } catch {
        [Console]::Error.WriteLine('!! cannot bind ' + $bindHost + ':' + $bindPort + ': ' + $_.Exception.Message)
        exit 1
    }
    Write-Output ('pqdoc serve — http://' + $bindHost + ':' + $bindPort + '/ — Ctrl-C to stop')
    try {
        while ($listener.IsListening) {
            $ctx = $null
            try {
                $ctx = $listener.GetContext()
            } catch {
                break   # listener stopped / closed
            }
            if ($null -eq $ctx) { break }
            Handle-Request $ctx
        }
    } finally {
        try { $listener.Close() } catch { }
    }
}

# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
$argv = @($args)

if ($argv.Count -ge 1 -and (Py-CEq ([string]$argv[0]) 'serve')) {
    $bindHost = '0.0.0.0'
    $bindPort = 8000
    for ($i = 1; $i -lt $argv.Count; $i++) {
        $a = [string]$argv[$i]
        if (Py-CEq $a '--host') {
            $i++
            if ($i -lt $argv.Count) { $bindHost = [string]$argv[$i] }
        } elseif ($a -clike '--host=*') {
            $bindHost = $a.Substring(7)
        } elseif (Py-CEq $a '--port') {
            $i++
            if ($i -lt $argv.Count) {
                try { $bindPort = [int]([string]$argv[$i]) }
                catch { [Console]::Error.WriteLine('!! invalid port: ' + $argv[$i]); exit 2 }
            }
        } elseif ($a -clike '--port=*') {
            try { $bindPort = [int]$a.Substring(7) }
            catch { [Console]::Error.WriteLine('!! invalid port: ' + $a.Substring(7)); exit 2 }
        }
        # extra positional args are ignored (argparse would error; we don't crash)
    }
    Serve-Main $bindHost $bindPort
    exit 0
}

# --- file mode (loose argparse equivalent) ---
$files = New-Object 'System.Collections.Generic.List[string]'
$outdir = $null
$redact = $false
$name = $null
$endOfOptions = $false
$i = 0
while ($i -lt $argv.Count) {
    $a = [string]$argv[$i]
    if ($endOfOptions) {
        $files.Add($a)
    } elseif (Py-CEq $a '--') {
        $endOfOptions = $true
    } elseif (Py-CEq $a '--redact') {
        $redact = $true
    } elseif ((Py-CEq $a '-o') -or (Py-CEq $a '--outdir')) {
        $i++
        if ($i -lt $argv.Count) { $outdir = [string]$argv[$i] }
        else { [Console]::Error.WriteLine('!! option requires a value: ' + $a); exit 2 }
    } elseif ($a -clike '--outdir=*') {
        $outdir = $a.Substring(9)
    } elseif (Py-CEq $a '--name') {
        $i++
        if ($i -lt $argv.Count) { $name = [string]$argv[$i] }
        else { [Console]::Error.WriteLine('!! option requires a value: ' + $a); exit 2 }
    } elseif ($a -clike '--name=*') {
        $name = $a.Substring(7)
    } elseif (($a.Length -gt 2) -and ($a[0] -eq '-') -and ($a[1] -eq 'o') -and (-not $a.StartsWith('--'))) {
        $outdir = $a.Substring(2)     # -oVALUE attached form
    } else {
        $files.Add($a)
    }
    $i++
}

if ($files.Count -eq 0) {
    [Console]::Error.WriteLine('!! no input files (usage: pqdoc.ps1 FILE... [-o OUTDIR] [--redact] [--name NAME]  |  pqdoc.ps1 serve [--host H] [--port P])')
    exit 2
}

$ok = New-Object 'System.Collections.Generic.List[string]'
$reports = New-Object System.Collections.ArrayList
foreach ($f in $files) {
    if (-not (Test-Path -LiteralPath $f -PathType Leaf)) {
        [Console]::Error.WriteLine('!! missing: ' + $f)
        continue
    }
    try {
        [void]$reports.Add((Build-Report $f $name))
        $ok.Add($f)
    } catch {
        $ex = $_.Exception
        if ($null -ne $ex -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        [Console]::Error.WriteLine('!! failed: ' + $f + ': ' + $ex.GetType().Name + '(' + $ex.Message.Replace("'", "") + ')')
    }
}

if ($redact) {
    foreach ($r in $reports) { Apply-Redaction $r }
}

# NOTE: $finalOutDir — PowerShell variable names are case-insensitive, so a
# distinct name from the parsed-arg $outdir is REQUIRED (they would collide).
$finalOutDir = $null
if ($ok.Count -gt 0) {
    if ($outdir) {
        $finalOutDir = $outdir
    } else {
        $finalOutDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($ok[0]))
    }
    [System.IO.Directory]::CreateDirectory($finalOutDir) | Out-Null
}
foreach ($r in $reports) {
    $md = [System.IO.Path]::Combine($finalOutDir, (Slugify $r.Name) + '.pqdoc.md')
    [System.IO.File]::WriteAllText($md, (Render-Markdown $r), $script:Utf8NoBom)
    Write-Output ('wrote ' + $md)
}
foreach ($r in $reports) {
    Write-Output ''
    Write-Output (Render-Summary $r)
    Write-Output ''
}
exit 0