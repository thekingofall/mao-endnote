param(
    [Parameter(Mandatory = $true)] [string]$InputPath,
    [Parameter(Mandatory = $true)] [string]$WorkPath,
    [ValidateRange(0, 1000000)] [int]$ExpectedRecordCount = 0,
    [ValidateRange(0, 1000000)] [int]$ExpectedBeforeCites = 0,
    [ValidateRange(0, 10000000)] [int]$ExpectedCiteNodeCount = 0
)

$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
$report = [ordered]@{
    status = 'runtime_not_tested'
    cwywTemplate = $null
    beforeCites = 0
    beforeCiteNodes = 0
    beforeRefLists = 0
    beforeFirstResult = $null
    probeResult = $null
    afterCites = 0
    afterCiteDataFields = 0
    afterCiteNodes = 0
    uniqueRecordCount = 0
    recordNumbers = @()
    missingRecordNumbers = @()
    unexpectedRecordNumbers = @()
    databaseIds = @()
    bibliographyEntries = 0
    citationOccurrenceHistogram = @{}
    libraryState = $null
    afterRefLists = 0
    afterFirstResult = $null
    reopenedRefLists = 0
    reopenedProbeResult = $null
    sourceSha256 = $null
    outputSha256 = $null
    saved = $false
}

function Test-IsPrimaryCiteCode {
    param([AllowEmptyString()] [string]$Code)
    return $Code.Trim() -match '^ADDIN\s+EN\.CITE(?:\s+<EndNote>|\s*$)'
}

function Get-ZipEntryText {
    param(
        [Parameter(Mandatory = $true)] [string]$ZipPath,
        [Parameter(Mandatory = $true)] [string]$EntryName
    )
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        $entry = $archive.GetEntry($EntryName)
        if (-not $entry) { throw "DOCX part is missing: $EntryName" }
        $stream = $entry.Open()
        try {
            $reader = New-Object IO.StreamReader($stream, [Text.Encoding]::UTF8, $true)
            try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        finally { $stream.Dispose() }
    }
    finally { $archive.Dispose() }
}

function Read-ComplexFields {
    param(
        [Parameter(Mandatory = $true)] [xml]$DocumentXml,
        [Parameter(Mandatory = $true)] [Xml.XmlNamespaceManager]$NamespaceManager
    )
    $wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $stack = New-Object Collections.ArrayList
    $fields = New-Object Collections.ArrayList
    $nodes = $DocumentXml.SelectNodes(
        '//w:body//*[self::w:fldChar or self::w:instrText]',
        $NamespaceManager
    )
    foreach ($node in $nodes) {
        if ($node.LocalName -eq 'fldChar') {
            $fieldType = $node.GetAttribute('fldCharType', $wordNamespace)
            if ($fieldType -eq 'begin') {
                $dataNode = $node.SelectSingleNode('./w:fldData', $NamespaceManager)
                $context = [pscustomobject]@{
                    Instruction = ''
                    FieldData = if ($dataNode) { $dataNode.InnerText } else { '' }
                    HasSeparate = $false
                    HasEnd = $false
                }
                [void]$stack.Add($context)
            }
            elseif ($fieldType -eq 'separate') {
                if ($stack.Count -eq 0) { throw 'Encountered a field separator without a field begin marker.' }
                $stack[$stack.Count - 1].HasSeparate = $true
            }
            elseif ($fieldType -eq 'end') {
                if ($stack.Count -eq 0) { throw 'Encountered a field end marker without a field begin marker.' }
                $context = $stack[$stack.Count - 1]
                $context.HasEnd = $true
                $stack.RemoveAt($stack.Count - 1)
                [void]$fields.Add($context)
            }
        }
        elseif ($node.LocalName -eq 'instrText' -and $stack.Count -gt 0) {
            $stack[$stack.Count - 1].Instruction += $node.InnerText
        }
    }
    if ($stack.Count -ne 0) { throw "DOCX contains $($stack.Count) unclosed complex fields." }
    return @($fields)
}

function Get-EndNotePayloadXml {
    param([Parameter(Mandatory = $true)]$Field)
    $instruction = ([string]$Field.Instruction).Trim()
    $match = [regex]::Match(
        $instruction,
        '^ADDIN\s+EN\.CITE\s+(?<payload><EndNote>.*</EndNote>)\s*$',
        [Text.RegularExpressions.RegexOptions]::Singleline
    )
    if ($match.Success) { return $match.Groups['payload'].Value }
    if ($instruction -notmatch '^ADDIN\s+EN\.CITE\s*$') {
        throw "Not a primary EndNote citation field: $instruction"
    }
    $encoded = [regex]::Replace([string]$Field.FieldData, '\s', '')
    if (-not $encoded) { throw 'A compact EndNote citation field has no w:fldData payload.' }
    $bytes = [Convert]::FromBase64String($encoded)
    $payload = [Text.Encoding]::UTF8.GetString($bytes)
    return $payload.TrimStart([char]0xFEFF)
}

function Test-EndNoteDocxStructure {
    param(
        [Parameter(Mandatory = $true)] [string]$DocxPath,
        [ValidateRange(0, 1000000)] [int]$ExpectedRecords = 0,
        [ValidateRange(0, 10000000)] [int]$ExpectedCiteNodes = 0,
        [ValidateRange(-1, 1000000)] [int]$ExpectedBibliographyEntries = -1,
        [AllowEmptyString()] [string]$ForbiddenVisibleText = ''
    )
    [xml]$documentXml = Get-ZipEntryText -ZipPath $DocxPath -EntryName 'word/document.xml'
    [xml]$settingsXml = Get-ZipEntryText -ZipPath $DocxPath -EntryName 'word/settings.xml'
    [xml]$stylesXml = Get-ZipEntryText -ZipPath $DocxPath -EntryName 'word/styles.xml'
    $wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $namespaceManager = New-Object Xml.XmlNamespaceManager($documentXml.NameTable)
    $namespaceManager.AddNamespace('w', $wordNamespace)
    $fields = Read-ComplexFields -DocumentXml $documentXml -NamespaceManager $namespaceManager
    $primaryFields = @($fields | Where-Object { Test-IsPrimaryCiteCode ([string]$_.Instruction) })
    $dataFields = @($fields | Where-Object { ([string]$_.Instruction).Trim() -match '^ADDIN\s+EN\.CITE\.DATA\s*$' })
    $referenceFields = @($fields | Where-Object { ([string]$_.Instruction).Trim() -match '^ADDIN\s+EN\.REFLIST\s*$' })
    $errors = New-Object Collections.Generic.List[string]
    $recordNumbers = New-Object Collections.Generic.List[int]
    $databaseIds = New-Object Collections.Generic.HashSet[string]

    if ($primaryFields.Count -lt 1) { $errors.Add('No primary ADDIN EN.CITE fields were found.') }
    if ($referenceFields.Count -ne 1) { $errors.Add("Expected one ADDIN EN.REFLIST field, found $($referenceFields.Count).") }
    $fieldIndex = 0
    foreach ($field in $primaryFields) {
        $fieldIndex += 1
        if (-not $field.HasSeparate -or -not $field.HasEnd) {
            $errors.Add("Citation field $fieldIndex is missing a separator or end marker.")
            continue
        }
        try {
            $payloadText = Get-EndNotePayloadXml -Field $field
            $payload = New-Object Xml.XmlDocument
            $payload.PreserveWhitespace = $true
            $payload.LoadXml($payloadText)
            $citeNodes = @($payload.SelectNodes('/EndNote/Cite'))
            if ($citeNodes.Count -eq 0) { throw 'Embedded EndNote XML contains no Cite nodes.' }
            foreach ($citeNode in $citeNodes) {
                $recNumNode = $citeNode.SelectSingleNode('./RecNum')
                $recordNumNode = $citeNode.SelectSingleNode('./record/rec-number')
                $keyNode = $citeNode.SelectSingleNode('./record/foreign-keys/key')
                if (-not $recNumNode -or -not $recordNumNode -or -not $keyNode) {
                    throw 'A Cite node is missing RecNum, record/rec-number, or foreign-keys/key.'
                }
                $recNum = [int]$recNumNode.InnerText
                $recordNum = [int]$recordNumNode.InnerText
                $keyNum = [int]$keyNode.InnerText
                if (($recNum -ne $recordNum) -or ($recNum -ne $keyNum)) {
                    throw "Record-number mismatch: RecNum=$recNum record=$recordNum key=$keyNum."
                }
                $databaseId = $keyNode.GetAttribute('db-id')
                if (-not $databaseId) { throw "Record $recNum has an empty db-id." }
                [void]$recordNumbers.Add($recNum)
                [void]$databaseIds.Add($databaseId)
            }
        }
        catch { $errors.Add("Citation field $fieldIndex is invalid: $($_.Exception.Message)") }
    }

    $uniqueRecords = @($recordNumbers | Sort-Object -Unique)
    $missingRecords = @()
    $unexpectedRecords = @()
    if ($ExpectedRecords -gt 0) {
        $missingRecords = @(1..$ExpectedRecords | Where-Object { $_ -notin $uniqueRecords })
        $unexpectedRecords = @($uniqueRecords | Where-Object { $_ -lt 1 -or $_ -gt $ExpectedRecords })
        if ($missingRecords.Count -gt 0) { $errors.Add("Missing EndNote records: $($missingRecords -join ', ').") }
        if ($unexpectedRecords.Count -gt 0) { $errors.Add("Unexpected EndNote records: $($unexpectedRecords -join ', ').") }
    }
    elseif ($uniqueRecords.Count -gt 0) {
        $expectedSequence = @(1..([int]($uniqueRecords | Measure-Object -Maximum).Maximum))
        if ((Compare-Object $expectedSequence $uniqueRecords).Count -ne 0) {
            $errors.Add('EndNote record numbers are not contiguous from 1 through the maximum record number.')
        }
    }
    if ($databaseIds.Count -ne 1) { $errors.Add("Citation payloads use $($databaseIds.Count) db-id values.") }
    if ($ExpectedCiteNodes -gt 0 -and $recordNumbers.Count -ne $ExpectedCiteNodes) {
        $errors.Add("Expected $ExpectedCiteNodes Cite nodes, found $($recordNumbers.Count).")
    }
    $visibleDocumentText = ($documentXml.SelectNodes('//w:t', $namespaceManager) |
        ForEach-Object { $_.InnerText }) -join ''
    if ($ForbiddenVisibleText -and $visibleDocumentText.Contains($ForbiddenVisibleText)) {
        $errors.Add('The saved DOCX still contains the CWYW probe placeholder.')
    }

    $stylesNamespace = New-Object Xml.XmlNamespaceManager($stylesXml.NameTable)
    $stylesNamespace.AddNamespace('w', $wordNamespace)
    $bibliographyStyleIds = New-Object Collections.Generic.HashSet[string]
    foreach ($styleNode in $stylesXml.SelectNodes('//w:style', $stylesNamespace)) {
        $styleId = $styleNode.GetAttribute('styleId', $wordNamespace)
        $nameNode = $styleNode.SelectSingleNode('./w:name', $stylesNamespace)
        $styleName = if ($nameNode) { $nameNode.GetAttribute('val', $wordNamespace) } else { '' }
        if ($styleId -eq 'EndNoteBibliography' -or $styleName -match '^EndNote\s*Bibliography$') {
            [void]$bibliographyStyleIds.Add($styleId)
        }
    }
    if ($bibliographyStyleIds.Count -eq 0) {
        $errors.Add('EndNoteBibliography style is missing.')
    }
    $bibliographyEntries = 0
    foreach ($paragraphStyle in $documentXml.SelectNodes('//w:p/w:pPr/w:pStyle', $namespaceManager)) {
        $paragraphStyleId = $paragraphStyle.GetAttribute('val', $wordNamespace)
        if ($bibliographyStyleIds.Contains($paragraphStyleId)) { $bibliographyEntries += 1 }
    }
    if ($ExpectedBibliographyEntries -ge 0 -and $bibliographyEntries -ne $ExpectedBibliographyEntries) {
        $errors.Add("Expected $ExpectedBibliographyEntries bibliography entries, found $bibliographyEntries.")
    }
    $settingsNamespace = New-Object Xml.XmlNamespaceManager($settingsXml.NameTable)
    $settingsNamespace.AddNamespace('w', $wordNamespace)
    $docVariables = @{}
    $libraryState = 'missing'
    foreach ($node in $settingsXml.SelectNodes('//w:docVar', $settingsNamespace)) {
        $name = $node.GetAttribute('name', $wordNamespace)
        $value = $node.GetAttribute('val', $wordNamespace)
        if ($name) { $docVariables[$name] = $value }
    }
    foreach ($requiredVariable in @('EN.InstantFormat', 'EN.Layout', 'EN.Libraries')) {
        if (-not $docVariables.ContainsKey($requiredVariable)) {
            $errors.Add("Document variable is missing: $requiredVariable.")
        }
    }
    if ($docVariables.ContainsKey('EN.Libraries')) {
        try {
            $libraryXml = New-Object Xml.XmlDocument
            $libraryXml.LoadXml($docVariables['EN.Libraries'])
            $libraryItem = $libraryXml.DocumentElement.SelectSingleNode('./item')
            if ($libraryItem) {
                $libraryState = 'linked'
                $libraryDbId = $libraryItem.GetAttribute('db-id')
                $libraryRecordNumbers = @(
                    $libraryItem.SelectNodes('./record-ids/item') |
                        ForEach-Object { [int]$_.InnerText } |
                        Sort-Object -Unique
                )
                if ($databaseIds.Count -eq 1 -and $libraryDbId -notin @($databaseIds)) {
                    $errors.Add('EN.Libraries db-id does not match citation payloads.')
                }
                if ((Compare-Object $libraryRecordNumbers $uniqueRecords).Count -ne 0) {
                    $errors.Add('EN.Libraries record ids do not match cited-record coverage.')
                }
            }
            elseif ($libraryXml.DocumentElement.Name -eq 'Libraries' -and
                    $libraryXml.DocumentElement.ChildNodes.Count -eq 0) {
                $libraryState = 'traveling-library'
            }
            else {
                throw 'Library item is missing from a non-empty EN.Libraries value.'
            }
        }
        catch { $errors.Add("Invalid EN.Libraries XML: $($_.Exception.Message)") }
    }

    $occurrenceHistogram = [ordered]@{}
    foreach ($recordNumber in $uniqueRecords) {
        $occurrenceHistogram[[string]$recordNumber] = @($recordNumbers | Where-Object { $_ -eq $recordNumber }).Count
    }
    return [pscustomobject]@{
        primaryCiteFields = $primaryFields.Count
        citeDataFields = $dataFields.Count
        citeNodes = $recordNumbers.Count
        uniqueRecordCount = $uniqueRecords.Count
        recordNumbers = $uniqueRecords
        missingRecordNumbers = $missingRecords
        unexpectedRecordNumbers = $unexpectedRecords
        databaseIds = @($databaseIds)
        occurrenceHistogram = $occurrenceHistogram
        libraryState = $libraryState
        refLists = $referenceFields.Count
        bibliographyEntries = $bibliographyEntries
        errors = @($errors)
    }
}

function Get-CwywTemplate {
    $patterns = @()
    foreach ($root in @($env:CommonProgramFiles, ${env:CommonProgramFiles(x86)})) {
        if ($root) {
            $patterns += (Join-Path $root 'ResearchSoft\Cwyw\*\EndNote Cwyw.dotm')
        }
    }
    foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($root) {
            $patterns += (Join-Path $root 'Common Files\ResearchSoft\Cwyw\*\EndNote Cwyw.dotm')
            $patterns += (Join-Path $root 'EndNote*\Cwyw\EndNote Cwyw.dotm')
        }
    }
    $matches = foreach ($pattern in ($patterns | Select-Object -Unique)) {
        Get-ChildItem -Path $pattern -File -ErrorAction SilentlyContinue
    }
    $matches | Sort-Object FullName -Descending | Select-Object -First 1
}

try {
    $isWindowsPlatform = [Runtime.InteropServices.RuntimeInformation]::IsOSPlatform(
        [Runtime.InteropServices.OSPlatform]::Windows
    )
    if (-not $isWindowsPlatform) {
        $report.reason = 'Windows is required for the Word COM round trip.'
        $report | ConvertTo-Json -Depth 6
        exit 2
    }
    $source = (Resolve-Path -LiteralPath $InputPath).Path
    $target = [IO.Path]::GetFullPath($WorkPath)
    if ([IO.Path]::GetExtension($source) -ine '.docx' -or [IO.Path]::GetExtension($target) -ine '.docx') {
        throw 'InputPath and WorkPath must use the .docx extension.'
    }
    if ([string]::Equals($source, $target, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'WorkPath must differ from InputPath.'
    }
    if (Test-Path -LiteralPath $target) {
        throw "WorkPath already exists: $target"
    }
    $template = Get-CwywTemplate
    if (-not $template) {
        $report.reason = 'EndNote Cite While You Write template was not found.'
        $report | ConvertTo-Json -Depth 6
        exit 2
    }
    $report.cwywTemplate = $template.FullName
    if (-not (Get-Process -Name 'EndNote' -ErrorAction SilentlyContinue)) {
        $report.reason = 'Open EndNote with a writable library before running the native round trip.'
        $report | ConvertTo-Json -Depth 6
        exit 2
    }
    Copy-Item -LiteralPath $source -Destination $target
    $report.sourceSha256 = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
    $beforeStructure = Test-EndNoteDocxStructure `
        -DocxPath $target `
        -ExpectedRecords $ExpectedRecordCount `
        -ExpectedCiteNodes $ExpectedCiteNodeCount
    if ($beforeStructure.errors.Count -gt 0) {
        throw "Initial DOCX EndNote validation failed: $($beforeStructure.errors -join ' | ')"
    }
    $report.beforeCites = $beforeStructure.primaryCiteFields
    $report.beforeCiteNodes = $beforeStructure.citeNodes
    $report.beforeRefLists = $beforeStructure.refLists
    if ($ExpectedBeforeCites -gt 0 -and $report.beforeCites -ne $ExpectedBeforeCites) {
        throw "Expected $ExpectedBeforeCites initial primary citation fields, found $($report.beforeCites)."
    }
    $beforeHistogramJson = $beforeStructure.occurrenceHistogram | ConvertTo-Json -Compress

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    [void]$word.AddIns.Add($template.FullName, $false)
    $doc = $word.Documents.Open($target, $false, $false)
    $firstCite = $null
    $comBeforeCites = 0
    $comBeforeRefLists = 0
    foreach ($field in $doc.Fields) {
        $fieldCode = [string]$field.Code.Text
        if (Test-IsPrimaryCiteCode $fieldCode) {
            $comBeforeCites += 1
            if (-not $firstCite) { $firstCite = $field }
        }
        if ($fieldCode.Trim() -match '^ADDIN\s+EN\.REFLIST\s*$') { $comBeforeRefLists += 1 }
    }
    if ($comBeforeCites -ne $report.beforeCites -or $comBeforeRefLists -ne 1) {
        throw "Word COM and OOXML disagree before update: COM cites=$comBeforeCites, OOXML cites=$($report.beforeCites), reflists=$comBeforeRefLists."
    }

    $report.beforeFirstResult = $firstCite.Result.Text
    $probeText = "[CWYW-PENDING-$([Guid]::NewGuid().ToString('N'))]"
    $firstCite.Result.Text = $probeText
    $report.probeResult = $firstCite.Result.Text
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($firstCite)
    $firstCite = $null
    [void]$word.Run('EndNote Cwyw.dotm!EndNoteMacros.ENFormatBibliography')
    $documentTextAfterUpdate = [string]$doc.Content.Text
    if ($documentTextAfterUpdate.Contains($probeText)) {
        throw 'CWYW did not remove the unique probe citation result.'
    }
    $report.afterFirstResult = if ($documentTextAfterUpdate.Contains([string]$report.beforeFirstResult)) {
        [string]$report.beforeFirstResult
    }
    else { '[probe removed by native rebuild]' }
    $comAfterRefLists = 0
    foreach ($field in $doc.Fields) {
        $fieldCode = [string]$field.Code.Text
        if ($fieldCode.Trim() -match '^ADDIN\s+EN\.REFLIST\s*$') { $comAfterRefLists += 1 }
    }
    if ($comAfterRefLists -ne 1) {
        throw "Unexpected rebuilt reference-list fields: $comAfterRefLists"
    }
    $doc.Save()
    $report.saved = $true

    $doc.Close(0)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
    $doc = $null

    $structure = Test-EndNoteDocxStructure `
        -DocxPath $target `
        -ExpectedRecords $ExpectedRecordCount `
        -ExpectedCiteNodes $ExpectedCiteNodeCount `
        -ExpectedBibliographyEntries $ExpectedRecordCount `
        -ForbiddenVisibleText $probeText
    $report.afterCites = $structure.primaryCiteFields
    $report.afterCiteDataFields = $structure.citeDataFields
    $report.afterCiteNodes = $structure.citeNodes
    $report.uniqueRecordCount = $structure.uniqueRecordCount
    $report.recordNumbers = $structure.recordNumbers
    $report.missingRecordNumbers = $structure.missingRecordNumbers
    $report.unexpectedRecordNumbers = $structure.unexpectedRecordNumbers
    $report.databaseIds = $structure.databaseIds
    $report.afterRefLists = $structure.refLists
    $report.bibliographyEntries = $structure.bibliographyEntries
    $report.citationOccurrenceHistogram = $structure.occurrenceHistogram
    $report.libraryState = $structure.libraryState
    if ($structure.errors.Count -gt 0) {
        throw "Saved DOCX EndNote validation failed: $($structure.errors -join ' | ')"
    }
    $afterHistogramJson = $structure.occurrenceHistogram | ConvertTo-Json -Compress
    if ($afterHistogramJson -ne $beforeHistogramJson) {
        throw 'Citation occurrence histogram changed during native EndNote formatting.'
    }
    $report.outputSha256 = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash

    $doc = $word.Documents.Open($target, $false, $true)
    foreach ($field in $doc.Fields) {
        $fieldCode = [string]$field.Code.Text
        if ($fieldCode.Trim() -match '^ADDIN\s+EN\.REFLIST\s*$') {
            $report.reopenedRefLists += 1
        }
        if ((Test-IsPrimaryCiteCode $fieldCode) -and -not $report.reopenedProbeResult) {
            $report.reopenedProbeResult = [string]$field.Result.Text
        }
    }
    if (([string]$doc.Content.Text).Contains($probeText)) {
        throw 'The unique CWYW probe reappeared after reopening the saved DOCX.'
    }
    if ($report.reopenedRefLists -ne 1) {
        throw "Reopened DOCX contains $($report.reopenedRefLists) reference-list fields."
    }
    if ([string]::IsNullOrWhiteSpace($report.reopenedProbeResult)) {
        $report.reopenedProbeResult = '[probe absent; compact citation fields persisted]'
    }
    $doc.Close(0)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
    $doc = $null

    $report.status = 'native_update_pass'
    $report | ConvertTo-Json -Depth 8
    exit 0
}
catch {
    $report.status = 'native_roundtrip_fail'
    $report.error = $_.Exception.Message
    $report.stackTrace = $_.ScriptStackTrace
    $report | ConvertTo-Json -Depth 6
    exit 1
}
finally {
    if ($doc) {
        try { $doc.Close(0) } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
    }
    if ($word) {
        try { $word.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
