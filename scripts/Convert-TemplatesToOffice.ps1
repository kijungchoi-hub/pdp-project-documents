param(
    [string]$RootPath = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path,
    [string[]]$SourceFolders = @('Templates'),
    [string]$OutputRootName = '',
    [string]$CompanyName = '[회사명]',
    [string]$DepartmentName = '[주관부서]',
    [string]$SecurityLevel = '[보안등급]',
    [string]$ApprovalLine = '[작성-검토-승인]',
    [string]$DocPrefix = 'PDP'
)

$ErrorActionPreference = 'Stop'

function Escape-Xml([string]$Text) {
    if ($null -eq $Text) { return '' }
    return [System.Security.SecurityElement]::Escape($Text)
}

function Get-TemplateOutputType([string]$BaseName) {
    $xlsxNames = @(
        'ANALYSIS_REQUIREMENTS_LIST_TEMPLATE',
        'ACCEPTANCE_CHECKLIST_TEMPLATE',
        'QUALITY_REVIEW_CHECKLIST_TEMPLATE',
        'CHANGE_REQUEST_LOG_TEMPLATE',
        'ISSUE_LOG_TEMPLATE',
        'RISK_REGISTER_TEMPLATE',
        'TEST_CASE_TEMPLATE',
        'TEST_RESULT_TEMPLATE',
        'DESIGN_DB_SCHEMA_TEMPLATE',
        'PROJECT_INITIATION_CHECKLIST',
        'TEMPLATE_CATALOG'
    )

    if ($xlsxNames -contains $BaseName) { return 'xlsx' }

    foreach ($pattern in @('LOG', 'REGISTER', 'CHECKLIST', 'LIST')) {
        if ($BaseName -like "*$pattern*") { return 'xlsx' }
    }

    return 'docx'
}

function Get-DocumentNumber([string]$BaseName, [string]$Extension) {
    return '{0}-{1}-{2}' -f $DocPrefix, $BaseName, $Extension.ToUpper()
}

function Get-MarkdownBlocks([string[]]$Lines) {
    $blocks = New-Object System.Collections.Generic.List[object]
    $tableBuffer = New-Object System.Collections.Generic.List[string]

    function Flush-Table {
        param($TargetBlocks, $TargetBuffer)
        if ($TargetBuffer.Count -eq 0) { return }
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($line in $TargetBuffer) {
            if ($line -match '^\|(.+)\|$') {
                $cells = $line.Trim('|').Split('|') | ForEach-Object { $_.Trim() }
                $isSeparator = $true
                foreach ($cell in $cells) {
                    if ($cell -notmatch '^:?-{3,}:?$') {
                        $isSeparator = $false
                        break
                    }
                }
                if (-not $isSeparator) {
                    [void]$rows.Add($cells)
                }
            }
        }
        if ($rows.Count -gt 0) {
            [void]$TargetBlocks.Add([pscustomobject]@{
                Type = 'table'
                Rows = $rows
            })
        }
        $TargetBuffer.Clear()
    }

    foreach ($raw in $Lines) {
        $line = $raw.TrimEnd()
        if ($line -match '^\|') {
            [void]$tableBuffer.Add($line)
            continue
        }

        Flush-Table $blocks $tableBuffer

        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -match '^###\s+(.*)$') { [void]$blocks.Add([pscustomobject]@{ Type = 'heading3'; Text = $matches[1] }); continue }
        if ($line -match '^##\s+(.*)$') { [void]$blocks.Add([pscustomobject]@{ Type = 'heading2'; Text = $matches[1] }); continue }
        if ($line -match '^#\s+(.*)$') { [void]$blocks.Add([pscustomobject]@{ Type = 'heading1'; Text = $matches[1] }); continue }
        if ($line -match '^\-\s+(.*)$') { [void]$blocks.Add([pscustomobject]@{ Type = 'bullet'; Text = $matches[1] }); continue }
        [void]$blocks.Add([pscustomobject]@{ Type = 'paragraph'; Text = $line })
    }

    Flush-Table $blocks $tableBuffer
    return $blocks
}

function New-DocxParagraph([string]$Text, [string]$Style) {
    $styleXml = if ($Style) { '<w:pStyle w:val="' + $Style + '"/>' } else { '' }
    $escaped = Escape-Xml $Text
    return '<w:p><w:pPr>' + $styleXml + '</w:pPr><w:r><w:t xml:space="preserve">' + $escaped + '</w:t></w:r></w:p>'
}

function New-DocxBullet([string]$Text) {
    $escaped = Escape-Xml $Text
    return '<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>• </w:t></w:r><w:r><w:t xml:space="preserve">' + $escaped + '</w:t></w:r></w:p>'
}

function New-DocxTable($Rows) {
    if (-not $Rows -or $Rows.Count -eq 0) { return '' }
    $maxCols = ($Rows | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    if (-not $maxCols -or $maxCols -lt 1) { return '' }
    $colWidth = [int][math]::Floor(9600 / $maxCols)
    $gridCols = ''
    for ($i = 0; $i -lt $maxCols; $i++) {
        $gridCols += '<w:gridCol w:w="' + $colWidth + '"/>'
    }
    $xml = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + $gridCols + '</w:tblGrid>'
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        $xml += '<w:tr>'
        for ($c = 0; $c -lt $maxCols; $c++) {
            $cell = if ($c -lt $Rows[$r].Count) { [string]$Rows[$r][$c].Trim() } else { '' }
            $cellEsc = Escape-Xml $cell
            $shd = if ($r -eq 0) { '<w:shd w:val="clear" w:color="auto" w:fill="D9EAF7"/>' } else { '' }
            $xml += '<w:tc><w:tcPr><w:tcW w:w="' + $colWidth + '" w:type="dxa"/>' + $shd + '</w:tcPr><w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr><w:r><w:t xml:space="preserve">' + $cellEsc + '</w:t></w:r></w:p></w:tc>'
        }
        $xml += '</w:tr>'
    }
    $xml += '</w:tbl>'
    return $xml
}

function Write-OpenXmlPackage([string]$DestinationPath, [hashtable]$Entries) {
    $zipPath = [System.IO.Path]::ChangeExtension($DestinationPath, '.zip')
    if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
    if (Test-Path $DestinationPath) { Remove-Item -LiteralPath $DestinationPath -Force }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entryPath in $Entries.Keys) {
            $entry = $archive.CreateEntry($entryPath)
            $stream = $entry.Open()
            try {
                $writer = New-Object System.IO.StreamWriter($stream, [System.Text.UTF8Encoding]::new($false))
                $writer.Write($Entries[$entryPath])
                $writer.Flush()
                $writer.Dispose()
            }
            finally {
                $stream.Dispose()
            }
        }
    }
    finally {
        $archive.Dispose()
    }

    Move-Item -LiteralPath $zipPath -Destination $DestinationPath -Force
}

function Convert-MarkdownToDocx([string]$SourcePath, [string]$DestinationPath) {
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    $title = $baseName -replace '_', ' '
    $relativeSource = $SourcePath.Substring($RootPath.Length + 1)
    $generatedDate = Get-Date -Format 'yyyy-MM-dd'
    $documentNumber = Get-DocumentNumber -BaseName $baseName -Extension 'docx'
    $lines = [System.IO.File]::ReadAllLines($SourcePath, [System.Text.UTF8Encoding]::new($false))
    $blocks = Get-MarkdownBlocks $lines
    $body = New-Object System.Collections.Generic.List[string]

    [void]$body.Add((New-DocxParagraph $title 'Title'))
    [void]$body.Add((New-DocxParagraph 'Template Conversion Output' 'Subtitle'))
    [void]$body.Add((New-DocxTable @(
        @('Field', 'Value'),
        @('Document Name', $title),
        @('Document No.', $documentNumber),
        @('Company', $CompanyName),
        @('Department', $DepartmentName),
        @('Security', $SecurityLevel),
        @('Approval', $ApprovalLine),
        @('Source Path', $relativeSource),
        @('Document Type', 'Report Template'),
        @('Version', 'v1.0'),
        @('Status', 'Generated'),
        @('Generated Date', $generatedDate)
    )))
    [void]$body.Add('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    foreach ($block in $blocks) {
        switch ($block.Type) {
            'heading1' { [void]$body.Add((New-DocxParagraph $block.Text 'Heading1')) }
            'heading2' { [void]$body.Add((New-DocxParagraph $block.Text 'Heading2')) }
            'heading3' { [void]$body.Add((New-DocxParagraph $block.Text 'Heading3')) }
            'bullet' { [void]$body.Add((New-DocxBullet $block.Text)) }
            'paragraph' { [void]$body.Add((New-DocxParagraph $block.Text 'BodyText')) }
            'table' { [void]$body.Add((New-DocxTable $block.Rows)) }
        }
    }

    $documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk" xmlns:wne="http://schemas.microsoft.com/office/2006/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14">
  <w:body>
    $($body -join "`n    ")
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHeader1"/>
      <w:footerReference w:type="default" r:id="rIdFooter1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>
      <w:cols w:space="708"/>
      <w:docGrid w:linePitch="360"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

    $stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Malgun Gothic" w:hAnsi="Malgun Gothic" w:eastAsia="Malgun Gothic"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:jc w:val="center"/><w:spacing w:before="400" w:after="300"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:jc w:val="center"/><w:spacing w:after="220"/></w:pPr><w:rPr><w:color w:val="44546A"/><w:sz w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="100"/></w:pPr><w:rPr><w:b/><w:color w:val="2F75B5"/><w:sz w:val="24"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="2"/><w:spacing w:before="160" w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="5B9BD5"/><w:sz w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="90" w:line="300" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
  <w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style>
</w:styles>
"@

    $headerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="18"/></w:rPr><w:t>' + (Escape-Xml $title) + '</w:t></w:r></w:p></w:hdr>'
    $footerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr><w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="18"/></w:rPr><w:t>Template</w:t></w:r><w:r><w:tab/></w:r><w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="18"/></w:rPr><w:t>Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'
    $now = (Get-Date).ToUniversalTime().ToString('s') + 'Z'
    $entries = @{
        '[Content_Types].xml'          = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
        '_rels/.rels'                  = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
        'docProps/core.xml'            = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + (Escape-Xml $title) + '</dc:title><dc:creator>OpenAI Codex</dc:creator><cp:lastModifiedBy>OpenAI Codex</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified></cp:coreProperties>'
        'docProps/app.xml'             = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>OpenAI Codex</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>'
        'word/document.xml'            = $documentXml
        'word/styles.xml'              = $stylesXml
        'word/header1.xml'             = $headerXml
        'word/footer1.xml'             = $footerXml
        'word/_rels/document.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'
    }

    Write-OpenXmlPackage -DestinationPath $DestinationPath -Entries $entries
}

function Convert-MarkdownToXlsx([string]$SourcePath, [string]$DestinationPath) {
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    $sheetName = if ($baseName.Length -gt 31) { $baseName.Substring(0, 31) } else { $baseName }
    $relativeSource = $SourcePath.Substring($RootPath.Length + 1)
    $documentNumber = Get-DocumentNumber -BaseName $baseName -Extension 'xlsx'
    $lines = [System.IO.File]::ReadAllLines($SourcePath, [System.Text.UTF8Encoding]::new($false))
    $blocks = Get-MarkdownBlocks $lines
    $rows = New-Object System.Collections.Generic.List[object]

    [void]$rows.Add(@('Field', 'Value'))
    [void]$rows.Add(@('Document Name', $baseName))
    [void]$rows.Add(@('Document No.', $documentNumber))
    [void]$rows.Add(@('Company', $CompanyName))
    [void]$rows.Add(@('Department', $DepartmentName))
    [void]$rows.Add(@('Security', $SecurityLevel))
    [void]$rows.Add(@('Approval', $ApprovalLine))
    [void]$rows.Add(@('Source Path', $relativeSource))
    [void]$rows.Add(@('Document Type', 'List Template'))
    [void]$rows.Add(@('Generated Date', (Get-Date -Format 'yyyy-MM-dd')))
    [void]$rows.Add(@(''))

    foreach ($block in $blocks) {
        switch ($block.Type) {
            'heading1' { [void]$rows.Add(@($block.Text)) }
            'heading2' { [void]$rows.Add(@($block.Text)) }
            'heading3' { [void]$rows.Add(@($block.Text)) }
            'paragraph' { [void]$rows.Add(@($block.Text)) }
            'bullet' { [void]$rows.Add(@('• ' + $block.Text)) }
            'table' {
                foreach ($tableRow in $block.Rows) {
                    [void]$rows.Add($tableRow)
                }
            }
        }
    }

    if ($rows.Count -eq 0) {
        [void]$rows.Add(@($baseName))
    }

    $maxCols = ($rows | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    if (-not $maxCols -or $maxCols -lt 1) { $maxCols = 1 }

    $sheetData = New-Object System.Text.StringBuilder
    for ($r = 0; $r -lt $rows.Count; $r++) {
        [void]$sheetData.Append('<row r="' + ($r + 1) + '">')
        for ($c = 0; $c -lt $rows[$r].Count; $c++) {
            $value = Escape-Xml ([string]$rows[$r][$c])
            $colName = ''
            $n = $c + 1
            while ($n -gt 0) {
                $mod = ($n - 1) % 26
                $colName = [char][int](65 + $mod) + $colName
                $n = [math]::Floor(($n - 1) / 26)
            }
            $styleId = if ($r -eq 0) { '1' } else { '0' }
            [void]$sheetData.Append('<c r="' + $colName + ($r + 1) + '" t="inlineStr" s="' + $styleId + '"><is><t xml:space="preserve">' + $value + '</t></is></c>')
        }
        [void]$sheetData.Append('</row>')
    }

    $colsXml = ''
    for ($i = 1; $i -le $maxCols; $i++) {
        $colsXml += '<col min="' + $i + '" max="' + $i + '" width="28" customWidth="1"/>'
    }

    $lastColName = ''
    $n = $maxCols
    while ($n -gt 0) {
        $mod = ($n - 1) % 26
        $lastColName = [char][int](65 + $mod) + $lastColName
        $n = [math]::Floor(($n - 1) / 26)
    }

    $sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' + $colsXml + '</cols><sheetData>' + $sheetData.ToString() + '</sheetData><autoFilter ref="A1:' + $lastColName + [string]$rows.Count + '"/></worksheet>'
    $workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + (Escape-Xml $sheetName) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'
    $stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="10"/><name val="Malgun Gothic"/></font><font><b/><sz val="10"/><name val="Malgun Gothic"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9EAF7"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    $now = (Get-Date).ToUniversalTime().ToString('s') + 'Z'
    $entries = @{
        '[Content_Types].xml'        = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
        '_rels/.rels'                = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
        'docProps/core.xml'          = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + (Escape-Xml $baseName) + '</dc:title><dc:creator>OpenAI Codex</dc:creator><cp:lastModifiedBy>OpenAI Codex</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified></cp:coreProperties>'
        'docProps/app.xml'           = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>OpenAI Codex</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>' + (Escape-Xml $sheetName) + '</vt:lpstr></vt:vector></TitlesOfParts><Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>'
        'xl/workbook.xml'            = $workbookXml
        'xl/styles.xml'              = $stylesXml
        'xl/worksheets/sheet1.xml'   = $sheetXml
        'xl/_rels/workbook.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    }

    Write-OpenXmlPackage -DestinationPath $DestinationPath -Entries $entries
}

$templateFiles = @(
    foreach ($folder in $SourceFolders) {
        Get-ChildItem -Path (Join-Path $RootPath $folder) -Recurse -Filter '*.md'
    }
) | Where-Object { $_.Name -ne 'INDEX.md' } | Sort-Object FullName

$results = New-Object System.Collections.Generic.List[object]

foreach ($file in $templateFiles) {
    $type = Get-TemplateOutputType $file.BaseName
    $outDir = $file.DirectoryName
    if ($OutputRootName) {
        $relativeDir = $file.DirectoryName.Substring($RootPath.Length).TrimStart('\')
        $outDir = Join-Path $RootPath (Join-Path $OutputRootName $relativeDir)
        if (-not (Test-Path $outDir)) {
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        }
    }
    $outPath = Join-Path $outDir ($file.BaseName + '.' + $type)
    if ($type -eq 'xlsx') {
        Convert-MarkdownToXlsx -SourcePath $file.FullName -DestinationPath $outPath
    }
    else {
        Convert-MarkdownToDocx -SourcePath $file.FullName -DestinationPath $outPath
    }
    [void]$results.Add([pscustomobject]@{
        Source = $file.FullName.Substring($RootPath.Length + 1)
        Output = $outPath.Substring($RootPath.Length + 1)
        Type   = $type
        DocumentNo = Get-DocumentNumber -BaseName $file.BaseName -Extension $type
    })
}

$results | Format-Table -AutoSize

if ($OutputRootName) {
    $manifestPath = Join-Path $RootPath (Join-Path $OutputRootName 'PACKAGE_MANIFEST.csv')
    $results | Select-Object DocumentNo,Type,Source,Output | Export-Csv -LiteralPath $manifestPath -NoTypeInformation -Encoding UTF8
}
