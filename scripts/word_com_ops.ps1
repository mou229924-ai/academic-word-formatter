<#
.SYNOPSIS
    Safe, transactional Microsoft Word COM helper for academic .docx post-processing on Windows.

.DESCRIPTION
    Performs native Word operations that python-docx cannot handle reliably:
    - UpdateFields          : Refreshes TOC, Table of Figures, cross-references, captions, and header/footer fields;
                              fails with non-zero exit code if any Fields.Update() returns a non-zero error index.
    - CopyTemplateStyles    : Copies style definitions from an official .docx/.dotx template via Word's engine.
    - ExportPdf             : Exports a PDF using Word's native renderer (only when explicitly requested).
    - UpdateAndExportPdf    : Refreshes all fields/TOC, saves the .docx, and exports PDF in one Word session.
    - ConvertToTransitional : Saves a copy as Transitional OOXML (.docx) when the source is Strict OOXML.

    Safety guarantees:
    - Validates ALL parameters, directory collisions, and format-matching extensions BEFORE creating directories or files.
    - Supports -ParamsJsonPath (UTF-8 JSON) so Git Bash / non-PowerShell callers pass Chinese/space paths losslessly.
    - Uses race-free atomic CreateNew reservation with _v2/_v3 collision avoidance for default DOCX AND default PDF paths.
    - Evaluates Word fields (including FILENAME and FILENAME \p) at the EXACT final output filename and path so both
      DOCX cached results and exported PDF visible text reflect the true delivery file.
    - Uses transactional backup + rollback: any pre-existing OutputPath is backed up first, PDF is exported to a
      temp file, and if Word fails, field update fails, or PDF replacement fails (e.g., PDF locked by reader),
      the original OutputPath is automatically restored (and any rollback failure is loudly reported to stderr with
      the exact backup path).
    - Never modifies the original file unless -InPlace is explicitly passed, and never overwrites TemplatePath.
    - Disables document macros (AutomationSecurity = ForceDisable) and UI alerts.
    - Releases every COM object via FinalReleaseComObject and tracks ONLY COM-spawned (-Embedding) WINWORD.EXE processes.
#>

[CmdletBinding()]
param(
    [string]$InputPath = "",

    [string]$Action = "UpdateFields",

    [string]$OutputPath = "",

    [string]$TemplatePath = "",

    [string]$PdfPath = "",

    [switch]$InPlace,

    [string]$ParamsJsonPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# Allow UTF-8 JSON parameter file (avoids Git Bash -> PowerShell 5.1 ANSI argv mojibake on Chinese paths)
if (-not [string]::IsNullOrWhiteSpace($ParamsJsonPath)) {
    if (-not (Test-Path -LiteralPath $ParamsJsonPath -PathType Leaf)) {
        throw "ParamsJsonPath does not exist or is not a file: $ParamsJsonPath"
    }
    $rawJson = [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $ParamsJsonPath).Path, [System.Text.Encoding]::UTF8)
    $cfg = $rawJson | ConvertFrom-Json
    if ($cfg.PSObject.Properties.Name -contains "InputPath" -and $cfg.InputPath)       { $InputPath    = [string]$cfg.InputPath }
    if ($cfg.PSObject.Properties.Name -contains "Action" -and $cfg.Action)             { $Action       = [string]$cfg.Action }
    if ($cfg.PSObject.Properties.Name -contains "OutputPath" -and $cfg.OutputPath)     { $OutputPath   = [string]$cfg.OutputPath }
    if ($cfg.PSObject.Properties.Name -contains "TemplatePath" -and $cfg.TemplatePath) { $TemplatePath = [string]$cfg.TemplatePath }
    if ($cfg.PSObject.Properties.Name -contains "PdfPath" -and $cfg.PdfPath)           { $PdfPath      = [string]$cfg.PdfPath }
    if ($cfg.PSObject.Properties.Name -contains "InPlace" -and $cfg.InPlace)           { $InPlace      = [switch]$true }
}

$VALID_ACTIONS = @("UpdateFields", "ExportPdf", "UpdateAndExportPdf", "CopyTemplateStyles", "ConvertToTransitional")
if ($Action -notin $VALID_ACTIONS) {
    throw "Invalid Action '$Action'. Expected one of: $($VALID_ACTIONS -join ', ')"
}
if ([string]::IsNullOrWhiteSpace($InputPath)) {
    throw "-InputPath is required."
}

# Word COM numeric constants (avoids requiring Microsoft.Office.Interop.Word PIA)
$wdAlertsNone                = 0
$wdDoNotSaveChanges          = 0
$wdFormatXMLDocument         = 12   # Transitional .docx
$wdExportFormatPDF           = 17
$wdExportOptimizeForPrint    = 0
$wdExportAllDocument         = 0
$wdExportDocumentContent     = 0
$wdExportCreateHeadingBkmks  = 1
$msoAutomationForceDisable   = 3

# WdStoryType IDs for StoryRanges.Item() traversal without COM IEnumerator leaks
$STORY_TYPES = @(
    @{ Id = 1;  Name = "MainText" },
    @{ Id = 2;  Name = "Footnotes" },
    @{ Id = 3;  Name = "Endnotes" },
    @{ Id = 4;  Name = "Comments" },
    @{ Id = 5;  Name = "TextFrame" },
    @{ Id = 6;  Name = "EvenPagesHeader" },
    @{ Id = 7;  Name = "PrimaryHeader" },
    @{ Id = 8;  Name = "EvenPagesFooter" },
    @{ Id = 9;  Name = "PrimaryFooter" },
    @{ Id = 10; Name = "FirstPageHeader" },
    @{ Id = 11; Name = "FirstPageFooter" }
)

$HF_INDICES = @(
    @{ Id = 1; Name = "Primary" },
    @{ Id = 2; Name = "FirstPage" },
    @{ Id = 3; Name = "EvenPages" }
)

function Assert-NotDirectory([string]$PathValue, [string]$ParamName) {
    if ([string]::IsNullOrWhiteSpace($PathValue)) {
        return
    }
    if ($PathValue.EndsWith('\') -or $PathValue.EndsWith('/')) {
        throw "$ParamName points to a directory path, not a file: $PathValue"
    }
    if (Test-Path -LiteralPath $PathValue -PathType Container) {
        throw "$ParamName points to an existing directory, not a file: $PathValue"
    }
}

function Resolve-FullPath([string]$PathValue, [switch]$MustExist, [string]$ParamName = "Path") {
    Assert-NotDirectory -PathValue $PathValue -ParamName $ParamName
    if ($MustExist) {
        if (-not (Test-Path -LiteralPath $PathValue -PathType Leaf)) {
            throw "$ParamName does not exist or is not a file: $PathValue"
        }
        return (Resolve-Path -LiteralPath $PathValue).Path
    }
    $full = [System.IO.Path]::GetFullPath($PathValue)
    Assert-NotDirectory -PathValue $full -ParamName $ParamName
    if (Test-Path -LiteralPath $full -PathType Leaf) {
        return (Resolve-Path -LiteralPath $full).Path
    }
    return $full
}

function Test-SamePath([string]$PathA, [string]$PathB) {
    if ([string]::IsNullOrWhiteSpace($PathA) -or [string]::IsNullOrWhiteSpace($PathB)) {
        return $false
    }
    $normA = $PathA.TrimEnd('\', '/')
    $normB = $PathB.TrimEnd('\', '/')
    return $normA.Equals($normB, [System.StringComparison]::OrdinalIgnoreCase)
}

function Reserve-UniqueFilePath {
    param(
        [string]$Directory,
        [string]$BaseStem,
        [string]$Extension
    )
    if (-not (Test-Path -LiteralPath $Directory)) {
        $null = New-Item -ItemType Directory -Path $Directory -Force
    }
    for ($n = 1; $n -le 10000; $n++) {
        $name = if ($n -eq 1) {
            "{0}{1}" -f $BaseStem, $Extension
        } else {
            "{0}_v{1}{2}" -f $BaseStem, $n, $Extension
        }
        $candidate = Join-Path $Directory $name
        if (Test-Path -LiteralPath $candidate) {
            continue
        }
        try {
            $fs = [System.IO.File]::Open(
                $candidate,
                [System.IO.FileMode]::CreateNew,
                [System.IO.FileAccess]::Write,
                [System.IO.FileShare]::None
            )
            $fs.Close()
            $fs.Dispose()
            return $candidate
        } catch [System.IO.IOException] {
            # Another process created this candidate first; retry next _vN suffix
            if (Test-Path -LiteralPath $candidate) {
                continue
            }
            throw
        }
    }
    throw "Failed to reserve unique default output path in '$Directory' for '$BaseStem$Extension' after 10000 attempts."
}

function New-SiblingTempPath([string]$TargetPath, [string]$Kind, [string]$ForceExt = "") {
    $dir  = [System.IO.Path]::GetDirectoryName($TargetPath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($TargetPath)
    $ext  = if ($ForceExt) { $ForceExt } else { [System.IO.Path]::GetExtension($TargetPath) }
    $token = [Guid]::NewGuid().ToString("N").Substring(0, 8)
    return Join-Path $dir (".{0}.{1}_{2}{3}" -f $stem, $Kind, $token, $ext)
}

function Remove-FileWithRetry([string]$FilePath) {
    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        return $true
    }
    for ($i = 0; $i -lt 5; $i++) {
        try {
            Remove-Item -LiteralPath $FilePath -Force
            return $true
        } catch {
            Start-Sleep -Milliseconds 150
        }
    }
    return $false
}

function Restore-BackupWithRetry([string]$BackupPath, [string]$DestPath) {
    if ([string]::IsNullOrWhiteSpace($BackupPath) -or -not (Test-Path -LiteralPath $BackupPath -PathType Leaf)) {
        return [PSCustomObject]@{ Restored = $true; LastError = "" }
    }
    $lastErr = ""
    for ($i = 0; $i -lt 5; $i++) {
        try {
            if (Test-Path -LiteralPath $DestPath -PathType Leaf) {
                Remove-Item -LiteralPath $DestPath -Force
            }
            Move-Item -LiteralPath $BackupPath -Destination $DestPath -Force
            return [PSCustomObject]@{ Restored = $true; LastError = "" }
        } catch {
            $lastErr = $_.Exception.Message
            Start-Sleep -Milliseconds 200
        }
    }
    return [PSCustomObject]@{ Restored = $false; LastError = $lastErr }
}

function Get-WinwordProcessMap {
    # Map PID -> CommandLine (or $null if unreadable) so COM-launched (-Embedding) processes can be distinguished
    $map = @{}
    try {
        $procs = Get-CimInstance -ClassName Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction Stop
        foreach ($p in @($procs)) {
            $map[[int]$p.ProcessId] = [string]$p.CommandLine
        }
        return $map
    } catch {
        try {
            $procs = Get-WmiObject -Class Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction Stop
            foreach ($p in @($procs)) {
                $map[[int]$p.ProcessId] = [string]$p.CommandLine
            }
            return $map
        } catch {
            foreach ($p in @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue)) {
                $map[[int]$p.Id] = $null
            }
            return $map
        }
    }
}

function Release-ComRef([ref]$ComObj) {
    if ($null -ne $ComObj.Value) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($ComObj.Value)) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObj.Value)
            }
        } catch {
            # Release best-effort; Quit/Close errors are tracked separately.
        }
        $ComObj.Value = $null
    }
}

function Invoke-UpdateFieldsOnObject {
    param(
        $ParentObj,
        [string]$Location,
        [System.Collections.Generic.List[object]]$ErrorList
    )
    $fields = $null
    try {
        $fields = $ParentObj.Fields
        if ($null -eq $fields) {
            return
        }
        $rc = [int]$fields.Update()
        if ($rc -ne 0) {
            $codeText = ""
            $resultText = ""
            $badField = $null
            $codeRange = $null
            $resRange = $null
            try {
                if ($rc -ge 1 -and $rc -le [int]$fields.Count) {
                    $badField = $fields.Item($rc)
                    $codeRange = $badField.Code
                    $resRange = $badField.Result
                    if ($null -ne $codeRange) { $codeText = ([string]$codeRange.Text).Trim() }
                    if ($null -ne $resRange) { $resultText = ([string]$resRange.Text).Trim() }
                }
            } catch {
                # Non-fatal if field text cannot be read
            } finally {
                Release-ComRef ([ref]$resRange)
                Release-ComRef ([ref]$codeRange)
                Release-ComRef ([ref]$badField)
            }
            $ErrorList.Add([PSCustomObject][ordered]@{
                location          = $Location
                first_error_index = $rc
                field_code        = $codeText
                field_result      = $resultText
            })
        }
    } finally {
        Release-ComRef ([ref]$fields)
    }
}

# ==============================================================================
# Phase 1: Pure validation (NO filesystem writes/reservations until all checks pass)
# ==============================================================================

$resolvedInput = Resolve-FullPath -PathValue $InputPath -MustExist -ParamName "-InputPath"
$extLower = [System.IO.Path]::GetExtension($resolvedInput).ToLowerInvariant()
if ($extLower -notin @(".docx", ".doc", ".docm")) {
    throw "Unsupported Word file extension: $extLower (expected .docx, .doc, or .docm)"
}

$mutatesDoc = $Action -in @("UpdateFields", "UpdateAndExportPdf", "CopyTemplateStyles", "ConvertToTransitional")
$exportsPdf = $Action -in @("ExportPdf", "UpdateAndExportPdf")

$resolvedTemplate = ""
if ($Action -eq "CopyTemplateStyles") {
    if ([string]::IsNullOrWhiteSpace($TemplatePath)) {
        throw "-TemplatePath is required when -Action CopyTemplateStyles"
    }
    $resolvedTemplate = Resolve-FullPath -PathValue $TemplatePath -MustExist -ParamName "-TemplatePath"
    $tplExt = [System.IO.Path]::GetExtension($resolvedTemplate).ToLowerInvariant()
    if ($tplExt -notin @(".docx", ".dotx", ".doc", ".dot", ".docm", ".dotm")) {
        throw "Unsupported template file extension: $tplExt"
    }
}

if (-not $mutatesDoc) {
    if ($InPlace) {
        throw "-InPlace is only valid for mutating actions, not -Action $Action."
    }
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        throw "-OutputPath is not used with -Action $Action (use -PdfPath instead)."
    }
}

$workPath = $resolvedInput
$needDefaultDocReserve = $false
$defaultDocSuffix = ""
$defaultDocExt = ""

if ($mutatesDoc) {
    if ($InPlace) {
        if ($Action -eq "ConvertToTransitional") {
            throw "Do not use -InPlace with -Action ConvertToTransitional; write to a new .docx copy."
        }
        if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
            throw "Do not combine -InPlace with -OutputPath."
        }
        if ($resolvedTemplate -and (Test-SamePath $resolvedInput $resolvedTemplate)) {
            throw "Refusing to modify TemplatePath in place: $resolvedTemplate"
        }
        $workPath = $resolvedInput
    } else {
        if ([string]::IsNullOrWhiteSpace($OutputPath)) {
            $needDefaultDocReserve = $true
            $defaultDocSuffix = switch ($Action) {
                "CopyTemplateStyles"    { "styled" }
                "ConvertToTransitional" { "transitional" }
                default                 { "updated" }
            }
            $defaultDocExt = if ($Action -eq "ConvertToTransitional") { ".docx" } else { $extLower }
        } else {
            $workPath = Resolve-FullPath -PathValue $OutputPath -ParamName "-OutputPath"
            $outExt = [System.IO.Path]::GetExtension($workPath).ToLowerInvariant()
            if ($Action -eq "ConvertToTransitional") {
                if ($outExt -ne ".docx") {
                    throw "OutputPath for ConvertToTransitional must end with .docx: $workPath"
                }
            } elseif ($outExt -ne $extLower) {
                throw "OutputPath extension '$outExt' does not match InputPath extension '$extLower' for -Action $Action (use matching extension '$extLower')."
            }
            if (Test-SamePath $workPath $resolvedInput) {
                throw "OutputPath matches InputPath. Pass -InPlace explicitly to edit an already-copied file in place."
            }
            if ($resolvedTemplate -and (Test-SamePath $workPath $resolvedTemplate)) {
                throw "Refusing to overwrite TemplatePath with OutputPath: $workPath"
            }
        }
    }
}

$resolvedPdf = ""
$needDefaultPdfReserve = $false
if ($exportsPdf) {
    if ([string]::IsNullOrWhiteSpace($PdfPath)) {
        $needDefaultPdfReserve = $true
    } else {
        $resolvedPdf = Resolve-FullPath -PathValue $PdfPath -ParamName "-PdfPath"
        $pdfExt = [System.IO.Path]::GetExtension($resolvedPdf).ToLowerInvariant()
        if ($pdfExt -ne ".pdf") {
            throw "PdfPath must end with .pdf: $resolvedPdf"
        }
        if ((Test-SamePath $resolvedPdf $resolvedInput) -or ($resolvedTemplate -and (Test-SamePath $resolvedPdf $resolvedTemplate)) -or (-not $needDefaultDocReserve -and (Test-SamePath $resolvedPdf $workPath))) {
            throw "Refusing to overwrite source/template/output Word file with PdfPath: $resolvedPdf"
        }
    }
} elseif (-not [string]::IsNullOrWhiteSpace($PdfPath)) {
    throw "-PdfPath is only valid with -Action ExportPdf or UpdateAndExportPdf."
}

# ==============================================================================
# Phase 2: Transactional workspace setup + atomic default path reservation
#   - Default DOCX and default PDF paths are atomically reserved with CreateNew
#     (using _v2, _v3, ... to avoid overwriting existing deliveries or racing
#     parallel jobs).
#   - Word operates at the EXACT final $workPath so FILENAME and FILENAME \p
#     fields evaluate to the true delivery filename & path in both DOCX and PDF.
#   - Any pre-existing explicit $workPath is backed up first and restored on error.
# ==============================================================================

$useManagedWork = ($mutatesDoc -and -not $InPlace)
$rollbackInPlaceOnPdfFail = ($InPlace -and $exportsPdf)

$fieldErrors   = New-Object 'System.Collections.Generic.List[object]'
$cleanupErrors = New-Object 'System.Collections.Generic.List[string]'

function Invoke-WordSession {
    param(
        [string]$SessionAction,
        [string]$SourcePath,
        [string]$TargetPath,
        [string]$TplPath,
        [string]$TargetPdf,
        [bool]$IsMutating,
        [System.Collections.IDictionary]$SummaryRef,
        [System.Collections.Generic.List[object]]$FieldErrList,
        [System.Collections.Generic.List[string]]$CleanupErrList
    )

    $preProcMap = Get-WinwordProcessMap
    $word = $null
    $docs = $null
    $doc  = $null
    $normalTpl = $null
    $spawnedPids = @()

    try {
        $word = New-Object -ComObject Word.Application
        $postProcMap = Get-WinwordProcessMap
        $newPids = @($postProcMap.Keys | Where-Object { -not $preProcMap.ContainsKey($_) })

        # Claim ONLY newly started COM automation instances (-Embedding / -Automation)
        # so an unrelated GUI Word window opened concurrently by the user is never blamed.
        $comPids = New-Object 'System.Collections.Generic.List[int]'
        foreach ($npid in $newPids) {
            $cmdLine = $postProcMap[$npid]
            if ($null -eq $cmdLine) {
                # Fallback only when WMI/CIM command line is inaccessible and exactly 1 new WINWORD appeared
                if ($newPids.Count -eq 1) {
                    $comPids.Add([int]$npid)
                }
            } elseif ($cmdLine -match '(?i)(?:^|\s)[-/](?:Embedding|Automation)(?:\s|$)') {
                $comPids.Add([int]$npid)
            }
        }
        $spawnedPids = $comPids.ToArray()

        $word.Visible = $false
        $word.DisplayAlerts = $wdAlertsNone
        $word.AutomationSecurity = $msoAutomationForceDisable

        $openPath = if ($SessionAction -eq "ConvertToTransitional") { $SourcePath } else { $TargetPath }
        $openReadOnly = ($SessionAction -in @("ExportPdf", "ConvertToTransitional"))

        $docs = $word.Documents
        $doc = $docs.Open($openPath, $false, $openReadOnly, $false)

        if ($SessionAction -eq "ConvertToTransitional") {
            $doc.SaveAs2($TargetPath, $wdFormatXMLDocument)
        }

        if ($SessionAction -eq "CopyTemplateStyles") {
            $doc.CopyStylesFromTemplate($TplPath)
        }

        if ($SessionAction -in @("UpdateFields", "UpdateAndExportPdf")) {
            Invoke-UpdateFieldsOnObject -ParentObj $doc -Location "Document.Fields" -ErrorList $FieldErrList

            # Walk StoryRanges by WdStoryType ID (avoids PowerShell COM IEnumerator leaks)
            $storyRanges = $null
            try {
                $storyRanges = $doc.StoryRanges
                foreach ($st in $STORY_TYPES) {
                    $range = $null
                    try {
                        $range = $storyRanges.Item([int]$st.Id)
                    } catch {
                        $range = $null
                    }
                    $guard = 0
                    while ($null -ne $range -and $guard -lt 200) {
                        Invoke-UpdateFieldsOnObject -ParentObj $range -Location ("StoryRange.{0}[{1}]" -f $st.Name, $guard) -ErrorList $FieldErrList
                        $SummaryRef.stories_walked++
                        $nextRange = $null
                        try {
                            $nextRange = $range.NextStoryRange
                        } catch {
                            $nextRange = $null
                        }
                        Release-ComRef ([ref]$range)
                        $range = $nextRange
                        $guard++
                    }
                    Release-ComRef ([ref]$range)
                }
            } finally {
                Release-ComRef ([ref]$storyRanges)
            }

            # Explicitly sweep all section headers/footers using 1-based indexing (no COM IEnumerator)
            $sections = $null
            try {
                $sections = $doc.Sections
                $secCount = [int]$sections.Count
                for ($si = 1; $si -le $secCount; $si++) {
                    $sec = $null
                    $headers = $null
                    $footers = $null
                    try {
                        $sec = $sections.Item($si)
                        $headers = $sec.Headers
                        foreach ($hf in $HF_INDICES) {
                            $hdr = $null
                            $hdrRange = $null
                            try {
                                $hdr = $headers.Item([int]$hf.Id)
                                if ($hdr.Exists) {
                                    $hdrRange = $hdr.Range
                                    Invoke-UpdateFieldsOnObject -ParentObj $hdrRange -Location ("Section[{0}].Header.{1}" -f $si, $hf.Name) -ErrorList $FieldErrList
                                }
                            } finally {
                                Release-ComRef ([ref]$hdrRange)
                                Release-ComRef ([ref]$hdr)
                            }
                        }

                        $footers = $sec.Footers
                        foreach ($hf in $HF_INDICES) {
                            $ftr = $null
                            $ftrRange = $null
                            try {
                                $ftr = $footers.Item([int]$hf.Id)
                                if ($ftr.Exists) {
                                    $ftrRange = $ftr.Range
                                    Invoke-UpdateFieldsOnObject -ParentObj $ftrRange -Location ("Section[{0}].Footer.{1}" -f $si, $hf.Name) -ErrorList $FieldErrList
                                }
                            } finally {
                                Release-ComRef ([ref]$ftrRange)
                                Release-ComRef ([ref]$ftr)
                            }
                        }
                    } finally {
                        Release-ComRef ([ref]$footers)
                        Release-ComRef ([ref]$headers)
                        Release-ComRef ([ref]$sec)
                    }
                }
            } finally {
                Release-ComRef ([ref]$sections)
            }

            $tocs = $null
            try {
                $tocs = $doc.TablesOfContents
                $tocCount = [int]$tocs.Count
                for ($ti = 1; $ti -le $tocCount; $ti++) {
                    $toc = $null
                    try {
                        $toc = $tocs.Item($ti)
                        $toc.Update()
                        $SummaryRef.tocs_updated++
                    } finally {
                        Release-ComRef ([ref]$toc)
                    }
                }
            } finally {
                Release-ComRef ([ref]$tocs)
            }

            $tofs = $null
            try {
                $tofs = $doc.TablesOfFigures
                $tofCount = [int]$tofs.Count
                for ($fi = 1; $fi -le $tofCount; $fi++) {
                    $tof = $null
                    try {
                        $tof = $tofs.Item($fi)
                        $tof.Update()
                        $SummaryRef.tofs_updated++
                    } finally {
                        Release-ComRef ([ref]$tof)
                    }
                }
            } finally {
                Release-ComRef ([ref]$tofs)
            }

            $doc.Repaginate()
        }

        if ($IsMutating -and $SessionAction -ne "ConvertToTransitional") {
            $doc.Save()
        }

        if ($SessionAction -in @("ExportPdf", "UpdateAndExportPdf")) {
            $doc.ExportAsFixedFormat(
                $TargetPdf,
                $wdExportFormatPDF,
                $false,                       # OpenAfterExport
                $wdExportOptimizeForPrint,
                $wdExportAllDocument,
                1, 1,
                $wdExportDocumentContent,
                $false,                       # IncludeDocProps
                $true,                        # KeepIRM
                $wdExportCreateHeadingBkmks
            )
        }
    }
    finally {
        if ($null -ne $doc) {
            try {
                $saveOpt = $wdDoNotSaveChanges
                $doc.Close([ref]$saveOpt)
            } catch {
                try {
                    $doc.Close($wdDoNotSaveChanges)
                } catch {
                    $CleanupErrList.Add("doc.Close failed: $($_.Exception.Message)")
                }
            }
            Release-ComRef ([ref]$doc)
        }

        Release-ComRef ([ref]$docs)

        if ($null -ne $word) {
            try {
                $normalTpl = $word.NormalTemplate
                if ($null -ne $normalTpl) { $normalTpl.Saved = $true }
            } catch {
                # Non-fatal if NormalTemplate is unavailable
            } finally {
                Release-ComRef ([ref]$normalTpl)
            }

            try {
                $quitOpt = $wdDoNotSaveChanges
                $word.Quit([ref]$quitOpt)
            } catch {
                try {
                    $word.Quit($wdDoNotSaveChanges)
                } catch {
                    $CleanupErrList.Add("word.Quit failed: $($_.Exception.Message)")
                }
            }
            Release-ComRef ([ref]$word)
        }

        # Double GC ensures RCWs whose references just went out of scope are finalized
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()

        # Verify our COM-spawned WINWORD.EXE actually terminated
        foreach ($procId in $spawnedPids) {
            $exited = $false
            for ($attempt = 0; $attempt -lt 25; $attempt++) {
                $proc = Get-Process -Id $procId -ErrorAction SilentlyContinue
                if ($null -eq $proc -or $proc.HasExited) {
                    $exited = $true
                    break
                }
                Start-Sleep -Milliseconds 200
            }
            if (-not $exited) {
                $CleanupErrList.Add("Spawned COM WINWORD.EXE (PID=$procId) did not exit after Quit() and COM release.")
            }
        }
    }
}

$reservedDefaultDoc = $false
$reservedDefaultPdf = $false
$stagePdfPath = ""
$backupDocPath = ""
$backupTaken = $false
$workPlaced = $false
$committedAll = $false

try {
    if ($needDefaultDocReserve) {
        $inDir = [System.IO.Path]::GetDirectoryName($resolvedInput)
        $inStem = [System.IO.Path]::GetFileNameWithoutExtension($resolvedInput)
        $workPath = Reserve-UniqueFilePath -Directory $inDir -BaseStem ("{0}_{1}" -f $inStem, $defaultDocSuffix) -Extension $defaultDocExt
        $reservedDefaultDoc = $true
    }

    if ($exportsPdf) {
        if ($needDefaultPdfReserve) {
            $pdfBase = if ($mutatesDoc) { $workPath } else { $resolvedInput }
            $pdfDir = [System.IO.Path]::GetDirectoryName($pdfBase)
            $pdfStem = [System.IO.Path]::GetFileNameWithoutExtension($pdfBase)
            $resolvedPdf = Reserve-UniqueFilePath -Directory $pdfDir -BaseStem $pdfStem -Extension ".pdf"
            $reservedDefaultPdf = $true
        } else {
            $pdfDir = [System.IO.Path]::GetDirectoryName($resolvedPdf)
            if (-not (Test-Path -LiteralPath $pdfDir)) {
                $null = New-Item -ItemType Directory -Path $pdfDir -Force
            }
        }
        $stagePdfPath = New-SiblingTempPath -TargetPath $resolvedPdf -Kind "tmp" -ForceExt ".pdf"
    }

    if ($useManagedWork) {
        if (-not $reservedDefaultDoc) {
            $outDir = [System.IO.Path]::GetDirectoryName($workPath)
            if (-not (Test-Path -LiteralPath $outDir)) {
                $null = New-Item -ItemType Directory -Path $outDir -Force
            }
            if (Test-Path -LiteralPath $workPath -PathType Leaf) {
                $backupDocPath = New-SiblingTempPath -TargetPath $workPath -Kind "bak"
                Move-Item -LiteralPath $workPath -Destination $backupDocPath -Force
                $backupTaken = $true
            }
        }
        if ($Action -ne "ConvertToTransitional") {
            Copy-Item -LiteralPath $resolvedInput -Destination $workPath -Force
        }
        $workPlaced = $true
    } elseif ($rollbackInPlaceOnPdfFail) {
        $backupDocPath = New-SiblingTempPath -TargetPath $workPath -Kind "bak"
        Copy-Item -LiteralPath $workPath -Destination $backupDocPath -Force
        $backupTaken = $true
        $workPlaced = $true
    }

    $summary = [ordered]@{
        status              = "ok"
        action              = $Action
        input               = $resolvedInput
        output_docx         = if ($mutatesDoc) { $workPath } else { $null }
        output_pdf          = if ($exportsPdf) { $resolvedPdf } else { $null }
        tocs_updated        = 0
        tofs_updated        = 0
        stories_walked      = 0
        field_update_errors = @()
        cleanup_errors      = @()
    }

    Invoke-WordSession `
        -SessionAction $Action `
        -SourcePath $resolvedInput `
        -TargetPath $workPath `
        -TplPath $resolvedTemplate `
        -TargetPdf $stagePdfPath `
        -IsMutating $mutatesDoc `
        -SummaryRef $summary `
        -FieldErrList $fieldErrors `
        -CleanupErrList $cleanupErrors

    # Final GC outside Invoke-WordSession scope
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    $summary.field_update_errors = $fieldErrors.ToArray()
    $summary.cleanup_errors = $cleanupErrors.ToArray()

    if ($fieldErrors.Count -gt 0 -or $cleanupErrors.Count -gt 0) {
        $summary.status = if ($fieldErrors.Count -gt 0) { "field_update_failed" } else { "cleanup_failed" }
        if ($useManagedWork) { $summary.output_docx = $null }
        if ($exportsPdf) { $summary.output_pdf = $null }
        if ($InPlace -and -not $exportsPdf) {
            $committedAll = $true
        }
        $summary | ConvertTo-Json -Depth 5
        exit 3
    }

    # Commit PDF atomically; if locked/unwritable, throw and trigger full DOCX rollback in finally{}
    if ($exportsPdf) {
        Move-Item -LiteralPath $stagePdfPath -Destination $resolvedPdf -Force
    }

    $committedAll = $true
    if ($backupDocPath) {
        $null = Remove-FileWithRetry -FilePath $backupDocPath
    }

    $summary | ConvertTo-Json -Depth 5
    exit 0
}
finally {
    if (-not $committedAll) {
        if ($backupTaken -and $backupDocPath) {
            $restoreRes = Restore-BackupWithRetry -BackupPath $backupDocPath -DestPath $workPath
            if (-not $restoreRes.Restored) {
                [Console]::Error.WriteLine(
                    "CRITICAL ROLLBACK ERROR: Failed to restore original file '$workPath' from backup '$backupDocPath'. " +
                    "Your previous file is still preserved at '$backupDocPath' and must be restored manually. " +
                    "Reason: $($restoreRes.LastError)"
                )
            }
        } elseif (($workPlaced -or $reservedDefaultDoc) -and $useManagedWork) {
            $null = Remove-FileWithRetry -FilePath $workPath
        }
        if ($reservedDefaultPdf -and $resolvedPdf) {
            $null = Remove-FileWithRetry -FilePath $resolvedPdf
        }
        if ($stagePdfPath) {
            $null = Remove-FileWithRetry -FilePath $stagePdfPath
        }
    }
}
