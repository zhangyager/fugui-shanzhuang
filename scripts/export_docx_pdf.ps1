[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputDocx,

    [Parameter(Mandatory = $true)]
    [string]$OutputPdf
)

$ErrorActionPreference = 'Stop'
$tempPdf = $null
$vbsPath = $null

try {
    $inputPath = (Resolve-Path -LiteralPath $InputDocx -ErrorAction Stop).Path
    if ([System.IO.Path]::GetExtension($inputPath) -ne '.docx') {
        throw "Input must be a DOCX file: $inputPath"
    }

    $outputPath = [System.IO.Path]::GetFullPath($OutputPdf)
    if ([System.IO.Path]::GetExtension($outputPath) -ne '.pdf') {
        throw "Output must be a PDF file: $outputPath"
    }

    $outputDirectory = [System.IO.Path]::GetDirectoryName($outputPath)
    if (-not [System.IO.Directory]::Exists($outputDirectory)) {
        [void][System.IO.Directory]::CreateDirectory($outputDirectory)
    }
    $outputDirectory = (Resolve-Path -LiteralPath $outputDirectory -ErrorAction Stop).Path
    $outputPath = Join-Path $outputDirectory ([System.IO.Path]::GetFileName($outputPath))
    $unique = [guid]::NewGuid().ToString('N')
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($outputPath)
    $tempPdf = Join-Path $outputDirectory ('.' + $stem + '.' + $unique + '.tmp.pdf')
    $vbsPath = Join-Path $outputDirectory ('.' + $stem + '.' + $unique + '.tmp.vbs')

    # PowerShell's COM adapter may bind to the Office primary interop assembly and
    # fail against 32-bit Word with TYPE_E_CANTLOADLIBRARY. 32-bit VBScript uses
    # late-bound IDispatch while still automating the same installed Word engine.
    $automationScript = @'
Option Explicit

Dim inputPath, outputPath, word, document, section, header, footer
Dim i, j, failure

inputPath = WScript.Arguments(0)
outputPath = WScript.Arguments(1)
failure = ""
Set word = Nothing
Set document = Nothing

Sub CaptureFailure(stage)
    If Err.Number <> 0 Then
        If Len(failure) = 0 Then
            failure = stage & ": 0x" & Hex(Err.Number) & " " & Err.Description
        End If
        Err.Clear
    End If
End Sub

On Error Resume Next
Set word = CreateObject("Word.Application")
CaptureFailure "CreateObject(Word.Application)"

If Len(failure) = 0 Then
    word.Visible = False
    CaptureFailure "word.Visible = False"
End If
If Len(failure) = 0 Then
    word.DisplayAlerts = 0
    CaptureFailure "word.DisplayAlerts = 0"
End If
If Len(failure) = 0 Then
    Set document = word.Documents.Open(inputPath, False, True)
    CaptureFailure "word.Documents.Open(inputPath, False, True)"
End If
If Len(failure) = 0 Then
    document.Fields.Update
    CaptureFailure "document.Fields.Update"
End If

If Len(failure) = 0 Then
    For i = 1 To document.Sections.Count
        Set section = document.Sections(i)
        For j = 1 To section.Headers.Count
            Set header = section.Headers(j)
            header.Range.Fields.Update
            CaptureFailure "header.Range.Fields.Update"
            Set header = Nothing
        Next
        For j = 1 To section.Footers.Count
            Set footer = section.Footers(j)
            footer.Range.Fields.Update
            CaptureFailure "footer.Range.Fields.Update"
            Set footer = Nothing
        Next
        Set section = Nothing
    Next
End If

If Len(failure) = 0 Then
    document.ExportAsFixedFormat outputPath, 17
    CaptureFailure "document.ExportAsFixedFormat outputPath, 17"
End If

If Not document Is Nothing Then
    document.Close False
    CaptureFailure "document.Close False"
    Set document = Nothing
End If
If Not word Is Nothing Then
    word.Quit
    CaptureFailure "word.Quit"
    Set word = Nothing
End If

If Len(failure) <> 0 Then
    WScript.StdErr.WriteLine failure
    WScript.Quit 1
End If
WScript.Quit 0
'@
    Set-Content -LiteralPath $vbsPath -Value $automationScript -Encoding Ascii

    $cscript = Join-Path $env:SystemRoot 'SysWOW64\cscript.exe'
    if (-not (Test-Path -LiteralPath $cscript -PathType Leaf)) {
        $cscript = Join-Path $env:SystemRoot 'System32\cscript.exe'
    }
    $automationOutput = & $cscript //B //NoLogo $vbsPath $inputPath $tempPdf 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw ("Word export failed: {0}" -f (($automationOutput | Out-String).Trim()))
    }

    if (-not (Test-Path -LiteralPath $tempPdf -PathType Leaf)) {
        throw "Word did not create the PDF: $tempPdf"
    }
    if ((Get-Item -LiteralPath $tempPdf).Length -le 100KB) {
        throw "Exported PDF is unexpectedly small (must exceed 100KB): $tempPdf"
    }

    Move-Item -LiteralPath $tempPdf -Destination $outputPath -Force
    $tempPdf = $null
    $result = Get-Item -LiteralPath $outputPath
    Write-Output ("Exported PDF: {0} ({1} bytes)" -f $result.FullName, $result.Length)
}
finally {
    if ($null -ne $vbsPath -and (Test-Path -LiteralPath $vbsPath)) {
        Remove-Item -LiteralPath $vbsPath -Force
    }
    if ($null -ne $tempPdf -and (Test-Path -LiteralPath $tempPdf)) {
        Remove-Item -LiteralPath $tempPdf -Force
    }
}
