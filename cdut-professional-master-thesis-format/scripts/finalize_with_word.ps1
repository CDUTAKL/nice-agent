param(
    [Parameter(Mandatory = $true)][string]$InputDocx,
    [Parameter(Mandatory = $true)][string]$OutputDocx,
    [Parameter(Mandatory = $true)][string]$OutputPdf,
    [string]$StatusJson,
    [int]$TimeoutSeconds = 240
)

$ErrorActionPreference = 'Stop'
$source = [System.IO.Path]::GetFullPath($InputDocx)
$docx = [System.IO.Path]::GetFullPath($OutputDocx)
$pdf = [System.IO.Path]::GetFullPath($OutputPdf)
$status = if ($StatusJson) { [System.IO.Path]::GetFullPath($StatusJson) } else { $null }
if ($source -eq $docx) { throw 'OutputDocx must differ from InputDocx.' }
if (-not (Test-Path -LiteralPath $source)) { throw "Input not found: $source" }
New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($docx)) | Out-Null
New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($pdf)) | Out-Null

$worker = {
    param($sourcePath, $docxPath, $pdfPath, $statusPath)
    $ErrorActionPreference = 'Stop'
    $word = $null
    $document = $null
    $tempDocx = "$docxPath.partial.docx"
    $tempPdf = "$pdfPath.partial.pdf"
    function Write-Status([string]$stage, [string]$state, [object]$detail) {
        if (-not $statusPath) { return }
        $payload = [ordered]@{
            schema_version = '1.0'
            stage = $stage
            state = $state
            updated_at = [DateTimeOffset]::Now.ToString('o')
            source = $sourcePath
            output_docx = $docxPath
            output_pdf = $pdfPath
            word_pid = $script:wordPid
            detail = $detail
        }
        $tmp = "$statusPath.tmp"
        $payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $tmp -Encoding UTF8
        Move-Item -LiteralPath $tmp -Destination $statusPath -Force
    }
    try {
        Remove-Item -LiteralPath $tempDocx, $tempPdf -Force -ErrorAction SilentlyContinue
        Write-Status 'starting' 'running' $null
        $word = New-Object -ComObject Word.Application
        Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class WindowProcess {
  [DllImport("user32.dll")]
  public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
        $hwndValue = $word.Hwnd
        if ($null -ne $hwndValue -and [int64]$hwndValue -ne 0) {
            $pidValue = [uint32]0
            [void][WindowProcess]::GetWindowThreadProcessId(
                [IntPtr][int64]$hwndValue,
                [ref]$pidValue
            )
            $script:wordPid = [int]$pidValue
        }
        Write-Status 'word_started' 'running' @{
            hwnd = $hwndValue
            pid_detection = if ($script:wordPid) { 'resolved' } else { 'unavailable' }
        }
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $document = $word.Documents.Open($sourcePath, $false, $true)
        Write-Status 'document_opened' 'running' $null
        foreach ($story in $document.StoryRanges) {
            $range = $story
            while ($null -ne $range) {
                [void]$range.Fields.Update()
                $range = $range.NextStoryRange
            }
        }
        foreach ($toc in $document.TablesOfContents) { [void]$toc.Update() }
        foreach ($tof in $document.TablesOfFigures) { [void]$tof.Update() }
        [void]$document.Repaginate()
        Write-Status 'fields_updated' 'running' $null
        $document.SaveAs2($tempDocx, 16)
        Write-Status 'docx_saved_partial' 'running' @{ bytes = (Get-Item -LiteralPath $tempDocx).Length }
        $document.ExportAsFixedFormat($tempPdf, 17, $false, 0, 0, 1, 9999, 0, $true, $true, 0, $true, $true, $false)
        Write-Status 'pdf_exported_partial' 'running' @{ bytes = (Get-Item -LiteralPath $tempPdf).Length }
        $document.Close($false)
        $document = $null
        $word.Quit()
        $word = $null
        Move-Item -LiteralPath $tempDocx -Destination $docxPath -Force
        Move-Item -LiteralPath $tempPdf -Destination $pdfPath -Force
        Write-Status 'committed' 'completed' @{
            docx_bytes = (Get-Item -LiteralPath $docxPath).Length
            pdf_bytes = (Get-Item -LiteralPath $pdfPath).Length
        }
    }
    catch {
        Write-Status 'failed' 'failed' @{
            message = $_.Exception.Message
            partial_docx = Test-Path -LiteralPath $tempDocx
            partial_pdf = Test-Path -LiteralPath $tempPdf
        }
        throw
    }
    finally {
        if ($null -ne $document) {
            try { $document.Close($false) } catch {}
        }
        if ($null -ne $word) {
            try { $word.Quit() } catch {}
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

$job = Start-Job -ScriptBlock $worker -ArgumentList $source, $docx, $pdf, $status
if (-not (Wait-Job -Job $job -Timeout $TimeoutSeconds)) {
    Stop-Job -Job $job
    Remove-Job -Job $job -Force
    if ($status) {
        [ordered]@{
            schema_version = '1.0'
            stage = 'timeout'
            state = 'failed'
            updated_at = [DateTimeOffset]::Now.ToString('o')
            source = $source
            output_docx = $docx
            output_pdf = $pdf
            detail = @{ timeout_seconds = $TimeoutSeconds }
        } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $status -Encoding UTF8
    }
    throw "Microsoft Word finalization timed out after $TimeoutSeconds seconds."
}
$state = $job.State
$output = Receive-Job -Job $job
$reason = $job.ChildJobs[0].JobStateInfo.Reason
Remove-Job -Job $job -Force
if ($state -ne 'Completed') {
    throw "Microsoft Word finalization failed: $reason"
}
if (-not (Test-Path -LiteralPath $docx) -or (Get-Item -LiteralPath $docx).Length -eq 0) {
    throw "Finalized DOCX was not produced: $docx"
}
if (-not (Test-Path -LiteralPath $pdf) -or (Get-Item -LiteralPath $pdf).Length -eq 0) {
    throw "PDF was not produced: $pdf"
}
Get-Item -LiteralPath $docx, $pdf | Select-Object FullName, Length, LastWriteTime
