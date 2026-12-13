param(
    [Parameter(Mandatory = $true)][string]$InputPptx,
    [Parameter(Mandatory = $true)][string]$OutputPdf
)

$application = $null
$presentation = $null
try {
    $application = New-Object -ComObject PowerPoint.Application
    # msoAutomationSecurityForceDisable = 3; never run document macros.
    $application.AutomationSecurity = 3
    $presentation = $application.Presentations.Open($InputPptx, $true, $false, $false)
    # ppSaveAsPDF = 32. The source is opened read-only and is never saved.
    $presentation.SaveAs($OutputPdf, 32)
    $presentation.Close()
    $presentation = $null
    $application.Quit()
    $application = $null
    if (-not (Test-Path -LiteralPath $OutputPdf)) {
        throw "PowerPoint did not create the requested PDF."
    }
}
finally {
    if ($null -ne $presentation) {
        try { $presentation.Close() } catch { }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($presentation)
    }
    if ($null -ne $application) {
        try { $application.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
