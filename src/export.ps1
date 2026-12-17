$ErrorActionPreference='Stop'
$powerpoint=New-Object -ComObject PowerPoint.Application
$deck=$powerpoint.Presentations.Open((Resolve-Path 'presentations/TechVal.pptx').Path,$true,$false,$false)
try {
    $deck.SaveAs((Join-Path (Get-Location) 'presentations/TechVal.pdf'),32)
} finally {
    $deck.Close()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($powerpoint)
}
