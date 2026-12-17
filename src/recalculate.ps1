$ErrorActionPreference='Stop'
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false
$excel.DisplayAlerts=$false
try {
    $book=$excel.Workbooks.Open((Resolve-Path 'models/TechVal.xlsx').Path,0,$false)
    $control=$book.Sheets.Item('Assumptions').Range('B5')
    $cases=@()
    foreach ($name in 'Bear','Bull','Base') {
        $control.Value2=$name
        $excel.CalculateFullRebuild()
        $dashboard=$book.Sheets.Item('Dashboard')
        $cases += [pscustomobject]@{Case=$name;DCF=$dashboard.Range('B7').Value2;ExitValue=$dashboard.Range('B8').Value2;Reverse=$dashboard.Range('B11').Value2;Flags=$dashboard.Range('B15').Value2}
    }
    $cases | Format-Table
    $cases | Export-Csv data/cases.csv -NoTypeInformation
    $book.Save()
    $book.Close($false)
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
