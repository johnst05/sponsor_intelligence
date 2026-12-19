# match_companies_house.ps1
# Matches sponsor names against Companies House bulk data locally.
# Outputs only matched records — small enough to import via Supabase Table Editor.

$sponsorPath = "C:\Users\Johns\Downloads\2026-05-08_-_Worker_and_Temporary_Worker.csv"
$chPath      = "C:\Users\Johns\Downloads\ch_active_filtered.csv"
$outputPath  = "C:\Users\Johns\Downloads\ch_matched_sponsors.csv"

function Normalize-Name($name) {
    $n = $name.ToUpper().Trim()
    # Strip trading-as suffix (everything after T/A, T/AS, trading as)
    $n = $n -replace '\s+T/AS?\s+.*$', ''
    $n = $n -replace '\s+TRADING AS\s+.*$', ''
    # Strip legal suffixes
    $n = $n -replace '\b(LIMITED|LTD|LLP|PLC|INC|CORP|CIC|CIO|UK)\b\.?', ''
    # Strip punctuation and normalize spaces
    $n = $n -replace '[^A-Z0-9 ]', ' '
    $n = $n -replace '\s+', ' '
    return $n.Trim()
}

Write-Host "Step 1: Loading sponsor names..."
$sponsorNames = @{}
Add-Type -AssemblyName Microsoft.VisualBasic
$sponsorReader = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($sponsorPath, [System.Text.Encoding]::UTF8)
try {
    $sponsorReader.SetDelimiters(',')
    [void]$sponsorReader.ReadFields() # skip header
    while (-not $sponsorReader.EndOfData) {
        $raw = $sponsorReader.ReadFields()[0].Trim()
        if (-not $raw) { continue }
        $key = Normalize-Name $raw
        if ($key -and -not $sponsorNames.ContainsKey($key)) {
            $sponsorNames[$key] = $raw
        }
    }
}
finally {
    $sponsorReader.Dispose()
}
Write-Host "  Loaded $($sponsorNames.Count) unique normalised sponsor names."

Write-Host "Step 2: Scanning Companies House data for matches..."
$matched = 0
$scanned = 0
$writer = $null
$chReader = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($chPath, [System.Text.Encoding]::UTF8)
try {
    $chReader.SetDelimiters(',')
    [void]$chReader.ReadFields() # skip header
    $writer = [System.IO.StreamWriter]::new($outputPath, $false, [System.Text.Encoding]::UTF8)
    $writer.WriteLine("organisation_name,company_number,sic_text_1")

    while (-not $chReader.EndOfData) {
        $fields = $chReader.ReadFields()
        $scanned++
        if ($fields.Count -lt 4) { continue }

        $key = Normalize-Name $fields[0]
        if ($sponsorNames.ContainsKey($key)) {
            $sponsorOrgName = $sponsorNames[$key].Replace('"','""')
            $chNum = $fields[1].Trim().Replace('"','""')
            $chSicClean = $fields[3].Trim().Replace('"','""')
            $writer.WriteLine("""$sponsorOrgName"",""$chNum"",""$chSicClean""")
            $matched++
        }

        if ($scanned % 1000000 -eq 0) {
            Write-Host "  Scanned $scanned CH rows, matched $matched so far..."
        }
    }
}
finally {
    $chReader.Dispose()
    if ($writer) { $writer.Dispose() }
}

$sizeMB = [math]::Round((Get-Item $outputPath).Length / 1MB, 2)
Write-Host ""
Write-Host "Done. Matched $matched companies. Output: $sizeMB MB at $outputPath"
