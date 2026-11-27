param([string]$Inputs, [string]$Output)

$ErrorActionPreference = 'Stop'
$paths = Get-Content -Raw -LiteralPath $Inputs | ConvertFrom-Json
$results = [ordered]@{}
$applicationIds = @{
  '.docx' = 'Word.Application'
  '.xlsx' = 'Excel.Application'
  '.pptx' = 'PowerPoint.Application'
}

foreach ($extension in $applicationIds.Keys) {
  $application = $null
  $originalSecurity = $null
  $originalAlerts = $null
  $selected = @($paths | Where-Object { [IO.Path]::GetExtension($_) -eq $extension })
  if ($selected.Count -eq 0) { continue }
  try {
    $application = New-Object -ComObject $applicationIds[$extension]
    $originalSecurity = $application.AutomationSecurity
    $application.AutomationSecurity = 3
    $originalAlerts = $application.DisplayAlerts
    $application.DisplayAlerts = if ($extension -eq '.pptx') { 1 } else { 0 }
    foreach ($path in $selected) {
      $document = $null
      try {
        $units = switch ($extension) {
          '.docx' {
            $document = $application.Documents.Open($path, $false, $true, $false)
            [int]$document.ComputeStatistics(2)
          }
          '.xlsx' {
            $document = $application.Workbooks.Open($path, 0, $true)
            [int]$document.Sheets.Count
          }
          '.pptx' {
            $document = $application.Presentations.Open($path, -1, 0, 0)
            [int]$document.Slides.Count
          }
        }
        $results[$path] = @{ opened = $true; units = $units }
      } catch {
        $results[$path] = @{ opened = $false; error = $_.Exception.Message }
      } finally {
        if ($document) {
          if ($extension -eq '.docx') { $document.Close([ref]0) }
          elseif ($extension -eq '.xlsx') { $document.Close($false) }
          else { $document.Close() }
        }
      }
    }
  } catch {
    foreach ($path in $selected) {
      if (!$results.Contains($path)) { $results[$path] = @{ opened = $false; error = $_.Exception.Message } }
    }
  } finally {
    if ($application) {
      if ($null -ne $originalAlerts) { $application.DisplayAlerts = $originalAlerts }
      if ($null -ne $originalSecurity) { $application.AutomationSecurity = $originalSecurity }
      if ($extension -eq '.docx' -and $application.Documents.Count -eq 0) { $application.Quit([ref]0) }
      if ($extension -eq '.xlsx' -and $application.Workbooks.Count -eq 0) { $application.Quit() }
    }
  }
}

[IO.File]::WriteAllText($Output, ($results | ConvertTo-Json -Depth 5))
