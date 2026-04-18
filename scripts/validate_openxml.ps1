# Validate a docx file with the Microsoft Open XML SDK — the
# closest available proxy for Word's own OOXML parser in CI.
# Requires windows-latest (pre-installed .NET SDK).

param([Parameter(Mandatory=$true)][string]$Docx)

$ErrorActionPreference = "Stop"

Write-Host "Installing DocumentFormat.OpenXml via NuGet..."
$tempDir = Join-Path $env:RUNNER_TEMP "openxml-sdk"
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
nuget install DocumentFormat.OpenXml `
    -Version 3.0.2 `
    -OutputDirectory $tempDir `
    -ExcludeVersion `
    -PackageSaveMode nuspec | Out-Null

$dll = Join-Path $tempDir `
    "DocumentFormat.OpenXml\lib\net6.0\DocumentFormat.OpenXml.dll"
Add-Type -Path $dll

Write-Host "Validating $Docx ..."
$doc = [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open(
    $Docx, $false)
try {
    $validator = [DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new()
    $errors = @($validator.Validate($doc))
    Write-Host ("Open XML SDK reported {0} validation errors." `
        -f $errors.Count)
    foreach ($e in $errors) {
        Write-Host ("  [{0}] {1}: {2}" -f `
            $e.ErrorType, $e.Id, $e.Description)
        if ($e.Path) {
            Write-Host ("    at {0}" -f $e.Path.XPath)
        }
    }
    if ($errors.Count -gt 0) { exit 1 }
} finally {
    $doc.Dispose()
}
