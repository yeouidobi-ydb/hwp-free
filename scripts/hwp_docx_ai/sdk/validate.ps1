param([Parameter(Mandatory=$true)][string]$DocumentPath)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName WindowsBase
$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $PSScriptRoot 'DocumentFormat.OpenXml.dll'))
$validator = [DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new([DocumentFormat.OpenXml.FileFormatVersions]::Office2013)
$validator.MaxNumberOfErrors = 0
$doc = [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open($DocumentPath, $false)
try {
    $errors = @($validator.Validate($doc))
    $examples = @($errors | Select-Object -First 15 | ForEach-Object {
        [ordered]@{ description = $_.Description; part = $_.Part.Uri.ToString(); xpath = $_.Path.XPath }
    })
    [ordered]@{ version = $assembly.GetName().Version.ToString(); schema = 'Office2013'; errors = $errors.Count; examples = $examples } | ConvertTo-Json -Depth 4 -Compress
} finally {
    $doc.Dispose()
}
