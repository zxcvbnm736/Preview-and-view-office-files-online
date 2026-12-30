# Build an unpackable Edge extension. Works with Windows PowerShell 5.1 and PowerShell 7.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$source = Join-Path $PSScriptRoot 'extension'
$dist = Join-Path $PSScriptRoot 'dist'
$manifest = [IO.File]::ReadAllText((Join-Path $source 'manifest.json')) | ConvertFrom-Json
$version = $manifest.version
if ($version -notmatch '^\d+(\.\d+){1,3}$') { throw 'Invalid extension version' }
New-Item -ItemType Directory -Path $dist -Force | Out-Null
$output = Join-Path $dist "office-viewer-$version.zip"
$staging = Join-Path $dist ("office-viewer-" + [guid]::NewGuid().ToString('N') + '.tmp')
$required = @('manifest.json', $manifest.background.service_worker, 'viewer/viewer.html',
  'viewer/app.js', 'viewer/style.css', 'libs/worker.min.js', 'lang/chi_sim.traineddata',
  'lang/eng.traineddata', 'libs/tesseract-core-simd-lstm.wasm.js',
  'libs/mammoth.browser.min.js', 'libs/jszip.min.js', 'libs/xlsx.full.min.js', 'libs/tesseract.min.js',
  'libs/worker.min.js.LICENSE.txt', 'libs/tesseract.min.js.LICENSE.txt',
  'licenses/mammoth.txt', 'licenses/jszip.txt', 'licenses/sheetjs.txt', 'licenses/tessdata_fast.txt',
  'licenses/tesseract.js.txt', 'licenses/tesseract.js-core.txt')
$required += $manifest.icons.PSObject.Properties.Value
foreach ($relative in $required) {
  if (!(Test-Path -LiteralPath (Join-Path $source $relative) -PathType Leaf)) {
    throw "Missing extension asset: $relative"
  }
}
$files = Get-ChildItem -LiteralPath $source -File -Recurse | Sort-Object -Property FullName
try {
  $zip = [IO.Compression.ZipFile]::Open($staging, [IO.Compression.ZipArchiveMode]::Create)
  try {
    foreach ($file in $files) {
      $relative = $file.FullName.Substring($source.Length + 1).Replace('\','/')
      if ($relative -notmatch '^(manifest\.json|background\.js|viewer/[\w.-]+\.(js|html|css)|libs/[\w.-]+\.js(\.LICENSE\.txt)?|licenses/[\w.-]+\.txt|lang/[\w.-]+\.traineddata|icons/icon(16|32|48|128)\.png)$') {
        throw "Unexpected file in extension/: $relative"
      }
      [IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
        $zip, $file.FullName, $relative, [IO.Compression.CompressionLevel]::Optimal
      ) | Out-Null
    }
  } finally { $zip.Dispose() }

  $check = [IO.Compression.ZipFile]::OpenRead($staging)
  try {
    if ($check.Entries.Count -ne $files.Count) { throw 'Incomplete ZIP' }
    foreach ($name in $required) {
      if (!$check.GetEntry($name)) { throw "Missing ZIP entry: $name" }
    }
  } finally { $check.Dispose() }
  Move-Item -LiteralPath $staging -Destination $output -Force
  Write-Output "Created $output ($($files.Count) files)"
  # Use .NET so the same command works in a minimal Windows PowerShell environment.
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $stream = [IO.File]::OpenRead($output)
    try {
      $hex = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '')
      Write-Output "SHA256: $hex"
    } finally { $stream.Dispose() }
  } finally { $sha.Dispose() }
} finally {
  if (Test-Path -LiteralPath $staging) { Remove-Item -LiteralPath $staging -Force }
}
