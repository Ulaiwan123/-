# PowerShell script to extract images and details from docx files (relative path)

$targetDir = "extracted_data\images"
if (-not (Test-Path $targetDir)) {
    New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
}

Add-Type -AssemblyName System.IO.Compression.FileSystem

$docxFiles = Get-ChildItem -Path "." -Filter "*.docx" -Recurse
Write-Host "Found $($docxFiles.Count) DOCX files to process."

foreach ($file in $docxFiles) {
    Write-Host "Processing file: $($file.Name)"
    $cleanName = $file.BaseName -replace '[^a-zA-Z0-9_\-\u0E00-\u0E7F]', '_'
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
        $extractedCount = 0
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -like "word/media/*") {
                $imgName = [System.IO.Path]::GetFileName($entry.FullName)
                $destPath = Join-Path $targetDir ($cleanName + "_" + $imgName)
                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $destPath, $true)
                $extractedCount++
            }
        }
        $zip.Dispose()
        Write-Host "  Extracted $extractedCount images from $($file.Name)"
    } catch {
        Write-Host "  Error processing $($file.Name): $_"
    }
}

Write-Host "Extraction completed!"
