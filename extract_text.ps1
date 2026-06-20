# PowerShell script to extract text from docx files (relative path)

$targetDir = "extracted_data\text"
if (-not (Test-Path $targetDir)) {
    New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
}

Add-Type -AssemblyName System.IO.Compression.FileSystem

$docxFiles = Get-ChildItem -Path "." -Filter "*.docx" -Recurse
Write-Host "Found $($docxFiles.Count) DOCX files to process."

foreach ($file in $docxFiles) {
    Write-Host "Processing file: $($file.Name)"
    $cleanName = $file.BaseName -replace '[^a-zA-Z0-9_\-\u0E00-\u0E7F]', '_'
    $destPath = Join-Path $targetDir ($cleanName + ".txt")
    
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
        $entry = $zip.GetEntry("word/document.xml")
        if ($entry -ne $null) {
            $stream = $entry.Open()
            $reader = New-Object System.IO.StreamReader($stream)
            $xmlText = $reader.ReadToEnd()
            $stream.Close()
            
            [xml]$xml = $xmlText
            $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
            $ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
            
            # Extract paragraphs
            $paragraphs = $xml.SelectNodes("//w:p", $ns)
            $lines = New-Object System.Collections.Generic.List[string]
            
            foreach ($p in $paragraphs) {
                # Find all text nodes inside this paragraph
                $tNodes = $p.SelectNodes(".//w:t", $ns)
                $pText = ""
                foreach ($t in $tNodes) {
                    $pText += $t.InnerText
                }
                if ($pText.Trim().Length -gt 0) {
                    $lines.Add($pText)
                }
            }
            
            [System.IO.File]::WriteAllLines($destPath, $lines, [System.Text.Encoding]::UTF8)
            Write-Host "  Extracted text to $destPath"
        } else {
            Write-Host "  No word/document.xml found in $($file.Name)"
        }
        $zip.Dispose()
    } catch {
        Write-Host "  Error processing $($file.Name): $_"
    }
}

Write-Host "Text extraction completed!"
