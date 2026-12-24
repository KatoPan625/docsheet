[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Path,

    [switch]$Recurse,

    [switch]$Overwrite,

    # .doc and .rtf to .docx instead of to PDF
    [switch]$Docx
)

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
} catch {
}

$rawInputs = New-Object System.Collections.Generic.List[string]
if ($null -ne $Path) {
    foreach ($p in $Path) {
        if (-not [string]::IsNullOrWhiteSpace($p)) {
            $rawInputs.Add($p)
        }
    }
}

# Read arguments passed via environment variables from "Word sang PDF.cmd"
# to preserve spaces, Vietnamese characters, &, !, %, parentheses, and trailing backslashes.
if (-not [string]::IsNullOrWhiteSpace($env:WSP_ARGC)) {
    $argc = 0
    if ([int]::TryParse($env:WSP_ARGC, [ref]$argc) -and $argc -gt 0) {
        for ($i = 1; $i -le $argc; $i++) {
            $v = [Environment]::GetEnvironmentVariable("WSP_ARG_$i")
            if ([string]::IsNullOrWhiteSpace($v)) {
                continue
            }
            if ($v -ieq '-Recurse') {
                $Recurse = $true
            } elseif ($v -ieq '-Overwrite') {
                $Overwrite = $true
            } elseif ($v -ieq '-Docx') {
                $Docx = $true
            } elseif ($v -ieq '-Path') {
                continue
            } else {
                $rawInputs.Add($v)
            }
        }
    }
}

$outExt = if ($Docx) { '.docx' } else { '.pdf' }
$outName = if ($Docx) { 'DOCX' } else { 'PDF' }
$inputList = if ($Docx) { '.doc, .rtf' } else { '.docx, .doc, .rtf' }

if ($rawInputs.Count -eq 0) {
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $owner = New-Object System.Windows.Forms.Form
    try {
        $dialog.Description = "Chọn thư mục chứa file Word ($inputList) cần chuyển sang $outName"
        $dialog.ShowNewFolderButton = $false
        $owner.TopMost = $true
        $owner.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
        $result = $dialog.ShowDialog($owner)
        if ($result -ne [System.Windows.Forms.DialogResult]::OK -or [string]::IsNullOrWhiteSpace($dialog.SelectedPath)) {
            Write-Host 'Đã hủy chọn thư mục.'
            exit 0
        }
        $rawInputs.Add($dialog.SelectedPath)
    } finally {
        $dialog.Dispose()
        $owner.Dispose()
    }
}

$allowedExts = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
if (-not $Docx) { [void]$allowedExts.Add('.docx') }
[void]$allowedExts.Add('.doc')
[void]$allowedExts.Add('.rtf')

$errorItems = New-Object System.Collections.Generic.List[object]
$seenFiles = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$candidateFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]
$skippedCount = 0

function Add-ErrorItem {
    param(
        [string]$Name,
        [string]$Reason
    )
    $errorItems.Add([PSCustomObject]@{
        Name   = $Name
        Reason = $Reason
    })
}

foreach ($inputPath in $rawInputs) {
    if (-not (Test-Path -LiteralPath $inputPath)) {
        Write-Host ("Lỗi: Không tìm thấy đường dẫn: " + $inputPath) -ForegroundColor Red
        Add-ErrorItem -Name $inputPath -Reason 'không tìm thấy đường dẫn'
        continue
    }

    try {
        $resolved = (Resolve-Path -LiteralPath $inputPath -ErrorAction Stop).ProviderPath
        $item = Get-Item -LiteralPath $resolved -ErrorAction Stop
    } catch {
        $msg = $_.Exception.Message
        Write-Host ("Lỗi: Không truy cập được đường dẫn: " + $inputPath + " (" + $msg + ")") -ForegroundColor Red
        Add-ErrorItem -Name $inputPath -Reason ("không truy cập được đường dẫn: " + $msg)
        continue
    }

    if ($item.PSIsContainer) {
        try {
            $gciParams = @{
                LiteralPath = $resolved
                File        = $true
                ErrorAction = 'Stop'
            }
            if ($Recurse) {
                $gciParams.Recurse = $true
            }
            $files = Get-ChildItem @gciParams
            foreach ($f in $files) {
                if ($f.Name.StartsWith('~$')) {
                    continue
                }
                if (-not $allowedExts.Contains($f.Extension)) {
                    continue
                }
                if ($seenFiles.Add($f.FullName)) {
                    $candidateFiles.Add($f)
                }
            }
        } catch {
            $msg = $_.Exception.Message
            Write-Host ("Lỗi: Không đọc được thư mục: " + $resolved + " (" + $msg + ")") -ForegroundColor Red
            Add-ErrorItem -Name $resolved -Reason ("không đọc được thư mục: " + $msg)
        }
    } else {
        if ($item.Name.StartsWith('~$')) {
            Write-Host ("Bỏ qua (file tạm của Word): " + $item.Name)
            $skippedCount++
            continue
        }
        if (-not $allowedExts.Contains($item.Extension)) {
            Write-Host ("Bỏ qua (không phải file " + $inputList + "): " + $item.Name)
            $skippedCount++
            continue
        }
        if ($seenFiles.Add($item.FullName)) {
            $candidateFiles.Add($item)
        }
    }
}

if ($candidateFiles.Count -eq 0) {
    Write-Host "Không tìm thấy file Word ($inputList) nào để chuyển."
    if ($errorItems.Count -gt 0) {
        Write-Host ''
        Write-Host '=== Tóm tắt ==='
        Write-Host 'Đã chuyển: 0'
        Write-Host ("Bỏ qua: " + $skippedCount)
        Write-Host ("Lỗi: " + $errorItems.Count)
        foreach ($err in $errorItems) {
            Write-Host ("  - " + $err.Name + ": " + $err.Reason) -ForegroundColor Red
        }
        exit 1
    }
    exit 0
}

$sortedFiles = @($candidateFiles | Sort-Object -Property FullName)

# Count duplicate (DirectoryName, BaseName) pairs so files like a.doc and a.docx
# never overwrite each other's PDF output.
$nameCounts = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($f in $sortedFiles) {
    $key = $f.DirectoryName + '|' + $f.BaseName
    if ($nameCounts.ContainsKey($key)) {
        $nameCounts[$key] = $nameCounts[$key] + 1
    } else {
        $nameCounts[$key] = 1
    }
}

$reservedTargets = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$jobs = New-Object System.Collections.Generic.List[object]
foreach ($f in $sortedFiles) {
    $key = $f.DirectoryName + '|' + $f.BaseName
    if ($nameCounts[$key] -gt 1) {
        $extLower = $f.Extension.TrimStart('.').ToLowerInvariant()
        $candidateName = $f.BaseName + ' (' + $extLower + ')' + $outExt
    } else {
        $candidateName = $f.BaseName + $outExt
    }

    $targetPdf = Join-Path -Path $f.DirectoryName -ChildPath $candidateName
    if (-not $reservedTargets.Add($targetPdf)) {
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($candidateName)
        $n = 2
        while ($true) {
            $altName = $stem + ' (' + $n + ')' + $outExt
            $altPath = Join-Path -Path $f.DirectoryName -ChildPath $altName
            if ($reservedTargets.Add($altPath)) {
                $targetPdf = $altPath
                break
            }
            $n++
        }
    }

    $jobs.Add([PSCustomObject]@{
        File      = $f
        TargetPdf = $targetPdf
    })
}

$wordProgId = [Type]::GetTypeFromProgID('Word.Application')
if ($null -eq $wordProgId) {
    Write-Host 'Lỗi: Không tìm thấy Microsoft Word trên máy này. Vui lòng cài Microsoft Word rồi thử lại.' -ForegroundColor Red
    exit 1
}

function New-WordInstance {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $w.DisplayAlerts = 0
    $w.AutomationSecurity = 3
    try {
        $w.ScreenUpdating = $false
    } catch {
    }
    return $w
}

function Close-WordInstance {
    param(
        [ref]$WordRef,
        [ref]$DocsRef
    )
    if ($null -ne $DocsRef.Value) {
        try {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($DocsRef.Value)
        } catch {
        }
        $DocsRef.Value = $null
    }
    if ($null -ne $WordRef.Value) {
        try {
            $noSave = 0
            $WordRef.Value.Quit([ref]$noSave)
        } catch {
            try {
                $WordRef.Value.Quit()
            } catch {
            }
        }
        try {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($WordRef.Value)
        } catch {
        }
        $WordRef.Value = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$needWord = $false
foreach ($job in $jobs) {
    if ($Overwrite -or -not (Test-Path -LiteralPath $job.TargetPdf)) {
        $needWord = $true
        break
    }
}

$word = $null
$documents = $null
$missing = [System.Reflection.Missing]::Value
$dummyPwd = '___DocSheet_Invalid_Password_Check___'
$wdFormat = if ($Docx) { 16 } else { 17 }
$wdDoNotSaveChanges = 0
$convertedCount = 0
$total = $jobs.Count

try {
    if ($needWord) {
        try {
            $word = New-WordInstance
            $documents = $word.Documents
        } catch {
            Write-Host ("Lỗi: Không khởi động được Microsoft Word: " + $_.Exception.Message) -ForegroundColor Red
            exit 1
        }
    }

    for ($i = 0; $i -lt $total; $i++) {
        $idx = $i + 1
        $job = $jobs[$i]
        $file = $job.File
        $targetPdf = $job.TargetPdf
        $targetLeaf = Split-Path -Leaf $targetPdf
        $displayName = $file.Name

        if (-not $Overwrite -and (Test-Path -LiteralPath $targetPdf)) {
            Write-Host ("[$idx/$total] Bỏ qua ($outName đã tồn tại): " + $displayName + " -> " + $targetLeaf) -ForegroundColor Yellow
            $skippedCount++
            continue
        }

        if ($targetLeaf -ieq ($file.BaseName + $outExt)) {
            Write-Host ("[$idx/$total] Đang chuyển: " + $displayName)
        } else {
            Write-Host ("[$idx/$total] Đang chuyển: " + $displayName + " -> " + $targetLeaf)
        }

        $tempName = '.__wsp_' + [Guid]::NewGuid().ToString('N').Substring(0, 8) + $outExt
        $tempPdf = Join-Path -Path $file.DirectoryName -ChildPath $tempName
        $doc = $null

        try {
            if ($null -eq $word -or $null -eq $documents) {
                $word = New-WordInstance
                $documents = $word.Documents
            }

            $openArgs = [object[]]@(
                [string]$file.FullName,
                $false,
                $true,
                $false,
                $dummyPwd,
                $dummyPwd,
                $false,
                $missing,
                $missing,
                $missing,
                $missing,
                $false,
                $false,
                $missing,
                $true
            )
            $doc = $documents.GetType().InvokeMember(
                'Open',
                [System.Reflection.BindingFlags]::InvokeMethod,
                $null,
                $documents,
                $openArgs
            )

            $doc.SaveAs2([string]$tempPdf, $wdFormat, $missing, $missing, $false)

            $doc.Close($wdDoNotSaveChanges)
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
            $doc = $null

            if (-not (Test-Path -LiteralPath $tempPdf)) {
                throw "Word không tạo được file $outName."
            }
            $tempInfo = Get-Item -LiteralPath $tempPdf -ErrorAction Stop
            if ($tempInfo.Length -le 0) {
                throw "File $outName xuất ra bị rỗng."
            }

            if ($Overwrite) {
                Move-Item -LiteralPath $tempPdf -Destination $targetPdf -Force -ErrorAction Stop
            } else {
                if (Test-Path -LiteralPath $targetPdf) {
                    Write-Host ("  -> Bỏ qua ($outName đã tồn tại): " + $targetLeaf) -ForegroundColor Yellow
                    $skippedCount++
                    continue
                }
                Move-Item -LiteralPath $tempPdf -Destination $targetPdf -ErrorAction Stop
            }

            $convertedCount++
            Write-Host ("  -> Đã tạo: " + $targetLeaf) -ForegroundColor Green
        } catch {
            $ex = $_.Exception
            $rootEx = $ex
            while ($null -ne $rootEx.InnerException) {
                $rootEx = $rootEx.InnerException
            }
            $hr = $rootEx.HResult
            $msg = $rootEx.Message
            if ([string]::IsNullOrWhiteSpace($msg)) {
                $msg = $ex.Message
            }

            if ($hr -eq -2146822880 -or $msg -match 'password|mật khẩu') {
                $reason = 'file có mật khẩu'
            } else {
                $cleanMsg = ($msg -replace '\r?\n', ' ').Trim()
                $reason = 'lỗi mở/chuyển file: ' + $cleanMsg
            }

            if ($hr -eq -2147023174 -or $hr -eq -2147417848) {
                Close-WordInstance -WordRef ([ref]$word) -DocsRef ([ref]$documents)
            }

            Write-Host ("  -> Lỗi: " + $reason) -ForegroundColor Red
            Add-ErrorItem -Name $displayName -Reason $reason
        } finally {
            if ($null -ne $doc) {
                try {
                    $doc.Close($wdDoNotSaveChanges)
                } catch {
                }
                try {
                    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
                } catch {
                }
                $doc = $null
            }
            if (Test-Path -LiteralPath $tempPdf) {
                Remove-Item -LiteralPath $tempPdf -Force -ErrorAction SilentlyContinue
            }
        }
    }
} finally {
    Close-WordInstance -WordRef ([ref]$word) -DocsRef ([ref]$documents)
}

Write-Host ''
Write-Host '=== Tóm tắt ==='
Write-Host ("Đã chuyển: " + $convertedCount)
Write-Host ("Bỏ qua: " + $skippedCount)
Write-Host ("Lỗi: " + $errorItems.Count)

if ($errorItems.Count -gt 0) {
    Write-Host ''
    Write-Host 'Chi tiết lỗi:' -ForegroundColor Red
    foreach ($err in $errorItems) {
        Write-Host ("  - " + $err.Name + ": " + $err.Reason) -ForegroundColor Red
    }
    exit 1
}

exit 0
