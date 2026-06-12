#!/usr/bin/env pwsh
# Resume Downloader - 批量下载 Excel 中的简历链接
# Usage: ./download.ps1 -ExcelPath <path> [-OutputDir <dir>] [-NameColumn <name>] [-UrlColumn <name>]

param(
    [Parameter(Mandatory=$true, Position=0)]
    [string]$ExcelPath,

    [Parameter(Mandatory=$false)]
    [string]$OutputDir,

    [Parameter(Mandatory=$false)]
    [string]$NameColumn,

    [Parameter(Mandatory=$false)]
    [string]$UrlColumn
)

# 验证 Excel 文件存在
if (-not (Test-Path $ExcelPath)) {
    Write-Error "Excel 文件不存在: $ExcelPath"
    exit 1
}

# 设置输出目录
if (-not $OutputDir) {
    $OutputDir = Split-Path -Parent $ExcelPath
}

if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

Write-Host "=== Resume Downloader ===" -ForegroundColor Cyan
Write-Host "Excel 文件: $ExcelPath"
Write-Host "输出目录: $OutputDir`n"

# 打开 Excel
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($ExcelPath)
    $worksheet = $workbook.Worksheets.Item(1)
    $usedRange = $worksheet.UsedRange
    $rowCount = $usedRange.Rows.Count
    $colCount = $usedRange.Columns.Count

    Write-Host "读取到 $rowCount 行, $colCount 列`n"

    # 识别列位置
    $nameColIndex = 0
    $urlColIndex = 0

    for ($col = 1; $col -le $colCount; $col++) {
        $header = $worksheet.Cells.Item(1, $col).Text

        # 识别姓名列
        if ($NameColumn) {
            if ($header -eq $NameColumn) { $nameColIndex = $col }
        } else {
            if ($header -match '姓名|name|学生|Name|名字') { $nameColIndex = $col }
        }

        # 识别链接列
        if ($UrlColumn) {
            if ($header -eq $UrlColumn) { $urlColIndex = $col }
        } else {
            if ($header -match '简历|链接|url|http|附件|文件|resume|cv|上传') { $urlColIndex = $col }
        }
    }

    if ($nameColIndex -eq 0 -or $urlColIndex -eq 0) {
        Write-Host "`n可用的列名：" -ForegroundColor Yellow
        for ($col = 1; $col -le $colCount; $col++) {
            Write-Host "  列 $col : $($worksheet.Cells.Item(1, $col).Text)"
        }
        Write-Error "`n无法自动识别姓名列或链接列。请使用 --name-column 和 --url-column 参数手动指定列名。"
        exit 1
    }

    Write-Host "姓名列: 第 $nameColIndex 列 - $($worksheet.Cells.Item(1, $nameColIndex).Text)"
    Write-Host "链接列: 第 $urlColIndex 列 - $($worksheet.Cells.Item(1, $urlColIndex).Text)`n"

    # 提取数据
    $students = @()
    for ($row = 2; $row -le $rowCount; $row++) {
        $name = $worksheet.Cells.Item($row, $nameColIndex).Text
        $url = $worksheet.Cells.Item($row, $urlColIndex).Text

        if ($name -and $url -and $url -ne "(跳过)" -and $url -match '^https?://') {
            $students += @{
                Name = $name.Trim()
                Url = $url.Trim()
                Row = $row
            }
        }
    }

    if ($students.Count -eq 0) {
        Write-Error "未找到有效的简历链接。请检查表格内容。"
        exit 1
    }

    Write-Host "找到 $($students.Count) 个有效简历`n" -ForegroundColor Green

    # 下载简历
    $nameCount = @{}
    $success = 0
    $failed = 0

    foreach ($student in $students) {
        $name = $student.Name
        $url = $student.Url

        # 确定文件扩展名
        $ext = if ($url -match '\.pdf\??') { '.pdf' }
               elseif ($url -match '\.docx\??') { '.docx' }
               elseif ($url -match '\.doc\??') { '.doc' }
               else { '.pdf' }

        # 处理重名
        if ($nameCount.ContainsKey($name)) {
            $nameCount[$name]++
            $filename = "$name`_$($nameCount[$name])$ext"
        } else {
            $nameCount[$name] = 1
            $filename = "$name$ext"
        }

        $outputPath = Join-Path $OutputDir $filename

        try {
            Write-Host "下载: $name -> $filename ... " -NoNewline

            Invoke-WebRequest -Uri $url -OutFile $outputPath -UseBasicParsing -TimeoutSec 60

            if (Test-Path $outputPath) {
                $fileSize = (Get-Item $outputPath).Length
                Write-Host "✓ $('{0:N0}' -f ($fileSize / 1KB)) KB" -ForegroundColor Green
                $success++
            } else {
                Write-Host "✗ 文件不存在" -ForegroundColor Red
                $failed++
            }
        }
        catch {
            Write-Host "✗ $($_.Exception.Message)" -ForegroundColor Red
            $failed++
        }

        Start-Sleep -Milliseconds 300
    }

    # 输出统计
    Write-Host "`n=== 下载完成 ===" -ForegroundColor Cyan
    Write-Host "成功: $success 个" -ForegroundColor Green
    if ($failed -gt 0) {
        Write-Host "失败: $failed 个" -ForegroundColor Red
    }
    Write-Host "保存位置: $OutputDir"

    # 显示文件列表
    Write-Host "`n已下载的文件：" -ForegroundColor Cyan
    Get-ChildItem -Path $OutputDir -Filter "*.*" |
        Where-Object { $_.Extension -match '\.(pdf|docx|doc)$' } |
        Sort-Object Name |
        ForEach-Object {
            Write-Host "  - $($_.Name) ($('{0:N0}' -f ($_.Length / 1KB)) KB)"
        }

} catch {
    Write-Error "发生错误: $($_.Exception.Message)"
    exit 1
} finally {
    # 清理 COM 对象
    if ($worksheet) {
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet) | Out-Null
    }
    if ($workbook) {
        $workbook.Close($false)
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
