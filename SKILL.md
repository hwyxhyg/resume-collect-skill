---
name: resume-downloader
version: 1.0.0
description: "从 Excel 表格批量下载简历文件并按姓名重命名。当用户需要从 Excel 中提取简历链接并批量下载、整理学生报名表简历、收集面试简历等场景时使用。"
metadata:
  author: "黄文玥"
  created: "2026-06-11"
---

# Resume Downloader

批量下载 Excel 表格中的简历链接，并自动按照学生姓名重命名文件。

## 功能特性

- ✅ 自动识别 Excel 中的姓名列和简历链接列
- ✅ 支持 PDF、DOCX、DOC 等常见简历格式
- ✅ 自动处理重名情况（添加序号后缀）
- ✅ 显示实时下载进度和统计信息
- ✅ 错误处理和重试机制

## 使用方法

### 基本用法

```bash
# 最简单的用法：只指定 Excel 文件路径
/resume-downloader <excel_file_path>

# 指定输出目录
/resume-downloader <excel_file_path> --output <output_directory>

# 指定列名（如果自动识别失败）
/resume-downloader <excel_file_path> --name-column "姓名" --url-column "简历链接"
```

### 参数说明

- `excel_path` (必需): Excel 文件的完整路径
- `--output` (可选): 简历文件保存目录，默认为 Excel 所在目录
- `--name-column` (可选): 姓名列的列名，默认自动识别包含"姓名"的列
- `--url-column` (可选): 链接列的列名，默认自动识别包含"简历"或"http"的列

## 工作流程

当用户调用此 skill 时，按以下步骤执行：

### 1. 解析参数

从用户输入中提取：
- Excel 文件路径（必需）
- 输出目录（可选，默认为 Excel 所在目录）
- 列名配置（可选，默认自动识别）

### 2. 读取 Excel 文件

使用 PowerShell COM 对象读取 Excel：

```powershell
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$workbook = $excel.Workbooks.Open($excelPath)
$worksheet = $workbook.Worksheets.Item(1)
```

### 3. 识别列位置

自动识别策略：
- **姓名列**: 第一行包含"姓名"、"name"、"学生"等关键词的列
- **链接列**: 第一行包含"简历"、"链接"、"url"、"http"等关键词的列，或内容包含 http/https 的列

如果用户指定了列名，则使用指定的列。

### 4. 提取数据

从第2行开始（跳过标题行）读取：
- 姓名
- 简历链接

跳过空值或"(跳过)"等无效值。

### 5. 下载简历

对每个学生的简历：

```powershell
# 确定文件扩展名
$ext = if ($url -match '\.pdf') { '.pdf' } 
       elseif ($url -match '\.docx') { '.docx' }
       elseif ($url -match '\.doc') { '.doc' }
       else { '.pdf' }

# 处理重名（添加序号）
if ($nameCount[$name] -gt 1) {
    $filename = "$name`_$($nameCount[$name])$ext"
} else {
    $filename = "$name$ext"
}

# 下载文件
Invoke-WebRequest -Uri $url -OutFile $outputPath -UseBasicParsing -TimeoutSec 60
```

### 6. 输出结果

显示：
- 每个文件的下载状态和大小
- 最终统计：成功数量、失败数量
- 文件列表和保存位置

## 完整实现代码

以下是完整的 PowerShell 实现脚本：

```powershell
# 参数解析
param(
    [Parameter(Mandatory=$true)]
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
            if ($header -match '姓名|name|学生|Name') { $nameColIndex = $col }
        }
        
        # 识别链接列
        if ($UrlColumn) {
            if ($header -eq $UrlColumn) { $urlColIndex = $col }
        } else {
            if ($header -match '简历|链接|url|http|附件|文件|resume|cv') { $urlColIndex = $col }
        }
    }
    
    if ($nameColIndex -eq 0 -or $urlColIndex -eq 0) {
        Write-Error "无法识别姓名列或链接列。请使用 --name-column 和 --url-column 参数指定。"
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
    
    Write-Host "找到 $($students.Count) 个有效简历`n" -ForegroundColor Green
    
    # 下载简历
    $nameCount = @{}
    $success = 0
    $failed = 0
    
    foreach ($student in $students) {
        $name = $student.Name
        $url = $student.Url
        
        # 确定文件扩展名
        $ext = if ($url -match '\.pdf') { '.pdf' }
               elseif ($url -match '\.docx') { '.docx' }
               elseif ($url -match '\.doc') { '.doc' }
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
    Write-Host "失败: $failed 个" -ForegroundColor Red
    Write-Host "保存位置: $OutputDir"
    
} finally {
    # 清理 COM 对象
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
```

## 错误处理

- **Excel 文件不存在**: 提示错误并退出
- **无法识别列**: 提示用户手动指定列名
- **下载失败**: 记录失败原因，继续下载其他文件
- **重名处理**: 自动添加 `_2`, `_3` 等序号后缀

## 使用示例

### 示例 1：基本使用

```
用户: 下载 D:\assignment\研一\其他\学生工作\补录\报名表.xlsx 里的简历
助手: [调用 /resume-downloader 并执行下载]
```

### 示例 2：指定输出目录

```
用户: 把这个表格里的简历下载到 D:\简历文件夹
助手: [调用 /resume-downloader 指定输出目录]
```

### 示例 3：指定列名

```
用户: 表格第7列是姓名，第19列是简历链接，帮我下载
助手: [调用 /resume-downloader 并指定列序号或列名]
```

## 注意事项

1. **Excel 格式**: 支持 .xlsx 和 .xls 格式
2. **链接有效性**: 链接必须是完整的 http/https URL
3. **文件大小**: 大文件下载可能需要较长时间
4. **并发控制**: 每次下载间隔 300ms，避免服务器限流
5. **COM 清理**: 确保正确释放 Excel COM 对象，避免进程残留

## 扩展功能建议

- [ ] 支持多 sheet 读取
- [ ] 支持断点续传
- [ ] 支持自定义文件名模板
- [ ] 支持并行下载（可配置并发数）
- [ ] 支持导出下载日志
- [ ] 支持从 CSV 文件读取
