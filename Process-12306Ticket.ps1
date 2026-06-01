<#
.SYNOPSIS
    处理 12306 铁路电子客票 OFD 文件 — 解压、解析、自动重命名
.DESCRIPTION
    从 12306 下载的电子发票（OFD 格式）是一堆 ZIP 包，每个包里混着 PDF 垃圾文件。
    本脚本自动完成：
      1. 解压每个 ZIP
      2. 删除 PDF 等无用文件，只保留 OFD
      3. 解析 OFD 内部 XBRL 数据提取出发站、到达站
      4. 从 Content.xml 提取乘车日期（≠ 开票日期！）
      5. 按「日期-出发站-到达站.ofd」格式重命名

    最终输出形如：
      2026-05-25-三门峡南-洛阳龙门.ofd
      2026-05-27-三门峡南-郑州东.ofd

.PARAMETER InputPath
    存放 12306 下载 ZIP 包的目录，默认当前目录。

.PARAMETER OutputDir
    处理后的 OFD 文件输出目录。默认在 InputPath 下建 "Processed" 子目录。

.EXAMPLE
    # 处理桌面上的火车票文件夹
    .\Process-12306Ticket.ps1 -InputPath "C:\Users\Me\Desktop\火车票"

    # 处理当前目录并输出到指定文件夹
    .\Process-12306Ticket.ps1 -InputPath ".\raw" -OutputDir ".\clean"

.NOTES
    作者: Painev1l
    协议: MIT
    踩坑记录见 README.md
#>

param(
    [Parameter(Mandatory = $false)]
    [string]$InputPath = (Get-Location).Path,

    [Parameter(Mandatory = $false)]
    [string]$OutputDir = ""
)

# ─── 初始化 ──────────────────────────────────────────────────────────────────

$ErrorActionPreference = "Stop"

# 确保 InputPath 是绝对路径
$InputPath = Resolve-Path $InputPath -ErrorAction Stop

if (-not $OutputDir) {
    $OutputDir = Join-Path $InputPath "Processed"
}
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

# 加载 ZIP 处理程序集
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ─── 工具函数 ────────────────────────────────────────────────────────────────

function Get-XmlValue {
    <#
    .SYNOPSIS
        从 XML 内容中安全提取标签值（处理命名空间 + 空值）。
    #>
    param(
        [string]$XmlContent,
        [string]$TagName
    )
    # 匹配带命名空间前缀的标签，如 <rai:DepartureStation>...</rai:DepartureStation>
    $pattern = "<$TagName[^>]*>(.*?)</$TagName>"
    $match = [regex]::Match($XmlContent, $pattern, [System.Text.RegularExpressions.RegexOptions]::Singleline)
    if ($match.Success) {
        $val = $match.Groups[1].Value.Trim()
        # 检查 xsi:nil="true" 空值
        if ($val -match '^$|xsi:nil') { return "" }
        return $val
    }
    return ""
}

function Get-TravelDateFromContentXml {
    <#
    .SYNOPSIS
        从 OFD 的 Content.xml 中提取乘车日期。
        注意：乘车日期藏在 <ofd:TextCode>2026年05月27日</ofd:TextCode> 中，
        不是开票日期（rai:DateOfIssue）！

        开票日期 ≠ 乘车日期，这是最常见的踩坑点。
    #>
    param(
        [string]$ContentXmlContent
    )
    $pattern = '(\d{4})年(\d{2})月(\d{2})日'
    $match = [regex]::Match($ContentXmlContent, $pattern)
    if ($match.Success) {
        $year   = $match.Groups[1].Value
        $month  = $match.Groups[2].Value
        $day    = $match.Groups[3].Value
        return "$year-$month-$day"
    }
    return ""
}

function Process-OfdFile {
    <#
    .SYNOPSIS
        解析单个 OFD 文件，提取乘车日期、出发站、到达站，然后按格式重命名。
    #>
    param(
        [string]$OfdPath,
        [string]$DestDir
    )

    Write-Host "  🔍 解析: $OfdPath" -ForegroundColor Cyan

    $tempDir = Join-Path ([System.IO.Path]::GetTempPath()) "ofd_$(Get-Random)"
    try {
        # OFD = ZIP 容器，打开并提取
        $zip = [System.IO.Compression.ZipFile]::OpenRead($OfdPath)

        # 提取 XBRL 文件获取车站信息
        $departureStation = ""
        $destinationStation = ""
        $travelDate = ""

        foreach ($entry in $zip.Entries) {
            $entryName = $entry.FullName

            if ($entryName -match 'rai_issuer_.*\.xml$') {
                # XBRL 数据：提取车站信息
                $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
                $xbrlContent = $reader.ReadToEnd()
                $reader.Close()

                $departureStation   = Get-XmlValue $xbrlContent "rai:DepartureStation"
                $destinationStation = Get-XmlValue $xbrlContent "rai:DestinationStation"

                Write-Host "    🚉 出发: $departureStation  到达: $destinationStation" -ForegroundColor Green
            }

            if ($entryName -match 'Content\.xml$' -and $entryName -notmatch 'Tpls/') {
                # 页面 Content.xml（非模板的）：提取乘车日期
                $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
                $contentXml = $reader.ReadToEnd()
                $reader.Close()

                $travelDate = Get-TravelDateFromContentXml $contentXml
                Write-Host "    📅 乘车日期: $travelDate" -ForegroundColor Green
            }
        }
        $zip.Dispose()

        # 验证数据完整性
        if (-not $travelDate) {
            Write-Warning "    ⚠️ 未提取到乘车日期，跳过一个文件"
            return $false
        }
        if (-not $departureStation -or -not $destinationStation) {
            Write-Warning "    ⚠️ 车站信息不完整 (出发='$departureStation', 到达='$destinationStation')，跳过一个文件"
            return $false
        }

        # 生成新文件名
        $newName = "{0}-{1}-{2}.ofd" -f $travelDate, $departureStation, $destinationStation
        $destPath = Join-Path $DestDir $newName

        # 如果目标已存在则加序号
        $counter = 1
        while (Test-Path $destPath) {
            $newName = "{0}-{1}-{2}_{3}.ofd" -f $travelDate, $departureStation, $destinationStation, $counter
            $destPath = Join-Path $DestDir $newName
            $counter++
        }

        Copy-Item -Path $OfdPath -Destination $destPath
        Write-Host "    ✅ → $newName" -ForegroundColor Yellow
        return $true

    }
    catch {
        Write-Warning "    ❌ 处理失败: $_"
        return $false
    }
    finally {
        if (Test-Path $tempDir) {
            Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

# ─── 主流程 ──────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "══════════════════════════════════════════" -ForegroundColor Magenta
Write-Host "  12306 铁路电子客票 OFD 处理器" -ForegroundColor Magenta
Write-Host "══════════════════════════════════════════" -ForegroundColor Magenta
Write-Host ""
Write-Host "📂 输入目录 : $InputPath" -ForegroundColor White
Write-Host "📂 输出目录 : $OutputDir" -ForegroundColor White
Write-Host ""

# 第 1 步：收集所有 ZIP 文件
$zipFiles = Get-ChildItem -Path $InputPath -Filter "*.zip" -File
if ($zipFiles.Count -eq 0) {
    Write-Warning "在 $InputPath 下未找到任何 ZIP 文件。"
    Write-Host "请确认 12306 下载的电子发票（ZIP 包）存放在此目录。" -ForegroundColor Red
    exit 1
}

Write-Host "📦 找到 $($zipFiles.Count) 个 ZIP 包" -ForegroundColor White

$extractRoot = Join-Path $InputPath "_extracted"
if (Test-Path $extractRoot) {
    Remove-Item -Path $extractRoot -Recurse -Force
}
New-Item -ItemType Directory -Path $extractRoot -Force | Out-Null

$allOfdFiles = @()
$totalProcessed = 0
$totalSkipped = 0

foreach ($zipFile in $zipFiles) {
    Write-Host ""
    Write-Host "─── 处理: $($zipFile.Name) ───" -ForegroundColor Cyan

    $extractDir = Join-Path $extractRoot $zipFile.BaseName
    New-Item -ItemType Directory -Path $extractDir -Force | Out-Null

    try {
        # ⚠️ 坑：ExtractToDirectory 第三个参数是 Encoding 类型，不是 Boolean！
        # 正确做法：逐条目 ExtractToFile
        $zip = [System.IO.Compression.ZipFile]::OpenRead($zipFile.FullName)
        foreach ($entry in $zip.Entries) {
            $entryPath = Join-Path $extractDir $entry.FullName
            $entryDir  = Split-Path $entryPath -Parent
            if (-not (Test-Path $entryDir)) {
                New-Item -ItemType Directory -Path $entryDir -Force | Out-Null
            }
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $entryPath, $true)
        }
        $zip.Dispose()
    }
    catch {
        Write-Warning "  ⚠️ 解压失败: $_"
        $totalSkipped++
        continue
    }

    # 删除 PDF 垃圾文件
    $pdfFiles = Get-ChildItem -Path $extractDir -Filter "*.pdf" -Recurse
    if ($pdfFiles) {
        $pdfFiles | Remove-Item -Force
        Write-Host "  🗑️ 删除了 $($pdfFiles.Count) 个 PDF 垃圾文件" -ForegroundColor DarkYellow
    }

    # 收集 OFD 文件
    $ofdFiles = Get-ChildItem -Path $extractDir -Filter "*.ofd" -Recurse
    if ($ofdFiles.Count -eq 0) {
        Write-Warning "  ⚠️ 未找到 OFD 文件，可能 ZIP 中没有有效电子客票"
        $totalSkipped++
        continue
    }

    Write-Host "  📄 发现 $($ofdFiles.Count) 个 OFD 文件" -ForegroundColor White
    $allOfdFiles += $ofdFiles

    # 逐个处理 OFD
    foreach ($ofdFile in $ofdFiles) {
        $result = Process-OfdFile -OfdPath $ofdFile.FullName -DestDir $OutputDir
        if ($result) { $totalProcessed++ } else { $totalSkipped++ }
    }
}

# 清理临时文件
if (Test-Path $extractRoot) {
    Remove-Item -Path $extractRoot -Recurse -Force -ErrorAction SilentlyContinue
}

# ─── 结果汇总 ────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "══════════════════════════════════════════" -ForegroundColor Magenta
Write-Host "  处理完成" -ForegroundColor Magenta
Write-Host "══════════════════════════════════════════" -ForegroundColor Magenta
Write-Host ""
Write-Host "  ✅ 成功: $totalProcessed 个文件" -ForegroundColor Green
if ($totalSkipped -gt 0) {
    Write-Host "  ⚠️ 跳过: $totalSkipped 个文件" -ForegroundColor Yellow
}
Write-Host "  📂 输出: $OutputDir" -ForegroundColor White
Write-Host ""

# 列出生成的文件
$outputFiles = Get-ChildItem -Path $OutputDir -Filter "*.ofd" -File | Sort-Object Name
if ($outputFiles.Count -gt 0) {
    Write-Host "📋 生成的文件:" -ForegroundColor White
    foreach ($f in $outputFiles) {
        Write-Host "  • $($f.Name)" -ForegroundColor Cyan
    }
}
