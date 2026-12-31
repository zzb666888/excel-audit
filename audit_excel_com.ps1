param(
    [Parameter(Mandatory = $true)]
    [string[]]$Paths,

    [switch]$FixSymmetricPrintSetup,

    [double]$SideMarginInches = 0.45,

    [string]$ExportPdfDir = ""
)

<#
.SYNOPSIS
Excel 工程资料与算量表 COM 强制重算、防折叠对称排版与导出 PDF 校验工具
功能：
  1. 启动后台 Excel COM，强制重算全部公式 (CalculateFull)
  2. 检查所有工作表是否存在 #REF! / #DIV/0! / #VALUE! / #NAME? / #N/A / #NUM! 公式错误及 ### 显示折叠
  3. 检查左右页边距是否对称、是否开启水平居中与单页宽适配 (传入 -FixSymmetricPrintSetup 可自动修正并保存)
  4. 传入 -ExportPdfDir 可一键批量导出 PDF 供交付前目视校验
#>

$ErrorActionPreference = 'Stop'

$resolvedFiles = @()
foreach ($p in $Paths) {
    if (Test-Path -LiteralPath $p -PathType Container) {
        $resolvedFiles += Get-ChildItem -LiteralPath $p -Recurse -Include *.xlsx, *.xls -File | Select-Object -ExpandProperty FullName
    } elseif (Test-Path -LiteralPath $p -PathType Leaf) {
        $resolvedFiles += (Resolve-Path -LiteralPath $p).Path
    } else {
        Write-Warning "路径不存在: $p"
    }
}

if ($resolvedFiles.Count -eq 0) {
    Write-Error "未找到待核验的 Excel 文件。"
    exit 1
}

if ($ExportPdfDir -ne "" -and -not (Test-Path -LiteralPath $ExportPdfDir)) {
    New-Item -ItemType Directory -Path $ExportPdfDir -Force | Out-Null
}

$excel = $null
$results = @()
$errorTokens = @('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!')

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    foreach ($file in $resolvedFiles) {
        $wb = $null
        try {
            $readOnly = -not $FixSymmetricPrintSetup.IsPresent
            $wb = $excel.Workbooks.Open($file, 0, $readOnly)
            $excel.CalculateFull()

            $fileErrors = @()
            $clipWarnings = @()
            $printIssues = @()
            $modified = $false

            foreach ($ws in $wb.Worksheets) {
                $sName = $ws.Name
                $ps = $ws.PageSetup

                if ($FixSymmetricPrintSetup.IsPresent) {
                    $ps.LeftMargin = $excel.InchesToPoints($SideMarginInches)
                    $ps.RightMargin = $excel.InchesToPoints($SideMarginInches)
                    $ps.CenterHorizontally = $true
                    $ps.Zoom = $false
                    $ps.FitToPagesWide = 1
                    if ($ps.FitToPagesTall -eq $false -or $ps.FitToPagesTall -eq 0) {
                        $ps.FitToPagesTall = 1
                    }
                    $modified = $true
                } else {
                    $diffPt = [math]::Abs($ps.LeftMargin - $ps.RightMargin)
                    if ($diffPt -gt 1.5 -or (-not $ps.CenterHorizontally)) {
                        $printIssues += "$sName(左右边距差=$([math]::Round($diffPt,1))pt, 水平居中=$($ps.CenterHorizontally))"
                    }
                }

                $used = $ws.UsedRange
                $rCount = [math]::Min($used.Rows.Count, 500)
                $cCount = [math]::Min($used.Columns.Count, 60)

                for ($r = 1; $r -le $rCount; $r++) {
                    for ($c = 1; $c -le $cCount; $c++) {
                        $cell = $used.Cells.Item($r, $c)
                        $disp = [string]$cell.Text
                        if ($disp -match '^#{3,}$') {
                            $clipWarnings += "$sName!R$($cell.Row)C$($cell.Column)(###列宽不足)"
                        }
                        foreach ($tok in $errorTokens) {
                            if ($disp.Contains($tok)) {
                                $fileErrors += "$sName!R$($cell.Row)C$($cell.Column)=$disp"
                                break
                            }
                        }
                    }
                }
            }

            if ($modified) {
                $wb.Save()
            }

            $pdfOut = ""
            if ($ExportPdfDir -ne "") {
                $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file)
                $pdfOut = Join-Path $ExportPdfDir "$baseName.pdf"
                $wb.ExportAsFixedFormat(0, $pdfOut)
            }

            $status = if ($fileErrors.Count -gt 0) { 'FAIL_FORMULA' } elseif ($clipWarnings.Count -gt 0) { 'WARN_CLIPPING' } else { 'PASS' }
            $results += [PSCustomObject]@{
                File          = $file
                Status        = $status
                FormulaErrors = ($fileErrors -join '; ')
                ClipWarnings  = ($clipWarnings -join '; ')
                PrintWarnings = ($printIssues -join '; ')
                ExportedPdf   = $pdfOut
            }
        }
        finally {
            if ($wb -ne $null) {
                try { $wb.Close($false) } catch {}
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
            }
        }
    }
}
finally {
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$results | ConvertTo-Json -Depth 4
