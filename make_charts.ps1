Add-Type -AssemblyName System.Drawing

$outDir = "c:\Users\NHI\Desktop\ex3\charts"
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }

function New-BarChart {
    param(
        [string]$FilePath,
        [string]$Title,
        [string]$Subtitle,
        [string[]]$Labels,
        [double[]]$Values,
        [string]$Unit = "%",
        [double]$MaxVal = 100
    )
    $w = 900; $h = 520
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::White)

    $fontTitle = New-Object System.Drawing.Font("Malgun Gothic", 16, [System.Drawing.FontStyle]::Bold)
    $fontSub = New-Object System.Drawing.Font("Malgun Gothic", 10, [System.Drawing.FontStyle]::Regular)
    $fontLabel = New-Object System.Drawing.Font("Malgun Gothic", 10, [System.Drawing.FontStyle]::Bold)
    $fontVal = New-Object System.Drawing.Font("Malgun Gothic", 10, [System.Drawing.FontStyle]::Bold)
    $fontAxis = New-Object System.Drawing.Font("Malgun Gothic", 9, [System.Drawing.FontStyle]::Regular)

    $brushDark = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(30, 41, 59))
    $brushGray = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(100, 116, 139))
    $penGrid = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(226, 232, 240), 1)
    $penAxis = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(148, 163, 184), 1.5)

    $g.DrawString($Title, $fontTitle, $brushDark, 40, 22)
    $g.DrawString($Subtitle, $fontSub, $brushGray, 40, 52)

    $left = 70; $top = 95; $right = $w - 40; $bottom = $h - 75
    $chartW = $right - $left
    $chartH = $bottom - $top

    # Grid lines
    for ($i = 0; $i -le 5; $i++) {
        $y = $bottom - ($chartH * $i / 5.0)
        $g.DrawLine($penGrid, $left, $y, $right, $y)
        $tickVal = [math]::Round($MaxVal * $i / 5.0, 0)
        $g.DrawString("$tickVal$Unit", $fontAxis, $brushGray, 18, $y - 8)
    }
    $g.DrawLine($penAxis, $left, $top, $left, $bottom)
    $g.DrawLine($penAxis, $left, $bottom, $right, $bottom)

    $n = $Labels.Length
    $slotW = $chartW / $n
    $barW = [math]::Min(70, $slotW * 0.55)

    $colors = @(
        [System.Drawing.Color]::FromArgb(37, 99, 235),
        [System.Drawing.Color]::FromArgb(16, 185, 129),
        [System.Drawing.Color]::FromArgb(245, 158, 11),
        [System.Drawing.Color]::FromArgb(99, 102, 241),
        [System.Drawing.Color]::FromArgb(239, 68, 68),
        [System.Drawing.Color]::FromArgb(14, 165, 233)
    )

    $sfCenter = New-Object System.Drawing.StringFormat
    $sfCenter.Alignment = [System.Drawing.StringAlignment]::Center

    for ($i = 0; $i -lt $n; $i++) {
        $val = $Values[$i]
        $barH = ($val / $MaxVal) * $chartH
        $x = $left + ($i * $slotW) + ($slotW - $barW) / 2.0
        $y = $bottom - $barH
        $brushBar = New-Object System.Drawing.SolidBrush($colors[$i % $colors.Length])
        $g.FillRectangle($brushBar, [float]$x, [float]$y, [float]$barW, [float]$barH)

        $cx = $x + $barW / 2.0
        $g.DrawString("$val$Unit", $fontVal, $brushDark, [float]$cx, [float]($y - 22), $sfCenter)
        $g.DrawString($Labels[$i], $fontLabel, $brushDark, [float]$cx, [float]($bottom + 10), $sfCenter)
    }

    $bmp.Save($FilePath, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose()
    $bmp.Dispose()
}

New-BarChart `
    -FilePath "$outDir\chart1_regional_ev_share.png" `
    -Title "주요 지역·국가별 신차 시장 내 EV 점유율 비교 (2025~2026년)" `
    -Subtitle "각 지역 공식 통계 및 시장조사 기관 발표 기준 (BEV 또는 NEV 침투율)" `
    -Labels @("중국(NEV)", "EU(BEV)", "한국(EV)", "미국(BEV)", "일본(EV)") `
    -Values @(70.0, 23.4, 24.2, 6.4, 4.6) `
    -Unit "%" `
    -MaxVal 80

New-BarChart `
    -FilePath "$outDir\chart2_us_brand_share.png" `
    -Title "미국 EV 시장 주요 제조사별 점유율 (2026년 기준)" `
    -Subtitle "출처: Cox Automotive / Kelley Blue Book (2026년 분기별 평균치 기준)" `
    -Labels @("테슬라", "GM", "현대·기아", "포드", "리비안") `
    -Values @(54.0, 12.5, 8.0, 6.0, 6.0) `
    -Unit "%" `
    -MaxVal 65

Write-Output "CHARTS_CREATED"
