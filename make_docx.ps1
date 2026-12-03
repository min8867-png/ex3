Add-Type -AssemblyName System.IO.Compression.FileSystem

$workDir = "c:\Users\NHI\Desktop\ex3\_docx_build"
$docxPath = "c:\Users\NHI\Desktop\ex3\EV_Market_Report_2026.docx"
$chart1 = "c:\Users\NHI\Desktop\ex3\charts\chart1_regional_ev_share.png"
$chart2 = "c:\Users\NHI\Desktop\ex3\charts\chart2_us_brand_share.png"

if (Test-Path $workDir) { Remove-Item $workDir -Recurse -Force }
if (Test-Path $docxPath) { Remove-Item $docxPath -Force }

New-Item -ItemType Directory -Path "$workDir\_rels" -Force | Out-Null
New-Item -ItemType Directory -Path "$workDir\word\_rels" -Force | Out-Null
New-Item -ItemType Directory -Path "$workDir\word\media" -Force | Out-Null

Copy-Item $chart1 "$workDir\word\media\image1.png"
Copy-Item $chart2 "$workDir\word\media\image2.png"

function Escape-Xml([string]$s) {
    if ($null -eq $s) { return "" }
    return $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

function New-Para([string]$text, [string]$style = "Normal", [bool]$bold = $false, [string]$color = "", [int]$size = 0) {
    $t = Escape-Xml $text
    $pPr = ""
    if ($style -ne "Normal") { $pPr = "<w:pPr><w:pStyle w:val=`"$style`"/></w:pPr>" }
    $rPr = "<w:rPr><w:rFonts w:ascii=`"Malgun Gothic`" w:eastAsia=`"Malgun Gothic`" w:hAnsi=`"Malgun Gothic`"/>"
    if ($bold) { $rPr += "<w:b/>" }
    if ($color -ne "") { $rPr += "<w:color w:val=`"$color`"/>" }
    if ($size -gt 0) { $rPr += "<w:sz w:val=`"$size`"/><w:szCs w:val=`"$size`"/>" }
    $rPr += "</w:rPr>"
    return "<w:p>$pPr<w:r>$rPr<w:t xml:space=`"preserve`">$t</w:t></w:r></w:p>"
}

function New-Bullet([string]$lead, [string]$body) {
    $l = Escape-Xml $lead
    $b = Escape-Xml $body
    $rPrB = "<w:rPr><w:rFonts w:ascii=`"Malgun Gothic`" w:eastAsia=`"Malgun Gothic`" w:hAnsi=`"Malgun Gothic`"/><w:b/></w:rPr>"
    $rPrN = "<w:rPr><w:rFonts w:ascii=`"Malgun Gothic`" w:eastAsia=`"Malgun Gothic`" w:hAnsi=`"Malgun Gothic`"/></w:rPr>"
    return "<w:p><w:pPr><w:ind w:left=`"360`"/></w:pPr><w:r>$rPrN<w:t xml:space=`"preserve`">• </w:t></w:r><w:r>$rPrB<w:t xml:space=`"preserve`">$l</w:t></w:r><w:r>$rPrN<w:t xml:space=`"preserve`">$b</w:t></w:r></w:p>"
}

function New-Table([string[]]$headers, [string[][]]$rows) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="6" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/><w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/></w:tblBorders></w:tblPr>')
    # Header
    [void]$sb.Append('<w:tr>')
    foreach ($h in $headers) {
        $ht = Escape-Xml $h
        [void]$sb.Append("<w:tc><w:tcPr><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"1E293B`"/><w:tcMar><w:top w:w=`"100`" w:type=`"dxa`"/><w:bottom w:w=`"100`" w:type=`"dxa`"/><w:left w:w=`"120`" w:type=`"dxa`"/><w:right w:w=`"120`" w:type=`"dxa`"/></w:tcMar></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii=`"Malgun Gothic`" w:eastAsia=`"Malgun Gothic`" w:hAnsi=`"Malgun Gothic`"/><w:b/><w:color w:val=`"FFFFFF`"/><w:sz w:val=`"19`"/></w:rPr><w:t xml:space=`"preserve`">$ht</w:t></w:r></w:p></w:tc>")
    }
    [void]$sb.Append('</w:tr>')
    # Rows
    $idx = 0
    foreach ($row in $rows) {
        $fill = if ($idx % 2 -eq 1) { "F8FAFC" } else { "FFFFFF" }
        [void]$sb.Append('<w:tr>')
        foreach ($cell in $row) {
            $ct = Escape-Xml $cell
            [void]$sb.Append("<w:tc><w:tcPr><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$fill`"/><w:tcMar><w:top w:w=`"90`" w:type=`"dxa`"/><w:bottom w:w=`"90`" w:type=`"dxa`"/><w:left w:w=`"120`" w:type=`"dxa`"/><w:right w:w=`"120`" w:type=`"dxa`"/></w:tcMar></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii=`"Malgun Gothic`" w:eastAsia=`"Malgun Gothic`" w:hAnsi=`"Malgun Gothic`"/><w:sz w:val=`"18`"/></w:rPr><w:t xml:space=`"preserve`">$ct</w:t></w:r></w:p></w:tc>")
        }
        [void]$sb.Append('</w:tr>')
        $idx++
    }
    [void]$sb.Append('</w:tbl><w:p/>')
    return $sb.ToString()
}

function New-Image([string]$rId, [int]$id, [string]$name) {
    $cx = 5400000 # ~15cm
    $cy = 3120000 # ~8.67cm
    return @"
<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="$cx" cy="$cy"/><wp:docPr id="$id" name="$name"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="$id" name="$name"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="$rId" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></a:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
"@
}

# [Content_Types].xml
$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
'@
[System.IO.File]::WriteAllText("$workDir\[Content_Types].xml", $contentTypes, [System.Text.Encoding]::UTF8)

# _rels/.rels
$rels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
'@
[System.IO.File]::WriteAllText("$workDir\_rels\.rels", $rels, [System.Text.Encoding]::UTF8)

# word/_rels/document.xml.rels
$docRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>
</Relationships>
'@
[System.IO.File]::WriteAllText("$workDir\word\_rels\document.xml.rels", $docRels, [System.Text.Encoding]::UTF8)

# word/styles.xml
$styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Malgun Gothic" w:eastAsia="Malgun Gothic" w:hAnsi="Malgun Gothic"/><w:sz w:val="21"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="280" w:after="120"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Malgun Gothic" w:eastAsia="Malgun Gothic" w:hAnsi="Malgun Gothic"/><w:b/><w:color w:val="1E3A8A"/><w:sz w:val="30"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="200" w:after="80"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Malgun Gothic" w:eastAsia="Malgun Gothic" w:hAnsi="Malgun Gothic"/><w:b/><w:color w:val="0F172A"/><w:sz w:val="24"/></w:rPr>
  </w:style>
</w:styles>
'@
[System.IO.File]::WriteAllText("$workDir\word\styles.xml", $styles, [System.Text.Encoding]::UTF8)

# word/document.xml
$body = New-Object System.Text.StringBuilder
[void]$body.Append((New-Para "글로벌 전기자동차(EV) 시장 동향 및 정책 비교 보고서" "Normal" $true "1E3A8A" 40))
[void]$body.Append((New-Para "미국 · 유럽 · 아시아 주요 시장 현황, 점유율 및 정부 보조금 정책 분석 (2025~2026년 기준)" "Normal" $false "64748B" 22))
[void]$body.Append((New-Para "작성일: 2026년 12월 3일" "Normal" $false "64748B" 18))

[void]$body.Append((New-Para "1. 요약 (Executive Summary)" "Heading1"))
[void]$body.Append((New-Para "2025~2026년 글로벌 전기자동차(EV) 시장은 지역별로 뚜렷한 차별화 양상을 보이고 있습니다. 미국은 연방 세액공제 조기 종료(2025년 9월) 이후 단기 조정을 거쳐 신차 내 순수전기차(BEV) 점유율이 5.5~6.5% 수준에서 안정화되었으며[1][2], 유럽은 EU CO₂ 배출 규제 강화에 힘입어 2026년 1~10월 EU BEV 점유율 23.4%를 달성하며 가솔린 차량을 추월했습니다[3][4]. 아시아에서는 중국이 신에너지차(NEV) 침투율 70%를 돌파한 가운데[6], 한국(2026년 1~10월 EV 비중 24.2%)과 일본(사상 첫 10만 대 돌파), 동남아(50만 대 돌파) 모두 가파른 성장세를 기록했습니다[8][10][12]."))

[void]$body.Append((New-Table `
    @("구분", "미국", "유럽 (EU+EFTA+UK)", "아시아 (중국·한국·일본·아세안)") `
    @(
        @("시장 현황", "보조금 종료 후 조정, BEV 점유율 5.5~6.5% 안정화 [1]", "2026.1~10월 EU BEV 23.4% (범유럽 24.8%), 가솔린 추월 [3]", "중국 NEV 70% 돌파 [6], 한국 24.2% [8], 일본 11.18만 대 [10]"),
        @("주요 브랜드", "테슬라(54~59%), GM(10~15%), 현대·기아(7~9%) [1]", "폭스바겐 그룹 1위, 테슬라, BYD 급부상, BMW [5]", "중국 BYD(27.2%) [7], 한국 국산차 49% [9], 아세안 BYD·빈패스트 [12]"),
        @("정책 기조", "연방 IRA 세액공제 조기 종료, 주 정부 리베이트 중심 [2]", "CO₂ 규제 강화, 독일 보조금 재도입, 프랑스 유럽산 우대 [4]", "중국 구매세 감면 축소 [6], 한국 전환지원금 신설 [8], 일본 예산 조기 소진 [11]")
    )))

[void]$body.Append((New-Image "rId2" 1 "Regional_EV_Share"))

[void]$body.Append((New-Para "2. 미국 시장 현황 및 정책" "Heading1"))
[void]$body.Append((New-Para "2.1 시장 현황 및 브랜드 점유율" "Heading2"))
[void]$body.Append((New-Bullet "보조금 종료 전후 급등락: " "연방 \$7,500 세액공제 종료 시한(2025년 9월 30일)을 앞두고 선수요가 몰리며 2025년 3분기 BEV 점유율이 역대 최고인 10.5%를 기록했습니다. 이후 2026년 2분기 5.8%, 3분기 6.4%로 조정되며 5.5~6.5% 수준에서 안정화되었습니다[1]."))
[void]$body.Append((New-Bullet "제조사별 점유율: " "테슬라가 54~59%로 압도적 1위를 유지하고 있으며, GM(10~15%)이 얼티엄 플랫폼 호조로 2위, 현대·기아(7~9%)가 안정적 3위권을 형성하고 있습니다. 포드와 리비안은 각각 5~7% 수준입니다[1]."))
[void]$body.Append((New-Image "rId3" 2 "US_Brand_Share"))

[void]$body.Append((New-Para "2.2 연방 및 주 정부 보조금 정책" "Heading2"))
[void]$body.Append((New-Bullet "연방 세액공제 조기 종료: " "2025년 7월 제정된 세제 개혁 법안(Public Law 119-21)에 따라 신차(30D)·중고(25E)·상업용(45W) EV 세액공제가 2025년 9월 30일부로 조기 종료되었습니다[2]."))
[void]$body.Append((New-Bullet "주(State) 정부 인센티브: " "캘리포니아(MyFirstEV 신차 \$3,500, 저소득 폐차 최대 \$12,000), 콜로라도(신차 최대 \$3,250, 폐차 최대 \$9,000), 뉴저지(Charge Up 최대 \$4,000) 등 주 정부 자체 지원금이 핵심 역할을 하고 있습니다[2]."))

[void]$body.Append((New-Para "3. 유럽 시장 현황 및 정책" "Heading1"))
[void]$body.Append((New-Para "3.1 시장 현황 및 경쟁 구도" "Heading2"))
[void]$body.Append((New-Bullet "가솔린 추월: " "2025년 범유럽 BEV 등록은 약 258만 대(전년 대비 +30%)를 기록했으며, 2026년 1~10월 EU BEV 점유율은 23.4%(범유럽 24.8%)로 급성장했습니다. 최근 12개월 누적 기준 BEV(약 23%)가 순수 가솔린(약 22%)을 처음으로 앞질렀습니다[3]."))
[void]$body.Append((New-Bullet "주요 브랜드: " "폭스바겐 그룹(스코다 Elroq·Enyaq, VW ID.4 등)이 볼륨 선두를 달리고 있으며, 테슬라(Model Y/3)가 단일 모델 강세를 유지하는 가운데 BYD(Seal U 등)가 빠르게 점유율을 확대하고 있습니다[5]."))

[void]$body.Append((New-Para "3.2 EU 및 주요국 보조금·규제 정책" "Heading2"))
[void]$body.Append((New-Bullet "EU 공통 규제: " "2025~2026년 제조사별 평균 CO₂ 배출 규제 강화가 EV 보급의 핵심 동인이며, 2035년 내연기관 금지 목표에 대해서는 90% 감축 조정 등 유연화 논의가 진행 중입니다[4]."))
[void]$body.Append((New-Bullet "독일·프랑스·영국: " "독일은 2026년부터 소득 기준(€80,000 이하)을 적용한 연방 보조금(BEV €3,000~€6,000)을 재도입했습니다. 프랑스는 에코 스코어 기반 'Coup de Pouce'(€3,000~€5,000+)로 유럽산을 우대하며, 영국은 ZEV 의무화와 함께 £37,000 이하 BEV에 £1,500~£3,750의 ECG 보조금을 지원합니다[4]."))

[void]$body.Append((New-Para "4. 아시아 시장 현황 및 정책" "Heading1"))
[void]$body.Append((New-Bullet "중국: " "월간 NEV 소매 침투율 70%를 돌파했으며 BYD가 내수 27.2%(글로벌 460만 대+)로 1위입니다[6][7]. 2026년부터 차량 구매세 100% 면제가 50% 감면(최대 1.5만 위안)으로 축소되었습니다[6]."))
[void]$body.Append((New-Bullet "한국: " "2026년 1~10월 누적 33.2만 대(비중 24.2%)로 급성장했으나 수입차 공세로 국산차 점유율은 49%로 하락했습니다[8][9]. 국비 기본 보조금(최대 300만 원)을 유지하고 노후차 전환지원금(최대 100만 원)을 신설했습니다[8]."))
[void]$body.Append((New-Bullet "일본 및 아세안: " "일본은 2026년 1~10월 사상 첫 10만 대(11.18만 대)를 돌파했으나, CEV 보조금(최대 130만 엔) 예산 조기 소진으로 11월 20일 접수가 마감되었습니다[10][11]. 아세안은 2025년 50만 대를 돌파하며 태국·인니·베트남을 중심으로 중국계(BYD)와 빈패스트가 시장을 주도하고 있습니다[12]."))

[void]$body.Append((New-Para "5. 참고문헌 (References)" "Heading1"))
$refs = @(
    "[1] Cox Automotive / Kelley Blue Book, 'U.S. Electric Vehicle Sales & Market Share Reports', 2025~2026.",
    "[2] U.S. IRS & Department of Energy (Energy.gov), 'Public Law 119-21 (OBBBA) Clean Vehicle Credit Guidance', 2025~2026.",
    "[3] European Automobile Manufacturers' Association (ACEA), 'New Car Registrations in Europe', 2025~2026.",
    "[4] European Commission, 독일 연방환경부(BMUV), 프랑스 공공서비스 포털, 영국 정부(GOV.UK), 'EV Subsidies & CO₂ Regulations', 2026.",
    "[5] Best-Selling-Cars & Counterpoint Research, 'Europe EV Brand & Model Rankings', 2025~2026.",
    "[6] China Briefing, CarNewsChina & 중국 국무원(gov.cn), 'NEV Purchase Tax & Trade-in Policy', 2025~2026.",
    "[7] CnEVPost & BYD Annual/Monthly Sales Filings, 2025~2026.",
    "[8] 대한민국 환경부(mcee.go.kr) & BusinessKorea, '2026년 전기차 보조금 개편안 및 판매 실적', 2026.",
    "[9] Korea Times & News1, '국내 승용 EV 시장 내 국산·수입차 점유율 동향', 2026.",
    "[10] Japan Today & BigGo, 'Japan EV Sales Surpass 100,000 Units in Jan-Oct 2026', 2026.",
    "[11] 일본 경제산업성(METI), '2026년 CEV 보조금 개편 및 조기 마감 공고', 2026.",
    "[12] International Energy Agency (IEA) & PwC, 'ASEAN Electric Vehicle Market Outlook', 2025~2026."
)
foreach ($r in $refs) {
    [void]$body.Append((New-Para $r "Normal" $false "334155" 18))
}

$docXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    $($body.ToString())
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>
"@
[System.IO.File]::WriteAllText("$workDir\word\document.xml", $docXml, [System.Text.Encoding]::UTF8)

[System.IO.Compression.ZipFile]::CreateFromDirectory($workDir, $docxPath)
Remove-Item $workDir -Recurse -Force
Write-Output "DOCX_CREATED: $docxPath"
