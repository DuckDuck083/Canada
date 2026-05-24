$ErrorActionPreference = "Stop"

$outFile = Join-Path $PSScriptRoot "Introducing_Canada.pptx"
$buildDir = Join-Path $PSScriptRoot "_pptx_build"

if (Test-Path $buildDir) {
  Remove-Item -LiteralPath $buildDir -Recurse -Force
}
New-Item -ItemType Directory -Path $buildDir | Out-Null

function New-Folder($path) {
  New-Item -ItemType Directory -Path (Join-Path $buildDir $path) -Force | Out-Null
}

function Write-Part($path, $content) {
  $fullPath = Join-Path $buildDir $path
  $folder = Split-Path -Parent $fullPath
  if ($folder -and !(Test-Path $folder)) {
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
  }
  [System.IO.File]::WriteAllText($fullPath, $content, [System.Text.UTF8Encoding]::new($false))
}

function Xml($value) {
  return [System.Security.SecurityElement]::Escape([string]$value)
}

function TextBox($id, $x, $y, $w, $h, $text, $size, $color, $bold = $false) {
  $safeText = Xml $text
  $b = if ($bold) { ' b="1"' } else { '' }
  return @"
<p:sp>
  <p:nvSpPr><p:cNvPr id="$id" name="Text $id"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$w" cy="$h"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" anchor="t"/>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="en-US" sz="$($size * 100)"$b><a:solidFill><a:srgbClr val="$color"/></a:solidFill></a:rPr><a:t>$safeText</a:t></a:r><a:endParaRPr lang="en-US" sz="$($size * 100)"/></a:p>
  </p:txBody>
</p:sp>
"@
}

function MultiTextBox($id, $x, $y, $w, $h, $lines, $size, $color) {
  $runs = ""
  foreach ($line in $lines) {
    $runs += "<a:p><a:r><a:rPr lang=`"en-US`" sz=`"$($size * 100)`"><a:solidFill><a:srgbClr val=`"$color`"/></a:solidFill></a:rPr><a:t>$(Xml $line)</a:t></a:r></a:p>"
  }
  return @"
<p:sp>
  <p:nvSpPr><p:cNvPr id="$id" name="Text $id"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$w" cy="$h"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>$runs</p:txBody>
</p:sp>
"@
}

function Rect($id, $x, $y, $w, $h, $fill, $line = $fill) {
  return @"
<p:sp>
  <p:nvSpPr><p:cNvPr id="$id" name="Shape $id"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$w" cy="$h"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="$fill"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="$line"/></a:solidFill></a:ln></p:spPr>
</p:sp>
"@
}

function MakeSlide($index, $title, $subtitle, $bullets, $accent = "D80621") {
  $shapeId = 2
  $body = ""
  $body += Rect $shapeId 0 0 12192000 6858000 "F6F8FB"; $shapeId++
  $body += Rect $shapeId 0 0 520000 6858000 $accent; $shapeId++
  $body += TextBox $shapeId 900000 520000 9400000 650000 "INTRODUCING CANADA" 18 $accent $true; $shapeId++
  $body += TextBox $shapeId 900000 1060000 9800000 1100000 $title 44 "17202A" $true; $shapeId++
  if ($subtitle) {
    $body += TextBox $shapeId 920000 2080000 9550000 640000 $subtitle 20 "4B5A66"; $shapeId++
  }
  if ($bullets.Count -gt 0) {
    $lines = @()
    foreach ($bullet in $bullets) { $lines += "• $bullet" }
    $body += MultiTextBox $shapeId 950000 2920000 10000000 2850000 $lines 21 "26323D"; $shapeId++
  }
  $body += TextBox $shapeId 10550000 6250000 900000 260000 "$index / 12" 13 "6E7B86" $true
  return SlideXml $body
}

function SlideXml($body) {
  return @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      $body
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"@
}

$slides = @(
  @{ Title="Canada"; Subtitle="A northern country shaped by vast landscapes, parliamentary democracy, Indigenous histories, immigration, bilingual institutions, and strong regional identities."; Bullets=@("Capital: Ottawa", "10 provinces and 3 territories", "Official languages: English and French", "Currency: Canadian dollar") },
  @{ Title="Basic Information"; Subtitle="Fast facts for a first introduction."; Bullets=@("Population: about 41.47 million on January 1, 2026 according to Statistics Canada", "Second-largest country in the world by total area", "Confederation: July 1, 1867", "National symbols include the maple leaf, beaver, red-and-white flag, and O Canada") },
  @{ Title="Geography"; Subtitle="A country of regions."; Bullets=@("Canada stretches from the Atlantic to the Pacific and north to the Arctic Ocean", "Major regions include Atlantic Canada, Quebec, Ontario, the Prairies, British Columbia, and the North", "Landscapes include boreal forest, tundra, mountains, lakes, farmland, coastlines, and large cities") },
  @{ Title="Government"; Subtitle="Constitutional monarchy and parliamentary democracy."; Bullets=@("The monarch is head of state and is represented federally by the governor general", "The prime minister is head of government and leads the cabinet", "Parliament includes the Crown, Senate, and House of Commons", "Prime Minister: Mark Carney; Governor General: Mary Simon as of May 24, 2026") },
  @{ Title="History"; Subtitle="Key moments."; Bullets=@("First Nations, Inuit, and Métis peoples have distinct societies, languages, laws, and traditions", "French and British colonial histories shaped settlement, trade, conflict, and institutions", "Confederation created Canada in 1867", "The Constitution Act, 1982 includes the Charter of Rights and Freedoms") },
  @{ Title="Culture"; Subtitle="Plural, regional, and multilingual."; Bullets=@("Canadian culture combines Indigenous traditions, French and British roots, and many immigrant communities", "Regional identity matters: Quebec, the North, Atlantic Canada, the Prairies, and the West Coast feel different", "Common associations include public health care, politeness, multiculturalism, hockey, outdoor life, and civic compromise") },
  @{ Title="Languages"; Subtitle="English, French, and many other voices."; Bullets=@("English and French are official languages of Parliament and the federal government", "Quebec is majority French-speaking and has a distinct cultural and legal identity", "Many Canadians also speak Punjabi, Mandarin, Cantonese, Spanish, Arabic, Tagalog, Italian, German, and other languages", "Indigenous language revitalization is an important cultural priority") },
  @{ Title="Food"; Subtitle="Comfort food, local ingredients, global influence."; Bullets=@("Poutine: fries, cheese curds, and gravy, strongly associated with Quebec", "Maple syrup is produced especially in Quebec, Ontario, New Brunswick, and Nova Scotia", "Other examples include butter tarts, Nanaimo bars, bannock, tourtière, smoked meat, seafood, wild rice, and Pacific salmon", "Immigration has made Canadian food deeply global") },
  @{ Title="Clothing"; Subtitle="Practical, seasonal, and culturally varied."; Bullets=@("Winter gear often includes parkas, insulated boots, mittens, tuques, scarves, and layers", "Everyday style is often casual: denim, flannel, athletic wear, rain jackets, and outdoor brands", "Cultural dress includes Indigenous regalia, Sikh turbans, hijabs, saris, ribbon skirts, and many formal traditions", "Regional climate shapes clothing choices across the country") },
  @{ Title="Architecture"; Subtitle="Old stone, glass towers, and climate-minded design."; Bullets=@("Parliament Hill in Ottawa uses Gothic Revival style and is a famous civic landmark", "Quebec City preserves French colonial and fortified architecture", "Toronto, Vancouver, Montreal, Calgary, and Edmonton show dense modern urban growth", "Indigenous and northern design often emphasize place, climate, materials, and community use") },
  @{ Title="Other Key Aspects"; Subtitle="What else defines Canada?"; Bullets=@("Economy: services, energy, minerals, agriculture, forestry, manufacturing, technology, and tourism", "Education is mostly provincial, with internationally known universities and colleges", "Publicly funded health insurance systems are administered by provinces and territories", "Canada is active in the G7, NATO, UN institutions, international trade, development, and climate discussions") },
  @{ Title="Sources"; Subtitle="Key references used for current facts."; Bullets=@("Statistics Canada population estimate, January 1, 2026", "Prime Minister of Canada announcement on the Governor General-designate, May 5, 2026", "Canada.ca information on the Crown and Canada's constitutional system", "Government of Canada information on official languages in federal institutions") }
)

New-Folder "_rels"
New-Folder "docProps"
New-Folder "ppt/_rels"
New-Folder "ppt/slides/_rels"
New-Folder "ppt/slideMasters/_rels"
New-Folder "ppt/slideLayouts/_rels"
New-Folder "ppt/theme"

$overrideSlides = ""
for ($i = 1; $i -le $slides.Count; $i++) {
  $overrideSlides += "<Override PartName=`"/ppt/slides/slide$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.presentationml.slide+xml`"/>"
}

Write-Part "[Content_Types].xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  $overrideSlides
</Types>
"@

Write-Part "_rels/.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@

Write-Part "docProps/core.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Introducing Canada</dc:title>
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-05-24T00:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-05-24T00:00:00Z</dcterms:modified>
</cp:coreProperties>
"@

Write-Part "docProps/app.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft PowerPoint</Application>
  <PresentationFormat>Widescreen</PresentationFormat>
  <Slides>12</Slides>
  <Company></Company>
</Properties>
"@

$slideIds = ""
$rels = "<Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster`" Target=`"slideMasters/slideMaster1.xml`"/>"
for ($i = 1; $i -le $slides.Count; $i++) {
  $rid = $i + 1
  $slideId = 255 + $i
  $slideIds += "<p:sldId id=`"$slideId`" r:id=`"rId$rid`"/>"
  $rels += "<Relationship Id=`"rId$rid`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide`" Target=`"slides/slide$i.xml`"/>"
}

Write-Part "ppt/presentation.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>$slideIds</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="wide"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"@

Write-Part "ppt/_rels/presentation.xml.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">$rels</Relationships>
"@

Write-Part "ppt/slideMasters/slideMaster1.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>
"@

Write-Part "ppt/slideMasters/_rels/slideMaster1.xml.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"@

Write-Part "ppt/slideLayouts/slideLayout1.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
"@

Write-Part "ppt/slideLayouts/_rels/slideLayout1.xml.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"@

Write-Part "ppt/theme/theme1.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Canada">
  <a:themeElements>
    <a:clrScheme name="Canada"><a:dk1><a:srgbClr val="17202A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="26323D"/></a:dk2><a:lt2><a:srgbClr val="F6F8FB"/></a:lt2><a:accent1><a:srgbClr val="D80621"/></a:accent1><a:accent2><a:srgbClr val="0F4C3A"/></a:accent2><a:accent3><a:srgbClr val="1F7A9B"/></a:accent3><a:accent4><a:srgbClr val="C68A1A"/></a:accent4><a:accent5><a:srgbClr val="5D6A75"/></a:accent5><a:accent6><a:srgbClr val="FFFFFF"/></a:accent6><a:hlink><a:srgbClr val="1F7A9B"/></a:hlink><a:folHlink><a:srgbClr val="5D6A75"/></a:folHlink></a:clrScheme>
    <a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>
"@

for ($i = 1; $i -le $slides.Count; $i++) {
  $s = $slides[$i - 1]
  Write-Part "ppt/slides/slide$i.xml" (MakeSlide $i $s.Title $s.Subtitle $s.Bullets)
  Write-Part "ppt/slides/_rels/slide$i.xml.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
}

if (Test-Path $outFile) {
  Remove-Item -LiteralPath $outFile -Force
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($outFile, [System.IO.Compression.ZipArchiveMode]::Create)
try {
  $root = (Resolve-Path $buildDir).Path.TrimEnd('\') + '\'
  Get-ChildItem -LiteralPath $buildDir -Recurse -File | ForEach-Object {
    $relativePath = $_.FullName.Substring($root.Length).Replace('\', '/')
    [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $relativePath) | Out-Null
  }
}
finally {
  $zip.Dispose()
}
Remove-Item -LiteralPath $buildDir -Recurse -Force
Write-Host "Created $outFile"
