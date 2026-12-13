$ErrorActionPreference='Stop'
$stage=Join-Path $env:TEMP 'Panoburg-build_x'
Add-Type -Path tests\FakePowerPoint.cs
Add-Type -AssemblyName System.IO.Compression.FileSystem
$a=[reflection.assembly]::LoadFrom("$stage\Panoburg.dll")
$insert=$a.GetType('Panoburg.Addin').GetMethod('Insert',[Reflection.BindingFlags]'Static,NonPublic')
[xml]$manifest=Get-Content "$stage\manifest.xml" -Raw -Encoding UTF8
[xml]$ribbon=Get-Content "$stage\ribbon.xml" -Raw -Encoding UTF8
$ids=@()
foreach($button in $ribbon.SelectNodes('//*[local-name()="button"]')){
  $tool=$button.id
  $fake=New-Object FakePowerPoint
  $insert.Invoke($null,@($fake,$tool))
  if ($fake.FileName -ne $tool -or $fake.Destination -ne 3 -or $fake.Left -ne 0 -or $fake.Width -ne 960 -or $fake.Height -ne 540){throw "Ribbon command failed $tool"}
  $z=[IO.Compression.ZipFile]::OpenRead("$stage\$tool.pptx")
  try {
    $reader=New-Object IO.StreamReader($z.GetEntry('ppt/webextensions/webextension1.xml').Open())
    [xml]$doc=$reader.ReadToEnd()
    $reader.Dispose()
    $ext=$doc.DocumentElement
    if($ext.reference.id -ne $manifest.OfficeApp.Id -or ($ext.properties.property.value | ConvertFrom-Json) -ne $tool -or $ids -contains $ext.id){throw "Invalid template $tool"}
    $ids+=$ext.id
  } finally {$z.Dispose()}
  Write-Host "OK $tool"
}
if($ids.Count -ne 6 -or !($ribbon.SelectSingleNode('//*[@id="heritage"]'))){throw 'Missing templates'}
