$ErrorActionPreference = 'Stop'

$fx = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
$roslyn = Get-ChildItem 'C:\Program Files\dotnet\sdk\*\Roslyn\bincore\csc.dll' -ErrorAction SilentlyContinue |
          Sort-Object FullName -Descending |
          Select-Object -First 1 -ExpandProperty FullName

if (-not $roslyn) {
    Write-Error '找不到 .NET SDK 內的 Roslyn csc.dll，請先安裝 .NET SDK 後再編譯。'
    exit 1
}

$srcDir = Join-Path $PSScriptRoot 'src'
$outExe = Join-Path $PSScriptRoot 'MOS-Excel_Tools.exe'
$csFiles = Get-ChildItem -Path $srcDir -Filter '*.cs' | Sort-Object Name | Select-Object -ExpandProperty FullName

dotnet $roslyn /nologo /target:winexe /platform:anycpu /optimize+ /langversion:latest /codepage:65001 /nostdlib+ `
  /r:"$fx\mscorlib.dll" /r:"$fx\System.dll" /r:"$fx\System.Core.dll" /r:"$fx\System.Drawing.dll" `
  /r:"$fx\System.Windows.Forms.dll" /r:"$fx\System.Xml.dll" /r:"$fx\System.Xml.Linq.dll" `
  /r:"$fx\System.IO.Compression.dll" /r:"$fx\System.IO.Compression.FileSystem.dll" /r:"$fx\Microsoft.CSharp.dll" `
  /out:"$outExe" `
  @csFiles

if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$fi = Get-Item -LiteralPath $outExe
Write-Output ("編譯完成：" + $fi.FullName + " (" + [math]::Round($fi.Length / 1024, 1) + " KB)")
