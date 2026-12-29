$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$outExe = Join-Path $root "CaiDat_ChuanHoaVB_TLuan.exe"
$wordAddin = Join-Path $root "TheThucVanBan.dotm"
$excelAddin = Join-Path $root "TheThucVanBan_Excel.xlam"
$srcCs = Join-Path $PSScriptRoot "Installer.cs"

& $csc `
    /target:winexe `
    /optimize+ `
    /utf8output `
    /out:$outExe `
    /reference:System.dll `
    /reference:System.Drawing.dll `
    /reference:System.Windows.Forms.dll `
    /resource:"$wordAddin,TheThucVanBan.dotm" `
    /resource:"$excelAddin,TheThucVanBan_Excel.xlam" `
    $srcCs

if ($LASTEXITCODE -ne 0) {
    throw "Build failed with exit code $LASTEXITCODE"
}

$info = Get-Item $outExe
Write-Host ("BUILD OK: {0} ({1:N0} bytes)" -f $info.FullName, $info.Length)
