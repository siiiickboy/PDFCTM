# PDFCTM - Quita los íconos puestos por instalar-iconos.ps1
$destino = Join-Path $env:LOCALAPPDATA 'PDFCTM\iconos'
Get-ChildItem -Path 'HKCU:\Software\Classes' -ErrorAction SilentlyContinue | ForEach-Object {
    $k = Join-Path $_.PSPath 'DefaultIcon'
    if (Test-Path $k) {
        $v = (Get-Item -Path $k).GetValue('')
        if ($v -and $v -like "$destino*") { Remove-Item -Path $k -Force; Write-Host "Quitado: $($_.PSChildName)" }
    }
}
$firma = '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int eventId, uint flags, IntPtr item1, IntPtr item2);'
$shell = Add-Type -MemberDefinition $firma -Name 'Shell' -Namespace 'PdfctmIconos' -PassThru
$shell::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)
Write-Host 'Listo.'
