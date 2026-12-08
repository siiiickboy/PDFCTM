# =========================================================================
#  PDFCTM - Íconos para archivos PDF, Word, Excel, PowerPoint y CSV en Windows
#  Chrome/Edge registran PDFCTM para abrir estos archivos, pero no les ponen
#  ícono. Este script se lo pone, solo para tu usuario (no necesita permisos
#  de administrador) y solo si PDFCTM es el programa predeterminado.
# =========================================================================
$ErrorActionPreference = 'Stop'
$origen  = Split-Path -Parent $MyInvocation.MyCommand.Path
$destino = Join-Path $env:LOCALAPPDATA 'PDFCTM\iconos'
New-Item -ItemType Directory -Force -Path $destino | Out-Null
Copy-Item -Path (Join-Path $origen 'file-*.ico') -Destination $destino -Force

$iconos = [ordered]@{ '.pdf' = 'file-pdf.ico'; '.docx' = 'file-docx.ico'; '.xlsx' = 'file-xlsx.ico'; '.pptx' = 'file-pptx.ico'; '.csv' = 'file-csv.ico' }
$usados = @{}
$cambios = 0

foreach ($ext in $iconos.Keys) {
    $clave = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\UserChoice"
    $progId = $null
    if (Test-Path $clave) { $progId = (Get-ItemProperty -Path $clave -ErrorAction SilentlyContinue).ProgId }
    if (-not $progId) { Write-Host "$ext : no tiene programa predeterminado elegido, se omite."; continue }

    $app = Get-ItemProperty -Path "HKCU:\Software\Classes\$progId\Application" -ErrorAction SilentlyContinue
    if (-not $app -or $app.ApplicationName -notlike '*PDFCTM*') {
        Write-Host "$ext : el predeterminado no es PDFCTM ($progId), se omite."
        continue
    }

    $archivo = $iconos[$ext]
    if ($usados.ContainsKey($progId)) {
        Write-Host "$ext : comparte registro con $($usados[$progId]); reinstala PDFCTM v1.0.2 o superior para tener un ícono por tipo."
        continue
    }
    $usados[$progId] = $ext

    $claveIcono = "HKCU:\Software\Classes\$progId\DefaultIcon"
    New-Item -Path $claveIcono -Force | Out-Null
    Set-Item -Path $claveIcono -Value ((Join-Path $destino $archivo) + ',0')
    Write-Host "$ext : ícono de PDFCTM aplicado."
    $cambios++
}

# Avisa a Windows que refresque los íconos
$firma = '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int eventId, uint flags, IntPtr item1, IntPtr item2);'
$shell = Add-Type -MemberDefinition $firma -Name 'Shell' -Namespace 'PdfctmIconos' -PassThru
$shell::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)
try { Start-Process -FilePath 'ie4uinit.exe' -ArgumentList '-show' -WindowStyle Hidden } catch { }

Write-Host ''
if ($cambios -gt 0) { Write-Host "Listo: $cambios tipo(s) de archivo con ícono de PDFCTM. Si aún se ven en blanco, reinicia el PC." }
else { Write-Host 'No se cambió nada. Primero elige PDFCTM como programa predeterminado (clic derecho > Abrir con > Elegir otra aplicación > PDFCTM > Usar siempre).' }
