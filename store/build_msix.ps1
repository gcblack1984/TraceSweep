<#
  Crea il pacchetto MSIX di TraceSweep per il Microsoft Store.

  Uso dalla cartella principale del progetto:
    powershell -ExecutionPolicy Bypass -File store\build_msix.ps1
        compila il programma e crea dist\TraceSweep_<versione>_x64.msix da caricare su Partner Center

    ... -FirmaDiProva
        in più firma il pacchetto con un certificato autofirmato, per installarlo e provarlo sul PC

    ... -UsaIdentitaDiProva
        usa un'identità fittizia se store\identita.json non è ancora compilato (solo per prove)

    ... -SaltaCompilazione
        usa la cartella dist\TraceSweep già esistente invece di ricompilare

  Serve il Windows SDK (contiene makeappx.exe, makepri.exe e signtool.exe):
  https://developer.microsoft.com/windows/downloads/windows-sdk/
#>
param(
    [switch]$FirmaDiProva,
    [switch]$UsaIdentitaDiProva,
    [switch]$SaltaCompilazione
)

$ErrorActionPreference = "Stop"
$Radice = Split-Path -Parent $PSScriptRoot
Set-Location $Radice
$Build = Join-Path $Radice "build\msix"
$Dist = Join-Path $Radice "dist"

function Passo($testo) { Write-Host ""; Write-Host "== $testo" -ForegroundColor Cyan }

# ---------------------------------------------------------------- identità
Passo "Lettura di store\identita.json"
$id = Get-Content (Join-Path $PSScriptRoot "identita.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$provvisoria = ($id.nome_pacchetto -match "INSERIRE") -or ($id.editore -match "INSERIRE")
if ($provvisoria) {
    if (-not $UsaIdentitaDiProva) {
        throw "store\identita.json contiene ancora i segnaposto. Copia i valori da Partner Center (Identità del prodotto) oppure usa -UsaIdentitaDiProva per una prova."
    }
    Write-Host "Identità non compilata: uso un'identità di prova (il pacchetto NON va caricato sullo Store)." -ForegroundColor Yellow
    $id.nome_pacchetto = "TraceSweep.Prova"
    $id.editore = "CN=TraceSweep Prova"
}
if ($id.versione -notmatch '^\d+\.\d+\.\d+\.0$') {
    throw "La versione in identita.json deve avere quattro numeri e terminare con .0 (esempio 1.3.0.0)."
}
Write-Host "Pacchetto: $($id.nome_pacchetto)"
Write-Host "Editore:   $($id.editore)"
Write-Host "Versione:  $($id.versione)"

# ---------------------------------------------------------------- strumenti SDK
Passo "Ricerca del Windows SDK"
$kit = Join-Path ${env:ProgramFiles(x86)} "Windows Kits\10\bin"
$cartellaSdk = Get-ChildItem $kit -Directory -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' -and (Test-Path (Join-Path $_.FullName "x64\makeappx.exe")) } |
    Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
if (-not $cartellaSdk) {
    throw "makeappx.exe non trovato. Installa il Windows SDK: https://developer.microsoft.com/windows/downloads/windows-sdk/"
}
$sdk = Join-Path $cartellaSdk.FullName "x64"
$makeappx = Join-Path $sdk "makeappx.exe"
$makepri = Join-Path $sdk "makepri.exe"
$signtool = Join-Path $sdk "signtool.exe"
Write-Host "SDK $($cartellaSdk.Name)"

# ---------------------------------------------------------------- compilazione
if (-not $SaltaCompilazione) {
    Passo "Compilazione con PyInstaller"
    python -m pip install --upgrade -r requirements.txt pyinstaller
    if ($LASTEXITCODE) { throw "Installazione delle dipendenze non riuscita." }
    python -m PyInstaller --noconfirm --clean --onedir --windowed `
        --name TraceSweep --contents-directory librerie --collect-all tkinterdnd2 `
        --icon icona.ico --add-data "icona.ico;." --add-data "assets/icona.png;assets" tracesweep.py
    if ($LASTEXITCODE) { throw "Compilazione non riuscita." }
}
$app = Join-Path $Dist "TraceSweep\TraceSweep.exe"
if (-not (Test-Path $app)) { throw "Non trovo $app. Compila prima il programma." }

# ---------------------------------------------------------------- struttura del pacchetto
Passo "Preparazione della cartella del pacchetto"
if (Test-Path $Build) { Remove-Item $Build -Recurse -Force }
New-Item -ItemType Directory -Path $Build | Out-Null
Copy-Item (Join-Path $Dist "TraceSweep") (Join-Path $Build "TraceSweep") -Recurse
Copy-Item (Join-Path $PSScriptRoot "Assets") (Join-Path $Build "Assets") -Recurse

$manifesto = Get-Content (Join-Path $PSScriptRoot "AppxManifest.xml") -Raw -Encoding UTF8
$manifesto = $manifesto.Replace("{{NOME_PACCHETTO}}", $id.nome_pacchetto)
$manifesto = $manifesto.Replace("{{EDITORE}}", [Security.SecurityElement]::Escape($id.editore))
$manifesto = $manifesto.Replace("{{NOME_EDITORE}}", [Security.SecurityElement]::Escape($id.nome_editore))
$manifesto = $manifesto.Replace("{{VERSIONE}}", $id.versione)
[IO.File]::WriteAllText((Join-Path $Build "AppxManifest.xml"), $manifesto, (New-Object Text.UTF8Encoding $false))

# ---------------------------------------------------------------- risorse (scale delle immagini)
Passo "Indice delle risorse (resources.pri)"
$config = Join-Path $Radice "build\priconfig.xml"
& $makepri createconfig /cf $config /dq it-IT /pv 10.0.0 /o | Out-Host
if ($LASTEXITCODE) { throw "makepri createconfig non riuscito." }
# un solo resources.pri con tutte le scale: senza questo makepri divide le risorse
# in file separati, pensati per i bundle, e Windows userebbe solo le immagini al 100%
[xml]$cfg = Get-Content $config -Raw
$pk = $cfg.resources.SelectSingleNode("packaging")
if ($pk) { [void]$cfg.resources.RemoveChild($pk); $cfg.Save($config) }
& $makepri new /pr $Build /cf $config /mn (Join-Path $Build "AppxManifest.xml") /of (Join-Path $Build "resources.pri") /o | Out-Host
if ($LASTEXITCODE) { throw "makepri new non riuscito." }

# ---------------------------------------------------------------- pacchetto
Passo "Creazione del pacchetto MSIX"
$suffisso = if ($provvisoria) { "_PROVA" } else { "" }
$msix = Join-Path $Dist ("TraceSweep_{0}_x64{1}.msix" -f $id.versione, $suffisso)
& $makeappx pack /d $Build /p $msix /o | Out-Host
if ($LASTEXITCODE) { throw "makeappx pack non riuscito." }

# ---------------------------------------------------------------- firma di prova
if ($FirmaDiProva) {
    Passo "Firma con certificato di prova"
    $cert = Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.Subject -eq $id.editore -and $_.FriendlyName -eq "TraceSweep prova" } | Select-Object -First 1
    if (-not $cert) {
        $cert = New-SelfSignedCertificate -Type Custom -Subject $id.editore -KeyUsage DigitalSignature `
            -FriendlyName "TraceSweep prova" -CertStoreLocation "Cert:\CurrentUser\My" `
            -TextExtension @("2.5.29.37={text}1.3.6.1.5.5.7.3.3", "2.5.29.19={text}")
    }
    $password = ConvertTo-SecureString -String "TraceSweep" -Force -AsPlainText
    $pfx = Join-Path $Radice "build\TraceSweep_prova.pfx"
    $cer = Join-Path $Dist "TraceSweep_prova.cer"
    Export-PfxCertificate -Cert $cert -FilePath $pfx -Password $password | Out-Null
    Export-Certificate -Cert $cert -FilePath $cer | Out-Null
    & $signtool sign /fd SHA256 /f $pfx /p TraceSweep $msix | Out-Host
    if ($LASTEXITCODE) { throw "Firma non riuscita." }

    $admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
    if ($admin) {
        Import-Certificate -FilePath $cer -CertStoreLocation Cert:\LocalMachine\TrustedPeople | Out-Null
        Add-AppxPackage -Path $msix -ForceApplicationShutdown
        Write-Host "TraceSweep di prova installato: lo trovi nel menu Start." -ForegroundColor Green
    } else {
        Write-Host ""
        Write-Host "Per installare la prova apri PowerShell come amministratore e lancia:" -ForegroundColor Yellow
        Write-Host "  Import-Certificate -FilePath `"$cer`" -CertStoreLocation Cert:\LocalMachine\TrustedPeople"
        Write-Host "  Add-AppxPackage -Path `"$msix`""
    }
}

Passo "Fatto"
Write-Host "Pacchetto: $msix" -ForegroundColor Green
if ($provvisoria) {
    Write-Host "Attenzione: identità di prova, il pacchetto non può essere caricato su Partner Center." -ForegroundColor Yellow
} elseif (-not $FirmaDiProva) {
    Write-Host "Questo file va caricato su Partner Center nella sezione Pacchetti: lo Store lo firma da sé."
}
