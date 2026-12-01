# compresser-docx.ps1 — réduit le poids d'un .docx en réencodant ses images
#
# Le poids d'un document Word vient presque toujours des images, stockées en
# pleine résolution. Ce script les redimensionne et les réencode, sans toucher
# au texte, aux styles ni à la mise en page.
#
# Usage :
#   powershell -ExecutionPolicy Bypass -File .\compresser-docx.ps1 -Chemin "C:\dossier\carte.docx"
#
# Options :
#   -Sortie       fichier de sortie (par défaut : carte.compresse.docx)
#   -LargeurMax   largeur maximale en pixels (défaut 1600)
#   -Qualite      qualité JPEG 1-100 (défaut 82 ; 70 pour un envoi léger)

param(
    [Parameter(Mandatory = $true)][string]$Chemin,
    [string]$Sortie,
    [int]$LargeurMax = 1600,
    [int]$Qualite = 82
)

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $Chemin)) {
    Write-Host "Fichier introuvable : $Chemin" -ForegroundColor Red
    exit 1
}

$Chemin = (Resolve-Path -LiteralPath $Chemin).Path
if (-not $Sortie) {
    $dossier = Split-Path -Parent $Chemin
    $nom = [IO.Path]::GetFileNameWithoutExtension($Chemin)
    $Sortie = Join-Path $dossier "$nom.compresse.docx"
}

$avant = (Get-Item -LiteralPath $Chemin).Length
$tmp = Join-Path $env:TEMP ("docx-" + [guid]::NewGuid().ToString("N"))

Write-Host "Décompression..." -ForegroundColor Cyan
[IO.Compression.ZipFile]::ExtractToDirectory($Chemin, $tmp)

$dossierMedia = Join-Path $tmp "word\media"
$images = @()
if (Test-Path -LiteralPath $dossierMedia) {
    $images = Get-ChildItem -LiteralPath $dossierMedia -File |
              Where-Object { $_.Extension -match '^\.(jpg|jpeg|png|bmp)$' }
}

if ($images.Count -eq 0) {
    Write-Host "Aucune image dans ce document : le poids vient d'ailleurs." -ForegroundColor Yellow
    Remove-Item -LiteralPath $tmp -Recurse -Force
    exit 0
}

Write-Host ("{0} image(s) à traiter" -f $images.Count) -ForegroundColor Cyan

$jpeg = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() |
        Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
$parametres = New-Object System.Drawing.Imaging.EncoderParameters(1)
$parametres.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter(
    [System.Drawing.Imaging.Encoder]::Quality, [long]$Qualite)

$totalAvant = 0
$totalApres = 0

foreach ($image in $images) {
    $totalAvant += $image.Length
    try {
        $source = [System.Drawing.Image]::FromFile($image.FullName)
        $ratio = [Math]::Min(1.0, $LargeurMax / $source.Width)
        $largeur = [Math]::Max(1, [int]($source.Width * $ratio))
        $hauteur = [Math]::Max(1, [int]($source.Height * $ratio))

        $bitmap = New-Object System.Drawing.Bitmap $largeur, $hauteur
        $graphique = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphique.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $graphique.DrawImage($source, 0, 0, $largeur, $hauteur)
        $graphique.Dispose()
        $source.Dispose()

        # on garde le nom d'origine : les liens internes du document y font référence
        $extension = $image.Extension.ToLower()
        if ($extension -in '.jpg', '.jpeg', '.bmp') {
            $bitmap.Save($image.FullName, $jpeg, $parametres)
        } else {
            $bitmap.Save($image.FullName, [System.Drawing.Imaging.ImageFormat]::Png)
        }
        $bitmap.Dispose()

        $apres = (Get-Item -LiteralPath $image.FullName).Length
        $totalApres += $apres
        Write-Host ("  {0} : {1:N0} Ko → {2:N0} Ko ({3}x{4})" -f `
            $image.Name, ($image.Length / 1KB), ($apres / 1KB), $largeur, $hauteur)
    }
    catch {
        $totalApres += $image.Length
        Write-Warning ("  {0} ignorée : {1}" -f $image.Name, $_.Exception.Message)
    }
}

if (Test-Path -LiteralPath $Sortie) { Remove-Item -LiteralPath $Sortie -Force }
Write-Host "Recompression du document..." -ForegroundColor Cyan
[IO.Compression.ZipFile]::CreateFromDirectory(
    $tmp, $Sortie, [IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item -LiteralPath $tmp -Recurse -Force

$apresTotal = (Get-Item -LiteralPath $Sortie).Length
Write-Host ""
Write-Host ("Avant : {0:N1} Mo" -f ($avant / 1MB))
Write-Host ("Après : {0:N1} Mo" -f ($apresTotal / 1MB)) -ForegroundColor Green
Write-Host ("Images : {0:N0} Ko → {1:N0} Ko" -f ($totalAvant / 1KB), ($totalApres / 1KB))
Write-Host ""
Write-Host "Fichier écrit : $Sortie" -ForegroundColor Green
Write-Host "Ouvre-le dans Word pour vérifier avant de l'envoyer."
