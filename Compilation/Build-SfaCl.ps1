# =====================================================================================================================
# Build-SfaCl.ps1 — compile la version ligne de commande de SFA (sfa-cl.exe) à partir de source\ (corrections Cetim)
# Rôle    : reproduit la procédure de source\README.md (freewrapTCLSH 6.51, teapot.zip), avec deux choix Cetim :
#           - les paquets Tcl nécessaires (tcom, twapi, Tclx, tdom) sont emballés dans l'exécutable : il ne dépend
#             d'aucun dossier C:\Tcl sur le poste ;
#           - SFA-NIST-files.zip (PMI attendues des modèles NIST, absent du dépôt GitHub) est emballé aussi : sans lui,
#             la version compilée perdrait la comparaison aux modèles NIST. On le prend dans %TEMP%\SFA, où la
#             version officielle du NIST le copie à chaque analyse d'un modèle NIST, et on le réempaquette avec la
#             taille de chaque fichier dans son en-tête local : le système de fichiers zip de freewrap (zvfs), qui
#             le monte (sfa-nist.tcl, modification M5), lit sinon des fichiers vides.
#           - vfs (vfs::zip) n'est pas emballé : copier un fichier hors d'un montage vfs::zip fait planter le Tcl
#             8.5.9 de freewrapTCLSH 6.51 (essai du 26/11/2026).
#           Le dossier source\ n'est pas modifié : les lignes « lappend auto_path » de sfa-cl.tcl sont réglées dans la
#           copie de travail (étape prévue par le README du NIST, pas une modification du code).
# Entrées : ..\source\ (fichiers .tcl, tclIndex, sfa-files.txt, teapot.zip) ; Outils\freewrapTCLSH651.zip
#           (SourceForge, freeWrap 6.51, MD5 17db44102451f1dbf6fc8a61b8b3115b) ; %TEMP%\SFA\SFA-NIST-files.zip.
# Sortie  : Compilation\bin\sfa-cl.exe (l'exécutable officiel ..\bin\sfa-cl.exe n'est pas touché).
# Usage   : powershell -ExecutionPolicy Bypass -File Build-SfaCl.ps1
# =====================================================================================================================
$ErrorActionPreference = 'Stop'
$here   = Split-Path -Parent $MyInvocation.MyCommand.Path
$root   = Split-Path -Parent $here
$source = Join-Path $root 'source'
$work   = Join-Path $here 'build'
$outDir = Join-Path $here 'bin'

# Paquets Tcl lus par sfa-cl.tcl : tcom (COM : IFCsvr, Excel), twapi, Tclx, tdom (lignes du README). Sans vfs,
# « catch {package require vfs::zip} » de sfa-cl.tcl échoue sans bruit et sfa-nist.tcl monte l'archive par zvfs.
$packages = @('tcom3.9', 'tdom0.8.3', 'twapi3.0.32', 'Tclx8.4')

# 1. Dossier de travail neuf --------------------------------------------------------------------------------------
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
New-Item -ItemType Directory -Force $work, $outDir | Out-Null

# 2. Sources : programme principal sfa-cl.tcl en tête, puis tous les autres sfa-*.tcl (sauf sfa.tcl, programme de
#    l'interface) et tclIndex. On ne reprend pas sfa-files.txt : la liste du NIST 5.54 omet sfa-pmi.tcl, que tclIndex
#    référence (PMI graphiques : « couldn't read file .../sfa-pmi.tcl » à l'analyse de CTC 01).
$others = Get-ChildItem (Join-Path $source 'sfa-*.tcl') | Where-Object { $_.Name -ne 'sfa-cl.tcl' } |
          Sort-Object Name | ForEach-Object { $_.Name }
$files  = @('sfa-cl.tcl') + $others + @('tclIndex')
foreach ($f in $files) { Copy-Item (Join-Path $source $f) $work }

# 3. Paquets Tcl et outil d'emballage ---------------------------------------------------------------------------------
Expand-Archive (Join-Path $source 'teapot.zip') $work
Expand-Archive (Join-Path $here 'Outils\freewrapTCLSH651.zip') (Join-Path $work 'freewrap')
$fw = Join-Path $work 'freewrap\freewrapTCLSH.exe'

# 4. Données des modèles NIST ---------------------------------------------------------------------------------------
$nist = Join-Path $env:TEMP 'SFA\SFA-NIST-files.zip'
if (-not (Test-Path $nist)) {
    throw "SFA-NIST-files.zip absent de $env:TEMP\SFA : lancer une fois la version officielle (bin\sfa-cl.exe) sur un modèle NIST."
}
# Réempaquetage : ZipArchive écrit dans un fichier (flux positionnable) met tailles et CRC dans l'en-tête local, sans
# descripteur de données (bit 3), ce que zvfs exige. Contenu et noms des entrées inchangés.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$nistOut = Join-Path $work 'SFA-NIST-files.zip'
$src = [IO.Compression.ZipFile]::OpenRead($nist)
$dst = [IO.Compression.ZipFile]::Open($nistOut, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($e in $src.Entries) {
        $n = $dst.CreateEntry($e.FullName, [IO.Compression.CompressionLevel]::Optimal)
        $n.LastWriteTime = $e.LastWriteTime
        $in = $e.Open(); $out = $n.Open()
        try { $in.CopyTo($out) } finally { $out.Dispose(); $in.Dispose() }
    }
} finally { $dst.Dispose(); $src.Dispose() }

# 5. Chemins des paquets dans l'exécutable : freewrap garde le chemin complet sans la lettre de lecteur (doc. 6.51,
#    « Naming and referring to wrapped files »), et package require ne descend pas dans les dossiers emballés : on
#    ajoute donc chaque dossier de paquet à auto_path, à la place des lignes commentées du README.
$libDisk  = Join-Path $work 'teapot\package\win32-ix86\lib'
$libFrozen = ($libDisk -replace '^[A-Za-z]:', '') -replace '\\', '/'
$lines = @($packages | ForEach-Object { "lappend auto_path $libFrozen/$_" })
$cl = Join-Path $work 'sfa-cl.tcl'
$text = [IO.File]::ReadAllText($cl)
$pattern = '(?m)^#lappend auto_path C:/Tcl/lib/teapot/package/win32-ix86/lib/tcom3\.9\r?\n(#lappend auto_path [^\r\n]*\r?\n){3}'
if ($text -notmatch $pattern) { throw "Lignes « #lappend auto_path » introuvables dans sfa-cl.tcl" }
$text = [regex]::Replace($text, $pattern, (($lines -join "`n") + "`n"))
[IO.File]::WriteAllText($cl, $text)

# 6. Liste des fichiers à emballer : programme principal en tête, chemins complets ---------------------------------
$wrap = @($files | ForEach-Object { Join-Path $work $_ })
$wrap += Join-Path $work 'SFA-NIST-files.zip'
foreach ($p in $packages) { $wrap += (Get-ChildItem -Recurse -File (Join-Path $libDisk $p)).FullName }
$listFile = Join-Path $work 'sfa-files-cl.txt'
[IO.File]::WriteAllLines($listFile, [string[]]$wrap)

# 7. Emballage -------------------------------------------------------------------------------------------------------
$exe = Join-Path $work 'sfa-cl.exe'
Push-Location $work
try { & $fw -f $listFile -o $exe | Out-Host } finally { Pop-Location }
if (-not (Test-Path $exe)) { throw "freewrapTCLSH n'a pas produit sfa-cl.exe" }
Copy-Item -Force $exe $outDir
$size = (Get-Item (Join-Path $outDir 'sfa-cl.exe')).Length
Write-Host ("sfa-cl.exe écrit dans {0} ({1:N0} octets, {2} fichiers emballés)" -f $outDir, $size, $wrap.Count)
