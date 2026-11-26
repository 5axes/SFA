# =====================================================================================================================
# Valider-Step.ps1 — gardien de la conformité des fichiers STEP produits (Cetim)
# Rôle    : donne un verdict sur un ou plusieurs fichiers STEP, sans jamais les modifier :
#           - niveau 1, schéma (stepcode, p21read en lecture stricte) : syntaxe Part 21, entités inconnues, nombre et
#             type des attributs, attributs obligatoires manquants, références vers des instances absentes ;
#           - niveau 2, syntaxe IFCsvr (sfa-cl.exe … stats) : second avis de l'analyseur ROSE, avec le n° de ligne ;
#           - niveau 2, pratiques CAx-IF (sfa-cl.exe … csv noopen gardien-options.dat) : PMI sémantiques et graphiques,
#             propriétés de validation, couverture des PMI et, pour les modèles du NIST, PMI attendues.
#           Un rapport JSON par fichier, rangé dans le dossier des rapports (gardien.config.json).
# Règles  : le fichier validé n'est jamais modifié ni déplacé : chaque outil travaille sur une copie, dans un dossier
#           temporaire court et sans accent (SFA écrit ses CSV dans le dossier personnel si le chemin est trop long, et
#           refuse les chemins accentués). Le nom de la copie garde celui du fichier (caractères spéciaux remplacés par
#           « _ ») : SFA reconnaît les modèles du NIST à leur nom. Un défaut est signalé, jamais corrigé.
#           Exécution locale, aucun envoi de fichier.
# Verdict : « non conforme » si un constat est une erreur ; sinon « avertissements » s'il y a un avertissement ;
#           sinon « conforme ». Les messages d'information de SFA (séparateur décimal d'Excel, polices) n'entrent pas
#           dans le verdict mais restent dans le rapport.
# Code de sortie (pire des fichiers) : 0 conforme, 1 avertissements, 2 non conforme, 3 outil indisponible ou délai
#           dépassé sans erreur trouvée par ailleurs, 4 aucun fichier STEP trouvé.
# Usage   : powershell -ExecutionPolicy Bypass -File Valider-Step.ps1 <fichier.stp|dossier> [...] [-Recurse]
#           [-SansSfa] [-DossierRapports <dossier>] [-GarderTravail] [-Json]
#           -SansSfa : niveau 1 seul (rapide) ; -Json : écrit aussi le rapport complet sur la sortie standard.
# =====================================================================================================================
param(
    [Parameter(Mandatory = $true, Position = 0, ValueFromRemainingArguments = $true)]
    [string[]] $Chemin,
    [switch] $Recurse,
    [switch] $SansSfa,
    [string] $DossierRapports,
    [switch] $GarderTravail,
    [switch] $Json
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$versionGardien = '1.0'
$maxConstats = 500   # par niveau : au-delà, un constat de synthèse (fichier très abîmé, messages répétés)

# ---------------------------------------------------------------------------------------------------------------------
# Configuration : chemins des outils, délai, dossiers (variables d'environnement développées, chemins relatifs au
# dossier du script).
# ---------------------------------------------------------------------------------------------------------------------
function Resolve-ConfigPath([string] $p) {
    if ([string]::IsNullOrWhiteSpace($p)) { return $null }
    $p = [Environment]::ExpandEnvironmentVariables($p)
    if (-not [IO.Path]::IsPathRooted($p)) { $p = Join-Path $here $p }
    return [IO.Path]::GetFullPath($p)
}
$config = Get-Content -Raw -Encoding UTF8 (Join-Path $here 'gardien.config.json') | ConvertFrom-Json
$sfaCl       = Resolve-ConfigPath $config.sfaCl
$p21read     = Resolve-ConfigPath $config.p21read
$roseSchemas = [Environment]::ExpandEnvironmentVariables($config.roseSchemas)
$delai       = [int] $config.delaiSecondes
$travailRacine = Resolve-ConfigPath $config.dossierTravail
if (-not $DossierRapports) { $DossierRapports = Resolve-ConfigPath $config.dossierRapports }
$optionsSfa  = Join-Path $here 'gardien-options.dat'
New-Item -ItemType Directory -Force $DossierRapports, $travailRacine | Out-Null

# ---------------------------------------------------------------------------------------------------------------------
# Lancement d'un outil : sortie standard et erreur dans des fichiers, délai maximal, arrêt forcé au-delà.
# ---------------------------------------------------------------------------------------------------------------------
function Invoke-Outil([string] $exe, [string] $arguments, [string] $dossier, [string] $nom) {
    $out = Join-Path $dossier "$nom.out.txt"
    $err = Join-Path $dossier "$nom.err.txt"
    $chrono = [Diagnostics.Stopwatch]::StartNew()
    $p = Start-Process -FilePath $exe -ArgumentList $arguments -WorkingDirectory $dossier -NoNewWindow -PassThru `
                       -RedirectStandardOutput $out -RedirectStandardError $err
    $null = $p.Handle                       # nécessaire pour lire ExitCode après la fin (PowerShell 5.1)
    $fini = $p.WaitForExit($delai * 1000)
    if (-not $fini) { try { $p.Kill() } catch { } }
    $chrono.Stop()
    $texte = ''
    foreach ($f in $out, $err) { if (Test-Path $f) { $texte += [IO.File]::ReadAllText($f) + "`n" } }
    return [pscustomobject]@{
        Code = $(if ($fini) { $p.ExitCode } else { $null }); DelaiDepasse = (-not $fini)
        DureeMs = [int] $chrono.ElapsedMilliseconds; Sortie = $texte
    }
}

function New-Niveau([string] $outil, [string] $version) {
    return [ordered]@{ outil = $outil; version = $version; etat = 'non exécuté'; raison = $null; dureeMs = $null
                       constats = New-Object System.Collections.ArrayList }
}

function Add-Constat($niveau, $constat) {
    if ($niveau.constats.Count -lt $maxConstats) { [void] $niveau.constats.Add($constat) }
    elseif ($niveau.constats.Count -eq $maxConstats) {
        [void] $niveau.constats.Add([ordered]@{ gravite = 'information'; code = 'liste-tronquee'
                                                message = "Seuls les $maxConstats premiers constats sont listés." })
    }
}

# ---------------------------------------------------------------------------------------------------------------------
# Niveau 1 : stepcode (p21read -s, lecture stricte). Deux formes de messages :
#   - bloc d'une instance en défaut : « ERROR:  ENTITY #37 Datum » suivi de lignes « attribut : message » (indentées)
#     et de suites non indentées (« Reference to non-existent ENTITY #999999. »), jusqu'à une ligne vide, une autre
#     ligne « ERROR » ou la fin d'une passe ; un constat par bloc, attribut = premier attribut cité ;
#   - ligne seule : « ERROR: instance #15 'PLANAR_BOXX': Unknown ENTITY type. », « ERROR: in 2nd pass, … » ; après un
#     défaut grave, stepcode se resynchronise (« trying to recover… », « instance #4269 '=' expected ») : ces lignes
#     n'ont ni instance ni entité fiables et sont classées « lecture-resynchronisee ».
# « ERROR in EXCHANGE FILE: incomplete instance #N » répète le défaut du bloc et n'est pas compté.
# ---------------------------------------------------------------------------------------------------------------------
function Test-Niveau1([string] $copie, [string] $dossier) {
    $n = New-Niveau 'stepcode p21read (lecture stricte)' ("{0:yyyy-MM-dd}" -f (Get-Item $p21read -ErrorAction SilentlyContinue).LastWriteTime)
    if (-not (Test-Path $p21read)) { $n.raison = "p21read introuvable : $p21read"; return $n }
    $r = Invoke-Outil $p21read "-s `"$copie`"" $dossier 'stepcode'
    $n.dureeMs = $r.DureeMs
    if ($r.DelaiDepasse) { $n.etat = 'délai dépassé'; $n.raison = "plus de $delai s"; return $n }
    $n.etat = 'exécuté'
    $bloc = $null   # constat de l'instance en cours de description, et ses lignes de détail
    $details = $null
    # Clôt le bloc courant : message = lignes de détail réunies, code selon leur contenu
    $finBloc = {
        if ($bloc) {
            $texte = (($details | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join ' | ')
            if ($texte.Length -gt 400) { $texte = $texte.Substring(0, 400) + '…' }
            if ($texte) { $bloc.message = $texte }
            if ($texte -match 'missing and required') { $bloc.code = 'attribut-obligatoire' }
            elseif ($texte -match 'non-existent ENTITY') { $bloc.code = 'reference-absente' }
            elseif ($texte -match 'attributes were expected|Unexpected character|Invalid|invalid') { $bloc.code = 'attribut-invalide' }
            Add-Constat $n $bloc
        }
        Set-Variable -Scope 1 -Name bloc -Value $null
        Set-Variable -Scope 1 -Name details -Value $null
    }
    foreach ($ligne in ($r.Sortie -split "`r?`n")) {
        if ($ligne -match '^FIRST PASS complete:\s+(\d+) instances') { & $finBloc; $n.instances = [int] $Matches[1]; continue }
        if ($ligne -match '^(ERROR|WARNING):?\s+ENTITY #(\d+) (\S+)') {
            & $finBloc
            $bloc = [ordered]@{ gravite = $(if ($Matches[1] -eq 'ERROR') { 'erreur' } else { 'avertissement' })
                                code = 'schema'; instance = [int] $Matches[2]; entite = $Matches[3].ToUpper(); attribut = $null
                                message = $null }
            $details = New-Object System.Collections.ArrayList
            continue
        }
        if ($ligne -match '^(ERROR|WARNING)(?! in EXCHANGE FILE):?\s*(.*)$') {
            & $finBloc
            $texte = $Matches[2].Trim()
            $c = [ordered]@{ gravite = $(if ($Matches[1] -eq 'ERROR') { 'erreur' } else { 'avertissement' })
                             code = 'schema'; instance = $null; entite = $null; attribut = $null; message = $texte }
            if ($texte -match "instance #(\d+) '([^']+)': Unknown ENTITY type") {
                $c.code = 'entite-inconnue'; $c.instance = [int] $Matches[1]; $c.entite = $Matches[2].ToUpper()
            } elseif ($texte -match 'in 2nd pass, instance #(\d+) not found') {
                $c.code = 'instance-absente'; $c.instance = [int] $Matches[1]
            } elseif ($texte -match "trying to recover|'=' expected") {
                $c.code = 'lecture-resynchronisee'
            }
            Add-Constat $n $c
            continue
        }
        if ($bloc) {
            if ($ligne -match '^\s*$' -or $ligne -match '^(ERROR in EXCHANGE FILE|SECOND PASS|Second pass|finished reading)') { & $finBloc; continue }
            if (-not $bloc.attribut -and $ligne -match '^\s{2}(\w+)\s*:') { $bloc.attribut = $Matches[1] }
            [void] $details.Add($ligne)
        }
    }
    & $finBloc
    # Code de sortie 1 sans constat lu : défaut non reconnu par l'analyse, signalé plutôt que tu
    if ($r.Code -ne 0 -and $n.constats.Count -eq 0) {
        Add-Constat $n ([ordered]@{ gravite = 'erreur'; code = 'schema'; message = "p21read : code de sortie $($r.Code) sans message reconnu" })
    }
    return $n
}

# ---------------------------------------------------------------------------------------------------------------------
# Niveau 2, syntaxe : sfa-cl.exe <copie> stats nolog, messages bruts de l'analyseur ROSE d'IFCsvr (ce que filtre le
# vérificateur de syntaxe de SFA, mais sans perdre la ligne des entités inconnues). ROSE_SCHEMAS doit désigner les
# schémas d'IFCsvr, sinon ROSE ajoute deux avertissements sans objet.
# ---------------------------------------------------------------------------------------------------------------------
function Test-SyntaxeSfa([string] $copie, [string] $dossier) {
    $n = New-Niveau 'SFA syntaxe (IFCsvr ROSE)' $null
    if (-not (Test-Path $sfaCl)) { $n.raison = "sfa-cl.exe introuvable : $sfaCl"; return $n }
    if (-not (Test-Path $roseSchemas)) { $n.raison = "IFCsvr non installé : $roseSchemas"; return $n }
    $env:ROSE_SCHEMAS = $roseSchemas
    $r = Invoke-Outil $sfaCl "`"$copie`" stats nolog" $dossier 'sfa-stats'
    $n.dureeMs = $r.DureeMs
    if ($r.DelaiDepasse) { $n.etat = 'délai dépassé'; $n.raison = "plus de $delai s"; return $n }
    $n.etat = 'exécuté'
    $base = [regex]::Escape([IO.Path]::GetFileNameWithoutExtension($copie))
    foreach ($ligne in ($r.Sortie -split "`r?`n")) {
        if ($ligne -match 'STEP File Analyzer and Viewer (\d+\.\d+)') { $n.version = $Matches[1]; continue }
        if ($ligne -match '^\s*(\d+) entities') { $n.instances = [int] $Matches[1]; continue }
        if ($ligne -match "^\s*$base(\((\d+)\))?: (error|warning): (.+)$") {
            $message = $Matches[4].Trim()
            $c = [ordered]@{ gravite = $(if ($Matches[3] -eq 'error') { 'erreur' } else { 'avertissement' })
                             code = 'syntaxe'; ligne = $(if ($Matches[2]) { [int] $Matches[2] } else { $null }); message = $message }
            # Entité ignorée ou référence non résolue : des données sont perdues, c'est une erreur quel que soit le
            # niveau donné par ROSE.
            if ($message -match "Unknown type '([^']+)', entity ignored") { $c.gravite = 'erreur'; $c.code = 'entite-inconnue'; $c.entite = $Matches[1] }
            elseif ($message -match 'Unresolved reference to instance #(\d+)') { $c.gravite = 'erreur'; $c.code = 'reference-absente'; $c.instance = [int] $Matches[1] }
            Add-Constat $n $c
        }
    }
    return $n
}

# ---------------------------------------------------------------------------------------------------------------------
# Niveau 2, pratiques CAx-IF : analyse complète en CSV. Constats lus dans le journal -sfa.log :
#   « *** Syntax Error: … (pratique, Sec. x.y) » : non-conformité à une pratique recommandée CAx-IF → erreur ;
#   « ** … » : autres messages ; information s'ils ne concernent que l'affichage, sinon avertissement (erreur de
#   traitement de SFA, construction douteuse « Possible Error », etc.).
# Couverture et PMI attendues des modèles du NIST : journal et Semantic-PMI-Coverage.csv.
# ---------------------------------------------------------------------------------------------------------------------
$motifsInformation = @(
    'decimal separator', 'Excel', 'You can always check the STEP file', 'Use F\d', 'GD&T symbols', 'font file',
    'ARIALUNI', 'administrator privileges', 'worksheets\.\s+To fix', 'Dimension units', 'Try the option',
    'See Help', 'Some CSV files are saved'
)
function Test-CaxIf([string] $copie, [string] $dossier) {
    $n = New-Niveau 'SFA pratiques CAx-IF' $null
    if (-not (Test-Path $sfaCl)) { $n.raison = "sfa-cl.exe introuvable : $sfaCl"; return $n, $null }
    if (-not (Test-Path $roseSchemas)) { $n.raison = "IFCsvr non installé : $roseSchemas"; return $n, $null }
    $env:ROSE_SCHEMAS = $roseSchemas
    $r = Invoke-Outil $sfaCl "`"$copie`" csv noopen `"$optionsSfa`"" $dossier 'sfa-caxif'
    $n.dureeMs = $r.DureeMs
    if ($r.DelaiDepasse) { $n.etat = 'délai dépassé'; $n.raison = "plus de $delai s"; return $n, $null }
    $n.etat = 'exécuté'
    $n.informations = New-Object System.Collections.ArrayList
    $racine = [IO.Path]::Combine($dossier, [IO.Path]::GetFileNameWithoutExtension($copie))
    $journal = "$racine-sfa.log"
    $texte = $(if (Test-Path $journal) { [IO.File]::ReadAllText($journal) } else { $r.Sortie })
    $nist = $null
    foreach ($ligne in ($texte -split "`r?`n")) {
        if ($ligne -match 'STEP File Analyzer and Viewer (\d+\.\d+)') { $n.version = $Matches[1]; continue }
        if ($ligne -match '^\s*(\d+) entities') { $n.instances = [int] $Matches[1]; continue }
        if ($ligne -match '^SchemaName:\s+(.+)$') { $n.schema = $Matches[1].Trim(); continue }
        if ($ligne -match 'Reading Expected PMI for: (nist_\w+)') { $nist = [ordered]@{ modele = $Matches[1] }; continue }
        if ($ligne -match '^\s*Expected PMI: (\d+)%') { if ($nist) { $nist.pmiAttenduesPourcent = [int] $Matches[1] }; continue }
        if ($ligne -match '^\*\*\* (Syntax Error: .+)$') {
            $message = $Matches[1].Trim()
            $section = $null
            if ($message -match '\(([^()]*Sec\.[^()]*)\)\s*$') { $section = $Matches[1] }
            Add-Constat $n ([ordered]@{ gravite = 'erreur'; code = 'pratique-caxif'; message = $message; section = $section })
            continue
        }
        if ($ligne -match '^ \*\*\s+(.+)$') {
            $message = $Matches[1].Trim()
            $info = $false
            foreach ($m in $motifsInformation) { if ($message -match $m) { $info = $true; break } }
            if ($info) { if ($n.informations.Count -lt $maxConstats) { [void] $n.informations.Add($message) } }
            else {
                $code = $(if ($message -match '^Error\b') { 'traitement-sfa' } else { 'message-sfa' })
                Add-Constat $n ([ordered]@{ gravite = 'avertissement'; code = $code; message = $message })
            }
        }
    }
    if (-not (Test-Path $journal)) {
        Add-Constat $n ([ordered]@{ gravite = 'avertissement'; code = 'journal-absent'; message = "Journal SFA absent : analyse lue sur la sortie standard" })
    }
    # Couverture des PMI sémantiques : lignes « élément ; nombre » avant la référence aux sections CAx-IF
    $csv = Join-Path "$racine-sfa-csv" 'Semantic-PMI-Coverage.csv'
    $couverture = $null
    if (Test-Path $csv) {
        $couverture = [ordered]@{}
        foreach ($ligne in [IO.File]::ReadAllLines($csv, [Text.Encoding]::UTF8)) {
            if ($ligne -match '^Section numbers') { break }
            $champs = $ligne -split ';'
            if ($champs.Count -ge 2 -and $champs[1] -match '^\d+$' -and $champs[0] -notmatch '^"') {
                $couverture[($champs[0] -replace '\s{2,}.*$', '').Trim()] = [int] $champs[1]
            }
        }
        if ($nist) {
            # Partie « Expected PMI » : pourcentages par type de correspondance
            $detail = [ordered]@{}
            foreach ($ligne in [IO.File]::ReadAllLines($csv, [Text.Encoding]::UTF8)) {
                if ($ligne -match '^(Exact match|Exact match with Exceptions|Partial match|Possible match|Missing match|No match);(\d+)') {
                    $detail[$Matches[1]] = [int] $Matches[2]
                }
            }
            $nist.correspondances = $detail
            if ($nist.pmiAttenduesPourcent -ne $null -and $nist.pmiAttenduesPourcent -lt 100) {
                Add-Constat $n ([ordered]@{ gravite = 'avertissement'; code = 'pmi-attendues'
                    message = "Modèle NIST $($nist.modele) : $($nist.pmiAttenduesPourcent) % des PMI attendues trouvées" })
            }
        }
    }
    $n.couverturePmiSemantiques = $couverture
    return $n, $nist
}

# ---------------------------------------------------------------------------------------------------------------------
# Validation d'un fichier : copie de travail, niveaux, verdict, rapport JSON.
# ---------------------------------------------------------------------------------------------------------------------
function Test-Fichier([IO.FileInfo] $fichier) {
    $dossier = Join-Path $travailRacine ([Guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Force $dossier | Out-Null
    $nomCopie = ($fichier.BaseName -replace '[^A-Za-z0-9._-]', '_') + $fichier.Extension.ToLower()
    $copie = Join-Path $dossier $nomCopie
    Copy-Item -LiteralPath $fichier.FullName $copie
    try {
        $niveaux = @(Test-Niveau1 $copie $dossier)
        $nist = $null
        if (-not $SansSfa) {
            $niveaux += Test-SyntaxeSfa $copie $dossier
            $caxif, $nist = Test-CaxIf $copie $dossier
            $niveaux += $caxif
        }
    } finally {
        if (-not $GarderTravail) { Remove-Item -Recurse -Force $dossier -ErrorAction SilentlyContinue }
    }
    # Verdict : pire constat ; un niveau non exécuté rend le résultat incomplet (code 3 s'il n'y a pas d'erreur)
    $tous = @($niveaux | ForEach-Object { $_.constats } | Where-Object { $_ })
    $erreurs = @($tous | Where-Object { $_.gravite -eq 'erreur' }).Count
    $avert = @($tous | Where-Object { $_.gravite -eq 'avertissement' }).Count
    $incomplet = @($niveaux | Where-Object { $_.etat -ne 'exécuté' }).Count -gt 0
    $verdict = $(if ($erreurs) { 'non conforme' } elseif ($avert) { 'avertissements' } else { 'conforme' })
    $code = $(if ($erreurs) { 2 } elseif ($incomplet) { 3 } elseif ($avert) { 1 } else { 0 })
    $rapport = [ordered]@{
        fichier = $fichier.FullName; sha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $fichier.FullName).Hash.ToLower()
        taille = $fichier.Length; date = (Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz'); gardien = $versionGardien
        verdict = $verdict; incomplet = $incomplet; erreurs = $erreurs; avertissements = $avert; codeSortie = $code
        niveaux = $niveaux; nist = $nist
        dossierTravail = $(if ($GarderTravail) { $dossier } else { $null })
    }
    $nomRapport = "{0}_{1:yyyyMMdd-HHmmss}.json" -f ($fichier.BaseName -replace '[^\w.-]', '_'), (Get-Date)
    $cheminRapport = Join-Path $DossierRapports $nomRapport
    [IO.File]::WriteAllText($cheminRapport, ($rapport | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
    $rapport.rapport = $cheminRapport
    return $rapport
}

# ---------------------------------------------------------------------------------------------------------------------
# Programme principal
# ---------------------------------------------------------------------------------------------------------------------
$extensions = @('.stp', '.step', '.p21')
$fichiers = @()
foreach ($c in $Chemin) {
    if (Test-Path -LiteralPath $c -PathType Container) {
        $fichiers += Get-ChildItem -LiteralPath $c -File -Recurse:$Recurse | Where-Object { $extensions -contains $_.Extension.ToLower() }
    } elseif (Test-Path -LiteralPath $c -PathType Leaf) {
        $fichiers += Get-Item -LiteralPath $c
    } else {
        Write-Warning "Introuvable : $c"
    }
}
if ($fichiers.Count -eq 0) { Write-Host 'Aucun fichier STEP à valider.'; exit 4 }

# Gravité des codes de sortie pour retenir le pire : non conforme (2) l'emporte sur outil indisponible (3)
$rang = @{ 0 = 0; 1 = 1; 3 = 2; 2 = 3 }
$pire = 0
foreach ($f in $fichiers) {
    $r = Test-Fichier $f
    $nistTexte = $(if ($r.nist) { " ; PMI attendues $($r.nist.modele) : $($r.nist.pmiAttenduesPourcent) %" } else { '' })
    Write-Host ("[{0}] {1} : {2} erreur(s), {3} avertissement(s){4}" -f $r.verdict.ToUpper(), $f.Name, $r.erreurs, $r.avertissements, $nistTexte)
    $durees = @()
    foreach ($niv in $r.niveaux) {
        $outilCourt = ($niv.outil.Split(' ')[0..1]) -join ' '
        $durees += "$outilCourt " + $(if ($niv.dureeMs -ne $null) { '{0:N1} s' -f ($niv.dureeMs / 1000) } else { $niv.etat })
        if ($niv.etat -ne 'exécuté') { Write-Host "    $($niv.outil) : $($niv.etat) ($($niv.raison))" }
        foreach ($c in @($niv.constats | Select-Object -First 10)) {
            $ou = @()
            if ($c.ligne) { $ou += "ligne $($c.ligne)" }
            if ($c.instance) { $ou += "#$($c.instance)" }
            if ($c.entite) { $ou += $c.entite }
            if ($c.attribut) { $ou += $c.attribut }
            $lieu = $(if ($ou.Count) { '(' + ($ou -join ', ') + ') ' } else { '' })
            Write-Host ("    {0,-13} {1,-14} {2}{3}" -f $c.gravite, $outilCourt, $lieu, $c.message)
        }
        if ($niv.constats.Count -gt 10) { Write-Host "    … $($niv.constats.Count - 10) autre(s) constat(s) dans le rapport" }
    }
    Write-Host "    durées : $($durees -join ' ; ')"
    Write-Host "    rapport : $($r.rapport)"
    if ($Json) { $r | ConvertTo-Json -Depth 8 }
    if ($rang[$r.codeSortie] -gt $rang[$pire]) { $pire = $r.codeSortie }
}
exit $pire
