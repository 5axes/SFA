# Gardien de la conformité des STEP (Cetim)

Le gardien donne un verdict sur les fichiers STEP produits, que ce soit par LibRT3D, par les tests ou par tout autre outil. Il ne modifie jamais un fichier : chaque outil travaille sur une copie. Il n'est intégré à aucun producteur de STEP : il est appelé par le script ci-dessous ou par l'agent Claude `gardien-step`.

## Contrôles

| Niveau | Outil | Contrôle | Durée |
|---|---|---|---|
| 1 | stepcode `p21read -s` (lecture stricte) | Syntaxe Part 21, entités inconnues, nombre et type des attributs, attributs obligatoires manquants, références absentes | < 1,5 s |
| 2 | SFA `sfa-cl.exe … stats` (IFCsvr ROSE) | Second avis de syntaxe, avec le n° de ligne | ≈ 2 s |
| 2 | SFA `sfa-cl.exe … csv noopen gardien-options.dat` | Pratiques recommandées CAx-IF : PMI sémantiques et graphiques, propriétés de validation ; couverture des PMI ; PMI attendues des modèles NIST | 30 à 90 s (pilote Excel) |

Les deux outils sont complémentaires :
- stepcode voit les attributs obligatoires à `$`, que SFA ne voit pas ;
- SFA voit les pratiques CAx-IF, et donne les PMI attendues des modèles NIST.

## Utilisation

```
powershell -NoProfile -ExecutionPolicy Bypass -File Valider-Step.ps1 <fichier.stp|dossier> [...] [-Recurse] [-SansSfa] [-DossierRapports <dossier>] [-GarderTravail] [-Json]
```

**Verdict** :
- *non conforme* : au moins une erreur ;
- *avertissements* : aucune erreur, mais au moins un avertissement ;
- *conforme* : ni l'un ni l'autre.

Les messages d'information de SFA (séparateur décimal, polices) n'entrent pas dans le verdict, mais restent dans le rapport.

**Codes de sortie** : le code retenu est celui du pire fichier. Le code 2 l'emporte sur le code 3.
- 0 : conforme ;
- 1 : avertissements ;
- 2 : non conforme ;
- 3 : outil indisponible ou délai dépassé ;
- 4 : aucun fichier.

**Rapport** : un fichier JSON par fichier validé, dans `%LOCALAPPDATA%\GardienSTEP\Rapports`. Il contient le fichier et son SHA-256, le verdict, les niveaux et leurs constats (`gravite`, `code`, `instance`, `entite`, `attribut`, `ligne`, `message`, `section`), les informations, la couverture des PMI sémantiques et les PMI attendues NIST.

## Fichiers

| Fichier | Rôle |
|---|---|
| `Valider-Step.ps1` | Script du gardien (PowerShell 5.1) |
| `gardien-options.dat` | Options de SFA propres au gardien : rapports CAx-IF, CSV, pas de visualiseur. Le fichier d'options de l'interface de SFA n'est ni lu ni modifié |
| `gardien.config.json` | Chemins de `sfa-cl.exe` (par défaut `..\Compilation\bin`, la version corrigée), de `p21read`, des schémas IFCsvr, délai par outil (120 s), dossiers des rapports et de travail |
| `%USERPROFILE%\.claude\agents\gardien-step.md` | Agent Claude en lecture seule : il lance le script, lit le rapport et explique chaque constat |

## Prérequis et points d'attention

- **Installations** : IFCsvr (installé avec SFA), Excel (sans Excel, SFA désactive ses rapports d'analyse), et stepcode compilé (`30_Devel\stepcode\build-ap242`).
- **Analyses simultanées** : une seule analyse SFA à la fois, car deux analyses qui pilotent Excel en même temps se gênent.
- **Dossier de travail** : `%TEMP%\GS\<8 car.>`, court et sans accent. Avec un chemin trop long, SFA écrit ses CSV dans le dossier personnel ; avec un chemin accentué, il échoue.
- **Nom de la copie** : il garde le nom du fichier, pour que SFA reconnaisse les modèles NIST.
- **Mise en veille** : si le poste se met en veille pendant une analyse, la durée affichée inclut la veille. Le délai maximal, lui, ne compte pas le temps de veille.

## Validation du 26/11/2026

| Fichier | Verdict | Constats principaux |
|---|---|---|
| `d1_attribut` (attribut obligatoire à `$`) | non conforme | stepcode : #3401 `rendering_method` manquant. Non vu par SFA |
| `d2_reference` (référence #999999) | non conforme | stepcode : #4269 référence absente ; SFA : référence non résolue |
| `d3_entite` (PLANAR_BOXX) | non conforme | stepcode : #15 entité inconnue ; SFA : ligne 19, entité ignorée |
| `d4_attribut_en_trop` (DATUM) | non conforme | stepcode : #37 ; SFA syntaxe : ligne 62 ; SFA CAx-IF : `identification` manquant, système de références introuvable |
| `nist_ctc_01` e1 | conforme | PMI attendues 100 % |
| `nist_ctc_05` e1, `nist_ftc_08` e2, `nist_ftc_11` e3, `nist_stc_10` e2 | non conforme | Défauts réels des fichiers du NIST (attributs obligatoires à `$`, pratiques CAx-IF) ; PMI attendues de 97 à 100 % |

Les fichiers abîmés sont produits par `..\Documentations\Essais\creer_fichiers_abimes.py`.

## Suites prévues

- **Liste de défauts connus** : signaler, sans les faire disparaître, les défauts hérités d'un fichier d'origine (modèles NIST) ou d'OpenCascade. Ces défauts restent visibles dans le rapport, marqués comme connus.
- **LibRT3D** : appeler le gardien après « Enregistrer sous AP242 » et dans les tests, à la place du niveau 2 intégré qui était prévu par la spécification 0.11.2.
