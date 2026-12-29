<p align="center"><img src="assets/nullmeta.png" width="110" alt="Logo NullMeta"></p>

# NullMeta

**Zéro métadonnée. Zéro trace.**

NullMeta supprime les métadonnées cachées des fichiers **Word, Excel, PowerPoint, PDF, XML** et des **photos JPEG/PNG** avant de les envoyer : auteur, société, dates, auteurs des commentaires et des révisions, chemins de votre ordinateur, comptes Office, position GPS des photos.

C'est une application Windows **portable** : un seul `.exe`, sans installation, qui fonctionne **entièrement hors ligne**.

[![Télécharger](https://img.shields.io/github/v/release/TechDisciple13/nullmeta?label=T%C3%A9l%C3%A9charger&color=1f7a4d)](https://github.com/TechDisciple13/nullmeta/releases/latest)
[![Licence MIT](https://img.shields.io/badge/licence-MIT-blue)](LICENSE)
![Windows](https://img.shields.io/badge/plateforme-Windows-0078D6)
[![Tests](https://github.com/TechDisciple13/nullmeta/actions/workflows/tests.yml/badge.svg)](https://github.com/TechDisciple13/nullmeta/actions/workflows/tests.yml)

---

## Pourquoi ?

Un document contient bien plus que ce que l'on voit. En ouvrant les propriétés d'un fichier Word ou PDF, n'importe quel destinataire peut lire :

- votre **nom** et celui de votre **entreprise** ;
- l'**e-mail** de votre compte Microsoft (via les commentaires) ;
- le **chemin de vos dossiers**, qui révèle souvent votre nom d'utilisateur Windows ;
- les **dates** de création et le **temps passé** à rédiger ;
- les **noms de toutes les personnes** ayant commenté ou modifié le document ;
- la **position GPS** et le modèle d'appareil des photos ;
- le **chemin complet** d'un classeur Excel sur votre disque.

En sécurité opérationnelle (OPSEC), ces informations servent à identifier l'auteur d'un document, à cartographier une organisation ou à préparer une attaque ciblée (hameçonnage). NullMeta les efface avant que le fichier ne quitte votre ordinateur.

## Fonctionnalités

- ✅ Nettoyage de **Word**, **Excel**, **PowerPoint**, **PDF**, **XML** et des **photos JPEG/PNG**
- ✅ Mode **Inspecter** : voir ce qu'un fichier révèle, sans le modifier
- ✅ Un seul fichier `.exe`, **sans installation**, utilisable sur n'importe quel PC Windows (même sans Python)
- ✅ **100 % hors ligne** : aucun fichier n'est envoyé sur Internet
- ✅ Glisser-déposer de fichiers ou de dossiers entiers, traitement par lots
- ✅ Journal détaillé de ce qui a été trouvé et supprimé
- ✅ L'original est conservé par défaut, une copie `_clean` est créée
- ✅ `.exe` compilé par GitHub Actions depuis le code public, avec **attestation de provenance signée**

## Télécharger

1. Allez sur la page [**Releases**](https://github.com/TechDisciple13/nullmeta/releases/latest).
2. Téléchargez `NullMeta.exe`.
3. Copiez-le où vous voulez (Bureau, clé USB, autre ordinateur) et double-cliquez dessus.

> **Avertissement Windows SmartScreen** : au premier lancement, Windows peut afficher « Windows a protégé votre ordinateur », car l'application n'est pas signée numériquement. Cliquez sur **Informations complémentaires**, puis sur **Exécuter quand même**.

### Vérifier que le `.exe` est authentique

Depuis la v1.1, chaque `.exe` est compilé sur les serveurs de GitHub à partir du code de ce dépôt, puis accompagné d'une **attestation de provenance** signée (Sigstore). Elle prouve que le fichier n'a pas été modifié après sa compilation.

```powershell
# Empreinte : à comparer avec le SHA256 indiqué dans la Release
Get-FileHash .\NullMeta.exe

# Attestation (nécessite GitHub CLI : https://cli.github.com)
gh attestation verify NullMeta.exe --repo TechDisciple13/nullmeta
```

## Utilisation

1. Lancez `NullMeta.exe`.
2. Ajoutez vos fichiers avec les boutons **Ajouter des fichiers…** / **Ajouter un dossier…**, ou par glisser-déposer dans la liste.
3. Cliquez sur **Inspecter** pour voir ce que contiennent les fichiers (rien n'est modifié), puis sur **Nettoyer**.

Par défaut, **l'original est conservé** et une copie nettoyée est créée à côté : `rapport.docx` → `rapport_clean.docx`.
Cochez « Écraser les fichiers originaux » pour remplacer directement les fichiers (une confirmation est demandée).

Astuce : vous pouvez aussi glisser des fichiers directement sur l'icône de `NullMeta.exe`.

## Ce qui est supprimé

| Format | Informations retirées |
|---|---|
| **Word** `.docx` `.docm` `.dotx` `.dotm` | Auteur, « Modifié par », société, responsable, titre, sujet, mots-clés, dates de création/modification, temps d'édition, logiciel utilisé, propriétés personnalisées, chemin du modèle sur votre PC, compte/e-mail lié aux commentaires, identifiants d'édition (rsid), données EXIF/GPS des images intégrées, horodatage interne de l'archive |
| | Les auteurs des **commentaires** et des **modifications suivies** deviennent « Auteur 1 », « Auteur 2 »… (le contenu est conservé) |
| | Le document est configuré pour que Word **ne réenregistre plus** d'informations personnelles |
| **PDF** | Auteur, titre, sujet, mots-clés, logiciel de création, producteur, dates, métadonnées XMP, données privées du logiciel d'édition, auteur et dates des annotations. L'identifiant unique du fichier est régénéré et les anciens objets orphelins sont purgés |
| **Excel** `.xlsx` `.xlsm` `.xltx` `.xltm` | Mêmes propriétés que Word, plus : **chemin complet du fichier sur votre ordinateur**, identifiant de co-édition, auteurs des notes (y compris le nom recopié au début de la note), personnes des commentaires modernes (e-mail, identifiant de compte), auteur et date d'actualisation des tableaux croisés dynamiques, EXIF des images |
| **PowerPoint** `.pptx` `.pptm` `.potx` `.potm` `.ppsx` `.ppsm` | Mêmes propriétés que Word, plus : auteurs des commentaires classiques et modernes (avec leur compte), dates des commentaires, **identifiant unique de votre installation d'Office**, EXIF des images |
| **XML** | Auteur, dernier auteur, société, responsable, propriétaire, dates de création/enregistrement, commentaires XML (les fichiers XML Word 2003 restent ouvrables dans Word) |
| **Photos** `.jpg` `.jpeg` `.png` | Données EXIF (**position GPS**, appareil, auteur, dates), XMP, IPTC, commentaires. L'orientation est conservée pour que la photo ne s'affiche pas pivotée |

## Limites

- Le **contenu visible** n'est pas modifié : un nom écrit dans le texte, un en-tête, une signature ou le **nom du fichier** restent tels quels.
- Les anciens formats **`.doc`**, **`.xls`** et **`.ppt`** (Office 97-2003) ne sont pas pris en charge : enregistrez-les d'abord en `.docx`, `.xlsx` ou `.pptx`.
- Les fichiers **protégés par mot de passe** ne peuvent pas être nettoyés : retirez la protection avant.
- Les notes du présentateur PowerPoint et le contenu des commentaires sont conservés (seuls leurs auteurs sont anonymisés).

## Compiler soi-même (développeurs)

Prérequis : Windows et [Python 3.11+](https://www.python.org/downloads/).

```powershell
git clone https://github.com/TechDisciple13/nullmeta.git
cd nullmeta
.\build.ps1
```

Le script crée un environnement virtuel, installe les dépendances et produit `dist\NullMeta.exe`.

Pour lancer l'application sans compiler :

```powershell
python -m pip install -r requirements.txt
python src\app.py
```

Pour lancer les tests :

```powershell
python -m pip install -r requirements-dev.txt
python -m pytest tests
```

Les tests créent pour chaque format un fichier rempli de fausses données personnelles, le nettoient, puis vérifient qu'il n'en reste aucune trace (y compris dans les parties compressées) et que le fichier reste lisible.

### Publier une nouvelle version

1. Mettre à jour `src/version.py` et `CHANGELOG.md`.
2. Pousser un tag : `git tag v1.2.0` puis `git push origin v1.2.0`.
3. GitHub Actions lance les tests, compile le `.exe`, signe l'attestation et publie la Release.

### Structure

```
src/
├── app.py            # Interface graphique (Tkinter)
├── cleaner.py        # Moteur de nettoyage (Office, PDF, XML, images)
└── version.py        # Numéro de version
tests/                # Tests automatiques (pytest)
tools/                # Icône, infos de version, notes de Release
assets/               # Icône de l'application
.github/workflows/    # Tests et Release automatiques
build.ps1             # Compilation du .exe avec PyInstaller
```

Bibliothèques utilisées : [pypdf](https://github.com/py-pdf/pypdf), [lxml](https://lxml.de/), [tkinterdnd2](https://github.com/Eliav2/tkinterdnd2), [PyInstaller](https://pyinstaller.org/).

## Licence

Distribué sous licence [MIT](LICENSE) : libre d'utilisation, de modification et de redistribution.

NullMeta est fourni « tel quel », sans garantie. Vérifiez toujours un document sensible avant de l'envoyer.
