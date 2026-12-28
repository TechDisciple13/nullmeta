# NullMeta

**Zéro métadonnée. Zéro trace.**

NullMeta supprime les métadonnées cachées des fichiers **Word, PDF et XML** avant de les envoyer : auteur, société, dates, auteurs des commentaires et des révisions, chemins de votre ordinateur, comptes Office, données EXIF/GPS des images.

C'est une application Windows **portable** : un seul `.exe`, sans installation, qui fonctionne **entièrement hors ligne**.

[![Télécharger](https://img.shields.io/github/v/release/TechDisciple13/nullmeta?label=T%C3%A9l%C3%A9charger&color=1f7a4d)](https://github.com/TechDisciple13/nullmeta/releases/latest)
[![Licence MIT](https://img.shields.io/badge/licence-MIT-blue)](LICENSE)
![Windows](https://img.shields.io/badge/plateforme-Windows-0078D6)

---

## Pourquoi ?

Un document contient bien plus que ce que l'on voit. En ouvrant les propriétés d'un fichier Word ou PDF, n'importe quel destinataire peut lire :

- votre **nom** et celui de votre **entreprise** ;
- l'**e-mail** de votre compte Microsoft (via les commentaires) ;
- le **chemin de vos dossiers**, qui révèle souvent votre nom d'utilisateur Windows ;
- les **dates** de création et le **temps passé** à rédiger ;
- les **noms de toutes les personnes** ayant commenté ou modifié le document ;
- la **position GPS** et le modèle d'appareil des photos insérées.

En sécurité opérationnelle (OPSEC), ces informations servent à identifier l'auteur d'un document, à cartographier une organisation ou à préparer une attaque ciblée (hameçonnage). NullMeta les efface avant que le fichier ne quitte votre ordinateur.

## Fonctionnalités

- ✅ Nettoyage de **Word** (`.docx` `.docm` `.dotx` `.dotm`), **PDF** et **XML**
- ✅ Un seul fichier `.exe`, **sans installation**, utilisable sur n'importe quel PC Windows (même sans Python)
- ✅ **100 % hors ligne** : aucun fichier n'est envoyé sur Internet
- ✅ Glisser-déposer de fichiers ou de dossiers entiers, traitement par lots
- ✅ Journal détaillé de ce qui a été trouvé et supprimé
- ✅ L'original est conservé par défaut, une copie `_clean` est créée

## Télécharger

1. Allez sur la page [**Releases**](https://github.com/TechDisciple13/nullmeta/releases/latest).
2. Téléchargez `NullMeta.exe`.
3. Copiez-le où vous voulez (Bureau, clé USB, autre ordinateur) et double-cliquez dessus.

> **Avertissement Windows SmartScreen** : au premier lancement, Windows peut afficher « Windows a protégé votre ordinateur », car l'application n'est pas signée numériquement. Cliquez sur **Informations complémentaires**, puis sur **Exécuter quand même**.

## Utilisation

1. Lancez `NullMeta.exe`.
2. Ajoutez vos fichiers avec les boutons **Ajouter des fichiers…** / **Ajouter un dossier…**, ou par glisser-déposer dans la liste.
3. Cliquez sur **Nettoyer**.

Par défaut, **l'original est conservé** et une copie nettoyée est créée à côté : `rapport.docx` → `rapport_clean.docx`.
Cochez « Écraser les fichiers originaux » pour remplacer directement les fichiers (une confirmation est demandée).

Astuce : vous pouvez aussi glisser des fichiers directement sur l'icône de `NullMeta.exe`.

## Ce qui est supprimé

| Format | Informations retirées |
|---|---|
| **Word** | Auteur, « Modifié par », société, responsable, titre, sujet, mots-clés, dates de création/modification, temps d'édition, logiciel utilisé, propriétés personnalisées, chemin du modèle sur votre PC, compte/e-mail lié aux commentaires, identifiants d'édition (rsid), données EXIF/GPS des images intégrées, horodatage interne de l'archive |
| | Les auteurs des **commentaires** et des **modifications suivies** deviennent « Auteur 1 », « Auteur 2 »… (le contenu est conservé) |
| | Le document est configuré pour que Word **ne réenregistre plus** d'informations personnelles |
| **PDF** | Auteur, titre, sujet, mots-clés, logiciel de création, producteur, dates, métadonnées XMP, données privées du logiciel d'édition, auteur et dates des annotations. L'identifiant unique du fichier est régénéré et les anciens objets orphelins sont purgés |
| **XML** | Auteur, dernier auteur, société, responsable, propriétaire, dates de création/enregistrement, commentaires XML (les fichiers XML Word 2003 restent ouvrables dans Word) |

## Limites

- Le **contenu visible** n'est pas modifié : un nom écrit dans le texte, un en-tête, une signature ou le **nom du fichier** restent tels quels.
- L'ancien format **`.doc`** (Word 97-2003) n'est pas pris en charge : enregistrez-le d'abord en `.docx`.
- Les fichiers **protégés par mot de passe** ne peuvent pas être nettoyés : retirez la protection avant.
- Excel et PowerPoint ne sont pas encore pris en charge.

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

### Structure

```
src/
├── app.py       # Interface graphique (Tkinter)
└── cleaner.py   # Moteur de nettoyage (Word, PDF, XML)
build.ps1        # Compilation du .exe avec PyInstaller
requirements.txt
```

Bibliothèques utilisées : [pypdf](https://github.com/py-pdf/pypdf), [lxml](https://lxml.de/), [tkinterdnd2](https://github.com/Eliav2/tkinterdnd2), [PyInstaller](https://pyinstaller.org/).

## Licence

Distribué sous licence [MIT](LICENSE) : libre d'utilisation, de modification et de redistribution.

NullMeta est fourni « tel quel », sans garantie. Vérifiez toujours un document sensible avant de l'envoyer.
