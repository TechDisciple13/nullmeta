# Historique des versions

## [1.1.0] - 2026-12-29

### Nouveautés
- **Excel** (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`) : auteur, société, dates, **chemin complet du fichier sur votre ordinateur**, identifiant de co-édition, auteurs des notes (y compris le nom recopié au début de chaque note), personnes des commentaires modernes (e-mail, identifiant de compte), auteur des actualisations de tableaux croisés dynamiques.
- **PowerPoint** (`.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, `.ppsm`) : auteur, société, dates, auteurs des commentaires (classiques et modernes, avec leur compte), dates des commentaires, **identifiant unique de votre installation d'Office** (revisionInfo).
- **Photos JPEG et PNG** : suppression des données EXIF (position GPS, appareil, auteur), XMP, IPTC et des commentaires. L'orientation est conservée pour que la photo ne s'affiche pas pivotée.
- **Mode « Inspecter »** : affiche les métadonnées présentes dans un fichier, sans rien modifier.
- **Icône** et informations de version dans le `.exe` (Propriétés → Détails).
- **Compilation par GitHub Actions** avec **attestation de provenance signée** et empreinte SHA256 publiée avec chaque version.
- **Tests automatiques** pour chaque format, lancés à chaque modification.

### Corrections
- Les images intégrées aux documents Office gardent leur orientation après nettoyage.
- Message clair pour les anciens formats `.xls` et `.ppt`, en plus de `.doc`.

## [1.0.0] - 2026-12-28

Première version : nettoyage des fichiers Word, PDF et XML.
