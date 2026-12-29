"""Construit les notes d'une Release à partir de CHANGELOG.md.

Usage : python tools/release_notes.py v1.1.0 <sha256> notes.md
"""
import os
import re
import sys

tag, sha256, out = sys.argv[1], sys.argv[2], sys.argv[3]
version = tag.lstrip("v")
root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
changelog = open(os.path.join(root, "CHANGELOG.md"), encoding="utf-8").read()

match = re.search(rf"^## \[{re.escape(version)}\][^\n]*\n(.*?)(?=^## \[|\Z)", changelog, re.M | re.S)
if not match:
    sys.exit(f"Section [{version}] introuvable dans CHANGELOG.md")

notes = f"""{match.group(1).strip()}

---

### Télécharger
Téléchargez **`NullMeta.exe`** ci-dessous : un seul fichier, sans installation, pour Windows 10/11.

> Au premier lancement, Windows SmartScreen peut afficher un avertissement (application non signée) : **Informations complémentaires** → **Exécuter quand même**.

### Vérifier l'authenticité
Ce `.exe` a été compilé par GitHub Actions directement depuis le code public de ce dépôt, et une attestation de provenance signée a été publiée.

- **SHA256** : `{sha256}`
- Vérifier l'empreinte (PowerShell) : `Get-FileHash .\\NullMeta.exe`
- Vérifier l'attestation (GitHub CLI) : `gh attestation verify NullMeta.exe --repo TechDisciple13/nullmeta`
"""
with open(out, "w", encoding="utf-8") as fh:
    fh.write(notes)
print(f"Notes de {tag} écrites dans {out}")
