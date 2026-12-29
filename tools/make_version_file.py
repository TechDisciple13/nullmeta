"""Écrit le fichier d'infos de version Windows (Propriétés > Détails du .exe) pour PyInstaller.

La version est lue dans src/version.py, seule source de vérité.
Usage : python tools/make_version_file.py <fichier de sortie>
"""
import os
import re
import sys

root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
text = open(os.path.join(root, "src", "version.py"), encoding="utf-8").read()
version = re.search(r'__version__\s*=\s*"([^"]+)"', text).group(1)
nums = [int(x) for x in re.findall(r"\d+", version)][:4]
nums += [0] * (4 - len(nums))
tup = ", ".join(str(n) for n in nums)

content = f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers=({tup}), prodvers=({tup}), mask=0x3f, flags=0x0,
                    OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040C04B0', [
      StringStruct('ProductName', 'NullMeta'),
      StringStruct('FileDescription', 'NullMeta - suppression des métadonnées'),
      StringStruct('FileVersion', '{version}'),
      StringStruct('ProductVersion', '{version}'),
      StringStruct('InternalName', 'NullMeta'),
      StringStruct('OriginalFilename', 'NullMeta.exe'),
      StringStruct('LegalCopyright', 'Licence MIT - github.com/TechDisciple13/nullmeta'),
    ])]),
    VarFileInfo([VarStruct('Translation', [0x040C, 1200])])
  ]
)
"""
out = sys.argv[1]
os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
with open(out, "w", encoding="utf-8") as fh:
    fh.write(content)
print(f"Version {version} -> {out}")
