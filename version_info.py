# Genera version_info.txt (metadatos del exe: editor, versión, ícono) para PyInstaller
import re
v = re.search(r'APP_VERSION\s*=\s*"([\d.]+)"', open("coa_config.py", encoding="utf-8").read()).group(1)
n = (v.split(".") + ["0"] * 4)[:4]
t = tuple(int(x) for x in n)
open("version_info.txt", "w", encoding="utf-8").write(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={t}, prodvers={t}, mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040A04B0', [
      StringStruct('CompanyName', 'José Ibarra'),
      StringStruct('FileDescription', 'Generador de Certificados de Análisis (COA)'),
      StringStruct('FileVersion', '{v}'),
      StringStruct('InternalName', 'GeneradorCOA'),
      StringStruct('LegalCopyright', '© José Ibarra'),
      StringStruct('OriginalFilename', 'GeneradorCOA.exe'),
      StringStruct('ProductName', 'Generador COA'),
      StringStruct('ProductVersion', '{v}')])]),
    VarFileInfo([VarStruct('Translation', [0x040A, 1200])])
  ]
)
""")
print("version_info.txt", v)
