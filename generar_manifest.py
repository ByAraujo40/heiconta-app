"""
generar_manifest.py
Genera app/manifest.json con el hash SHA256 de cada archivo.
Ejecuta esto ANTES de hacer git push cuando hayas hecho cambios.

Uso:   python generar_manifest.py
"""
import hashlib
import json
from pathlib import Path

APP_DIR    = Path(__file__).parent / "app"
EXTENSIONS = {".py", ".html", ".png", ".ico", ".jpg", ".jpeg"}


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


if not APP_DIR.exists():
    print(f"ERROR: No existe la carpeta '{APP_DIR}'")
    print("Crea la carpeta 'app/' y copia allí menu.py, modulos/, etc.")
    raise SystemExit(1)

files: dict[str, str] = {}
for f in sorted(APP_DIR.rglob("*")):
    if f.is_dir():
        continue
    if "__pycache__" in str(f):
        continue
    if f.name == "manifest.json":
        continue
    if f.suffix.lower() in EXTENSIONS:
        rel = f.relative_to(APP_DIR).as_posix()
        files[rel] = sha256(f)

manifest_path = APP_DIR / "manifest.json"
manifest_path.write_text(
    json.dumps({"files": files}, indent=2, ensure_ascii=False),
    encoding="utf-8",
)

print(f"✓ manifest.json generado con {len(files)} archivos:")
for path in files:
    print(f"  {path}")
print(f"\nAhora haz: git add . && git commit -m 'actualización' && git push")
