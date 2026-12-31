#!/usr/bin/env python3
"""Genera la carpeta dist/ lista para publicar en GitHub Pages.

Uso:  python3 build.py https://ORGANIZACION.github.io/REPOSITORIO

Reemplaza las direcciones en commands.js y en el manifiesto, calcula el alto del logo
y copia las imágenes. El identificador del complemento queda guardado en addin-id.txt
para que no cambie entre versiones.
"""
import shutil
import subprocess
import sys
import uuid
from pathlib import Path
from urllib.parse import urlparse

from PIL import Image

RAIZ = Path(__file__).resolve().parent
DIST = RAIZ / "dist"
ANCHO_LOGO = 200  # ancho del logo en pantalla, en píxeles


def main():
    if len(sys.argv) != 2 or not sys.argv[1].startswith("https://"):
        sys.exit("Uso: python3 build.py https://ORGANIZACION.github.io/REPOSITORIO  (debe empezar con https://)")

    base = sys.argv[1].rstrip("/")
    dominio = "{u.scheme}://{u.netloc}".format(u=urlparse(base))

    archivo_id = RAIZ / "addin-id.txt"
    if not archivo_id.exists():
        archivo_id.write_text(str(uuid.uuid4()) + "\n", encoding="utf-8")
    addin_id = archivo_id.read_text(encoding="utf-8").strip()

    with Image.open(RAIZ / "assets" / "logo.gif") as logo:
        alto_logo = round(ANCHO_LOGO * logo.height / logo.width)

    if DIST.exists():
        shutil.rmtree(DIST)
    (DIST / "assets").mkdir(parents=True)

    cambios = {
        "{{BASE_URL}}": base,
        "{{DOMAIN}}": dominio,
        "{{ADDIN_ID}}": addin_id,
        "{{LOGO_W}}": str(ANCHO_LOGO),
        "{{LOGO_H}}": str(alto_logo),
    }

    def aplicar(texto):
        for clave, valor in cambios.items():
            texto = texto.replace(clave, valor)
        return texto

    for nombre in ("commands.js", "commands.html", "web.js"):
        texto = (RAIZ / "src" / nombre).read_text(encoding="utf-8")
        (DIST / nombre).write_text(aplicar(texto), encoding="utf-8")

    # Une commands.js con MSAL en un solo archivo compatible con Outlook clásico.
    # Requiere haber ejecutado "npm install" una vez en esta carpeta.
    temporal = RAIZ / "src" / ".commands.tmp.js"
    temporal.write_text((DIST / "commands.js").read_text(encoding="utf-8"), encoding="utf-8")
    try:
        subprocess.run(
            [str(RAIZ / "node_modules" / ".bin" / "esbuild"), str(temporal), "--bundle", "--minify",
             "--format=iife", "--target=es2015", "--charset=ascii", "--legal-comments=inline",
             "--outfile=" + str(DIST / "commands.js"), "--allow-overwrite", "--log-level=warning"],
            check=True,
        )
    finally:
        temporal.unlink()

    manifiesto = (RAIZ / "manifest.template.xml").read_text(encoding="utf-8")
    (DIST / "manifest.xml").write_text(aplicar(manifiesto), encoding="utf-8")

    for patron in ("*.png", "*.gif"):
        for imagen in (RAIZ / "assets").glob(patron):
            shutil.copy2(imagen, DIST / "assets" / imagen.name)

    # GitHub Pages: evita que Jekyll procese los archivos.
    (DIST / ".nojekyll").write_text("", encoding="utf-8")

    print("dist/ generado para", base)


if __name__ == "__main__":
    main()
