"""Convierte cada plantilla a PDF con LibreOffice sin interfaz y saca las vistas previas PNG de docs/vistas/.

    python3 generar/vistas.py                     vistas de docs/ (primera página útil de cada plantilla)
    python3 generar/vistas.py --revisar DIR       además deja en DIR el PDF y un PNG por página, para revisarlas

Necesita `soffice` y `pdftoppm` (poppler). Licencia MIT (ver LICENSE-MIT).
"""

from __future__ import annotations

import pathlib
import shutil
import subprocess
import sys
import tempfile

RAIZ = pathlib.Path(__file__).resolve().parent.parent
PLANTILLAS = RAIZ / "plantillas"
VISTAS = RAIZ / "docs" / "vistas"
# Página del PDF que sirve de vista previa en el catálogo (la que mejor dice qué hace cada plantilla).
PAGINA_VISTA = {
    "control-de-cartera-del-despacho": 3,
    "recargos-y-actualizacion": 4,
    "plazos-en-dias-habiles": 4,
    "papel-de-trabajo-iva-mensual": 5,
    "validar-lista-de-rfc": 3,
    "isr-sueldos-y-salarios": 5,
    "papel-de-trabajo-anual-personas-morales": 7,
    "papel-de-trabajo-anual-personas-fisicas": 5,
    "papel-de-trabajo-ajuste-anual-por-inflacion": 5,
    "papel-de-trabajo-depreciacion-fiscal": 7,
    "calculadora-de-honorarios-del-despacho": 7,
    "solicitud-de-documentos-al-cliente": 1,
    "carta-de-encargo-del-despacho": 1,
}


CSS_DOCX = """
@page { size: Letter; margin: 2cm 2.3cm; }
body { font: 10.5pt/1.4 Arial, "Liberation Sans", sans-serif; color: #141416; }
h1 { font-size: 16pt; color: #1a2b4a; margin: 0 0 8pt; }
h2 { font-size: 12pt; color: #1a2b4a; margin: 14pt 0 6pt; }
p { margin: 0 0 6pt; }
table { border-collapse: collapse; width: 100%; margin: 0 0 8pt; }
td, th { border: 1px solid #c9c0ac; padding: 3pt 5pt; vertical-align: top; font-size: 9.5pt; }
td p { margin: 0; }
table:first-of-type td { background: #fbf3dc; }
thead td, thead th { background: #1a2b4a; color: #fff; font-weight: bold; }
table:last-of-type td { border: 0; }
mark { background: #fff7e0; color: inherit; }
"""


def chrome():
    raiz = pathlib.Path.home() / ".cache" / "ms-playwright"
    for c in sorted(raiz.glob("chromium_headless_shell-*/chrome-headless-shell-linux64/chrome-headless-shell"), reverse=True):
        return c
    return shutil.which("chromium") or shutil.which("google-chrome")


def docx_a_pdf_sin_writer(archivo: pathlib.Path, destino: pathlib.Path) -> pathlib.Path:
    """Sin LibreOffice Writer: docx → HTML (mammoth) → PDF (Chromium sin interfaz). Es una vista aproximada."""
    import re
    import mammoth
    html = mammoth.convert_to_html(open(archivo, "rb")).value
    html = re.sub(r"(\[[^\]<]+\])", r"<mark>\1</mark>", html)
    pagina = destino / (archivo.stem + ".html")
    pagina.write_text(f"<!doctype html><meta charset=utf-8><style>{CSS_DOCX}</style>{html}", encoding="utf-8")
    pdf = destino / (archivo.stem + ".pdf")
    subprocess.run([str(chrome()), "--headless", "--no-sandbox", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={pdf}", pagina.as_uri()], check=True, capture_output=True, timeout=120)
    return pdf


def a_pdf(archivo: pathlib.Path, destino: pathlib.Path, perfil: pathlib.Path) -> pathlib.Path:
    r = subprocess.run(["soffice", f"-env:UserInstallation=file://{perfil}", "--headless", "--convert-to", "pdf",
                        "--outdir", str(destino), str(archivo)], capture_output=True, timeout=600)
    pdf = destino / (archivo.stem + ".pdf")
    if not pdf.exists() and archivo.suffix == ".docx":
        print(f"  {archivo.name}: LibreOffice Writer no está instalado; vista aproximada con mammoth y Chromium")
        return docx_a_pdf_sin_writer(archivo, destino)
    if not pdf.exists():
        raise SystemExit(f"No se pudo convertir {archivo.name}: {r.stderr.decode()[-300:]}")
    return pdf


def main():
    revisar = None
    if "--revisar" in sys.argv:
        revisar = pathlib.Path(sys.argv[sys.argv.index("--revisar") + 1])
        revisar.mkdir(parents=True, exist_ok=True)
    VISTAS.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="vistas-") as t:
        t = pathlib.Path(t)
        for archivo in sorted(PLANTILLAS.iterdir()):
            if archivo.suffix not in (".xlsx", ".docx"):
                continue
            pdf = a_pdf(archivo, t, t / "perfil")
            pagina = PAGINA_VISTA.get(archivo.stem, 1)
            subprocess.run(["pdftoppm", "-png", "-r", "110", "-f", str(pagina), "-l", str(pagina), "-singlefile",
                            str(pdf), str(VISTAS / archivo.stem)], check=True)
            if revisar:
                shutil.copy(pdf, revisar / pdf.name)
                subprocess.run(["pdftoppm", "-png", "-r", "70", str(pdf), str(revisar / archivo.stem)], check=True)
            print(f"{archivo.name}: vista de la página {pagina}")


if __name__ == "__main__":
    main()
