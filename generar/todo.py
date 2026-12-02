"""Genera todas las plantillas de plantillas/ con sus scripts.

    python3 generar/todo.py

Licencia MIT (ver LICENSE-MIT).
"""

from __future__ import annotations

import importlib.util
import pathlib
import sys

AQUI = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))

from comun import guardar  # noqa: E402

NO_SON = {"comun.py", "documento.py", "inhabiles.py", "inpc.py", "todo.py", "vistas.py"}


def main():
    for script in sorted(AQUI.glob("*.py")):
        if script.name in NO_SON:
            continue
        spec = importlib.util.spec_from_file_location(script.stem.replace("-", "_"), script)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        if m.ARCHIVO.endswith(".xlsx"):
            ruta = guardar(m.construir(), m.ARCHIVO)
        else:
            ruta = m.guardar_documento()
        print(f"generado {ruta.relative_to(AQUI.parent)}")


if __name__ == "__main__":
    main()
