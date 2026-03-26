# -*- coding: utf-8 -*-
"""
RUNNER FINAL — PIPELINE INFORMES DE MERCADO
===========================================

Orden de ejecución:

1) calendario/calendario.py
2) cambios_porcentuales/modulo_heatmap_dwm.py
3) multi_scraping/runner/runner_completo.py
4) informes/generar_informe_word_mercados.py
5) informes/cuñas.py

Uso:
py runner_final_informes.py
"""

from __future__ import annotations

import subprocess
import sys
import time
from pathlib import Path
from datetime import datetime


# =========================================================
# CONFIG
# =========================================================

PYTHON_EXE = Path(sys.executable)

SCRIPT_CALENDARIO = Path(
r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\calendario\calendario.py"
)

SCRIPT_HEATMAP = Path(
r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\cambios_porcentuales\modulo_heatmap_dwm.py"
)

SCRIPT_RUNNER = Path(
r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\multi_scraping\runner\runner_completo.py"
)

SCRIPT_INFORME = Path(
r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes\generar_informe_word_mercados.py"
)

SCRIPT_CUNAS = Path(
r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes\cuñas.py"
)

SCRIPTS = [

("Actualizar calendario económico", SCRIPT_CALENDARIO),

("Actualizar heatmap y cambios porcentuales", SCRIPT_HEATMAP),

("Actualizar noticias scraping", SCRIPT_RUNNER),

("Generar informe Word mercados", SCRIPT_INFORME),

("Generar cuñas IA", SCRIPT_CUNAS),

]

STOP_ON_ERROR = True
SLEEP_BETWEEN_STEPS = 2


# =========================================================
# HELPERS
# =========================================================

def now_txt():

    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def print_divider():

    print("=" * 80)


def validate_paths():

    missing = [p for _, p in SCRIPTS if not p.exists()]

    if missing:

        print_divider()
        print("ERROR: faltan archivos requeridos:")

        for p in missing:

            print(f" - {p}")

        print_divider()

        sys.exit(1)


def run_script(label, script_path):

    print_divider()
    print(f"[{now_txt()}] Ejecutando: {label}")
    print(f"Archivo: {script_path}")
    print_divider()

    start = time.time()

    result = subprocess.run(

        [str(PYTHON_EXE), str(script_path)],

        cwd=str(script_path.parent),

        text=True,

    )

    elapsed = time.time() - start

    if result.returncode != 0:

        print_divider()
        print(f"ERROR en: {label}")
        print(f"Código de salida: {result.returncode}")
        print(f"Duración: {elapsed:.2f} segundos")
        print_divider()

        if STOP_ON_ERROR:

            sys.exit(result.returncode)

    else:

        print_divider()
        print(f"OK: {label}")
        print(f"Duración: {elapsed:.2f} segundos")
        print_divider()


# =========================================================
# MAIN
# =========================================================

def main():

    print_divider()
    print("RUNNER FINAL — INFORMES DE MERCADO")
    print(f"Python: {PYTHON_EXE}")
    print(f"Inicio: {now_txt()}")
    print_divider()

    validate_paths()

    for idx, (label, script_path) in enumerate(SCRIPTS, start=1):

        print(f"\nPaso {idx}/{len(SCRIPTS)}")

        run_script(label, script_path)

        if idx < len(SCRIPTS):

            time.sleep(SLEEP_BETWEEN_STEPS)

    print_divider()
    print(f"Proceso completo finalizado correctamente: {now_txt()}")
    print_divider()


if __name__ == "__main__":

    main()