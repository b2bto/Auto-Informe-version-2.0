
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

# Carpeta principal del proyecto.
BASE_DIR = Path(__file__).resolve().parent

# Carpeta donde PyInstaller genera el ejecutable.
DIST_DIR = BASE_DIR / "dist"
APP_DIR = DIST_DIR / "NUSE-123"

# Archivos que deben quedar junto al ejecutable.
RECURSOS = [
    "incidentes_mes.xlsx",
    "plantilla-8am.pptx",
    "plantilla-2pm.pptx",
    "plantilla-8pm.pptx",
    "ImagenesInforme",
]

# Verifico que todos los archivos necesarios existan.
for recurso in RECURSOS:
    if not (BASE_DIR / recurso).exists():
        raise FileNotFoundError(
            f"No se encontró el recurso necesario: {recurso}"
        )

# Compruebo que exista el icono.
if not (BASE_DIR / "Icono.ico").exists():
    raise FileNotFoundError("No se encontró Icono.ico")

# Conservo los informes anteriores antes de recompilar.
carpeta_salida_anterior = APP_DIR / "salida"

with tempfile.TemporaryDirectory() as temporal:
    respaldo_salida = Path(temporal) / "salida"

    if carpeta_salida_anterior.exists():
        shutil.copytree(carpeta_salida_anterior, respaldo_salida)

    # Configuración de PyInstaller.
    comando = [
        sys.executable,
        "-m", "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--windowed",
        "--name", "NUSE-123",
        "--icon", "Icono.ico",

        "--hidden-import", "win32com.client",
        "--hidden-import", "pythoncom",
        "--hidden-import", "pywintypes",

        "--add-data", "incidentes_mes.xlsx;.",
        "--add-data", "plantilla-8am.pptx;.",
        "--add-data", "plantilla-2pm.pptx;.",
        "--add-data", "plantilla-8pm.pptx;.",
        "--add-data", "ImagenesInforme;ImagenesInforme",

        "interfaz.py",
    ]

    print("\nIniciando compilación de NUSE-123...\n")

    resultado = subprocess.run(comando, cwd=BASE_DIR)

    if resultado.returncode != 0:
        raise RuntimeError("La compilación de PyInstaller falló.")

    # Muevo los recursos desde _internal hasta la raíz del ejecutable.
    carpeta_interna = APP_DIR / "_internal"

    for recurso in RECURSOS:
        origen = carpeta_interna / recurso
        destino = APP_DIR / recurso

        if not origen.exists():
            raise FileNotFoundError(
                f"PyInstaller no generó el recurso esperado: {origen}"
            )

        if destino.exists():
            if destino.is_dir():
                shutil.rmtree(destino)
            else:
                destino.unlink()

        shutil.move(str(origen), str(destino))

    # Restauro los informes anteriores o creo la carpeta de salida.
    carpeta_salida = APP_DIR / "salida"

    if carpeta_salida.exists():
        shutil.rmtree(carpeta_salida)

    if respaldo_salida.exists():
        shutil.copytree(respaldo_salida, carpeta_salida)
    else:
        carpeta_salida.mkdir(parents=True)

print("\nCompilación y organización terminadas correctamente.")
print(f"Ejecutable: {APP_DIR / 'NUSE-123.exe'}")
