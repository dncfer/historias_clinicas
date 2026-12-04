#!/usr/bin/env python3
"""
Agente de Preparación de Entorno Clínico
Portable, auto-reparable y configurable externamente.
"""

import subprocess
import sys
import os
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
VENV_PATH = SCRIPT_DIR / ".venv"
MAIN_SCRIPT = SCRIPT_DIR / "historias_v2.py"
REQUIREMENTS = SCRIPT_DIR / "requirements.txt"


def ejecutar_comando(comando, descripcion):
    print(f"\n🔧 {descripcion}...")
    resultado = subprocess.run(comando, shell=True, capture_output=True, text=True)
    if resultado.returncode != 0:
        print(f"❌ Error en '{descripcion}':\n{resultado.stderr}")
        return False
    print(f"✅ {descripcion} completado.")
    return True


def preparar_entorno():
    if not VENV_PATH.exists():
        if not ejecutar_comando(
            f"python3 -m venv {VENV_PATH}", "Creando entorno virtual"
        ):
            return False
    else:
        print("✅ Entorno virtual ya existe.")

    pip_path = (
        VENV_PATH / "Scripts" / "pip" if os.name == "nt" else VENV_PATH / "bin" / "pip"
    )

    if REQUIREMENTS.exists():
        if not ejecutar_comando(
            f"{pip_path} install -r {REQUIREMENTS}",
            "Verificando/instalando dependencias",
        ):
            return False
    else:
        print("⚠️  No se encontró requirements.txt. Omitiendo instalación.")
    return True


def ejecutar_script_principal():
    if not MAIN_SCRIPT.exists():
        print(f"❌ Script principal no encontrado: {MAIN_SCRIPT}")
        return False

    activate_cmd = f"source {VENV_PATH}/bin/activate && python3 {MAIN_SCRIPT}"
    print(f"\n🚀 Ejecutando script clínico: {MAIN_SCRIPT.name}")
    print("=" * 50)

    try:
        proceso = subprocess.Popen(activate_cmd, shell=True, executable="/bin/bash")
        proceso.wait()

        # Código -2 significa SIGINT (Ctrl+C) en Linux
        if proceso.returncode == 0 or proceso.returncode == -2:
            return True

    except KeyboardInterrupt:
        print("\n✨ Agente detenido. Sesión clínica cancelada limpiamente.")
        return True

    return False


if __name__ == "__main__":
    print("🏥 Agente de Entorno Clínico v1.0")
    print(f" Directorio base: {SCRIPT_DIR}")

    if preparar_entorno() and ejecutar_script_principal():
        print("\n✨ Sesión clínica finalizada correctamente.")
    else:
        print("\n❌ Fallo en la preparación/ejecución. Revisa los errores arriba.")
        sys.exit(1)
