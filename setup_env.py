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
    """Ejecuta una lista de argumentos (sin shell: rutas con espacios seguras)."""
    print(f"\n🔧 {descripcion}...")
    resultado = subprocess.run(comando, capture_output=True, text=True)
    if resultado.returncode != 0:
        print(f"❌ Error en '{descripcion}':\n{resultado.stderr.strip()}")
        if descripcion.startswith("Creando") and "ensurepip" in (resultado.stderr or ""):
            print("   👉 En Debian/Ubuntu/Linux Mint instala el módulo venv con:")
            print("      sudo apt install python3-venv python3-pip")
        return False
    print(f"✅ {descripcion} completado.")
    return True


def python_del_venv():
    if os.name == "nt":
        return VENV_PATH / "Scripts" / "python.exe"
    return VENV_PATH / "bin" / "python"


def pip_del_venv():
    if os.name == "nt":
        return VENV_PATH / "Scripts" / "pip.exe"
    return VENV_PATH / "bin" / "pip"


def preparar_entorno():
    if not VENV_PATH.exists():
        if not ejecutar_comando(
            [sys.executable, "-m", "venv", str(VENV_PATH)], "Creando entorno virtual"
        ):
            return False
    else:
        print("✅ Entorno virtual ya existe.")

    if REQUIREMENTS.exists():
        if not ejecutar_comando(
            [str(pip_del_venv()), "install", "-r", str(REQUIREMENTS)],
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

    # Se usa el Python del venv directamente: no hace falta activarlo con bash.
    comando = [str(python_del_venv()), str(MAIN_SCRIPT)]
    print(f"\n🚀 Ejecutando script clínico: {MAIN_SCRIPT.name}")
    print("=" * 50)

    try:
        proceso = subprocess.Popen(comando)
        proceso.wait()

        # Código -2 significa SIGINT (Ctrl+C) en Linux
        if proceso.returncode == 0 or proceso.returncode == -2:
            return True

    except KeyboardInterrupt:
        print("\n✨ Agente detenido. Sesión clínica cancelada limpiamente.")
        return True

    return False


if __name__ == "__main__":
    print("🏥 Agente de Entorno Clínico v1.1")
    print(f" Directorio base: {SCRIPT_DIR}")

    if preparar_entorno() and ejecutar_script_principal():
        print("\n✨ Sesión clínica finalizada correctamente.")
    else:
        print("\n❌ Fallo en la preparación/ejecución. Revisa los errores arriba.")
        sys.exit(1)
