#!/bin/bash
# Lanza el agente de historias clínicas desde cualquier lugar.
# Funciona aunque el repo esté clonado en otra máquina u otro usuario:
# la ruta se calcula a partir de la ubicación de este propio script.
set -u

DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$DIR" || exit 1

python3 setup_env.py

echo ""
echo "Sesion finalizada. Presiona Enter para cerrar..."
read -r || true
exit 0
