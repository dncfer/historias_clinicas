#!/usr/bin/env python3
"""
Sistema de Historias Clinicas - v2
==================================
Correcciones sobre duplica_reutilizable_sin_pregunta.py:
  1. Ctrl+C nunca pierde datos: el backup se refresca tras CADA guardado
     y solo se restaura al ultimo estado guardado.
  2. Detecta si _vim_temp_relat.txt esta abierto en Vim (.swp) antes de
     reescribirlo (evita perder el texto).
  3. Usa copy.copy() en lugar del .copy() deprecado de openpyxl.
  4. Funcion unica copiar_hoja() (antes duplicada en 2 lugares).
  5. Posiciones de relato e impresora configurables en CONFIG.
  6. Hoja activa = ultima hoja NUMERICA (mas robusto que la ultima hoja).
  7. Verifica la impresora con lpstat antes de imprimir y lista las
     disponibles si falla.
  8. Limpieza del backup en TODAS las salidas (finally).
  9. Archivo vacio tras Vim -> tambien se limpia el backup.
 10. Avisa si el relato no contiene linea "Dx".

Requisitos: python3, openpyxl, vim, libreoffice, cups (lp/lpstat)
Ver README.md para la instalación completa en otra máquina.
"""
import os
import sys
import json
import copy
import signal
import shutil
import datetime
import subprocess
from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, Alignment

# === CONFIGURACION ===
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_EXCEL = os.path.join(BASE_DIR, "hc_impresion.xlsx")
RUTA_BACKUP = RUTA_EXCEL + ".bak"
TEMP_FILE = os.path.join(BASE_DIR, "_vim_temp_relat.txt")

POSICIONES = {
    "1": {"nombre": "ARRIBA", "celda": "C2"},
    "2": {"nombre": "MEDIO", "celda": "C16"},
    "3": {"nombre": "ABAJO", "celda": "C33"},
}

# Impresora. Se puede cambiar SIN editar el codigo con una variable de entorno:
#   HC_IMPRESORA="Otra_Impresora" python3 historias_v2.py
# Valor vacio ("") = impresora por defecto del sistema.
# Si la indicada no existe, se avisa y se usa la por defecto en su lugar.
IMPRESORA = os.environ.get("HC_IMPRESORA", "HP_LaserJet_Professional_P_1102w")

# Celdas y formato de la plantilla en blanco (solo si hc_impresion.xlsx no existe)
PLANTILLA_MERGES = ["C2:I14", "C16:I30", "C33:I47"]
PLANTILLA_ANCHOS = {"B": 5.42, "I": 15.57}
PLANTILLA_FILAS = list(range(1, 15)) + list(range(16, 31)) + list(range(33, 48))
PLANTILLA_FUENTE = Font(name="Times New Roman", size=6)
PLANTILLA_ALINEACION = Alignment(horizontal="left", vertical="top", wrap_text=True)

# Globales de estado
vim_process = None
wb = None
excel_modificado = False  # True cuando hay cambios en memoria sin guardar


def respaldo(refrescar=False):
    """Crea (.bak = estado inicial) o refresca (.bak = ultimo guardado)."""
    try:
        shutil.copy2(RUTA_EXCEL, RUTA_BACKUP)
    except Exception as e:
        print(f"⚠️ No se pudo escribir el backup: {e}")
    if refrescar:
        print("   ↻ Backup actualizado al ultimo estado guardado.")


def limpiar_respaldo():
    if os.path.exists(RUTA_BACKUP):
        try:
            os.unlink(RUTA_BACKUP)
        except Exception:
            pass


def guardar_libro():
    """Guarda el Excel y refresca el backup para que Ctrl+C no pierda nada."""
    global excel_modificado
    wb.save(RUTA_EXCEL)
    excel_modificado = False
    respaldo(refrescar=True)


def manejador_cancelacion(signum, frame):
    """Ctrl+C: restaura el ULTIMO ESTADO GUARDADO del Excel. Nunca toca Vim."""
    print("\n\n⚠️  Cancelación detectada...")

    global vim_process
    if vim_process and vim_process.poll() is None:
        try:
            vim_process.terminate()
            vim_process.wait(timeout=2)
        except Exception:
            pass

    # Solo restaura si quedaron cambios en memoria sin guardar
    if excel_modificado and os.path.exists(RUTA_BACKUP):
        try:
            shutil.copy2(RUTA_BACKUP, RUTA_EXCEL)
            print("✅ Excel restaurado al último estado guardado.")
        except Exception as e:
            print(f"❌ Error al restaurar backup: {e}")
    else:
        print("✅ Excel sin cambios pendientes. Nada que restaurar.")

    # Limpieza SOLO de temporales de impresión (nunca TEMP_FILE)
    for f in ["/tmp/hc_print_temp.xlsx", "/tmp/hc_print_temp.pdf"]:
        if os.path.exists(f):
            try:
                os.unlink(f)
            except Exception:
                pass

    limpiar_respaldo()
    print("📕 Relato en Vim conservado para la próxima vez.")
    os._exit(0)


signal.signal(signal.SIGINT, manejador_cancelacion)


# === VIM / RELATO ===

def vim_abierto():
    """True si existe swap de Vim para el temporal (archivo abierto)."""
    directorio, nombre = os.path.dirname(TEMP_FILE) or ".", os.path.basename(TEMP_FILE)
    prefijo = "." + nombre  # Vim genera ._vim_temp_relat.txt.swp
    try:
        for s in os.listdir(directorio):
            if s.startswith(prefijo) and s.endswith((".swp", ".swo", ".swn")):
                return s
    except Exception:
        pass
    return None


def capturar_texto_vim():
    """Abre Vim conservando el texto anterior. Rastrea PID para Ctrl+C."""
    global vim_process

    swap = vim_abierto()
    if swap:
        print(f"\n⚠️  Atención: hay un archivo de bloqueo de Vim ({swap}).")
        print("   Parece que _vim_temp_relat.txt está ABIERTO en otra ventana.")
        resp = preguntar("   ¿Abrir Vim de todos modos? (s/N): ").strip().lower()
        if resp != "s":
            print("⏸️ Operación cancelada. Cierra esa ventana de Vim y reintenta.")
            sys.exit(1)

    fecha_hoy = datetime.datetime.now().strftime("%d/%m/%Y")
    contenido_antiguo = ""
    if os.path.exists(TEMP_FILE):
        with open(TEMP_FILE, "r", encoding="utf-8") as f:
            lineas = f.readlines()
            if len(lineas) > 1:
                contenido_antiguo = "".join(lineas[1:])

    with open(TEMP_FILE, "w", encoding="utf-8") as f:
        f.write(f"{fecha_hoy}\n{contenido_antiguo}")

    modo = "CONTINUANDO relato anterior" if contenido_antiguo.strip() else "NUEVO relato"
    print(f"\n📝 Se abrió Vim ({modo}). Fecha actualizada: {fecha_hoy}")
    print("   Para salir: ESC → :wq → Enter\n")

    cmd = ["vim", TEMP_FILE]

    vim_process = subprocess.Popen(cmd)
    vim_process.wait()
    vim_process = None

    if not os.path.exists(TEMP_FILE):
        return None
    with open(TEMP_FILE, "r", encoding="utf-8") as f:
        contenido = f.read().strip()
    return contenido if contenido else None


def preguntar(texto, defecto=""):
    """input() seguro: si no hay terminal disponible, cancela sin traceback."""
    try:
        return input(texto)
    except EOFError:
        print("\n⏸️ Entrada no disponible. Sesión cancelada.")
        sys.exit(0)  # cancelar no es un fallo


def relato_tiene_dx(texto):
    for linea in texto.splitlines():
        if linea.strip().lower().startswith("dx"):
            return True
    return False


# === EXCEL ===

def crear_plantilla():
    """Crea hc_impresion.xlsx vacio con el formato de la plantilla original.

    Permite clonar el repositorio en otra maquina sin tener que copiar a mano
    el Excel (que nunca se versiona por contener datos de pacientes).
    """
    wb_nuevo = Workbook()
    ws = wb_nuevo.active
    ws.title = "1"

    for rango in PLANTILLA_MERGES:
        ws.merge_cells(rango)
    for col, ancho in PLANTILLA_ANCHOS.items():
        ws.column_dimensions[col].width = ancho
    for fila in PLANTILLA_FILAS:
        ws.row_dimensions[fila].height = 15.0
    for pos in POSICIONES.values():
        celda = ws[pos["celda"]]
        celda.font = copy.copy(PLANTILLA_FUENTE)
        celda.alignment = copy.copy(PLANTILLA_ALINEACION)

    wb_nuevo.save(RUTA_EXCEL)
    wb_nuevo.close()


def comprobar_dependencias():
    """Avisa de las herramientas de sistema que falten (no bloquea el arranque)."""
    requisitos = [
        ("vim", "vim"),
        ("libreoffice", "libreoffice"),
        ("lp", "cups-client"),
        ("lpstat", "cups-client"),
    ]
    faltan = sorted({paquete for cmd, paquete in requisitos
                     if shutil.which(cmd) is None})
    if faltan:
        print("⚠️  Faltan herramientas de sistema: " + ", ".join(faltan))
        print("   Instálalas con:  sudo apt install " + " ".join(faltan))


def hoja_activa_nombre(wb_obj):
    """Ultima hoja numerica (patron 1,2,3...); si no hay, la ultima hoja."""
    numericas = []
    for name in wb_obj.sheetnames:
        if name.isdigit():
            numericas.append(int(name))
    if numericas:
        return str(max(numericas))
    return wb_obj.sheetnames[-1]


def copiar_hoja(ws_origen, ws_destino, limpiar_relato=False):
    """Copia valores, formato, dimensiones y celdas combinadas.

    El orden importa: primero valores/estilos y AL FINAL las fusiones,
    porque una vez combinada la celda destino pasa a ser MergedCell
    (de solo lectura) y fallaría al asignar su valor.
    """
    for col_letter, col_dim in ws_origen.column_dimensions.items():
        ws_destino.column_dimensions[col_letter].width = col_dim.width
    for row_num, row_dim in ws_origen.row_dimensions.items():
        ws_destino.row_dimensions[row_num].height = row_dim.height

    for row in ws_origen.iter_rows():
        for cell in row:
            target = ws_destino.cell(row=cell.row, column=cell.column)
            if not isinstance(target, MergedCell):
                target.value = cell.value
            if cell.has_style:
                target.font = copy.copy(cell.font)
                target.border = copy.copy(cell.border)
                target.fill = copy.copy(cell.fill)
                target.number_format = cell.number_format
                target.protection = copy.copy(cell.protection)
                target.alignment = copy.copy(cell.alignment)

    for merged_range in ws_origen.merged_cells.ranges:
        ws_destino.merge_cells(str(merged_range))

    if limpiar_relato:
        limpiar_celdas_relato(ws_destino)


def limpiar_celdas_relato(ws):
    for pos in POSICIONES.values():
        celda = ws[pos["celda"]]
        if not isinstance(celda, MergedCell):
            celda.value = None


def crear_siguiente_hoja(wb_obj):
    hoja_origen_nombre = hoja_activa_nombre(wb_obj)
    ws_origen = wb_obj[hoja_origen_nombre]
    max_num = 0
    for name in wb_obj.sheetnames:
        if name.isdigit():
            max_num = max(max_num, int(name))
    nuevo_nombre = str(max_num + 1)

    ws_nueva = wb_obj.create_sheet(title=nuevo_nombre)
    copiar_hoja(ws_origen, ws_nueva, limpiar_relato=True)
    print(f"\n✅ Hoja '{nuevo_nombre}' creada y limpia (basada en '{hoja_origen_nombre}')")
    return ws_nueva, nuevo_nombre


def guardar_relato(ws, texto, posicion_key):
    info = POSICIONES[posicion_key]
    celda = ws[info["celda"]]
    if isinstance(celda, MergedCell):
        print(f"❌ La celda {info['celda']} está combinada (merged) y no admite "
              "texto. Revisa la plantilla del Excel.")
        return False
    celda.value = texto
    print(f"    Relato escrito en posición {info['nombre']} ({info['celda']})")
    return True


def hoja_tiene_relato(ws):
    return any(ws[pos["celda"]].value for pos in POSICIONES.values())


# === IMPRESION ===

def impresora_disponible(nombre):
    """Verifica con lpstat que la impresora exista. True si hay opciones."""
    if not nombre:
        return True  # usará la impresora por defecto del sistema
    try:
        r = subprocess.run(["lpstat", "-p", nombre],
                           capture_output=True, text=True, timeout=10)
        return r.returncode == 0
    except Exception:
        return False  # lpstat no disponible: no bloquear, solo advertir


def listar_impresoras():
    try:
        r = subprocess.run(["lpstat", "-p"], capture_output=True, text=True,
                           timeout=10)
        print("   Impresoras disponibles:")
        for linea in (r.stdout or "").splitlines():
            if linea.startswith("printer"):
                print(f"     - {linea.replace('printer ', '')}")
    except Exception:
        print("   (No se pudo consultar lpstat)")


def imprimir_hoja(wb_obj, nombre_hoja):
    print("\n🖨️  Generando PDF e imprimiendo...")
    temp_dir = "/tmp"
    temp_excel = os.path.join(temp_dir, "hc_print_temp.xlsx")
    expected_pdf = os.path.join(temp_dir, "hc_print_temp.pdf")

    # Limpieza previa: evitar cachés corruptas de sesiones anteriores
    for f in [temp_excel, expected_pdf]:
        if os.path.exists(f):
            try:
                os.unlink(f)
            except Exception:
                pass

    try:
        # Libro nuevo con SOLO la hoja deseada -> PDF de 1 sola página
        wb_temp = Workbook()
        default_sheet = wb_temp.active
        if default_sheet is not None:
            wb_temp.remove(default_sheet)

        ws_destino = wb_temp.create_sheet(title=nombre_hoja)
        copiar_hoja(wb_obj[nombre_hoja], ws_destino)
        wb_temp.save(temp_excel)
        wb_temp.close()

        cmd_pdf = [
            "libreoffice", "--headless", "--norestore",
            "--convert-to", "pdf", "--outdir", temp_dir, temp_excel,
        ]
        resultado_conv = subprocess.run(cmd_pdf, capture_output=True,
                                        text=True, timeout=60)

        if not os.path.exists(expected_pdf):
            print(f"❌ Error al generar PDF:\n{resultado_conv.stderr}")
            return False

        impresora_a_usar = IMPRESORA
        if IMPRESORA and not impresora_disponible(IMPRESORA):
            print(f"⚠️  La impresora '{IMPRESORA}' no está disponible.")
            listar_impresoras()
            print("   → Se usará la impresora por defecto del sistema.")
            print("   (Cambia el nombre con la variable de entorno HC_IMPRESORA)")
            impresora_a_usar = ""

        cmd_print = ["lp"]
        if impresora_a_usar:
            cmd_print += ["-d", impresora_a_usar]
        cmd_print.append(expected_pdf)
        resultado_print = subprocess.run(cmd_print, capture_output=True, text=True)

        if resultado_print.returncode == 0:
            print(f"✅ Impresión enviada correctamente (Hoja '{nombre_hoja}')")
            return True
        print(f"⚠️ Error al enviar a impresora:\n{resultado_print.stderr}")
        listar_impresoras()
        return False

    except subprocess.TimeoutExpired:
        print("⏱️ LibreOffice tardó demasiado (>60s).")
        return False
    except Exception as e:
        print(f"❌ Error inesperado en impresión: {e}")
        return False
    finally:
        for f in [temp_excel, expected_pdf]:
            if os.path.exists(f):
                try:
                    os.unlink(f)
                except Exception:
                    pass


# === PRINCIPAL ===

def main():
    global wb, excel_modificado
    print("=" * 55)
    print("  SISTEMA DE HISTORIAS CLÍNICAS - v2")
    print("=" * 55)

    if not os.path.exists(RUTA_EXCEL):
        print(f"ℹ️  No se encontró {os.path.basename(RUTA_EXCEL)}")
        print("   Creando plantilla en blanco (primera ejecución)...")
        try:
            crear_plantilla()
            print(f"✅ Plantilla creada en {RUTA_EXCEL}")
        except Exception as e:
            print(f"❌ No se pudo crear la plantilla: {e}")
            sys.exit(1)

    comprobar_dependencias()

    respaldo()  # .bak = estado inicial de esta sesión
    try:
        wb = load_workbook(RUTA_EXCEL)
        if not wb.sheetnames:
            print("❌ El archivo no tiene hojas.")
            sys.exit(1)

        hoja_activa = hoja_activa_nombre(wb)
        print(f"📄 Hoja activa actual: '{hoja_activa}'")
        ws_activa = wb[hoja_activa]

        editar_pendiente = False
        if hoja_tiene_relato(ws_activa):
            print("\n⚠️ La hoja activa contiene una historia pendiente de imprimir.")
            accion = (
                preguntar("[I] Imprimir pendiente, [E] Editar, [C] Cancelar [Enter=I]: ")
                .strip().lower() or "i"
            )

            if accion == "c":
                print("⏸️ Proceso cancelado. La información queda guardada.")
                return
            if accion == "i":
                if imprimir_hoja(wb, hoja_activa):
                    crear_siguiente_hoja(wb)
                    excel_modificado = True
                    guardar_libro()
                    print(f"\n💾 Libro guardado. Total hojas: {len(wb.sheetnames)}")
                else:
                    print("\n⏸️ Impresión no completada. La historia queda "
                          "pendiente para reintentarla.")
                return
            if accion == "e":
                editar_pendiente = True
                print("✏️ Se editará la historia pendiente.")
            else:
                print("⚠️ Opción no válida. La historia queda guardada.")
                return

        relato = capturar_texto_vim()
        if not relato:
            print("\n⚠️ Sin texto capturado. Saliendo...")
            return

        if not relato_tiene_dx(relato):
            print("\n⚠️ No se detectó línea 'Dx' en el relato. "
                  'Recuerda añadir una línea que empiece con "Dx".')

        print(f" Texto capturado: {len(relato)} caracteres")
        print("\n¿Dónde ubicar el relato?")
        for k, v in POSICIONES.items():
            print(f"  [{k}] {v['nombre']:8s} → Celda {v['celda']}")

        opcion = preguntar("\nElige (1/2/3) [Enter=1]: ").strip() or "1"
        if opcion not in POSICIONES:
            opcion = "1"

        if editar_pendiente:
            limpiar_celdas_relato(ws_activa)

        if not guardar_relato(ws_activa, relato, opcion):
            return
        excel_modificado = True
        guardar_libro()
        print("💾 Historia guardada antes de iniciar la impresión.")

        imp = preguntar("\n¿Imprimir ahora? (s/n/c) [Enter=s]: ").strip().lower()
        if imp == "c":
            print("⚠️ Proceso cancelado. La historia queda pendiente de impresión.")
            return
        if imp == "n":
            print("⏸️ Historia guardada. Queda pendiente de impresión.")
            return

        if not imprimir_hoja(wb, hoja_activa):
            print("\n⏸️ Impresión no completada. La historia queda pendiente "
                  "para reintentarla.")
            return

        crear_siguiente_hoja(wb)
        excel_modificado = True
        guardar_libro()
        nueva_activa = hoja_activa_nombre(wb)

        print(f"\n💾 Libro guardado. Total hojas: {len(wb.sheetnames)}")
        print(f"   Próxima ejecución usará la hoja '{nueva_activa}'")
        print("\n✏️  Borrador conservado automáticamente para la próxima vez.")
        print("✨ ¡Proceso completado!")

    except Exception as e:
        print(f"\n❌ Error inesperado: {e}")
        sys.exit(1)

    finally:
        # En TODAS las salidas normales se elimina el backup
        limpiar_respaldo()


if __name__ == "__main__":
    main()

