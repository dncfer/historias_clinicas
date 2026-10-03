#!/usr/bin/env python3
import subprocess
import sys
import os
from openpyxl import load_workbook
import datetime

# ~ se expande automáticamente a /home/daniel en Linux o C:\Users\Daniel en Windows
RUTA_EXCEL = os.path.expanduser("~/proyectos/historias_clinicas/hc_impresion.xlsx")
TEMP_FILE = "_vim_temp_relat.txt"

POSICIONES = {
    "1": {"nombre": "ARRIBA", "celda": "C2"},
    "2": {"nombre": "MEDIO", "celda": "C16"},
    "3": {"nombre": "ABAJO", "celda": "C33"},
}

def capturar_texto_vim():
    """Abre Vim conservando el texto anterior pero actualizando la fecha."""
    
    fecha_hoy = datetime.datetime.now().strftime("%d/%m/%Y")
    contenido_antiguo = ""

    # 1. Si el archivo existe, leemos todo EXCEPTO la primera línea (la fecha vieja)
    if os.path.exists(TEMP_FILE):
        with open(TEMP_FILE, "r", encoding="utf-8") as f:
            lineas = f.readlines()
            # Guardamos desde la segunda línea en adelante (el relato)
            if len(lineas) > 1:
                contenido_antiguo = "".join(lineas[1:])

    # 2. Reescribimos el archivo: Fecha NUEVA + Texto VIEJO
    with open(TEMP_FILE, "w", encoding="utf-8") as f:
        f.write(f"{fecha_hoy}\n")
        f.write(contenido_antiguo)

    modo = "CONTINUANDO relato anterior" if contenido_antiguo.strip() else "NUEVO relato"
    print(f"\n📝 Se abrió Vim ({modo}). Fecha actualizada: {fecha_hoy}")
    print("   Para salir: ESC → :wq → Enter\n")

    subprocess.call(["vim", TEMP_FILE])

    if not os.path.exists(TEMP_FILE):
        return None

    with open(TEMP_FILE, "r", encoding="utf-8") as f:
        contenido = f.read().strip()

    return contenido if contenido else None

def obtener_hoja_activa(wb):
    return wb.sheetnames[-1]


def limpiar_celdas_relato(ws):
    for pos in POSICIONES.values():
        ws[pos["celda"]].value = None


def crear_siguiente_hoja_sin_copy(wb):
    hoja_origen_nombre = obtener_hoja_activa(wb)
    ws_origen = wb[hoja_origen_nombre]

    max_num = 0
    for name in wb.sheetnames:
        try:
            n = int(name)
            if n > max_num:
                max_num = n
        except ValueError:
            continue

    nuevo_numero = max_num + 1
    nuevo_nombre = str(nuevo_numero)
    ws_nueva = wb.create_sheet(title=nuevo_nombre)

    # Copiar formato manualmente
    for col_letter, col_dim in ws_origen.column_dimensions.items():
        ws_nueva.column_dimensions[col_letter].width = col_dim.width
    for row_num, row_dim in ws_origen.row_dimensions.items():
        ws_nueva.row_dimensions[row_num].height = row_dim.height
    for merged_range in ws_origen.merged_cells.ranges:
        ws_nueva.merge_cells(str(merged_range))
    for row in ws_origen.iter_rows():
        for cell in row:
            target_cell = ws_nueva.cell(row=cell.row, column=cell.column)
            if cell.has_style:
                target_cell.font = cell.font.copy()
                target_cell.border = cell.border.copy()
                target_cell.fill = cell.fill.copy()
                target_cell.number_format = cell.number_format
                target_cell.protection = cell.protection.copy()
                target_cell.alignment = cell.alignment.copy()

    limpiar_celdas_relato(ws_nueva)
    print(
        f"\n✅ Hoja '{nuevo_nombre}' creada y limpia (basada en '{hoja_origen_nombre}')"
    )
    return ws_nueva, nuevo_nombre


def guardar_relato(ws, texto, posicion_key):
    info = POSICIONES[posicion_key]
    ws[info["celda"]] = texto
    print(f"   📝 Relato escrito en posición {info['nombre']} ({info['celda']})")


def hoja_tiene_relato(ws):
    return any(ws[pos["celda"]].value for pos in POSICIONES.values())


def imprimir_hoja(wb, nombre_hoja):
    """Imprime SOLO la hoja especificada ocultando las demás temporalmente."""
    print("\n🖨️  Generando PDF e imprimiendo...")
    temp_dir = "/tmp"
    pdf_path = os.path.join(temp_dir, "hc_print_temp.pdf")

    # Guardamos una copia temporal del libro para manipular la visibilidad
    temp_excel = os.path.join(temp_dir, "hc_print_temp.xlsx")
    wb.save(temp_excel)

    try:
        # Abrimos la copia con openpyxl para ocultar las otras hojas
        wb_temp = load_workbook(temp_excel)

        # Ocultar todas las hojas excepto la que queremos imprimir
        for sheet_name in wb_temp.sheetnames:
            if sheet_name != nombre_hoja:
                wb_temp[sheet_name].sheet_state = "hidden"

        wb_temp.save(temp_excel)

        # Ahora convertimos esa copia (que solo tiene una hoja visible) a PDF
        cmd_pdf = [
            "libreoffice",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            temp_dir,
            temp_excel,
        ]

        resultado_conv = subprocess.run(
            cmd_pdf, capture_output=True, text=True, timeout=60
        )

        # LibreOffice suele nombrar el PDF igual que el xlsx
        expected_pdf = os.path.join(temp_dir, "hc_print_temp.pdf")

        if not os.path.exists(expected_pdf):
            print(f"❌ Error al generar PDF:\n{resultado_conv.stderr}")
            return False

        # Imprimir la página 1 (la única que existe en este PDF)
        cmd_print = [
            "lp",
            "-d",
            "HP_LaserJet_Professional_P_1102w",
            "-P",
            "1",
            expected_pdf,
        ]

        resultado_print = subprocess.run(cmd_print, capture_output=True, text=True)

        if resultado_print.returncode == 0:
            print(f"✅ Impresión enviada correctamente (Hoja '{nombre_hoja}')")
            return True
        else:
            print(f"⚠️ Error al enviar a impresora:\n{resultado_print.stderr}")
            return False

    except subprocess.TimeoutExpired:
        print("⏱️ LibreOffice tardó demasiado (>60s).")
        return False
    except Exception as e:
        print(f"❌ Error inesperado en impresión: {e}")
        return False
    finally:
        # Limpieza de archivos temporales
        for f in [temp_excel, pdf_path]:
            if os.path.exists(f):
                os.unlink(f)


def main():
    print("=" * 55)
    print("    SISTEMA DE HISTORIAS CLÍNICAS - PERSISTENTE")
    print("=" * 55)

    if not os.path.exists(RUTA_EXCEL):
        print(f"❌ Archivo no encontrado: {RUTA_EXCEL}")
        sys.exit(1)

    wb = load_workbook(RUTA_EXCEL)
    if not wb.sheetnames:
        print("❌ El archivo no tiene hojas.")
        sys.exit(1)

    hoja_activa = obtener_hoja_activa(wb)
    print(f"📄 Hoja activa actual: '{hoja_activa}'")
    ws_activa = wb[hoja_activa]
    editar_pendiente = False

    if hoja_tiene_relato(ws_activa):
        print("\n⚠️ La hoja activa contiene una historia pendiente de imprimir.")
        accion = (
            input("[I] Imprimir pendiente, [E] Editar, [C] Cancelar [Enter=I]: ")
            .strip()
            .lower()
            or "i"
        )
        if accion == "c":
            print("⏸️ Proceso cancelado. La información queda guardada.")
            return
        if accion == "i":
            if imprimir_hoja(wb, hoja_activa):
                crear_siguiente_hoja_sin_copy(wb)
                wb.save(RUTA_EXCEL)
                print(f"\n💾 Libro guardado. Total hojas: {len(wb.sheetnames)}")
            else:
                print(
                    "\n⏸️ Impresión no completada. La historia queda pendiente "
                    "para reintentarla."
                )
            return
        if accion == "e":
            editar_pendiente = True
            print("✏️ Se editará la historia pendiente.")
        elif accion != "i":
            print("⚠️ Opción no válida. La historia queda guardada.")
            return

    relato = capturar_texto_vim()
    if not relato:
        print("\n⚠️ Sin texto capturado. Saliendo...")
        return

    print(f"📄 Texto capturado: {len(relato)} caracteres")

    print("\n¿Dónde ubicar el relato?")
    for k, v in POSICIONES.items():
        print(f"  [{k}] {v['nombre']:8s} → Celda {v['celda']}")
    opcion = input("\nElige (1/2/3) [Enter=1]: ").strip() or "1"
    if opcion not in POSICIONES:
        opcion = "1"

    if editar_pendiente:
        limpiar_celdas_relato(ws_activa)
    guardar_relato(ws_activa, relato, opcion)

    # Guardar antes de imprimir para conservar la historia si falla o se cancela.
    wb.save(RUTA_EXCEL)
    print("💾 Historia guardada antes de iniciar la impresión.")

    imp = input("\n¿Imprimir ahora? (s/n/c) [Enter=s]: ").strip().lower()
    if imp == "c":
        print("⏸️ Proceso cancelado. La historia queda pendiente de impresión.")
        return
    if imp == "n":
        print("⏸️ Historia guardada. Queda pendiente de impresión.")
        return
    if not imprimir_hoja(wb, hoja_activa):
        print(
            "\n⏸️ Impresión no completada. La historia queda pendiente "
            "para reintentarla."
        )
        return

    crear_siguiente_hoja_sin_copy(wb)
    wb.save(RUTA_EXCEL)
    nueva_activa = obtener_hoja_activa(wb)
    print(f"\n💾 Libro guardado. Total hojas: {len(wb.sheetnames)}")
    print(f"   Próxima ejecución usará la hoja '{nueva_activa}'")

    print("\n✏️  Borrador conservado automáticamente para la próxima vez.")
    print("✨ ¡Proceso completado!")


if __name__ == "__main__":
    main()
