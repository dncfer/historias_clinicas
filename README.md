# Historias Clínicas

Herramienta de línea de comandos para redactar historias clínicas en **Vim**,
guardarlas en un **Excel** y **imprimirlas** (PDF → CUPS).

Diseñada para Linux (probada en Linux Mint / Ubuntu).

---

## Requisitos del sistema

| Programa | Paquete (Debian/Ubuntu/Mint) | Para qué |
|---|---|---|
| Python 3.10+ | `python3` | ejecutar el programa |
| venv de Python | `python3-venv` | crear el entorno virtual |
| Vim | `vim` | redactar el relato |
| LibreOffice | `libreoffice` | convertir a PDF para imprimir |
| CUPS | `cups-client` | enviar a la impresora (`lp`, `lpstat`) |

Instalación de una sola vez en la máquina nueva:

```bash
sudo apt update
sudo apt install -y python3 python3-venv vim libreoffice cups-client
```

## Instalación

```bash
git clone https://github.com/dncfer/historias_clinicas.git
cd historias_clinicas
./lanzar_consultas.sh
```

`lanzar_consultas.sh` crea el entorno virtual, instala las dependencias de
`requirements.txt` (openpyxl) y arranca el programa. No hace falta nada más.

## Primera ejecución

Si **no existe** `hc_impresion.xlsx`, el programa crea automáticamente una
plantilla en blanco con las tres posiciones de relato. No hay que copiar
ningún archivo a mano.

> ⚠️ `hc_impresion.xlsx` **nunca se sube a GitHub**: contiene datos de pacientes.
> Está en `.gitignore`. Cada máquina trabaja con su propio archivo.

## Uso

1. `./lanzar_consultas.sh`
2. Se abre **Vim** con el borrador anterior (primera línea = fecha, se
   actualiza sola). Salir con `ESC` → `:wq` → `Enter`.
3. Elige la posición del relato: `[1] ARRIBA`, `[2] MEDIO`, `[3] ABAJO`.
4. Responde `s` para imprimir (o `n` para dejarlo pendiente).

Atajos: `Enter` acepta la opción por defecto, `c` cancela sin perder nada.

### Si hay una historia pendiente de imprimir

Al arrancar, si la hoja activa ya contiene un relato, pregunta:

- **`I`** → imprimirla y pasar a la hoja siguiente
- **`E`** → editarla de nuevo
- **`C`** → cancelar (todo queda guardado)

## Impresora

Por defecto usa la configurada en `historias_v2.py`. Se puede cambiar **sin
tocar el código** con una variable de entorno:

```bash
HC_IMPRESORA="HP_LaserJet_Professional_P_1102w" ./lanzar_consultas.sh
```

Para ver el nombre exacto de tus impresoras:

```bash
lpstat -p
```

Si la impresora indicada no está disponible, el programa avisa, lista las
existentes y **usa la impresora por defecto del sistema** en lugar de fallar.
Para usar directamente la del sistema: `HC_IMPRESORA="" ./lanzar_consultas.sh`

## Seguridad de los datos

- `hc_impresion.xlsx` → ignorado por git (datos de pacientes).
- `hc_impresion.xlsx.bak` → respaldo temporal de la sesión; se borra solo.
- `_vim_temp_relat.txt` → borrador en Vim; se conserva entre sesiones.
- Nunca subas estos archivos al repositorio. Antes de publicar, comprueba con:

```bash
git status --ignored --short
git log --all --objects -- hc_impresion.xlsx   # debe estar vacío
```

## Estructura

```
historias_v2.py                  # programa principal
setup_env.py                     # crea el venv, instala dependencias y arranca
lanzar_consultas.sh              # punto de entrada (funciona desde cualquier ruta)
requirements.txt                 # dependencias de Python
hc_impresion.xlsx                # TU archivo de datos (no se versiona)
_vim_temp_relat.txt              # borrador del relato (no se versiona)
```

## Solución de problemas

| Síntoma | Solución |
|---|---|
| `ensurepip is not available` | `sudo apt install python3-venv` |
| `⚠️ Faltan herramientas de sistema: ...` | `sudo apt install vim libreoffice cups-client` |
| `❌ Archivo no encontrado: ... hc_impresion.xlsx` | Borrar y volver a lanzar: se regenera la plantilla |
| `Error al generar PDF` | Comprobar que LibreOffice arranca: `libreoffice --headless --convert-to pdf` |
| `La impresora 'X' no está disponible` | `lpstat -p` y ajustar `HC_IMPRESORA` |
| Vim dice que el archivo está abierto | Cerrar la otra ventana de Vim o responder `n` |
