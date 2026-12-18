
import importlib
import os
import sys
import time
from datetime import datetime

from openpyxl import Workbook, load_workbook

import config
from modules.rellenar_bo import rellenar_bo


COORDENADAS_DISPONIBLES = {
    "leonardo": "modules.coordenadas",
    "richard": "modules.coordenadas_Richard",
    "maria": "modules.coordenadas_Maria",
    "daniel": "modules.coordenadas_Daniel",
}


def seleccionar_modulo_coordenadas():
    """Solicita el equipo y carga un módulo de coordenadas utilizable."""
    while True:
        print("\n¿Qué computadora utilizará el RPA?")
        print("Opciones: Leonardo, Richard, Maria, Daniel")
        seleccion = input("Computadora: ").strip().casefold()
        nombre_modulo = COORDENADAS_DISPONIBLES.get(seleccion)

        if nombre_modulo is None:
            print("Nombre incorrecto. Intente nuevamente.")
            continue

        try:
            modulo = importlib.import_module(nombre_modulo)
        except (ImportError, ModuleNotFoundError) as error:
            print(f"No se pudo cargar el módulo de coordenadas de {seleccion.title()}: {error}")
            continue

        if not callable(getattr(modulo, "obtener_export_siebel", None)):
            print(f"El módulo de {seleccion.title()} no contiene obtener_export_siebel. Intente nuevamente.")
            continue

        print(f"Coordenadas seleccionadas: {seleccion.title()}")
        return modulo

# ============================================================
# OBTENER ACTIVIDADES PENDIENTES DEL BO
# ============================================================

def es_pendiente_identificacion(valor):
    """Determina si un campo debe provocar la búsqueda previa en Siebel."""
    if valor is None or str(valor).strip() == "":
        return True

    valor_normalizado = str(valor).strip().upper()
    return valor_normalizado in {"#VALORMÚLTIP", "POR DEFINIR", "N/A"}


def fila_requiere_busqueda(valor_descripcion, valor_area):
    """La fila se consulta si Y (Descripción) O AB (Área_Aprueba) requiere revisión."""
    return (
        es_pendiente_identificacion(valor_descripcion)
        or es_pendiente_identificacion(valor_area)
    )


def obtener_actividades_pendientes(ruta_bo):

    print("\n[2/6] Revisando actividades pendientes del BO...", flush=True)

    wb = load_workbook(
        ruta_bo,
        read_only=True,
        data_only=True
    )

    try:
        ws = wb[config.HOJA_BO]
        actividades = []

        # K = Num_Actividad | Y = Descripcion_Act | AB = Área_Aprueba
        for fila in range(2, ws.max_row + 1):

            num_actividad = ws.cell(fila, 11).value
            descripcion = ws.cell(fila, 25).value
            area_aprueba = ws.cell(fila, 28).value

            if fila_requiere_busqueda(descripcion, area_aprueba) and num_actividad is not None:
                actividad = str(num_actividad).strip()
                if actividad:
                    actividades.append(actividad)

    finally:
        wb.close()

    # Eliminar IDs repetidos manteniendo el orden
    actividades = list(dict.fromkeys(actividades))

    print(f"Actividades pendientes: {len(actividades)}")
    return actividades


# ============================================================
# CONSTRUIR CONSULTA OR
# ============================================================

def construir_consulta_or(actividades):

    codigo_or = " OR ".join(actividades)

    return codigo_or


# ============================================================
# REGISTRO DE MODIFICACIONES
# ============================================================

def guardar_registro(cambios, ruta_registro):

    if not cambios:

        print("\nNo hay modificaciones que registrar.")
        return

    fecha_ejecucion = datetime.now().strftime(
        "%d/%m/%Y %H:%M:%S"
    )

    # Si existe el registro, abrirlo
    if os.path.exists(ruta_registro):

        wb = load_workbook(ruta_registro)
        ws = wb.active

    else:

        # Crear registro nuevo
        wb = Workbook()
        ws = wb.active
        ws.title = "Modificaciones"

        ws.append([
            "Fecha ejecución",
            "Num_Actividad",
            "Columna modificada",
            "Valor anterior",
            "Valor nuevo",
            "Observacion"
        ])

    # Agregar modificaciones
    for cambio in cambios:

        # Compatibilidad con registros existentes de 5 columnas:
        # si la hoja ya tiene encabezados, agrega Observacion cuando corresponda.
        ws.append([
            fecha_ejecucion,
            cambio["actividad"],
            cambio["columna"],
            cambio["valor_anterior"],
            cambio["valor_nuevo"],
            cambio.get("observacion", "Modificación realizada.")
        ])

    wb.save(ruta_registro)
    wb.close()

    print(f"\nRegistro actualizado: {ruta_registro}")


# ============================================================
# VALIDAR EXPORT DE SIEBEL
# ============================================================

def validar_export_siebel(ruta_siebel):

    print("\nValidando export de Siebel...")

    if not os.path.exists(ruta_siebel):
        raise FileNotFoundError(
            f"No se generó el export de Siebel: {ruta_siebel}"
        )

    if os.path.getsize(ruta_siebel) == 0:
        raise ValueError(
            f"El export de Siebel está vacío: {ruta_siebel}"
        )

    print("Export de Siebel validado correctamente.")
# ============================================================
# MAIN
# ============================================================

def main():

    modulo_coordenadas = seleccionar_modulo_coordenadas()

    print("=" * 60)
    print("RPA RELLENADO BO")
    print("EXTRACCIÓN AUTOMÁTICA DESDE SIEBEL")
    print("=" * 60)

    # --------------------------------------------------------
    # 1. VALIDAR BO ORIGINAL
    # --------------------------------------------------------

    print("\n[1/6] Verificando el archivo BO de entrada...", flush=True)
    if not os.path.exists(config.RUTA_BO):

        print("\nERROR: No se encontró el archivo BO.")
        print(config.RUTA_BO)
        return

    print("\nBO encontrado:")
    print(config.RUTA_BO)

    # --------------------------------------------------------
    # 2. IDENTIFICAR ACTIVIDADES PENDIENTES
    # --------------------------------------------------------

    actividades = obtener_actividades_pendientes(
        config.RUTA_BO
    )

    if not actividades:

        print("\nNo se encontraron actividades pendientes.")
        print("No es necesario ejecutar Siebel.")

        return

    print(
        f"\nSe encontraron {len(actividades)} "
        "actividades pendientes."
    )

    # --------------------------------------------------------
    # 3. CONSTRUIR CONSULTA OR
    # --------------------------------------------------------

    print(f"\nActividades pendientes para consultar: {len(actividades)}", flush=True)
    codigo_or = construir_consulta_or(actividades)

    print("\nConsulta preparada para Siebel.")

    # --------------------------------------------------------
    # 4. PREPARAR RUTA ÚNICA PARA LA EXPORTACIÓN
    # --------------------------------------------------------

    ruta_siebel = config.generar_ruta_export_siebel()
    print(f"\nEl export de esta ejecución se guardará en: {ruta_siebel}")

    # --------------------------------------------------------
    # 5. EXTRAER INFORMACIÓN DESDE SIEBEL
    # --------------------------------------------------------

    print("\n" + "=" * 60)
    print("INICIANDO AUTOMATIZACIÓN DE SIEBEL")
    print("=" * 60)

    print("\n[3/6] Iniciando extraccion desde Siebel...", flush=True)
    modulo_coordenadas.obtener_export_siebel(codigo_or, ruta_siebel)

    # --------------------------------------------------------
    # 6. VALIDAR EXPORT NUEVO
    # --------------------------------------------------------

    print("\n[4/6] Validando el archivo exportado...", flush=True)
    validar_export_siebel(ruta_siebel)

    # --------------------------------------------------------
    # 7. COMPARAR Y RELLENAR BO
    # --------------------------------------------------------

    print("\n" + "=" * 60)
    print("INICIANDO RELLENADO DEL BO")
    print("=" * 60)

    print("\n[5/6] Procesando el BO y rellenando campos pendientes...", flush=True)
    cambios = rellenar_bo(
        ruta_bo=config.RUTA_BO,
        ruta_siebel=ruta_siebel,
        ruta_salida=config.RUTA_BO_RELLENADO
    )

    # --------------------------------------------------------
    # 8. REGISTRAR MODIFICACIONES
    # --------------------------------------------------------

    print("\n[6/6] Guardando el registro de modificaciones...", flush=True)
    guardar_registro(
        cambios,
        config.RUTA_REGISTRO
    )

    # --------------------------------------------------------
    # 9. FINALIZACIÓN
    # --------------------------------------------------------

    print("\n" + "=" * 60)
    print("PROCESO FINALIZADO")
    print("=" * 60)

    print("\nArchivos generados:")

    print("\nExport de Siebel:")
    print(ruta_siebel)

    print("\nBO rellenado:")
    print(config.RUTA_BO_RELLENADO)

    print("\nRegistro de modificaciones:")
    print(config.RUTA_REGISTRO)


# ============================================================
# EJECUCIÓN
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nProceso interrumpido por el usuario.")

    except Exception as e:

        print("\n" + "=" * 60)
        print("ERROR DURANTE EL PROCESO")
        print("=" * 60)

        print(e)

        sys.exit(1)
