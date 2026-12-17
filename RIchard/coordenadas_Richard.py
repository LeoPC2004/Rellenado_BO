
import time
import pyautogui
import pyperclip
import os



# =========================================================
# CONFIGURACIÓN DE COORDENADAS
# =========================================================

# Apertura de Siebel

# [2026-12-10 13:53:52] HERRAMIENTAS = (508, 117)
# [2026-12-17 13:41:49] HERRAMIENTAS = (509, 124)
HERRAMIENTAS = (524, 116)

# [2026-12-10 13:54:00] SIEBEL = (508, 207)
# [2026-12-17 13:41:53] SIEBEL = (635, 175)
SIEBEL = (601, 179)

# [2026-12-10 13:54:18] COORDENADA_1 = (1058, 691)
# [2026-12-17 13:42:01] COORDENADA_1 = (1056, 653)
COORDENADA_1 = (1079, 692)  # Campo usuario

# [2026-12-10 13:54:25] COORDENADA_2 = (1212, 690)
# [2026-12-17 13:42:05] COORDENADA_2 = (1218, 655)
COORDENADA_2 = (1256, 691)  # Campo contraseña

# [2026-12-10 13:54:35] LOGIN = (1354, 680)
# [2026-12-17 13:42:16] LOGIN = (1333, 653)
LOGIN = (1365, 690)

# Navegación

# [2026-12-17 13:42:41] FACTURAS = (1806, 238)
FACTURAS = (1806, 235) ##?

# [2026-12-17 13:42:48] CONSULTA_ACTIVIDADES_ARGENTINAS = (1774, 435)
CONSULTA_ACTIVIDADES_ARGENTINAS = (1785, 432) 

# [2026-12-17 13:42:56] MODULO_CONSULTA = (508, 269)
MODULO_CONSULTA = (522, 297) ##?

# [2026-12-17 13:43:02] NUM_ACTIVIDAD = (190, 322)
NUM_ACTIVIDAD = (190, 345) ##?

# [2026-12-17 13:43:07] IR = (436, 268)
IR = (443, 291) ##?

# Exportación

# [2026-12-17 13:47:18] MENU = (277, 297)
MENU = (368, 295)

# [2026-12-17 13:47:29] EXPORTAR = (338, 612)
EXPORTAR = (419, 617)

# [2026-12-17 13:47:35] SIGUIENTE = (1694, 832)
SIGUIENTE = (1699, 835)

# [2026-12-17 13:47:42] GUARDAR = (1032, 599)
GUARDAR = (1034, 600)

# [2026-12-17 13:48:05] CERRAR = (1165, 651)
CERRAR = (1163, 655) ##?


# =========================================================
# APERTURA DE EDGE
# =========================================================

def abrir_edge():

    print("Abriendo Microsoft Edge...")

    os.system("start microsoft-edge:")

    time.sleep(6)

# =========================================================
# INGRESO A SIEBEL
# =========================================================

def login_siebel():
    print("Ingresando a Siebel...")

    pyautogui.click(*HERRAMIENTAS)
    time.sleep(3)

    pyautogui.click(*SIEBEL)
    time.sleep(5)

    pyautogui.doubleClick(*COORDENADA_1)
    time.sleep(2)

    pyautogui.doubleClick(*COORDENADA_2)
    time.sleep(2)

    pyautogui.click(*LOGIN)
    time.sleep(15)


# =========================================================
# NAVEGACIÓN AL MÓDULO DE CONSULTA
# =========================================================

def navegar_consulta():
    print("Navegando al módulo de consulta...")

    pyautogui.click(*FACTURAS)
    time.sleep(5)

    pyautogui.click(*CONSULTA_ACTIVIDADES_ARGENTINAS)
    time.sleep(5)

    pyautogui.click(*MODULO_CONSULTA)
    time.sleep(5)


# =========================================================
# EJECUTAR CONSULTA
# =========================================================

def ejecutar_consulta(codigo_or):
    print("Ingresando actividades para la consulta...")

    pyautogui.click(*NUM_ACTIVIDAD)
    time.sleep(2)

    pyautogui.hotkey("ctrl", "a")
    pyperclip.copy(str(codigo_or))
    pyautogui.hotkey("ctrl", "v")

    time.sleep(2)

    pyautogui.click(*IR)
    time.sleep(15)


# =========================================================
# EXPORTAR RESULTADOS DE SIEBEL
# =========================================================

def exportar_siebel(ruta_siebel):
    print("Exportando resultados de Siebel...")

    pyautogui.click(*MENU)
    time.sleep(2)

    pyautogui.click(*EXPORTAR)
    time.sleep(5)

    pyautogui.click(*SIGUIENTE)
    time.sleep(5)

    pyautogui.click(*GUARDAR)
    time.sleep(5)

    # Cuadro de guardado de Windows
    pyautogui.hotkey("alt", "n")
    time.sleep(2)

    pyautogui.hotkey("ctrl", "a")
    time.sleep(1)

    pyperclip.copy(ruta_siebel)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(3)

    pyautogui.press("enter")

    # Esperar a que el CSV exista y su tamaño permanezca estable.
    limite_espera = time.monotonic() + 180
    tamano_anterior = None
    lecturas_estables = 0

    while time.monotonic() < limite_espera:
        if os.path.isfile(ruta_siebel):
            tamano_actual = os.path.getsize(ruta_siebel)

            if tamano_actual > 0 and tamano_actual == tamano_anterior:
                lecturas_estables += 1
                if lecturas_estables >= 2:
                    break
            else:
                lecturas_estables = 0

            tamano_anterior = tamano_actual

        time.sleep(1)
    else:
        raise TimeoutError(
            f"La exportación de Siebel no terminó a tiempo: {ruta_siebel}"
        )

    # Cerrar ventana de exportación
    pyautogui.click(*CERRAR)
    time.sleep(3)

    print("Exportación finalizada.")


# =========================================================
# PROCESO COMPLETO DE COORDENADAS
# =========================================================

def obtener_export_siebel(codigo_or, ruta_siebel):

    abrir_edge()

    login_siebel()

    navegar_consulta()

    ejecutar_consulta(codigo_or)

    exportar_siebel(ruta_siebel)

    print("Proceso de extracción de Siebel completado.")
