
import sys
import ctypes
import os
import tkinter as tk
from tkinter import messagebox, ttk
import atexit
import threading
import itertools
import traceback

# ==========================================
# CONFIGURACIÓN CORPORATIVA
# ==========================================

COLOR_FONDO = "#14243A"
COLOR_PANEL = "#1E334D"
COLOR_PANEL_SECUNDARIO = "#263F5B"
COLOR_PRINCIPAL = "#2D8CDB"
COLOR_HOVER = "#45A3ED"
COLOR_NARANJA = "#E67E22"
COLOR_VERDE = "#27AE60"
COLOR_ROJO = "#E74C3C"
COLOR_TEXTO = "#FFFFFF"
COLOR_SECUNDARIO = "#A9BCD0"

# ==========================================
# EVITAR DOBLE INSTANCIA
# ==========================================

mutex = ctypes.windll.kernel32.CreateMutexW(
    None, False, "NUSE-123-UNIQUE-MUTEX"
)

last_error = ctypes.windll.kernel32.GetLastError()

if last_error == 183:

    user32 = ctypes.windll.user32

    hwnd = user32.FindWindowW(
        None, "Sistema de Reportes NOC"
    )

    if hwnd:
        user32.ShowWindow(hwnd, 9)
        user32.SetForegroundWindow(hwnd)

    sys.exit()


def cerrar_mutex():
    try:
        ctypes.windll.kernel32.CloseHandle(mutex)
    except Exception:
        pass


atexit.register(cerrar_mutex)

# ==========================================
# RUTA BASE
# ==========================================

if getattr(sys, "frozen", False):
    base_dir = os.path.dirname(sys.executable)
else:
    base_dir = os.path.dirname(os.path.abspath(__file__))

os.chdir(base_dir)

import generar_informe as motor
from generar_informe import generar_informe

# ==========================================
# ADMINISTRACIÓN DE DIAPOSITIVAS
# ==========================================

def administrar_diapositivas():

    try:
        catalogo = motor.obtener_catalogo_diapositivas()
        configuracion = motor.cargar_configuracion_diapositivas()
    except Exception as e:
        messagebox.showerror("Administrar diapositivas", str(e), parent=ventana)
        return

    if not catalogo:
        messagebox.showwarning(
            "Administrar diapositivas",
            "No se encontraron diapositivas configurables.",
            parent=ventana
        )
        return

    dialogo = tk.Toplevel(ventana)
    dialogo.title("Administrar diapositivas")
    dialogo.geometry("650x680")
    dialogo.minsize(560, 500)
    dialogo.configure(bg=COLOR_FONDO)
    dialogo.transient(ventana)
    dialogo.grab_set()

    tk.Label(
        dialogo,
        text="ADMINISTRACIÓN DE DIAPOSITIVAS",
        font=("Segoe UI", 13, "bold"),
        bg=COLOR_FONDO,
        fg=COLOR_TEXTO
    ).pack(pady=(16, 4))

    tk.Label(
        dialogo,
        text="Esta selección se aplicará a los tres turnos: mañana, tarde y noche.",
        font=("Segoe UI", 9),
        bg=COLOR_FONDO,
        fg=COLOR_SECUNDARIO,
        wraplength=590
    ).pack(pady=(0, 10))

    contenedor = tk.Frame(dialogo, bg=COLOR_PANEL)
    contenedor.pack(fill="both", expand=True, padx=18, pady=8)

    lienzo = tk.Canvas(contenedor, bg=COLOR_PANEL, highlightthickness=0)
    barra = ttk.Scrollbar(contenedor, orient="vertical", command=lienzo.yview)
    lista = tk.Frame(lienzo, bg=COLOR_PANEL)
    ventana_lista = lienzo.create_window((0, 0), window=lista, anchor="nw")

    lista.bind(
        "<Configure>",
        lambda e: lienzo.configure(scrollregion=lienzo.bbox("all"))
    )
    lienzo.bind(
        "<Configure>",
        lambda e: lienzo.itemconfigure(ventana_lista, width=e.width)
    )
    lienzo.configure(yscrollcommand=barra.set)
    lienzo.pack(side="left", fill="both", expand=True)
    barra.pack(side="right", fill="y")

    variables = {}
    excluidas = set(configuracion.get("general", []))

    for elemento in catalogo:
        layout = elemento["layout"]
        texto = f"{elemento['numero']}. {elemento['titulo']}"
        variable = tk.BooleanVar(value=layout in excluidas)
        variables[layout] = variable

        tk.Checkbutton(
            lista,
            text=texto,
            variable=variable,
            onvalue=True,
            offvalue=False,
            bg=COLOR_PANEL,
            fg=COLOR_TEXTO,
            selectcolor=COLOR_PANEL_SECUNDARIO,
            activebackground=COLOR_PANEL,
            activeforeground=COLOR_TEXTO,
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=550
        ).pack(fill="x", anchor="w", padx=10, pady=4)

    tk.Label(
        dialogo,
        text="Marque una sección para excluirla. Desmárquela para incluirla.",
        font=("Segoe UI", 8),
        bg=COLOR_FONDO,
        fg=COLOR_SECUNDARIO
    ).pack(pady=(2, 4))

    pie = tk.Frame(dialogo, bg=COLOR_FONDO)
    pie.pack(fill="x", padx=18, pady=(4, 16))

    def guardar():
        nueva = {
            "general": [nombre for nombre, variable in variables.items() if variable.get()]
        }
        try:
            motor.guardar_configuracion_diapositivas(nueva)
        except Exception as e:
            messagebox.showerror("Error", str(e), parent=dialogo)
            return

        messagebox.showinfo(
            "Configuración guardada",
            "La selección se guardó y se aplicará a los tres turnos.",
            parent=dialogo
        )
        dialogo.destroy()

    tk.Button(
        pie, text="CANCELAR", command=dialogo.destroy,
        font=("Segoe UI", 9, "bold"), bg=COLOR_PANEL_SECUNDARIO,
        fg=COLOR_TEXTO, bd=0, padx=18, pady=9, cursor="hand2"
    ).pack(side="right", padx=(8, 0))

    tk.Button(
        pie, text="GUARDAR CONFIGURACIÓN", command=guardar,
        font=("Segoe UI", 9, "bold"), bg=COLOR_PRINCIPAL,
        fg=COLOR_TEXTO, bd=0, padx=18, pady=9, cursor="hand2"
    ).pack(side="right")

# ==========================================
# VENTANA PRINCIPAL
# ==========================================

ventana = tk.Tk()

ventana.title("Sistema de Reportes NOC")
ventana.geometry("480x590")
ventana.resizable(False, False)
ventana.configure(bg=COLOR_FONDO)

# ==========================================
# ESTILO DE BARRA DE PROGRESO NOC
# ==========================================

estilo = ttk.Style()

estilo.theme_use("clam")

estilo.configure(
    "NOC.Horizontal.TProgressbar",
    troughcolor="#344B63",
    background="#20C5A5",
    bordercolor="#344B63",
    lightcolor="#20C5A5",
    darkcolor="#20C5A5",
    thickness=9
)

# ==========================================
# PERSONALIZAR BARRA DE WINDOWS
# ==========================================

def personalizar_barra_windows():

    try:

        # Obtener el identificador de la ventana principal
        hwnd = ctypes.windll.user32.GetAncestor(
            ventana.winfo_id(),
            2  # GA_ROOT
        )

        dwm = ctypes.windll.dwmapi

        # Configurar la función de Windows
        dwm.DwmSetWindowAttribute.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_void_p,
            ctypes.c_uint
        ]

        dwm.DwmSetWindowAttribute.restype = ctypes.c_long

        # Activar modo oscuro
        valor_oscuro = ctypes.c_int(1)

        resultado = dwm.DwmSetWindowAttribute(
            hwnd,
            20,
            ctypes.byref(valor_oscuro),
            ctypes.sizeof(valor_oscuro)
        )

        # Intentar atributo alternativo para versiones anteriores
        if resultado != 0:

            resultado = dwm.DwmSetWindowAttribute(
                hwnd,
                19,
                ctypes.byref(valor_oscuro),
                ctypes.sizeof(valor_oscuro)
            )

        # Cambiar color de la barra de título
        color_titulo = ctypes.c_uint32(0x003A2414)

        resultado_color = dwm.DwmSetWindowAttribute(
            hwnd,
            35,
            ctypes.byref(color_titulo),
            ctypes.sizeof(color_titulo)
        )

        # Cambiar color del texto de la barra
        color_texto = ctypes.c_uint32(0x00FFFFFF)

        resultado_texto = dwm.DwmSetWindowAttribute(
            hwnd,
            36,
            ctypes.byref(color_texto),
            ctypes.sizeof(color_texto)
        )

        print("Personalización de barra de Windows:")
        print("Modo oscuro:", resultado)
        print("Color de título:", resultado_color)
        print("Color de texto:", resultado_texto)

    except Exception as e:

        print("Error al personalizar la barra:", e)

# Centrar ventana
ventana.update_idletasks()

x = (ventana.winfo_screenwidth() - 480) // 2
y = (ventana.winfo_screenheight() - 590) // 2

ventana.geometry(f"480x590+{x}+{y}")

# ==========================================
# VARIABLES
# ==========================================

turno_var = tk.StringVar(value="")
procesando = False
animacion_activa = False
animacion_puntos = itertools.cycle([".", "..", "..."])

# ==========================================
# FUNCIONES VISUALES
# ==========================================

def actualizar_estado(mensaje, color=COLOR_SECUNDARIO):

    estado_label.config(
        text=f"● {mensaje}",
        fg=color
    )


def animar_proceso():

    if not animacion_activa:
        return

    puntos = next(animacion_puntos)

    estado_label.config(
        text=f"● Generando informe{puntos}",
        fg=COLOR_NARANJA
    )

    ventana.after(400, animar_proceso)


def bloquear_interfaz():

    boton_administrar.config(state="disabled")

    boton.config(
        text="PROCESANDO...",
        bg=COLOR_PANEL_SECUNDARIO,
        fg=COLOR_SECUNDARIO,
        state="disabled",
        cursor="watch"
    )

    for radio in radios:
        radio.config(state="disabled")

    actualizar_estado(
        "Preparando generación del informe...",
        COLOR_NARANJA
    )

    # Iniciar animación de progreso
    barra_progreso.configure(mode="indeterminate")
    barra_progreso.start(12)


def habilitar_interfaz():

    boton_administrar.config(state="normal")

    boton.config(
        text="GENERAR INFORME",
        bg=COLOR_NARANJA,
        fg=COLOR_TEXTO,
        state="normal",
        cursor="hand2"
    )

    for radio in radios:
        radio.config(state="normal")

    # Detener la animación de progreso
    barra_progreso.stop()
    barra_progreso.configure(mode="determinate")



def mostrar_resultado(exito, turno, error=None):

    global procesando, animacion_activa

    procesando = False
    animacion_activa = False

    habilitar_interfaz()

    if exito:

        # Mostrar barra completa
        barra_progreso["value"] = 100

        boton.config(
            text="INFORME GENERADO ✓",
            bg=COLOR_VERDE
        )

        actualizar_estado(
            f"✓ Informe de turno {turno} generado correctamente.",
            COLOR_VERDE
        )

        ventana.after(
            3000,
            restaurar_boton
        )

    else:

        # Reiniciar barra cuando ocurre un error
        barra_progreso["value"] = 0

        boton.config(
            text="ERROR AL GENERAR",
            bg=COLOR_ROJO
        )

        mensaje = error or "Ocurrió un error inesperado al generar el informe."

        actualizar_estado(
            "✕ " + mensaje,
            COLOR_ROJO
        )

        messagebox.showerror(
            "Error al generar el informe",
            mensaje,
            parent=ventana
        )

        ventana.after(
            3000,
            restaurar_boton
        )

def restaurar_boton():

    if not procesando:
        boton.config(
            text="GENERAR INFORME",
            bg=COLOR_NARANJA
        )
        barra_progreso["value"] = 0


# ==========================================
# GENERACIÓN EN SEGUNDO PLANO
# ==========================================


# ==========================================
# GENERACIÓN EN SEGUNDO PLANO
# ==========================================

def ejecutar_informe():

    global procesando, animacion_activa

    if procesando:
        return

    turno = turno_var.get()

    if not turno:

        actualizar_estado(
            "Seleccione un turno antes de continuar.",
            COLOR_ROJO
        )

        return

    procesando = True
    animacion_activa = True

    turno_nombre = turno.capitalize()

    turno_horario = {
        "mañana": "Mañana",
        "tarde": "Tarde",
        "noche": "Noche"
    }.get(turno, turno_nombre)

    bloquear_interfaz()

    actualizar_estado(
        f"Preparando informe del turno: {turno_horario}",
        COLOR_NARANJA
    )

    # Iniciar animación
    animar_proceso()

    def trabajo():

        try:

            generar_informe(turno)

            ventana.after(
                0,
                lambda: mostrar_resultado(
                    True, turno_horario
                )
            )

        except Exception as e:

            # Mensaje sencillo para mostrar al usuario
            mensaje_error = str(e)

            # Detalle técnico completo para el registro
            detalle_error = traceback.format_exc()

            # Guardar el error en el archivo de registro
            with open(
                "error_informe.txt",
                "w",
                encoding="utf-8"
            ) as archivo:

                archivo.write(detalle_error)

            ventana.after(
                0,
                lambda: mostrar_resultado(
                    False,
                    turno_horario,
                    mensaje_error
                )
            )

    threading.Thread(
        target=trabajo,
        daemon=True
    ).start()


# ==========================================
# ENCABEZADO
# ==========================================

encabezado = tk.Frame(
    ventana,
    bg=COLOR_FONDO
)

encabezado.pack(fill="x", pady=(25, 5))

tk.Label(
    encabezado,
    text="SISTEMA DE REPORTES NOC",
    font=("Segoe UI", 17, "bold"),
    bg=COLOR_FONDO,
    fg=COLOR_TEXTO
).pack()

tk.Label(
    encabezado,
    text="PLATAFORMA AUTOMATIZADA DE INFORMES",
    font=("Segoe UI", 8),
    bg=COLOR_FONDO,
    fg=COLOR_SECUNDARIO
).pack(pady=5)


# ==========================================
# PANEL PRINCIPAL
# ==========================================

panel = tk.Frame(
    ventana,
    bg=COLOR_PANEL,
    highlightthickness=1,
    highlightbackground="#36516E"
)

panel.pack(
    fill="both",
    expand=True,
    padx=30,
    pady=(10,5)
)

tk.Label(
    panel,
    text="GENERACIÓN DE INFORMES",
    font=("Segoe UI", 12, "bold"),
    bg=COLOR_PANEL,
    fg=COLOR_TEXTO
).pack(pady=(22, 5))

tk.Label(
    panel,
    text="Seleccione el horario que desea procesar",
    font=("Segoe UI", 9),
    bg=COLOR_PANEL,
    fg=COLOR_SECUNDARIO
).pack(pady=(0, 15))


# ==========================================
# SELECCIÓN DE TURNOS
# ==========================================

radios = []

for texto, valor in [
    ("TURNO MAÑANA", "mañana"),
    ("TURNO TARDE", "tarde"),
    ("TURNO NOCHE", "noche")
]:

    radio = tk.Radiobutton(
        panel,
        text=texto,
        variable=turno_var,
        value=valor,
        bg=COLOR_PANEL_SECUNDARIO,
        fg=COLOR_TEXTO,
        selectcolor=COLOR_PRINCIPAL,
        activebackground=COLOR_PANEL_SECUNDARIO,
        activeforeground=COLOR_TEXTO,
        font=("Segoe UI", 10, "bold"),
        anchor="w",
        padx=15,
        pady=9,
        bd=0,
        cursor="hand2"
    )

    radio.pack(
        fill="x",
        padx=30,
        pady=4
    )

    radios.append(radio)


# ==========================================
# BOTÓN GENERAR
# ==========================================

def on_enter(event):

    if not procesando:
        boton.config(bg=COLOR_HOVER)


def on_leave(event):

    if not procesando:
        boton.config(bg=COLOR_NARANJA)


boton = tk.Button(
    panel,
    text="GENERAR INFORME",
    command=ejecutar_informe,
    font=("Segoe UI", 11, "bold"),
    bg=COLOR_NARANJA,
    fg=COLOR_TEXTO,
    activebackground=COLOR_HOVER,
    activeforeground=COLOR_TEXTO,
    bd=0,
    relief="flat",
    cursor="hand2",
    height=2
)

boton.pack(
    fill="x",
    padx=30,
    pady=(20, 15)
)

boton.bind("<Enter>", on_enter)
boton.bind("<Leave>", on_leave)

# Configuración general de diapositivas para los tres turnos.
boton_administrar = tk.Button(
    panel,
    text="ADMINISTRAR DIAPOSITIVAS",
    command=administrar_diapositivas,
    font=("Segoe UI", 9, "bold"),
    bg=COLOR_PRINCIPAL,
    fg=COLOR_TEXTO,
    activebackground=COLOR_HOVER,
    activeforeground=COLOR_TEXTO,
    bd=0,
    relief="flat",
    cursor="hand2",
    height=2
)
boton_administrar.pack(fill="x", padx=30, pady=(0, 12))


# ==========================================
# INDICADOR DE ESTADO
# ==========================================

# ==========================================
# INDICADOR DE ESTADO
# ==========================================

separador = tk.Frame(
    panel,
    bg="#36516E",
    height=1
)

separador.pack(
    fill="x",
    padx=25,
    pady=5
)

tk.Label(
    panel,
    text="ESTADO DEL PROCESO",
    font=("Segoe UI", 8, "bold"),
    bg=COLOR_PANEL,
    fg=COLOR_SECUNDARIO
).pack(pady=(10, 5))

# Contenedor visual para el mensaje de estado
estado_frame = tk.Frame(
    panel,
    bg=COLOR_PANEL_SECUNDARIO,
    highlightthickness=1,
    highlightbackground="#36516E"
)

estado_frame.pack(
    fill="x",
    padx=30,
    pady=(0, 18)
)

estado_label = tk.Label(
    estado_frame,
    text="● Sistema listo para generar informes.",
    font=("Segoe UI", 9, "bold"),
    bg=COLOR_PANEL_SECUNDARIO,
    fg=COLOR_VERDE,
    wraplength=350,
    justify="center",
    padx=10,
    pady=12
)

estado_label.pack(fill="x")

# ==========================================
# BARRA DE PROGRESO INTEGRADA
# ==========================================

barra_progreso = ttk.Progressbar(
    estado_frame,
    orient="horizontal",
    mode="indeterminate",
    style="NOC.Horizontal.TProgressbar"
)

barra_progreso.pack(
    fill="x",
    padx=15,
    pady=(0, 12)
)

# ==========================================
# PIE DE VENTANA
# ==========================================

tk.Label(
    ventana,
    text="SISTEMA NOC  |  AUTOMATIZACIÓN DE REPORTES",
    font=("Segoe UI", 8),
    bg=COLOR_FONDO,
    fg=COLOR_SECUNDARIO
).pack(pady=(5, 8))


# ==========================================
# INICIAR
# ==========================================

animacion_puntos = itertools.cycle([".", "..", "..."])

# Esperar a que Windows termine de crear la ventana
ventana.after(300, personalizar_barra_windows)

ventana.mainloop()
