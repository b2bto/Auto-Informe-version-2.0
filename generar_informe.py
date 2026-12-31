# LIBRERÍAS

# Librerías estándar del sistema
import os  # Para manejar rutas y archivos
import sys  # Para saber cómo se ejecuta el programa (exe o .py)
import copy  # Para clonar objetos (en este caso diapositivas)
import time  # Para pausas del sistema
from datetime import datetime, timedelta  # Manejo de fechas y tiempos
import re
import json
import pythoncom

# Librerías externas
import pyperclip  # Para leer texto copiado (portapapeles, ej: WhatsApp)
import win32com.client  # Para controlar PowerPoint desde Python (exportar PDF)
from PIL import Image, ImageEnhance, ImageOps, ImageFilter  # Para procesar y mejorar imágenes
from openpyxl import load_workbook, Workbook  # Para leer y crear archivos Excel

# Librerías de PowerPoint
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE

# ERRORES PERSONALIZADOS DEL INFORME

class InformeError(Exception):
    """Error controlado durante la generación del informe."""
    pass

# RUTA BASE DEL PROGRAMA

# Aquí detecto desde dónde se está ejecutando el programa
# Si está compilado (exe), toma la ruta del ejecutable
# Si no, toma la ruta del archivo .py
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Rutas principales de archivos
RUTA_EXCEL = os.path.join(BASE_DIR, "incidentes_mes.xlsx")
RUTA_CONFIGURACION = os.path.join(BASE_DIR, "configuracion.json")
RUTA_PLANTILLA_8AM = os.path.join(BASE_DIR,"plantilla-8am.pptx")
RUTA_PLANTILLA_2PM = os.path.join(BASE_DIR,"plantilla-2pm.pptx")
RUTA_PLANTILLA_8PM = os.path.join(BASE_DIR,"plantilla-8pm.pptx")

# Rutas donde están las imágenes según turno
CARPETA_IMG_8AM = os.path.join(BASE_DIR,"ImagenesInforme","IMG-8AM")
CARPETA_IMG_2PM = os.path.join(BASE_DIR,"ImagenesInforme","IMG-2PM")
CARPETA_IMG_8PM = os.path.join(BASE_DIR,"ImagenesInforme","IMG-8PM")

# Carpeta donde se guardan los resultados finales
CARPETA_SALIDA = os.path.join(BASE_DIR,"salida")

# Lista de agencias que deberían aparecer sí o sí
AGENCIAS_ESPERADAS = [
    "SUR",
    "CRUE",
    "MOVILIDAD",
    "BOMBEROS",
    "MEBOG",
    "IDIGER"
]

# MESES

# Diccionario para convertir número de mes a texto
MESES = {
    1:"enero",2:"febrero",3:"marzo",4:"abril",
    5:"mayo",6:"junio",7:"julio",8:"agosto",
    9:"septiembre",10:"octubre",11:"noviembre",12:"diciembre"
}

# ESTRUCTURA DEL EXCEL

HOJAS_EXCEL = {
    "Incidentes": [
        "Codigo",
        "Agencia",
        "Tipo",
        "Fecha",
        "Caso", 
        "Plataforma"
    ],

    "Novedades": [
        "Hora",
        "Agencia",
        "Novedad",
        "Estado"
    ],

    "EstadoGeneral": [
        "TotalAlertas",
        "PorcentajeAutomaticas",
        "InvestigacionesManuales",
        "Critico",
        "Alto",
        "Medio",
        "Bajo",
        "Amenaza",
        "Estacion",
        "Recomendacion"
    ]
}

# VALORES POR DEFECTO

RECOMENDACION_DEFAULT = (
    "Se recomienda reforzar los controles asociados a la plataforma "
    "PremierOne mediante el monitoreo continuo de eventos, la revisión "
    "periódica de los avisos de seguridad (Security Advisories) y la "
    "aplicación de buenas prácticas por parte de los usuarios, "
    "garantizando la resiliencia operativa y el cumplimiento de los "
    "lineamientos de seguridad de la operación del NUSE."
)

ESTADO_GENERAL_DEFAULT = [
    0,                  # TotalAlertas
    0,                  # PorcentajeAutomaticas
    0,                  # InvestigacionesManuales
    0,                  # Critico
    0,                  # Alto
    0,                  # Medio
    0,                  # Bajo
    "",                 # Amenaza
    "",                 # Estacion
    RECOMENDACION_DEFAULT
]


# TEXTO AUTOMÁTICO DE CONTINUIDAD SEGÚN EL TURNO

def obtener_continuidad_default(turno):

    mensajes = {
        "08_AM": (
            "Horario 19:50 – 07:50 h: La herramienta no registró "
            "ninguna novedad ni incidencia en el servicio."
        ),

        "02_PM": (
            "Horario 07:50 – 13:50 h: La herramienta no registró "
            "ninguna novedad ni incidencia en el servicio."
        ),

        "08_PM": (
            "Horario 13:50 – 19:50 h: La herramienta no registró "
            "ninguna novedad ni incidencia en el servicio."
        )
    }

    return mensajes.get(turno, mensajes["08_AM"])

# Índice original de Novedades antes de insertar las dos páginas.
# Se mantiene en 26 porque Python empieza a contar desde cero.
INDICE_NOVEDADES = 26

DIAPOSITIVAS_CONTINUIDAD = 2

# Novedades pasa a tener numeración 18.
BASE_TITULO_NOVEDADES = 18

# CONFIGURACIÓN DE DIAPOSITIVAS
# La plantilla original nunca se modifica. La exclusión se aplica
# únicamente a la copia que se genera para cada informe.

CONFIGURACION_DIAPOSITIVAS_DEFAULT = {
    "general": ["D25"]
}


def cargar_configuracion_diapositivas():
    if not os.path.exists(RUTA_CONFIGURACION):
        return copy.deepcopy(CONFIGURACION_DIAPOSITIVAS_DEFAULT)

    try:
        with open(RUTA_CONFIGURACION, "r", encoding="utf-8") as archivo:
            configuracion = json.load(archivo)

        configuracion.setdefault("general", ["D25"])

        # Compatibilidad con configuraciones anteriores:
        # desde esta versión las exclusiones son siempre globales.
        # Se ignoran las antiguas listas individuales por turno.
        return {"general": list(configuracion.get("general", ["D25"]))}

    except Exception as e:
        raise InformeError(
            f"No se pudo leer configuracion.json. Detalle: {e}"
        ) from e


def guardar_configuracion_diapositivas(configuracion):
    try:
        # Guardar únicamente la configuración general para los tres turnos.
        configuracion = {"general": list(configuracion.get("general", []))}
        temporal = RUTA_CONFIGURACION + ".tmp"

        with open(temporal, "w", encoding="utf-8") as archivo:
            json.dump(configuracion, archivo, ensure_ascii=False, indent=4)

        os.replace(temporal, RUTA_CONFIGURACION)

    except Exception as e:
        raise InformeError(
            f"No se pudo guardar configuracion.json. Detalle: {e}"
        ) from e


def obtener_catalogo_diapositivas():
    rutas = [
        RUTA_PLANTILLA_8AM,
        RUTA_PLANTILLA_2PM,
        RUTA_PLANTILLA_8PM
    ]

    catalogo = {}

    for ruta in rutas:
        if not os.path.exists(ruta):
            continue

        try:
            presentacion = Presentation(ruta)
        except Exception as e:
            raise InformeError(
                f"No se pudo leer la plantilla {os.path.basename(ruta)}: {e}"
            ) from e

        layouts_usados = {
            slide.slide_layout.name for slide in presentacion.slides
        }

        for layout in presentacion.slide_layouts:
            if layout.name not in layouts_usados or layout.name == "D2":
                continue

            fuentes_shapes = [layout.shapes]

            for grupo_shapes in fuentes_shapes:
                for shape in grupo_shapes:
                    if not shape.has_text_frame:
                        continue

                    for parrafo in shape.text_frame.paragraphs:
                        coincidencia = re.match(
                            r"^\s*(\d+)\.\s*(.+?)\s*$",
                            parrafo.text
                        )

                        if coincidencia:
                            numero = int(coincidencia.group(1))
                            titulo = coincidencia.group(2).strip()

                            catalogo[layout.name] = {
                                "layout": layout.name,
                                "numero": numero,
                                "titulo": titulo
                            }
                            break

                    if layout.name in catalogo:
                        break

                if layout.name in catalogo:
                    break

    # Novedades (D28) puede tener su título dibujado en el patrón.
    # En ese caso se incorpora al catálogo por el nombre del diseño.
    if "D28" not in catalogo:
        for ruta in rutas:
            if not os.path.exists(ruta):
                continue
            presentacion = Presentation(ruta)
            if "D28" in {slide.slide_layout.name for slide in presentacion.slides}:
                catalogo["D28"] = {
                    "layout": "D28",
                    "numero": BASE_TITULO_NOVEDADES,
                    "titulo": "Novedades"
                }
                break

    # Compatibilidad con la exclusión que ya existía en el programa.
    # Se muestra aunque el título de D25 esté dibujado en el patrón y no
    # sea legible como texto desde python-pptx.
    if "D25" not in catalogo:
        for ruta in rutas:
            if not os.path.exists(ruta):
                continue
            presentacion = Presentation(ruta)
            if (
                "D25" in {
                    slide.slide_layout.name for slide in presentacion.slides
                }
            ):
                catalogo["D25"] = {
                    "layout": "D25",
                    "numero": 16,
                    "titulo": "Disponibilidad VPN VESTA FW_CUNI"
                }
                break

    return sorted(
        catalogo.values(),
        key=lambda elemento: (elemento["numero"], elemento["layout"])
    )


def obtener_diapositivas_excluir(turno=None, prs=None):
    # La misma selección se aplica a mañana, tarde y noche.
    configuracion = cargar_configuracion_diapositivas()
    exclusiones = configuracion["general"]

    catalogo = obtener_catalogo_diapositivas()

    layouts_presentes = None
    if prs is not None:
        layouts_presentes = {
            slide.slide_layout.name for slide in prs.slides
        }

    return {
        elemento["layout"]: elemento["numero"]
        for elemento in catalogo
        if elemento["layout"] in exclusiones
        and (
            layouts_presentes is None
            or elemento["layout"] in layouts_presentes
        )
    }


# FORMATO CORPORATIVO TEXTO

# Esta función aplica el formato estándar a los textos del PowerPoint
def aplicar_formato(run, size=16, r=126, g=126, b=126):
    run.font.name = "Calibri"  # Tipo de letra
    run.font.size = Pt(size)  # Tamaño
    run.font.color.rgb = RGBColor(r,g,b)  # Color


# CLONAR DIAPOSITIVA (CON POSICIÓN)

# Esta función copia una diapositiva completa y la ubica en una posición específica
def clonar_diapositiva(prs, slide_index, posicion_destino):

    # Obtengo la diapositiva base
    slide = prs.slides[slide_index]
    layout = slide.slide_layout

    # Creo una nueva diapositiva con el mismo layout
    new_slide = prs.slides.add_slide(layout)

    # Copio todos los elementos (shapes) de la diapositiva original
    for shape in slide.shapes:
        el = shape.element
        new_el = copy.deepcopy(el)
        new_slide.shapes._spTree.insert_element_before(new_el, 'p:extLst')

    # Reorganizo la posición de la nueva diapositiva dentro del archivo
    slide_id_list = prs.slides._sldIdLst
    slides = list(slide_id_list)

    slide_id = slides[-1]  # tomo la última (la que acabo de crear)

    slide_id_list.remove(slide_id)
    slide_id_list.insert(posicion_destino, slide_id)

    return new_slide

# BUSCAR DIAPOSITIVA POR SHAPE
def obtener_slide_por_shape(prs, nombre_shape):

    for slide in prs.slides:

        for shape in slide.shapes:

            if shape.name == nombre_shape:
                return slide

    return None


# CALCULAR NUMERACIÓN ACTUAL DE UNA SECCIÓN

def obtener_numero_seccion_actual(numero_original, diapositivas_excluir=None):

    diapositivas_excluir = diapositivas_excluir or {}
    numeros_excluidos = set(diapositivas_excluir.values())

    desplazamiento = sum(
        1 for numero in numeros_excluidos
        if numero < numero_original
    )

    return numero_original - desplazamiento


# CAMBIAR NÚMERO CONSERVANDO EL FORMATO DEL TEXTO

def actualizar_numero_parrafo(parrafo, nuevo_numero):

    coincidencia = re.match(
        r"^(\s*)(\d+)(?=\.\s)",
        parrafo.text
    )

    if not coincidencia:
        return False

    inicio, fin = coincidencia.span(2)

    posicion = 0

    for run in parrafo.runs:

        texto = run.text
        inicio_run = posicion
        fin_run = posicion + len(texto)

        if inicio_run <= inicio and fin <= fin_run:

            inicio_local = inicio - inicio_run
            fin_local = fin - inicio_run

            run.text = (
                texto[:inicio_local]
                + str(nuevo_numero)
                + texto[fin_local:]
            )

            return True

        posicion = fin_run

    raise InformeError(
        "No fue posible actualizar la numeración "
        "sin alterar el formato del párrafo."
    )


# ACTUALIZAR ÍNDICE Y TÍTULOS DEL PATRÓN

def actualizar_indice_y_titulos(prs, diapositivas_excluir=None):

    diapositivas_excluir = diapositivas_excluir or {}
    numeros_excluidos = set(diapositivas_excluir.values())
    novedades_excluidas = (
        "D28" in diapositivas_excluir
        or BASE_TITULO_NOVEDADES in numeros_excluidos
    )

    disenos_indice = [
        layout for layout in prs.slide_layouts
        if layout.name == "D2"
    ]
    if len(disenos_indice) != 1:
        raise InformeError("No se encontró de forma única el diseño D2 del índice.")

    layout_indice = disenos_indice[0]
    shapes_indice = [
        shape for shape in layout_indice.shapes
        if shape.name == "Indice-Txt"
    ]
    if len(shapes_indice) != 1:
        raise InformeError("No se encontró el cuadro de texto Indice-Txt.")

    shape_indice = shapes_indice[0]

    # Quitar secciones excluidas y renumerar las restantes.
    for parrafo in list(shape_indice.text_frame.paragraphs):
        coincidencia = re.match(r"^\s*(\d+)(?=\.\s)", parrafo.text)
        if not coincidencia:
            continue
        numero_original = int(coincidencia.group(1))
        if numero_original in numeros_excluidos:
            parrafo._p.getparent().remove(parrafo._p)
            continue
        numero_nuevo = obtener_numero_seccion_actual(
            numero_original, diapositivas_excluir
        )
        if numero_nuevo != numero_original:
            actualizar_numero_parrafo(parrafo, numero_nuevo)

    # Novedades solo se procesa si está incluida. Si se excluyó, su
    # renglón ya fue retirado y no debe generar un error.
    if not novedades_excluidas:
        parrafo_novedades = None
        for parrafo in shape_indice.text_frame.paragraphs:
            if re.match(r"^\s*\d+\.\s*Novedades\s*$", parrafo.text, re.IGNORECASE):
                parrafo_novedades = parrafo
                break
        if parrafo_novedades is None:
            raise InformeError("No se encontró el renglón Novedades en el índice.")

        total_novedades = sum(
            1 for slide in prs.slides
            if any(shape.name == "titulo-Novedades" for shape in slide.shapes)
        )
        if total_novedades == 0:
            raise InformeError("No se encontraron diapositivas de Novedades.")

        numero_base = int(re.match(r"^\s*(\d+)", parrafo_novedades.text).group(1))
        ultimo_parrafo_xml = parrafo_novedades._p
        for i in range(1, total_novedades):
            nuevo_parrafo = copy.deepcopy(parrafo_novedades._p)
            elementos_texto = nuevo_parrafo.xpath(".//a:t")
            if not elementos_texto:
                raise InformeError("No fue posible copiar el formato del índice.")
            texto_completo = "".join(elemento.text or "" for elemento in elementos_texto)
            coincidencia = re.match(r"^(\s*)(\d+)", texto_completo)
            if not coincidencia:
                raise InformeError("No fue posible numerar una continuación de Novedades.")
            inicio, fin = coincidencia.span(2)
            posicion = 0
            for elemento in elementos_texto:
                texto = elemento.text or ""
                inicio_elemento = posicion
                fin_elemento = posicion + len(texto)
                if inicio_elemento <= inicio and fin <= fin_elemento:
                    inicio_local = inicio - inicio_elemento
                    fin_local = fin - inicio_elemento
                    elemento.text = texto[:inicio_local] + str(numero_base + i) + texto[fin_local:]
                    break
                posicion = fin_elemento
            elementos_texto[-1].text = (elementos_texto[-1].text or "") + " (continuación)"
            ultimo_parrafo_xml.addnext(nuevo_parrafo)
            ultimo_parrafo_xml = nuevo_parrafo
        print(f"Índice de Novedades actualizado: {total_novedades} diapositiva(s).")

    # Actualizar los títulos numéricos de los diseños, pasando siempre
    # el mapa de exclusiones correspondiente al turno actual.
    for layout in prs.slide_layouts:
        if layout.name in diapositivas_excluir:
            continue
        for shape in layout.shapes:
            if not shape.has_text_frame or shape.name == "Indice-Txt":
                continue
            for parrafo in shape.text_frame.paragraphs:
                coincidencia = re.match(r"^\s*(\d+)(?=\.\s)", parrafo.text)
                if not coincidencia:
                    continue
                numero_original = int(coincidencia.group(1))
                numero_nuevo = obtener_numero_seccion_actual(
                    numero_original, diapositivas_excluir
                )
                if numero_nuevo != numero_original:
                    actualizar_numero_parrafo(parrafo, numero_nuevo)

    print("Índice y títulos actualizados correctamente.")


# ELIMINAR DIAPOSITIVAS EXCLUIDAS

def eliminar_diapositivas_excluidas(prs, diapositivas_excluir=None):

    diapositivas_excluir = diapositivas_excluir or {}

    if not diapositivas_excluir:
        print("No hay diapositivas para excluir.")
        return

    indices_eliminar = set()

    # Novedades puede tener varias páginas clonadas con el mismo diseño D28.
    # Se eliminan todas, no se exige que exista una sola.
    novedades_excluidas = (
        "D28" in diapositivas_excluir
        or BASE_TITULO_NOVEDADES in diapositivas_excluir.values()
    )
    if novedades_excluidas:
        for indice, slide in enumerate(prs.slides):
            tiene_titulo_novedades = any(
                shape.name == "titulo-Novedades" for shape in slide.shapes
            )
            if slide.slide_layout.name == "D28" or tiene_titulo_novedades:
                indices_eliminar.add(indice)

    # Las demás secciones deben corresponder a una sola diapositiva.
    for nombre_diseno in diapositivas_excluir:
        if nombre_diseno == "D28":
            continue

        encontradas = [
            i for i, slide in enumerate(prs.slides)
            if slide.slide_layout.name == nombre_diseno
        ]

        if len(encontradas) != 1:
            raise InformeError(
                f"Se esperaba encontrar una sola diapositiva "
                f"con el diseño '{nombre_diseno}', pero se encontraron "
                f"{len(encontradas)}."
            )

        indices_eliminar.add(encontradas[0])

    # Eliminar desde la última posición para no alterar los índices pendientes.
    for indice in sorted(indices_eliminar, reverse=True):
        slide_id = prs.slides._sldIdLst[indice]
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)
        print(f"Diapositiva eliminada: {indice + 1}")

# DETECTAR TURNO AUTOMATICO
# Esta función detecta el turno dependiendo de la hora actual
def obtener_turno():

    ahora = datetime.now()
    hora = ahora.hour
    minuto = ahora.minute

    # Convierto la hora a decimal para comparar mejor
    hora_decimal = hora + minuto/60

    # Defino rangos de turno
    if hora_decimal < 8.5:
        return "08_AM", "00:00", "08:00"

    elif hora_decimal < 14.5:
        return "02_PM", "00:00", "14:00"

    elif hora_decimal < 20.5:
        return "08_PM", "00:00", "20:00"

    else:
        return "08_PM", "00:00", "20:00"


# ACTUALIZAR TEXTO DIAPOSITIVA 1

# Esta función actualiza la fecha y el rango horario en la portada
def actualizar_texto(prs, hora_inicio, hora_fin):

    slide = prs.slides[0]  # primera diapositiva

    ahora = datetime.now()
    dia = f"{ahora.day:02d}"
    mes = MESES[ahora.month].capitalize()
    anno = ahora.year

    # Líneas que se van a mostrar
    linea1 = f"Bogotá D.C. {dia} de {mes} del {anno}"
    linea2 = f"Desde las {hora_inicio} hasta las {hora_fin}"

    for shape in slide.shapes:

        # Busco el cuadro de texto correcto
        if shape.name == "txtFecha" and shape.has_text_frame:

            tf = shape.text_frame
            tf.clear()  # limpio lo que tenga

            # Primera línea (fecha)
            p1 = tf.paragraphs[0]
            p1.text = linea1
            p1.font.name = "Calibri"
            p1.font.size = Pt(24)
            p1.font.color.rgb = RGBColor(255,255,255)
            p1.alignment = PP_ALIGN.CENTER

            # Segunda línea (horario)
            p2 = tf.add_paragraph()
            p2.text = linea2
            p2.font.name = "Calibri"
            p2.font.size = Pt(24)
            p2.font.color.rgb = RGBColor(255,255,255)
            p2.alignment = PP_ALIGN.CENTER




# ACTUALIZAR SUBTÍTULO DIAPOSITIVA 8

def actualizar_subtitulo_diapositiva_8(prs):

    # Obtengo la diapositiva 8
    slide = prs.slides[7]

    # Obtengo el mes y año actuales
    ahora = datetime.now()
    mes = MESES[ahora.month].capitalize()
    anno = ahora.year

    # Construyo el subtítulo completo en una sola línea
    subtitulo = f"PremierOne CAD · Bogotá Colombia · {mes} {anno}"

    # Busco el cuadro de texto por su nombre
    for shape in slide.shapes:

        if shape.name == "T-PremierOneCAD" and shape.has_text_frame:

            tf = shape.text_frame
            tf.clear()

            # Escribo todo el texto en un solo párrafo
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = subtitulo

            # Aplico el formato original
            run.font.name = "Calibri"
            run.font.size = Pt(16)
            run.font.color.rgb = RGBColor(27, 95, 167)

            print(f"Subtítulo actualizado: {subtitulo}")

            return

    print("No se encontró el cuadro T-PremierOneCAD en la diapositiva 8.")


# ACTUALIZAR TEXTO DIAPOSITIVA 16 (solo 8AM)

# Esta función actualiza los textos de la diapositiva 16,
# pero solo aplica para el informe del turno de las 8AM
def actualizar_estadisticas_8am(prs):

    # Accedo directamente a la diapositiva 16 (índice 15 porque empieza en 0)
    slide = prs.slides[15]

    # CALCULAR FECHAS

    # Obtengo la fecha actual
    hoy = datetime.now()

    # Calculo ayer y antier
    ayer = hoy - timedelta(days=1)
    antier = hoy - timedelta(days=2)

    # Formateo las fechas en formato día/mes/año
    fecha_ayer = ayer.strftime("%d/%m/%Y")
    fecha_antier = antier.strftime("%d/%m/%Y")

    # ARMAR TEXTOS

    # Texto para estadísticas de un solo día (ayer)
    txt1 = f"Estadística general de llamadas con corte desde las 00:00 AM hasta las 11:59 PM del {fecha_ayer}"

    # Texto para estadísticas acumuladas (antier + ayer)
    txt2 = f"Estadística total llamadas con corte desde las 00:00 AM hasta las 11:59 PM del {fecha_antier} y {fecha_ayer}"

    # Recorro todos los elementos de la diapositiva
    for shape in slide.shapes:

        # Si encuentro el primer cuadro de texto
        if shape.name == "txt-D16-1" and shape.has_text_frame:

            tf = shape.text_frame
            tf.clear()  # limpio el contenido anterior

            # Configuración del cuadro
            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT

            # Configuro el párrafo
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER

            # Agrego el texto
            run = p.add_run()
            run.text = txt1

            # Aplico formato corporativo
            aplicar_formato(run)

        # Segundo cuadro de texto
        elif shape.name == "txt-D16-2" and shape.has_text_frame:

            tf = shape.text_frame
            tf.clear()

            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT

            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER

            run = p.add_run()
            run.text = txt2

            aplicar_formato(run)

# NORMALIZAR PLATAFORMA
def normalizar_plataforma(valor):

    plataforma = str(valor or "").strip().lower()
    plataforma = plataforma.replace(" ", "").replace("-", "")

    if plataforma == "activeeye":
        return "ActiveEye"

    if plataforma == "sonicwall":
        return "SonicWall"

    # Si está vacío o no corresponde a una plataforma válida
    return ""

# LEER INCIDENTES DESDE EXCEL

def leer_incidentes():

    if not os.path.exists(RUTA_EXCEL):
        return []

    try:
        wb = load_workbook(RUTA_EXCEL, data_only=True)

    except PermissionError as e:
        raise InformeError(
            "No se pudo leer incidentes_mes.xlsx porque está abierto "
            "o bloqueado. Ciérrelo e intente nuevamente."
        ) from e

    except Exception as e:
        raise InformeError(
            f"No se pudo leer el archivo incidentes_mes.xlsx. Detalle: {e}"
        ) from e

    try:

        if "Incidentes" not in wb.sheetnames:
            return []

        ws = wb["Incidentes"]
        incidentes = []

        for row in ws.iter_rows(min_row=2, values_only=True):

            if not row or len(row) < 4:
                continue

            codigo = row[0]
            agencia = row[1]
            tipo = row[2]
            fecha = row[3]
            caso = row[4] if len(row) > 4 else None
            plataforma = row[5] if len(row) > 5 else None

            if not codigo or not agencia or not tipo:
                continue

            # Normalizar y validar plataforma
            plataforma = normalizar_plataforma(plataforma)

            if plataforma not in ("SonicWall", "ActiveEye"):
                continue

            incidentes.append({
                "fecha": fecha,
                "codigo": str(codigo).strip(),
                "agencia": str(agencia).strip().upper(),
                "tipo": str(tipo).strip().lower(),
                "caso": str(caso).strip() if caso is not None else "",
                "plataforma": plataforma
            })

        return incidentes

    finally:
        wb.close()

# FORMATEAR FECHA DE INCIDENTE

def formatear_fecha_incidente(fecha):

    if isinstance(fecha, datetime):
        return fecha.strftime("%d/%m/%Y")

    if hasattr(fecha, "strftime"):
        return fecha.strftime("%d/%m/%Y")

    return str(fecha or "Sin fecha")

# CREAR EXCEL DE INCIDENTES SI NO EXISTE

def crear_excel_incidentes():

    archivo_nuevo = False

    # Abrir o crear Excel

    if os.path.exists(RUTA_EXCEL):

        try:
            wb = load_workbook(RUTA_EXCEL)

        except PermissionError as e:
            raise InformeError(
                "No se pudo acceder al archivo incidentes_mes.xlsx. "
                "Es posible que esté abierto en Excel. "
                "Ciérrelo e intente nuevamente."
            ) from e

    else:
        wb = Workbook()
        archivo_nuevo = True

        # elimina la hoja vacía por defecto
        wb.remove(wb.active)

    # Validar todas las hojas

    for nombre_hoja, encabezados in HOJAS_EXCEL.items():

        # Crear hoja si no existe

        if nombre_hoja not in wb.sheetnames:

            ws = wb.create_sheet(nombre_hoja)
            ws.append(encabezados)

            print(f"✅ Hoja creada: {nombre_hoja}")

            # Datos iniciales de EstadoGeneral
            if nombre_hoja == "EstadoGeneral":
                ws.append(ESTADO_GENERAL_DEFAULT)

            continue

        # Validar encabezados

        ws = wb[nombre_hoja]

        actuales = []

        for celda in ws[1]:
            actuales.append(
                "" if celda.value is None else str(celda.value).strip()
            )

        cambio = False

        for columna, esperado in enumerate(encabezados, start=1):

            if columna > len(actuales):
                ws.cell(row=1, column=columna).value = esperado
                cambio = True

            elif actuales[columna-1] != esperado:
                ws.cell(row=1, column=columna).value = esperado
                cambio = True

        # Si EstadoGeneral quedó solo con encabezados
        if nombre_hoja == "EstadoGeneral" and ws.max_row < 2:

            ws.append(ESTADO_GENERAL_DEFAULT)
            cambio = True

        if cambio:
            print(f"🔧 Encabezados reparados: {nombre_hoja}")

    try:
        wb.save(RUTA_EXCEL)

    except PermissionError as e:
        raise InformeError(
            "No se pudo guardar incidentes_mes.xlsx porque está abierto "
            "o bloqueado por otro proceso. Ciérrelo e intente nuevamente."
        ) from e

    finally:
        wb.close()

    if archivo_nuevo:
        print("✅ Excel creado correctamente.")


# LEER NOVEDADES DESDE EXCEL

def leer_novedades(turno):

    wb = None

    # Si no existe el archivo, retorno vacío
    if not os.path.exists(RUTA_EXCEL):
        return []

    try:

        # Abrir el archivo Excel
        try:
            wb = load_workbook(RUTA_EXCEL, data_only=True)

        except PermissionError as e:
            raise InformeError(
                "No se pudieron leer las novedades porque incidentes_mes.xlsx "
                "está abierto o bloqueado. Ciérrelo e intente nuevamente."
            ) from e

        except Exception as e:
            raise InformeError(
                f"No se pudieron leer las novedades del archivo Excel. Detalle: {e}"
            ) from e

        # Verificar que exista la hoja
        if "Novedades" not in wb.sheetnames:
            return []

        ws = wb["Novedades"]

        novedades = []
        mensaje_continuidad = ""

        # Recorrer los registros desde la fila 2
        for row in ws.iter_rows(min_row=2, values_only=True):

            if not row or len(row) < 4:
                continue

            agencia = row[1]
            novedad = row[2]
            estado = row[3]

            # Ignorar registros incompletos
            if novedad is None or estado is None:
                continue

            # Normalizar valores
            estado = str(estado).strip().upper()
            agencia = str(agencia or "").strip().upper()
            texto = str(novedad).strip()

            # Solo leer registros activos con texto
            if estado != "ACTIVA" or not texto:
                continue

            # Identificar el mensaje de continuidad
            if agencia == "CONTINUIDAD":

                # Guardarlo una sola vez
                if not mensaje_continuidad:
                    mensaje_continuidad = texto

            else:

                # Agregar novedades habituales
                novedades.append(texto)

        # Si no existe continuidad activa, generar el mensaje según el turno
        if not mensaje_continuidad:
            mensaje_continuidad = obtener_continuidad_default(turno)

        # Agregar continuidad al principio de las novedades
        novedades.insert(0, mensaje_continuidad)

        return novedades

    finally:

        # Cerrar el Excel solamente si se abrió correctamente
        if wb is not None:
            wb.close()
def convertir_numero(valor, defecto=0):
    try:
        if valor is None or str(valor).strip() == "":
            return defecto

        numero = float(valor)

        if numero.is_integer():
            return int(numero)

        return numero

    except (ValueError, TypeError):
        return defecto

# LEER ESTADO GENERAL DESDE EXCEL
def leer_estado_general():

    if not os.path.exists(RUTA_EXCEL):
        return None

    wb = None

    try:
        wb = load_workbook(RUTA_EXCEL, data_only=True)

        if "EstadoGeneral" not in wb.sheetnames:
            print("❌ No existe la hoja EstadoGeneral")
            return None

        ws = wb["EstadoGeneral"]

        # Verifica que exista una fila de datos
        if ws.max_row < 2:
            print("❌ La hoja EstadoGeneral no contiene datos.")
            return None

        # Leer encabezados
        encabezados = [
            str(celda.value).strip() if celda.value else ""
            for celda in ws[1]
        ]

        # Leer datos
        valores = [
            celda.value
            for celda in ws[2]
        ]

        datos = dict(zip(encabezados, valores))
        # Convertir los campos numéricos para evitar errores de cálculo
        campos_numericos = [
            "TotalAlertas",
            "PorcentajeAutomaticas",
            "InvestigacionesManuales",
            "Critico",
            "Alto",
            "Medio",
            "Bajo"
        ]

        for campo in campos_numericos:
            datos[campo] = convertir_numero(datos.get(campo))

        # Valores por defecto
        datos["TotalAlertas"] = datos.get("TotalAlertas") or 0
        datos["PorcentajeAutomaticas"] = datos.get("PorcentajeAutomaticas") or 0
        datos["InvestigacionesManuales"] = datos.get("InvestigacionesManuales") or 0
        datos["Critico"] = datos.get("Critico") or 0
        datos["Alto"] = datos.get("Alto") or 0
        datos["Medio"] = datos.get("Medio") or 0
        datos["Bajo"] = datos.get("Bajo") or 0
        datos["Amenaza"] = datos.get("Amenaza") or ""
        datos["Estacion"] = datos.get("Estacion") or ""
        recomendacion = datos.get("Recomendacion") or RECOMENDACION_DEFAULT

        recomendacion = (
            str(recomendacion)
            .replace("_x000B_", "\n")
            .replace("\r\n", "\n")
            .replace("\r", "\n")
        )

        datos["Recomendacion"] = recomendacion

        return datos

    except PermissionError as e:
        raise InformeError(
            "No se pudo leer la hoja EstadoGeneral porque incidentes_mes.xlsx "
            "está abierto o bloqueado. Ciérrelo e intente nuevamente."
        ) from e

    except Exception as e:
        raise InformeError(
            f"No se pudo leer la información de EstadoGeneral. Detalle: {e}"
        ) from e

    finally:
        if wb is not None:
            wb.close()

# CONTAR TIPOS DE INCIDENTES

# Esta función cuenta cuántos incidentes hay por cada tipo (malware, ransomware u otros)
def contar_tipos_incidente(incidentes):

    # Inicializo contadores
    malware = 0
    ransomware = 0
    otros = 0

    # Recorro todos los incidentes
    for inc in incidentes:

        # Normalizo el texto del tipo para evitar errores de comparación
        tipo = inc["tipo"].lower().strip()

        # Clasifico según el contenido del tipo
        if "malware" in tipo:
            malware += 1
        elif "ransomware" in tipo:
            ransomware += 1
        else:
            otros += 1

    # Retorno los tres conteos
    return malware, ransomware, otros

# DETECTAR AGENCIAS AFECTADAS
# Esta función identifica qué agencias están involucradas en los incidentes
def detectar_agencias(incidentes):

    mapa = {
        "SUR": "SUR",
        "CRU": "CRUE",
        "CRUE": "CRUE",
        "CAD": "CAD",
        "ADM": "ADM",
        "MOV": "MOVILIDAD",
        "MOVILIDAD": "MOVILIDAD",
        "BOM": "BOMBEROS",
        "BOMBEROS": "BOMBEROS",
        "MEBOG": "MEBOG",
        "IDIGER": "IDIGER",
    }

    agencias = set()

    for inc in incidentes:
        codigo = str(inc.get("agencia", "")).strip().upper()

        if codigo in mapa:
            agencias.add(mapa[codigo])

    return sorted(agencias)


# FORMATEAR LISTA AGENCIAS

# Esta función arma un texto bonito tipo: A, B y C
def formatear_agencias(lista):

    # Si no hay nada
    if not lista:
        return ""

    # Si solo hay una
    if len(lista) == 1:
        return lista[0]

    # Si hay dos
    if len(lista) == 2:
        return f"{lista[0]} y {lista[1]}"

    # Si hay más de dos
    return ", ".join(lista[:-1]) + f" y {lista[-1]}"


# GENERAR TEXTO INCIDENTES D7
# Esta función construye todo el párrafo de la diapositiva 7
def generar_texto_incidentes():

    # Leer todos los registros
    incidentes = leer_incidentes()

    # Filtrar exclusivamente SonicWall
    incidentes = [
        inc for inc in incidentes
        if inc["plataforma"] == "SonicWall"
    ]

    hoy = datetime.now()
    mes = MESES[hoy.month]
    anno = hoy.year

    fecha_inicio = f"1 de {mes} de {anno}"
    fecha_fin = f"{hoy.day} de {mes} de {anno}"

    # PERÍODO ANALIZADO
    periodo = (
        f"El registro del top de amenazas corresponde al período "
        f"comprendido entre el {fecha_inicio} y el {fecha_fin}."
    )

    # RESUMEN SIN INCIDENTES
    resumen_sin_incidentes = (
        "Durante el período indicado, no se han identificado "
        "incidentes de seguridad asociados a software malicioso "
        "en las plataformas monitoreadas."
    )

    # RECOMENDACIONES SIN INCIDENTES
    recomendaciones = (
        "Es importante reforzar los controles de seguridad "
        "asociados al software malicioso, tales como el monitoreo "
        "periódico de eventos de seguridad, la actualización "
        "continua de las herramientas antivirus, el respaldo de "
        "las soluciones de seguridad y los programas de "
        "concientización dirigidos a los usuarios sobre phishing, "
        "descargas no autorizadas y buenas prácticas de seguridad "
        "de la información."
    )

    # RECOMENDACIONES PARA EL ESCENARIO CON INCIDENTES
    recomendaciones_incidentes = (
        "Reforzar los controles de seguridad asociados al software "
        "malicioso mediante el monitoreo periódico de eventos de "
        "seguridad, la actualización continua de herramientas "
        "antivirus, el respaldo de las soluciones de seguridad "
        "y los programas de concientización a los usuarios sobre "
        "phishing, descargas no autorizadas y buenas prácticas "
        "de seguridad de la información. "
        "Estas medidas permitirán reducir el riesgo de incidentes, "
        "fortalecer la resiliencia operativa y garantizar el "
        "cumplimiento de los lineamientos de seguridad de la operación."
    )

    # CIERRE PARA EL ESCENARIO SIN INCIDENTES
    cierre = (
        "La aplicación de estas medidas permitirá reducir el "
        "riesgo de incidentes, mantener la resiliencia operativa "
        "y garantizar el cumplimiento de los lineamientos "
        "de la operación."
    )

    # SI NO EXISTEN INCIDENTES
    if not incidentes:

        return {
            "periodo": periodo,
            "total": 0,
            "agencias": "",
            "resumen": resumen_sin_incidentes,
            "detalles": [],
            "recomendaciones": recomendaciones,
            "cierre": cierre
        }

    # CONTAR INCIDENTES
    total = len(incidentes)

    malware, ransomware, otros = contar_tipos_incidente(incidentes)

    # DETECTAR AGENCIAS
    agencias = detectar_agencias(incidentes)
    agencias_txt = formatear_agencias(agencias)

    # RESUMIR TIPOS DE INCIDENTES
    tipos = []

    if malware:
        tipos.append(
            f"{malware} evento{'s' if malware != 1 else ''} de malware"
        )

    if ransomware:
        tipos.append(
            f"{ransomware} evento{'s' if ransomware != 1 else ''} de ransomware"
        )

    if otros:
        tipos.append(
            f"{otros} evento{'s' if otros != 1 else ''} de otro tipo"
        )

    tipos_txt = ", ".join(tipos)

    agencias_texto = (
        f"en las agencias {agencias_txt}"
        if len(agencias) > 1
        else f"en la agencia {agencias_txt}"
        if len(agencias) == 1
        else "en las agencias monitoreadas"
    )

    resumen = (
        f"Se identificaron {total} "
        f"incidente{'s' if total != 1 else ''} de seguridad "
        f"{agencias_texto}, correspondientes a {tipos_txt}."
    )

    # DETALLE DE INCIDENTES
    detalles = []

    for inc in incidentes:

        detalles.append({
            "codigo": inc["codigo"],
            "agencia": inc["agencia"],
            "tipo": inc["tipo"].upper(),
            "fecha": formatear_fecha_incidente(inc["fecha"]),
            "caso": inc["caso"]
        })

    return {
        "periodo": periodo,
        "total": total,
        "agencias": agencias_txt,
        "resumen": resumen,
        "detalles": detalles,
        "recomendaciones": recomendaciones_incidentes
    }


# ==========================================
# ACTUALIZAR DIAPOSITIVA 7
# FORMATO VISUAL CORPORATIVO
# ==========================================


def actualizar_diapositiva_7(prs):

    slide = obtener_slide_por_shape(prs, "txt-D7")

    if slide is None:
        print("❌ No se encontró la diapositiva de Incidentes.")
        return
    datos = generar_texto_incidentes()


    # COLORES CORPORATIVOS
    AZUL = RGBColor(27, 95, 167)
    GRIS = RGBColor(126, 126, 126)
    GRIS_OSCURO = RGBColor(75, 75, 75)
    NARANJA = RGBColor(230, 126, 34)

    # TAMAÑO DINÁMICO
    cantidad = datos["total"]

    if cantidad <= 2:
        tamano = 13
    elif cantidad <= 5:
        tamano = 12
    elif cantidad <= 10:
        tamano = 11
    else:
        tamano = 10

    # BUSCAR CUADRO DE TEXTO
    for shape in slide.shapes:

        if shape.name != "txt-D7" or not shape.has_text_frame:
            continue

        tf = shape.text_frame
        tf.clear()

        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        tf.vertical_anchor = MSO_ANCHOR.TOP

        # MÁRGENES INTERNOS
        tf.margin_left = Inches(0.08)
        tf.margin_right = Inches(0.08)
        tf.margin_top = Inches(0.06)
        tf.margin_bottom = Inches(0.06)

        # CONTROL DEL PRIMER PÁRRAFO
        primer_parrafo = True

        def nuevo_parrafo():

            nonlocal primer_parrafo

            if primer_parrafo:
                primer_parrafo = False
                return tf.paragraphs[0]

            return tf.add_paragraph()

        # AGREGAR TÍTULOS
        def agregar_titulo(texto):

            p = nuevo_parrafo()

            p.alignment = PP_ALIGN.LEFT
            p.space_before = Pt(7)
            p.space_after = Pt(3)

            run = p.add_run()
            run.text = texto.upper()

            run.font.name = "Calibri"
            run.font.size = Pt(11)
            run.font.bold = True
            run.font.color.rgb = AZUL

        # AGREGAR TEXTO
        def agregar_texto(texto, negrita=False, color=GRIS):

            p = nuevo_parrafo()

            p.alignment = PP_ALIGN.JUSTIFY
            p.space_before = Pt(0)
            p.space_after = Pt(5)
            p.line_spacing = 1.05

            run = p.add_run()
            run.text = texto

            run.font.name = "Calibri"
            run.font.size = Pt(tamano)
            run.font.bold = negrita
            run.font.color.rgb = color

        # ==================================
        # ESCENARIO 1: SIN INCIDENTES
        # TEXTO CONTINUO SIN SUBTÍTULOS
        # ==================================

        if cantidad == 0:

            agregar_texto(datos["periodo"])
            agregar_texto(datos["resumen"])
            agregar_texto(datos["recomendaciones"])
            agregar_texto(datos["cierre"])

        # ==================================
        # ESCENARIO 2: CON INCIDENTES
        # CONSERVAR SUBTÍTULOS Y DETALLES
        # ==================================

        else:

            # 1. PERÍODO ANALIZADO
            agregar_titulo("Período analizado")
            agregar_texto(datos["periodo"])

            # 2. RESUMEN DE INCIDENTES
            agregar_titulo("Resumen de incidentes")
            agregar_texto(datos["resumen"])

            # 3. DETALLE DE INCIDENTES
            if datos["detalles"]:

                for incidente in datos["detalles"]:

                    p = nuevo_parrafo()

                    p.alignment = PP_ALIGN.LEFT
                    p.space_before = Pt(1)
                    p.space_after = Pt(3)

                    # Código
                    run = p.add_run()
                    run.text = f"• {incidente['codigo']}"

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.bold = True
                    run.font.color.rgb = GRIS_OSCURO

                    # Agencia
                    run = p.add_run()
                    run.text = f"  |  {incidente['agencia']}"

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.color.rgb = GRIS

                    # Tipo
                    run = p.add_run()
                    run.text = f"  |  {incidente['tipo']}"

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.bold = True
                    run.font.color.rgb = NARANJA

                    # Fecha
                    run = p.add_run()
                    run.text = f"  |  {incidente['fecha']}"

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.color.rgb = GRIS

                    # Caso
                    if incidente["caso"]:

                        run = p.add_run()
                        run.text = f"  |  {incidente['caso']}"

                        run.font.name = "Calibri"
                        run.font.size = Pt(tamano)
                        run.font.color.rgb = GRIS

            # 4. RECOMENDACIONES
            agregar_titulo("Recomendaciones de seguridad")
            agregar_texto(datos["recomendaciones"])

        print("✅ Diapositiva 7 actualizada correctamente.")
        return

    print("❌ No se encontró el cuadro de texto txt-D7.")



# GENERAR TEXTO DE ESTADO GENERAL

def generar_texto_estado_general(datos):

    hoy = datetime.now()
    mes = MESES[hoy.month]
    anno = hoy.year

    total_criticidad = (
        datos.get("Bajo", 0)
        + datos.get("Medio", 0)
        + datos.get("Alto", 0)
        + datos.get("Critico", 0)
    )

    # PRIMER PÁRRAFO: RESUMEN GENERAL
    primer_parrafo = (
        f"Durante {mes} de {anno}, con el monitoreo SOC activo, "
        f"se generaron {datos.get('TotalAlertas', 0)} alertas de seguridad, "
        f"de las cuales el {datos.get('PorcentajeAutomaticas', 0)}% fueron "
        f"resueltas de forma automatizada y "
        f"{datos.get('InvestigacionesManuales', 0)} requirieron "
        "investigación manual del equipo SOC."
    )

    
    # SEGUNDO PÁRRAFO: AMENAZAS IDENTIFICADAS

    if total_criticidad == 0:

        segundo_parrafo = (
            "No se identificaron amenazas creíbles en las alertas "
            "evaluadas y no existen alertas activas en ningún nivel "
            "de criticidad."
        )

    else:

        # IDENTIFICAR PRIORIDADES ACTIVAS
        prioridades_detectadas = []

        niveles = [
            ("P1", "Bajo"),
            ("P2", "Medio"),
            ("P3", "Alto"),
            ("P4", "Critico")
        ]

        for prioridad, campo in niveles:

            if datos.get(campo, 0) > 0:
                prioridades_detectadas.append(prioridad)

        # UNIR PRIORIDADES CON "Y"
        if len(prioridades_detectadas) > 1:
            prioridades_txt = (
                ", ".join(prioridades_detectadas[:-1])
                + " y "
                + prioridades_detectadas[-1]
            )
        else:
            prioridades_txt = prioridades_detectadas[0]

        amenaza = str(datos.get("Amenaza") or "").strip()

        if amenaza:

            segundo_parrafo = (
                f"Durante el período evaluado se identificaron eventos "
                f"relacionados con {amenaza.lower()} "
                f"({prioridades_txt}), cuya clasificación según "
                "los niveles de criticidad fue la siguiente:"
            )

        else:

            segundo_parrafo = (
                f"Durante el período evaluado se identificaron alertas "
                f"activas ({prioridades_txt}), cuya clasificación según "
                "los niveles de criticidad fue la siguiente:"
            )

    # RESUMEN DINÁMICO DE PRIORIDADES P1-P4
    prioridades = []

    niveles = [
        ("P1 – Low", "Bajo"),
        ("P2 – Medium", "Medio"),
        ("P3 – High", "Alto"),
        ("P4 – Critical", "Critico")
    ]

    for prioridad, campo in niveles:

        cantidad = datos.get(campo, 0)

        if cantidad > 0:
            prioridades.append(f"{prioridad} ({cantidad})")

    resumen_prioridades = " | ".join(prioridades)

    # RECOMENDACIÓN
    recomendacion = str(datos.get("Recomendacion") or "").strip()

    # LEYENDA DE PRIORIDADES
    leyenda_prioridades = (
        "P1 – Low (Bajo) | P2 – Medium (Medio) | "
        "P3 – High (Alto) | P4 – Critical (Crítico)"
    )

    # CONSTRUIR LOS CINCO BLOQUES DEL INFORME
    texto = [
        primer_parrafo,
        segundo_parrafo,
        resumen_prioridades,
        recomendacion,
        leyenda_prioridades
    ]

    # Eliminar bloques vacíos
    texto = [linea for linea in texto if linea]

    return texto

# ACTUALIZAR DIAPOSITIVA 7-1

def actualizar_estado_general(prs):

    slide = obtener_slide_por_shape(prs, "txt-D7-1")

    if slide is None:
        print("❌ No se encontró la diapositiva Estado General.")
        return

    # LEER ESTADO GENERAL
    datos = leer_estado_general()

    if datos is None:
        raise InformeError(
            "No fue posible leer la hoja EstadoGeneral. "
            "Verifique que tenga información en el Excel."
        )

    # LEER INCIDENTES
    incidentes = leer_incidentes()

    # FILTRAR EXCLUSIVAMENTE ACTIVEEYE
    incidentes_activeeye = [
        inc for inc in incidentes
        if inc["plataforma"] == "ActiveEye"
    ]

    # GENERAR TEXTO
    texto = generar_texto_estado_general(
        datos
    )

    # CALCULAR TAMAÑO DE LETRA
    total_criticidad = (
        datos.get("Bajo", 0)
        + datos.get("Medio", 0)
        + datos.get("Alto", 0)
        + datos.get("Critico", 0)
    )

    tamano = 13 if total_criticidad == 0 else 12

    if len(incidentes_activeeye) > 2:
        tamano -= 1

    if len(incidentes_activeeye) > 5:
        tamano -= 1

    if len(incidentes_activeeye) > 10:
        tamano -= 1

    tamano = max(tamano, 9)

    # BUSCAR CUADRO DE TEXTO
    for shape in slide.shapes:

        if shape.name == "txt-D7-1" and shape.has_text_frame:

            tf = shape.text_frame
            tf.clear()

            tf.word_wrap = True
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.vertical_anchor = MSO_ANCHOR.TOP

            for i, linea in enumerate(texto):

                if i == 0:
                    p = tf.paragraphs[0]
                else:
                    p = tf.add_paragraph()

                p.space_before = Pt(0)

                # TÍTULO DE INCIDENTES
                if linea.startswith("Incidentes registrados:"):

                    p.space_after = Pt(3)
                    p.alignment = PP_ALIGN.LEFT

                    run = p.add_run()
                    run.text = linea

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(89, 89, 89)

                # DETALLE DE INCIDENTES: FORMATO TIPO SONICWALL
                elif linea.startswith("•"):

                    p.space_after = Pt(3)
                    p.alignment = PP_ALIGN.LEFT

                    # Separar los datos del incidente
                    partes = linea.lstrip("• ").split(" | ")

                    for indice, dato in enumerate(partes):

                        run = p.add_run()

                        if indice > 0:
                            run.text = "  |  "

                            aplicar_formato(run, size=tamano)

                            run = p.add_run()

                        run.text = dato

                        aplicar_formato(run, size=tamano)

                        # CÓDIGO: NEGRITA
                        if indice == 0:
                            run.font.bold = True

                        # AGENCIA: GRIS
                        elif indice == 1:
                            run.font.color.rgb = RGBColor(150, 150, 150)

                        # TIPO: NARANJA Y NEGRITA
                        elif indice == 2:
                            run.font.bold = True
                            run.font.color.rgb = RGBColor(237, 125, 49)

                        # FECHA Y CASO: GRIS
                        elif indice in (3, 4):
                            run.font.color.rgb = RGBColor(150, 150, 150)

                        # PRIORIDAD: NEGRITA
                        elif indice == 5:
                            run.font.bold = True
                            run.font.color.rgb = RGBColor(89, 89, 89)

                # RESALTAR RESUMEN DINÁMICO DE PRIORIDADES P1-P4
                elif linea.startswith(("P1", "P2", "P3", "P4")) and " (" in linea:

                    p.space_before = Pt(4)
                    p.space_after = Pt(8)
                    p.alignment = PP_ALIGN.LEFT

                    run = p.add_run()
                    run.text = linea

                    run.font.name = "Calibri"
                    run.font.size = Pt(tamano)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(105, 105, 105)

                # CLASIFICACIÓN DE ALERTAS Y LEYENDA P1-P4
                elif linea.startswith(("P1", "Bajo", "Medio", "Alto", "Crítico")):

                    # Dejar espacio después de los niveles de criticidad
                    if linea.startswith("Bajo:"):
                        p.space_after = Pt(12)
                    else:
                        p.space_after = Pt(3)

                    p.alignment = PP_ALIGN.LEFT

                    run = p.add_run()
                    run.text = linea

                    aplicar_formato(run, size=tamano)

                # PÁRRAFOS GENERALES
                else:

                    p.space_after = Pt(6)
                    p.alignment = PP_ALIGN.JUSTIFY

                    run = p.add_run()
                    run.text = linea.replace("\n", "\v")

                    aplicar_formato(run, size=tamano)

            print("✅ Estado General actualizado correctamente.")
            print(
                "Incidentes ActiveEye:",
                len(incidentes_activeeye)
            )

            return

    print("❌ No se encontró el cuadro de texto txt-D7-1.")




# ACTUALIZAR TITULO NOVEDADES
def actualizar_titulo_novedades(slide, numero):

    # Buscar el título original en el layout D28
    titulo_original = None

    for shape in slide.slide_layout.shapes:
        if shape.name == "15-Novedades":
            titulo_original = shape
            break

    if titulo_original is None:
        print("❌ No se encontró el título original del layout D28.")
        return

    # Quitar el texto heredado del layout.
    # Los títulos se crearán individualmente en cada diapositiva.
    titulo_original.text_frame.clear()

    # Buscar el título independiente de la diapositiva
    titulo = None

    for shape in slide.shapes:
        if shape.name == "titulo-Novedades":
            titulo = shape
            break

    # Crear el cuadro de texto si no existe
    if titulo is None:
        titulo = slide.shapes.add_textbox(
            titulo_original.left,
            titulo_original.top,
            titulo_original.width,
            titulo_original.height
        )
        titulo.name = "titulo-Novedades"

    # Escribir el título correspondiente
    tf = titulo.text_frame
    tf.clear()

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    run = p.add_run()
    run.text = f"{numero}. Novedades"

    # Formato del título
    run.font.name = "Calibri"
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = RGBColor(27, 95, 167)

# CALCULAR TAMAÑO DINÁMICO TEXTO

def calcular_tamano_bloque(novedades):

    total = sum(len(n) for n in novedades)

    if total < 300:
        return 18
    elif total < 600:
        return 16
    elif total < 900:
        return 14
    else:
        return 12
    

# ACTUALIZAR DIAPOSITIVA NOVEDADES
def actualizar_diapositiva_26(prs, turno, diapositivas_excluir=None):

    # Novedades ahora está después de las dos páginas nuevas.
    slide_index = INDICE_NOVEDADES + DIAPOSITIVAS_CONTINUIDAD
    
    # Validación: verifica que exista la diapositiva.
    if len(prs.slides) <= slide_index:
        print("❌ La plantilla no tiene suficientes diapositivas.")
        return

    # OBTENER NOVEDADES DESDE EXCEL

    novedades = leer_novedades(turno)

    # Si no hay novedades operativas, colocar mensaje predeterminado.
    if not novedades:
        novedades = [
            "Durante el periodo del informe no se registran novedades relevantes en la operación."
        ]

    MAX_POR_SLIDE = 4
    BASE_TITULO = obtener_numero_seccion_actual(
        BASE_TITULO_NOVEDADES, diapositivas_excluir
    )

    # Divido las novedades en bloques de máximo 4.
    bloques = [
        novedades[i:i + MAX_POR_SLIDE]
        for i in range(0, len(novedades), MAX_POR_SLIDE)
    ]

    tamano = calcular_tamano_bloque(novedades)

    for i, bloque in enumerate(bloques):

        # CREAR / OBTENER DIAPOSITIVA

        if i == 0:

            # Utiliza la diapositiva D28 original.
            slide = prs.slides[slide_index]

        else:

            # Inserta las diapositivas adicionales antes de la última.
            posicion = len(prs.slides) - 2

            slide = clonar_diapositiva(
                prs,
                slide_index,
                posicion
            )

        # RENOMBRAR SHAPES

        for shp in slide.shapes:

            if shp.name == "txt-D28":
                shp.name = f"txt-D{28 + i}"

            elif shp.name == "titulo-D28":
                shp.name = f"titulo-D{28 + i}"

        # ACTUALIZAR TÍTULO

        actualizar_titulo_novedades(
            slide,
            BASE_TITULO + i
        )

        # ESCRIBIR NOVEDADES

        nombre_shape = f"txt-D{28 + i}"

        encontro_texto = False

        for shape in slide.shapes:

            if shape.name == nombre_shape and shape.has_text_frame:
                encontro_texto = True

                tf = shape.text_frame
                tf.clear()

                tf.word_wrap = True
                tf.auto_size = MSO_AUTO_SIZE.NONE
                tf.vertical_anchor = MSO_ANCHOR.TOP

                primera_linea = True

                for novedad in bloque:

                    lineas = novedad.split("\n")

                    for num_linea, linea in enumerate(lineas):

                        if primera_linea:
                            p = tf.paragraphs[0]
                            primera_linea = False
                        else:
                            p = tf.add_paragraph()

                        p.alignment = PP_ALIGN.LEFT

                        if num_linea == len(lineas) - 1:
                            p.space_after = Pt(10)
                        else:
                            p.space_after = Pt(0)

                        run = p.add_run()

                        if num_linea == 0:
                            run.text = f"• {linea}"
                        else:
                            run.text = linea

                        run.font.name = "Calibri"
                        run.font.size = Pt(tamano)
                        run.font.color.rgb = RGBColor(156, 156, 156)

                break

        # Verificar si se encontró el cuadro de texto
        if not encontro_texto:
            print(f"❌ No se encontró el cuadro de texto: {nombre_shape}")

# FORMATEAR NOMBRES
def formatear_nombre(nombre):

    if not nombre:
        return ""

    nombre = str(nombre)

    # Normaliza espacios especiales (WhatsApp)
    nombre = nombre.replace("\xa0", " ")

    # Elimina cualquier cantidad de :, ., -, > al inicio
    nombre = re.sub(r'^[\s:.\-<>]+', '', nombre)

    # Elimina espacios repetidos
    nombre = " ".join(nombre.split())

    partes = [p.capitalize() for p in nombre.lower().split()]

    return " ".join(partes)

def normalizar_agencia(texto):

    if not texto:
        return ""

    texto = str(texto).upper()

    texto = texto.replace("\xa0", " ")

    texto = re.sub(r'^[^A-ZÁÉÍÓÚÑ]+', '', texto)

    texto = re.sub(r'[^A-ZÁÉÍÓÚÑ ]', '', texto)

    texto = " ".join(texto.split())

    return texto

# EXTRAER AGENCIA
def extraer_agencia(linea):

    m = re.search(
        r"UBICACI[ÓO]N\s*:*\s*:*\s*(.+?)\s*$",
        linea,
        re.IGNORECASE
    )

    if not m:
        return None

    return normalizar_agencia(m.group(1))


# EXTRAER JEFE
def extraer_jefe(linea):

    linea = linea.strip()

    m = re.search(r"JEFE\s+DE\s+SALA\s*:*\s*:*\s*(.+?)\s*$", linea, re.I)

    if m:
        return formatear_nombre(m.group(1))

    return None


# EXTRAER FORMATO CORTO
def extraer_formato_corto(linea):

    linea = linea.strip()

    patrones = [
        r"^(.+?)\s*-->\s*:*\s*(.+)$",
        r"^(.+?)\s*-\s*(.+)$",
        r"^(.+?)\s*:+\s*:*\s*(.+)$",
    ]

    for patron in patrones:

        m = re.match(patron, linea)

        if m:

            agencia = normalizar_agencia(m.group(1))
            nombre = formatear_nombre(m.group(2))

            return agencia, nombre

    return None, None


# EXTRAER NOMBRES WHATSAPP
def obtener_disponibles_portapapeles():

    disponibles = {}

    texto = pyperclip.paste()
    lineas = texto.splitlines()

    agencia = None

    for linea in lineas:

        linea = linea.strip()

        if not linea:
            continue

        # UBICACIÓN
        ag = extraer_agencia(linea)

        if ag:
            agencia = ag
            continue

        # JEFE DE SALA
        jefe = extraer_jefe(linea)

        if jefe:

            if agencia:
                disponibles[agencia] = jefe

            agencia = None
            continue

        # FORMATO CORTO
        ag, jefe = extraer_formato_corto(linea)

        if ag and jefe:
            disponibles[ag] = jefe

    return disponibles




# ==============================
# AJUSTAR Y MEJORAR IMAGEN (PRO)
# ==============================

def ajustar_imagen_con_margen(ruta, marco, color_fondo=(255, 255, 255)):
    try:
        # Calidad de procesamiento.
        DPI = 300
        MAX_PIX = 5000

        EMU_POR_PULGADA = 914400

        # Obtengo las dimensiones reales del marco de PowerPoint.
        marco_w = int(marco.width)
        marco_h = int(marco.height)

        # Convierto las dimensiones del marco a píxeles.
        ancho_pulgadas = marco_w / EMU_POR_PULGADA
        alto_pulgadas = marco_h / EMU_POR_PULGADA

        ancho_px = max(1, round(ancho_pulgadas * DPI))
        alto_px = max(1, round(alto_pulgadas * DPI))

        # Limito el tamaño máximo sin alterar las proporciones.
        escala_maxima = min(
            1,
            MAX_PIX / max(ancho_px, alto_px)
        )

        ancho_px = max(1, round(ancho_px * escala_maxima))
        alto_px = max(1, round(alto_px * escala_maxima))

        with Image.open(ruta) as img_original:

            # Corrijo la orientación de la imagen si es necesario.
            img = ImageOps.exif_transpose(img_original)

            # Conservo la imagen original sin alterar sus colores.
            if img.mode == "RGBA":
                fondo_original = Image.new(
                    "RGBA",
                    img.size,
                    color_fondo + (255,)
                )
                fondo_original.alpha_composite(img)
                img = fondo_original.convert("RGB")
            else:
                img = img.convert("RGB")

            # Ajusto la imagen sin recortar ninguna parte.
            # Se conserva su proporción original.
            img = ImageOps.contain(
                img,
                (ancho_px, alto_px),
                method=Image.Resampling.LANCZOS
            )

            # Mejoro ligeramente el contraste para destacar los detalles.
            img = ImageEnhance.Contrast(img).enhance(1.03)

            # Aplico una máscara de enfoque para definir textos,
            # bordes, indicadores y elementos pequeños.
            img = img.filter(
                ImageFilter.UnsharpMask(
                    radius=1.2,
                    percent=120,
                    threshold=3
                )
            )

            # Refuerzo moderadamente la nitidez general.
            img = ImageEnhance.Sharpness(img).enhance(1.15)

            # Creo un fondo transparente del tamaño exacto del marco.
            fondo = Image.new(
                "RGBA",
                (ancho_px, alto_px),
                (0, 0, 0, 0)
            )

            # Alineo las imágenes de VERINT con el subtítulo.
            if marco.name in ("imgMarco-D17-1", "imgMarco-D17-2"):
                pos_x = 0
            else:
                # Las demás imágenes conservan su centrado horizontal.
                pos_x = (ancho_px - img.width) // 2

            # Mantengo el centrado vertical.
            pos_y = (alto_px - img.height) // 2

            # Inserto la captura sobre el fondo transparente.
            fondo.paste(img, (pos_x, pos_y))

            # Guardo la imagen procesada.
            nombre_base = os.path.splitext(
                os.path.basename(ruta)
            )[0]

            ruta_temp = os.path.join(
                os.path.dirname(ruta),
                f"{nombre_base}_PRO.png"
            )

            fondo.save(
                ruta_temp,
                format="PNG",
                dpi=(DPI, DPI),
                optimize=True
            )

        # Devuelvo la imagen con la posición y dimensiones del marco.
        return (
            ruta_temp,
            marco.left,
            marco.top,
            marco.width,
            marco.height
        )

    except Exception as e:
        print(f"❌ Error procesando imagen {ruta}: {e}")

        return (
            ruta,
            marco.left,
            marco.top,
            marco.width,
            marco.height
        )
    

# PROCESAR IMAGENES (OPT + PRO)
def procesar_imagenes(prs, CARPETA_IMAGENES):

    if not os.path.exists(CARPETA_IMAGENES):
        print("⚠ Carpeta de imágenes no encontrada:", CARPETA_IMAGENES)
        return 0

    total = 0
    extensiones = (".png", ".jpg", ".jpeg")

    for archivo in os.listdir(CARPETA_IMAGENES):

        nombre = archivo.lower()

        # Ignora imágenes temporales y versiones OPT
        if nombre.endswith(("_pro.png", "_opt.png")):
            continue

        if not nombre.endswith(extensiones):
            continue

        if "-d" not in nombre:
            continue

        ruta_original = os.path.join(CARPETA_IMAGENES, archivo)

        # Busca primero la versión OPT
        nombre_base = os.path.splitext(archivo)[0]
        ruta_opt = os.path.join(
            CARPETA_IMAGENES,
            f"{nombre_base}_opt.png"
        )

        # Utiliza OPT si existe; de lo contrario, la original
        if os.path.exists(ruta_opt):
            ruta = ruta_opt
            print("Procesando imagen optimizada:", os.path.basename(ruta))
        else:
            ruta = ruta_original
            print("Procesando imagen original:", archivo)

        # Extrae el código de la diapositiva
        nombre_sin_ext = archivo

        while nombre_sin_ext.lower().endswith(extensiones):
            nombre_sin_ext = os.path.splitext(nombre_sin_ext)[0]

        codigo = nombre_sin_ext.lower().split("-d", 1)[1].upper()
        codigo = f"D{codigo}"

        nombre_marco = f"imgMarco-{codigo}"
        marco_encontrado = False

        for slide in prs.slides:

            if marco_encontrado:
                break

            for shape in slide.shapes:

                if shape.name.upper() == nombre_marco.upper():
                    marco_encontrado = True

                    # Elimina la imagen anterior si existe
                    for s in list(slide.shapes):
                        if s.name == f"imgAuto-{codigo}":
                            slide.shapes._spTree.remove(s._element)

                    # Genera la versión PRO a partir de OPT
                    ruta_temp, left, top, new_w, new_h = ajustar_imagen_con_margen(
                        ruta,
                        shape,
                        color_fondo=(255, 255, 255)
                    )

                    # Inserta la imagen PRO en PowerPoint
                    pic = slide.shapes.add_picture(
                        ruta_temp,
                        left,
                        top,
                        width=new_w,
                        height=new_h
                    )

                    pic.name = f"imgAuto-{codigo}"
                    if nombre_base == "Img-D7":
                        pic.name = "imagen-D7"
                    elif nombre_base == "Img-D7-1":
                        pic.name = "imagen-D7-1"

                    total += 1

                    print("Imagen insertada:", archivo)

                    break

        if not marco_encontrado:
            print("⚠ No se encontró marco para:", archivo)

    return total




# LIMPIAR IMAGENES TEMPORALES
def limpiar_imagenes_temporales(carpeta):

    if not os.path.exists(carpeta):
        return

    for archivo in os.listdir(carpeta):

        if archivo.endswith("_PRO.png"):

            ruta = os.path.join(carpeta, archivo)

            try:
                os.remove(ruta)
                print("🧹 Eliminado:", archivo)
            except Exception as e:
                print(f"⚠ No se pudo eliminar {archivo}: {e}")


# LIMPIAR RANGO
def limpiar_rango(nombre):

    if not nombre:
        return ""

    nombre = str(nombre).lower()

    # Elimina signos de puntuación
    nombre = re.sub(r"[.,:;]", " ", nombre)


    # Elimina espacios repetidos
    nombre = " ".join(nombre.split())

    rangos = {
        "mayor", "my","m.y",
        "teniente", "tn", "tte","t", "te",
        "capitan", "cap", "cpt",
        "coronel", "cr", "cor",
        "subteniente", "st", "si",
        "sargento", "sg", "sgto", "sgt",
        "intendente", "int", "it",
        "patrullero", "pt",
        "cabo", "Cbo", "cbo",
        "oficial", "of",
        "doctor", "doct", "dr"
    }

    partes = [p for p in nombre.split() if p not in rangos]

    return " ".join(partes).title()

# INSERTAR NOMBRES
def insertar_nombres(prs, disponibles):

    # Selecciona la diapositiva 3 (índice 2)
    slide = prs.slides[2]

    # Recorre todos los elementos (shapes) de la diapositiva
    for shape in slide.shapes:

        # Obtiene el nombre del shape (se usa como identificador de agencia)
        agencia = normalizar_agencia(shape.name)

        # Verifica que el shape corresponda a una agencia esperada y tenga texto
        if agencia in AGENCIAS_ESPERADAS and shape.has_text_frame:

            # Si hay nombre disponible para esa agencia
            if agencia in disponibles:
                # Limpia el rango (ej: Mayor, Teniente, etc.)
                nombre = limpiar_rango(disponibles[agencia])
            else:
                # Si no hay datos, coloca texto por defecto
                nombre = "Sin reporte"

            # Accede al cuadro de texto del shape
            tf = shape.text_frame
            tf.clear()  # Limpia contenido anterior

            # Toma el primer párrafo
            p = tf.paragraphs[0]

            # Agrega un nuevo texto (run)
            run = p.add_run()
            run.text = f"{agencia}: {nombre}"

            # Aplica formato corporativo (fuente, tamaño, color)
            aplicar_formato(run)

            # Evita salto automático de línea
            tf.word_wrap = False

            # Ajusta el ancho del cuadro de texto
            shape.width = Inches(4.5)

# EXPORTAR A PDF

def exportar_pdf(ruta_pptx, ruta_pdf):

    powerpoint = None
    presentation = None
    com_inicializado = False

    try:

        # Inicializar COM en el hilo actual
        pythoncom.CoInitialize()
        com_inicializado = True

        print("Iniciando PowerPoint mediante COM...")

        # Abrir PowerPoint
        powerpoint = win32com.client.DispatchEx(
            "PowerPoint.Application"
        )

        print("PowerPoint iniciado correctamente.")

        # Minimizo la ventana de PowerPoint mientras se genera el PDF.
        try:
            powerpoint.WindowState = 2
        except Exception:
            pass

        # Abrir la presentación usando argumentos posicionales
        presentation = powerpoint.Presentations.Open(
            os.path.abspath(ruta_pptx),
            False,
            False,
            False
        )

        print("Presentación abierta correctamente.")

        # ==========================================
        # AJUSTES VISUALES D7 (SOLO SI LAS DIAPOSITIVAS EXISTEN)
        # ==========================================

        # D7 puede haber sido excluida desde la administración general.
        # En ese caso, no se realiza el centrado y la exportación continúa.
        slide_d7 = None
        for s in presentation.Slides:
            for shape in s.Shapes:
                if shape.Name == "txt-D7":
                    slide_d7 = s
                    break
            if slide_d7 is not None:
                break

        if slide_d7 is not None:
            try:
                texto = slide_d7.Shapes("txt-D7")
                imagen = slide_d7.Shapes("imagen-D7")
                rango = texto.TextFrame2.TextRange
                centro_texto = rango.BoundTop + rango.BoundHeight / 2
                imagen.Top = centro_texto - imagen.Height / 2
                print("Imagen D7 centrada respecto al texto visible.")
            except Exception as e:
                print(f"⚠ Se omite el centrado de imagen D7: {e}")
        else:
            print("ℹ D7 no está incluida; se omite su ajuste visual.")

        # D7-1 también puede no existir si se excluyó Estado General.
        slide_d7_1 = None
        for s in presentation.Slides:
            for shape in s.Shapes:
                if shape.Name == "txt-D7-1":
                    slide_d7_1 = s
                    break
            if slide_d7_1 is not None:
                break

        if slide_d7_1 is not None:
            try:
                texto_1 = slide_d7_1.Shapes("txt-D7-1")
                imagen_1 = slide_d7_1.Shapes("imagen-D7-1")
                marco_1 = slide_d7_1.Shapes("imgMarco-D7-1")
                rango_1 = texto_1.TextFrame2.TextRange
                centro_texto_1 = rango_1.BoundTop + rango_1.BoundHeight / 2
                desplazamiento_1 = (
                    centro_texto_1 - (imagen_1.Top + imagen_1.Height / 2)
                )
                imagen_1.Top += desplazamiento_1
                marco_1.Top += desplazamiento_1
                print("✅ Imagen D7-1 centrada respecto al texto.")
            except Exception as e:
                print(f"⚠ Se omite el centrado de imagen D7-1: {e}")
        else:
            print("ℹ D7-1 no está incluida; se omite su ajuste visual.")

        # ==========================================
        # AJUSTAR ÍNDICE D2 SOLO SI SE DESBORDA
        # ==========================================

        for slide in presentation.Slides:

            if slide.CustomLayout.Name == "D2":

                indice = slide.CustomLayout.Shapes("Indice-Txt")
                marco = indice.TextFrame2
                texto_indice = marco.TextRange

                alto_disponible = (
                    indice.Height
                    - marco.MarginTop
                    - marco.MarginBottom
                )

                alto_texto = texto_indice.BoundHeight

                print("\n===== AJUSTE AUTOMÁTICO ÍNDICE D2 =====")
                print("Alto disponible:", alto_disponible)
                print("Alto inicial:", alto_texto)

                # Si cabe, no modificar absolutamente nada
                if alto_texto > alto_disponible:

                    # PRIMER AJUSTE: reducir espacio entre párrafos
                   """ texto_indice.ParagraphFormat.SpaceBefore = 7

                    alto_texto = texto_indice.BoundHeight

                    print("Espaciado reducido a 2 puntos.")
                    print("Alto después del primer ajuste:", alto_texto)

                    # SEGUNDO AJUSTE: reducir fuente solo si sigue desbordado
                    if alto_texto > alto_disponible:

                        texto_indice.Font.Size = 9.5

                        alto_texto = texto_indice.BoundHeight

                        print("Fuente reducida a 9.5 puntos.")
                        print("Alto después del segundo ajuste:", alto_texto)"""
                   # PRIMER AJUSTE: reducir espacio entre párrafos
                texto_indice.ParagraphFormat.SpaceBefore = 7

                alto_texto = texto_indice.BoundHeight

                print("Espaciado reducido a 2 puntos.")
                print("Alto después del primer ajuste:", alto_texto)

                # SEGUNDO AJUSTE: reducir fuente solo si sigue desbordado
                if alto_texto > alto_disponible:

                    texto_indice.Font.Size = 9.5

                    alto_texto = texto_indice.BoundHeight

                    print("Fuente reducida a 9.5 puntos.")
                    print("Alto después del segundo ajuste:", alto_texto)

                    if alto_texto <= alto_disponible:
                        print("✅ Índice ajustado correctamente.")
                    else:
                        print("⚠ El índice todavía se desborda.")

                    presentation.Save()

                else:
                    print("✅ El índice cabe. No se modifica.")

                print("=======================================\n")

                break

        # Exportar la presentación a PDF
        presentation.ExportAsFixedFormat(
            Path=os.path.abspath(ruta_pdf),
            FixedFormatType=2,
            Intent=2,
            PrintRange=None
        )

        print("PDF exportado correctamente.")


    except Exception as e:

        raise InformeError(
            "No se pudo exportar el informe a PDF. "
            "Verifique que PowerPoint esté instalado y que el archivo "
            "de presentación no esté abierto o bloqueado. "
            f"Detalle: {e}"
        ) from e

    finally:

        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass

        if powerpoint is not None:
            try:
                powerpoint.Quit()
            except Exception:
                pass

        # Liberar COM en el mismo hilo
        if com_inicializado:
            pythoncom.CoUninitialize()
# GENERAR INFORME
def generar_informe(turno_manual=None):

    # Asegura que exista el Excel de incidentes
    crear_excel_incidentes()

    # 1. Definir el turno
    if turno_manual == "mañana":
        turno, hora_inicio, hora_fin = "08_AM", "00:00", "08:00"
    elif turno_manual == "tarde":
        turno, hora_inicio, hora_fin = "02_PM", "00:00", "14:00"
    elif turno_manual == "noche":
        turno, hora_inicio, hora_fin = "08_PM", "00:00", "20:00"
    else:
        # Si no se especifica, detecta automáticamente
        turno, hora_inicio, hora_fin = obtener_turno()

    # 2. Seleccionar rutas según el turno
    if turno == "08_AM":
        ruta_plantilla = RUTA_PLANTILLA_8AM
        CARPETA_IMAGENES = CARPETA_IMG_8AM
    elif turno == "02_PM":
        ruta_plantilla = RUTA_PLANTILLA_2PM
        CARPETA_IMAGENES = CARPETA_IMG_2PM
    else:
        ruta_plantilla = RUTA_PLANTILLA_8PM
        CARPETA_IMAGENES = CARPETA_IMG_8PM

    # Validación: verificar que exista la plantilla
    if not os.path.exists(ruta_plantilla):
        raise InformeError(
            f"No se encontró la plantilla necesaria para el turno seleccionado: "
            f"{os.path.basename(ruta_plantilla)}. "
            "Verifique que el archivo exista junto al ejecutable."
        )

    # 3. Abrir la presentación
    try:
        prs = Presentation(ruta_plantilla)

    except PermissionError as e:
        raise InformeError(
            f"No se pudo acceder a {os.path.basename(ruta_plantilla)}. "
            "Verifique que la plantilla no esté abierta o bloqueada."
        ) from e

    except Exception as e:
        raise InformeError(
            f"No se pudo abrir la plantilla "
            f"{os.path.basename(ruta_plantilla)}. "
            f"Puede estar dañada o bloqueada. Detalle: {e}"
        ) from e

    # Obtener las diapositivas que se excluirán en este turno.
    # La presentación se abre desde la plantilla original, que permanece intacta.
    diapositivas_excluir = obtener_diapositivas_excluir(turno, prs)

    # Actualizaciones de contenido
    actualizar_texto(prs, hora_inicio, hora_fin)
    actualizar_subtitulo_diapositiva_8(prs)
    actualizar_diapositiva_7(prs)
    actualizar_estado_general(prs)

    # Novedades se genera únicamente cuando está habilitada para este turno.
    if "D28" not in diapositivas_excluir and BASE_TITULO_NOVEDADES not in diapositivas_excluir.values():
        actualizar_diapositiva_26(prs, turno, diapositivas_excluir)

    # Obtiene nombres desde el portapapeles (WhatsApp)
    disponibles = obtener_disponibles_portapapeles()

    # Valida si faltan agencias
    for agencia in AGENCIAS_ESPERADAS:
        if agencia not in disponibles:
            print("⚠ Falta jefe de sala:", agencia)

    # Inserta los nombres en la diapositiva correspondiente
    insertar_nombres(prs, disponibles)

    # PROCESAR IMÁGENES
    total = procesar_imagenes(prs, CARPETA_IMAGENES)

    # Solo para turno de la mañana (8AM)
    if turno == "08_AM":
        actualizar_estadisticas_8am(prs)

    # ACTUALIZAR ÍNDICE Y ELIMINAR DIAPOSITIVAS
    actualizar_indice_y_titulos(prs, diapositivas_excluir)
    eliminar_diapositivas_excluidas(prs, diapositivas_excluir)
  
    # GENERAR NOMBRE DE ARCHIVO
    ahora = datetime.now()
    dia = ahora.day
    mes = MESES[ahora.month]

    nombre_archivo = f"Reporte Seguimiento Operación NUSE 123 {dia} de {mes} {turno}"

    # CREAR CARPETAS DE SALIDA
    carpeta_informe = os.path.join(CARPETA_SALIDA, "informe")
    carpeta_pdf = os.path.join(CARPETA_SALIDA, f"{mes}-pdf")

    os.makedirs(carpeta_informe, exist_ok=True)
    os.makedirs(carpeta_pdf, exist_ok=True)

    # Rutas finales
    ruta_pptx = os.path.join(carpeta_informe, f"{nombre_archivo}.pptx")
    ruta_pdf = os.path.join(carpeta_pdf, f"{nombre_archivo}.pdf")

    # GUARDAR PRESENTACIÓN
    try:
        prs.save(ruta_pptx)
        print("Guardando PPT:", ruta_pptx)
        
    except PermissionError as e:
        raise InformeError(
            f"No se pudo guardar el archivo {nombre_archivo}.pptx "
            "porque está abierto o bloqueado. Ciérrelo e intente nuevamente."
        ) from e

    except Exception as e:
        raise InformeError(
            f"Ocurrió un error al guardar la presentación PowerPoint. "
            f"Detalle: {e}"
        ) from e


    # Eliminar un PDF anterior para validar la nueva exportación
    if os.path.exists(ruta_pdf):

        try:
            os.remove(ruta_pdf)

        except PermissionError as e:
            raise InformeError(
                "No se pudo reemplazar el PDF anterior porque está abierto. "
                "Cierre el documento e intente nuevamente."
            ) from e

   # EXPORTAR A PDF
    exportar_pdf(ruta_pptx, ruta_pdf)

    # Espera hasta 5 segundos a que PowerPoint termine de crear el PDF
    for _ in range(10):
        if os.path.exists(ruta_pdf):
            break
        time.sleep(0.5)  # Da tiempo a que PowerPoint termine la exportación
    
    # VALIDAR CREACIÓN DEL PDF
    if not os.path.exists(ruta_pdf):

        limpiar_imagenes_temporales(CARPETA_IMAGENES)

        raise InformeError(
            "El archivo PowerPoint se generó correctamente, pero no se pudo "
            "crear el PDF. Verifique PowerPoint y vuelva a intentarlo. "
            f"La presentación quedó guardada en: {ruta_pptx}"
        )

    # MENSAJE FINAL
    print("\nInforme generado correctamente")
    print("Imágenes insertadas:", total)
    print("PPT:", ruta_pptx)
    print("PDF:", ruta_pdf)

    # Abre automáticamente el PDF
    os.startfile(ruta_pdf)
    # Elimina las imágenes temporales
    limpiar_imagenes_temporales(CARPETA_IMAGENES)

# EJECUTAR SOLO EN CONSOLA
if __name__ == "__main__":
    # Ejecuta generación del informe
    generar_informe()

# Autor - (Luis Rojas Rincon)