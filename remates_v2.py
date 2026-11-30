#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
REMATES DE PROPIEDADES EN CHILE  -  BARRIDO COMPLETO + OPORTUNIDADES  (v2)
================================================================================
Qué hace, en cada ejecución y todo automático:
  1. Instala solo las bibliotecas que falten.
  2. Barre EN VIVO las fuentes: TGR (remates de Tesorería), MACAL (macal.cl, todas las
     propiedades publicadas) y los AVISOS (.docx de resúmenes semanales en la carpeta "avisos").
  3. Usa el catastro nacional del SII (archivos BRORGA...N_NAC_... y ...A_NAC_...) para:
       - entregar dirección y avalúo fiscal a partir del ROL (comuna + manzana + predio), o
       - encontrar el ROL a partir de la dirección cuando la fuente no lo trae.
  4. Calcula la OPORTUNIDAD de cada propiedad y elige las 30 mejores del país, con cupos
     por zona (por defecto 2 de la provincia de Concepción, 2 de la Región Metropolitana
     y 2 de la Región de Valparaíso). Todo se cambia en la sección CONFIGURACIÓN.
  5. Guarda Excel y CSV en la carpeta "salidas".

Cómo se ejecuta (Terminal, dentro de la carpeta del proyecto):
    /usr/local/bin/python3 remates_v2.py
Pruebas sin internet:      /usr/local/bin/python3 remates_v2.py --prueba
Solo preparar catastro:    /usr/local/bin/python3 remates_v2.py --indexar
Saltar una fuente:         --sin-macal   --sin-avisos   --sin-tgr

Reglas de este programa:
  * Datos 100% en vivo. Si una fuente falla, se avisa en pantalla y en la hoja RESUMEN
    (nunca se rellena con datos antiguos). La TGR es obligatoria: si falla, el programa se detiene.
  * Nunca inventa valores. Lo estimado se rotula "ESTIMADO"; lo publicado, "REAL".
  * El ROL siempre se busca con COMUNA + manzana + predio.
  * "Oportunidad" es un indicador para REVISAR candidatas, no una tasación ni una promesa.
"""
import sys
import subprocess
import importlib


# ------------------------------------------------------------------------------
# 0. INSTALACIÓN AUTOMÁTICA DE BIBLIOTECAS
# ------------------------------------------------------------------------------
def instalar(paquete):
    base = [sys.executable, "-m", "pip", "install", "--quiet", paquete]
    for extra in ([], ["--break-system-packages"], ["--user"]):
        try:
            subprocess.check_call(base + extra, stdout=subprocess.DEVNULL)
            return True
        except Exception:
            continue
    return False


def asegurar_bibliotecas():
    necesarias = [("pandas", "pandas"), ("requests", "requests"), ("openpyxl", "openpyxl"),
                  ("docx", "python-docx"), ("bs4", "beautifulsoup4")]
    # ^ precio_mercado.py (módulo complementario) reutiliza requests y bs4, ya asegurados aquí.
    for modulo, paquete in necesarias:
        try:
            importlib.import_module(modulo)
        except ImportError:
            print(f"  Instalando '{paquete}' (solo la primera vez)...")
            if not instalar(paquete):
                print(f"\nNO pude instalar '{paquete}'. Escribe en Terminal:\n"
                      f"    {sys.executable} -m pip install {paquete}\n"
                      f"y vuelve a ejecutar el programa.")
                sys.exit(1)
            importlib.invalidate_caches()


asegurar_bibliotecas()

import os
import re
import json
import time
import sqlite3
import tempfile
import zipfile
import unicodedata
import hashlib
import traceback
import datetime as dt
from pathlib import Path

import pandas as pd
import requests

# ---- Módulo complementario de precio de mercado (debe estar en la misma carpeta) ----
try:
    import precio_mercado
    PRECIO_MERCADO_DISPONIBLE = True
except ImportError:
    PRECIO_MERCADO_DISPONIBLE = False

# ---- Rescate con IA para avisos sin ROL (debe estar en la misma carpeta) ----
# Pedido de Rodrigo, 11-11-2026 - ver avisos_ia.py para el detalle. Si este
# módulo faltara por algún motivo, el programa sigue igual que siempre, solo
# que sin la posibilidad de rescatar avisos sin ROL.
try:
    import avisos_ia
    AVISOS_IA_DISPONIBLE = True
except ImportError:
    AVISOS_IA_DISPONIBLE = False

# ------------------------------------------------------------------------------
# CONFIGURACIÓN  (aquí se cambian los criterios; no hace falta tocar nada más)
# ------------------------------------------------------------------------------
URL_TGR = "https://remates.tgr.cl/v1/getListaRematesActivos"

# ---- Fuentes que se barren en cada ejecución (True = sí) ----
FUENTES = {"TGR": True, "MACAL": True, "AVISOS": True, "PRECIO_MERCADO": True}
FUENTES_OBLIGATORIAS = set()        # NINGUNA detiene el programa (decisión explícita: el barrido
                                     # siempre debe llegar hasta el final, pase lo que pase).
FUENTES_CRITICAS_ALERTA = {"TGR"}   # si una de estas falla, no se detiene el programa, pero se
                                     # lanza una alerta fuerte en pantalla y (si está configurado
                                     # más abajo) un correo, porque sin ella el resultado del día
                                     # queda incompleto en lo más importante.
TGR_MAXIMO_INTENTOS = 3
TGR_ESPERA_ENTRE_INTENTOS_SEG = 3

# ---- Correo de alerta cuando falla una fuente crítica (opcional, gratis vía Gmail) ----
# Para activarlo: sacar una "contraseña de aplicación" en https://myaccount.google.com/apppasswords
# (necesita verificación en 2 pasos activada en la cuenta) y completar los 3 datos de abajo.
# Si se deja vacío, el aviso solo aparece en pantalla, no se manda correo.
CORREO_ALERTA_REMITENTE = ""
CORREO_ALERTA_CONTRASEÑA_APP = ""
CORREO_ALERTA_DESTINO = ""

# ---- TGR: el mínimo SÍ viene publicado, pero la TGR lo rotula mal ----
# Confirmado por Álvaro el 04-11-2026 (caso Lastarria 70, rol 070-1713-60): lo
# que la TGR llama "tasacion" en su propio aviso de remate es, en realidad, el
# MÍNIMO real de la subasta (es un error de nomenclatura de la propia TGR, no
# un valor a recalcular). El mínimo NO pasa por ningún factor ni estimación:
# "el mínimo es el que sale en el aviso, sea cual sea el aviso" (Álvaro).
# Antes este programa asumía que "tasacion" era un avalúo y ESTIMABA el
# mínimo multiplicándolo por 2/3 - eso era el bug reportado por Álvaro
# (mostraba $64MM en vez de los $96.335.353 reales). Se deja esta constante
# solo como registro histórico del factor incorrecto; ya no se usa.
TGR_MINIMO_FACTOR_SOBRE_TASACION_HISTORICO = 2 / 3  # NO USAR: factor del bug corregido el 05-11-2026

# ---- Selección de las mejores oportunidades ----
N_TOP = 30
# Cupos por zona: se toman PRIMERO las mejores de cada zona, y el resto de los 30 por ranking nacional.
#   "PROV:082" = provincia de Concepción | "REG:RM" = Región Metropolitana | "REG:05" = Región de Valparaíso
CUPOS = {"PROV:082": 2, "REG:RM": 2, "REG:05": 2}

# ---- Doble ranking (avalúo fiscal vs. precio de mercado) - decisión explícita con Rodrigo ----
# Ranking A: mejores por oportunidad vs. AVALÚO FISCAL (como siempre).
# Ranking B: mejores por oportunidad vs. PRECIO DE MERCADO (solo propiedades con ese dato).
# Comodín: el resto de los cupos, las mejores oportunidades de cualquiera de los dos (sin repetir).
# Si el Ranking B no llega a su cupo (poca data de mercado todavía), los cupos que le faltan se
# los "presta" al Ranking A, para que el consolidado final se acerque al máximo igual.
# La cuota por zona (CUPOS) se exige POR SEPARADO dentro de cada ranking (A y B cada uno con la suya).
N_TOP_FISCAL = 20
N_TOP_MERCADO = 20
N_TOP_COMODIN = 10
N_TOP_MAXIMO = N_TOP_FISCAL + N_TOP_MERCADO + N_TOP_COMODIN   # 50

# ---- Cuota mínima de la TGR (pedido explícito de Rodrigo, 2026-10-09) ----
# Si el ranking de arriba no junta por sí solo al menos este número de
# propiedades de la TGR, se "fuerzan" las mejores candidatas de la TGR que
# falten, reemplazando a las propiedades NO-TGR (o TGR sin causa) con peor
# oportunidad. El TOP nunca cambia de tamaño (sigue en 50 como máximo):
# solo se intercambian cupos.
MINIMO_TGR_EN_TOP = 10
# De esas (al menos) 10 de la TGR, al menos este número deben tener
# tribunal Y rol de causa (= "carpeta judicial" disponible para consultar
# en el Poder Judicial).
MINIMO_TGR_CON_CAUSA_EN_TOP = 5

# ---- Cuota mínima de avisos NUEVOS (pedido de Rodrigo, 2026-10-09) ----
# Si esta semana llegó algún archivo .docx de avisos que nunca se había
# usado en una corrida anterior, se fuerzan sus mejores oportunidades al
# TOP (con su carpeta judicial si la trae). Si NO hay ningún archivo
# nuevo, esta regla no hace nada.
MINIMO_AVISOS_NUEVOS_EN_TOP = 3
NOMBRE_ZONA = {"PROV:082": "Provincia de Concepción", "REG:RM": "Región Metropolitana",
               "REG:05": "Región de Valparaíso"}
VALOR_MINIMO_REF = 20_000_000       # se descartan propiedades cuyo avalúo (referencia) sea menor, en pesos
# OJO (pedido de Álvaro, llamada 09-11-2026): estas dos YA NO se usan para decidir si
# una propiedad es elegible o no - se dejan solo como registro histórico. Antes:
#   - OPORTUNIDAD_MIN_PCT: exigía que el mínimo del remate fuera al menos 1% más barato
#     que el valor de referencia. Ahora NO se exige ningún mínimo - el % de oportunidad
#     (incluso en 0% o negativo) queda igual visible en la columna correspondiente, para
#     que se decida a mano caso por caso, en vez de descartarse automáticamente.
#   - EXCLUIR_DESTINOS_TOP: estacionamientos/bodegas sueltos quedaban fuera. Ahora SÍ se
#     incluyen como el resto de las propiedades.
OPORTUNIDAD_MIN_PCT_HISTORICO = 1.0
OPORTUNIDAD_MAX_PCT = 400.0         # sobre este % se considera dato dudoso y va a la hoja REVISAR
SOLO_VIGENTES = True                # solo remates con fecha de hoy en adelante
EXCLUIR_DESTINOS_TOP_HISTORICO = {"Z", "L"}
EXIGIR_CRUCE_SII = True             # solo entran al top propiedades verificadas en el catastro SII
INCLUIR_RUT_DEUDOR = False           # True = agrega también el RUT del dueño (datos de la TGR); el
                                     # nombre (columna "demandado_propietario") se agrega siempre -
                                     # Álvaro lo pidió como dato obligatorio en cualquier aviso
                                     # (WhatsApp, 12-11-2026: "muestra el nombre del demandado o
                                     # propietario", "son datos obligatorios en cualquier aviso").

# ---- Macal ----
MACAL_BASE = "https://macal.cl"
MACAL_MAX_PAGINAS = 60              # tope de seguridad del listado
MACAL_PAUSA_SEG = 0.3               # pausa de cortesía entre consultas

# ---- Carpeta de avisos (.docx de resúmenes semanales) ----
AVISOS_CARPETA_NOMBRE = "avisos"

# Destinos del SII que se confirmaron con los datos. Los demás se muestran solo con su letra.
DESTINOS_CONFIRMADOS = {"H": "Habitacional", "L": "Bodega", "Z": "Estacionamiento"}

# ------------------------------------------------------------------------------
# RUTAS
# ------------------------------------------------------------------------------
try:
    BASE = Path(__file__).resolve().parent
except NameError:
    BASE = Path.cwd()
DATOS = BASE / "datos"
SALIDAS = BASE / "salidas"
HOME = Path.home()
CARPETAS_BUSQUEDA = [BASE, DATOS, HOME / "Downloads", HOME / "Descargas",
                     HOME / "Desktop", HOME / "Escritorio", HOME / "python"]

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"),
    "Accept": "application/json",
}

# ------------------------------------------------------------------------------
# TABLA DE COMUNAS (código SII  |  nombre  |  código Tesorería)
# El ROL de la TGR trae el código de TESORERÍA; el catastro usa el código SII.
# ------------------------------------------------------------------------------
COMUNAS = [
    ("01101", "ARICA", "001"),
    ("01106", "CAMARONES", "295"),
    ("01201", "IQUIQUE", "002"),
    ("01203", "PICA", "004"),
    ("01204", "POZO ALMONTE", "005"),
    ("01206", "HUARA", "003"),
    ("01208", "CAMINA", "296"),
    ("01210", "COLCHANE", "297"),
    ("01211", "ALTO HOSPICIO", "347"),
    ("01301", "PUTRE", "294"),
    ("01302", "GENERAL LAGOS", "293"),
    ("02101", "TOCOPILLA", "006"),
    ("02103", "MARIA ELENA", "298"),
    ("02201", "ANTOFAGASTA", "007"),
    ("02202", "TALTAL", "009"),
    ("02203", "MEJILLONES", "008"),
    ("02206", "SIERRA GORDA", "299"),
    ("02301", "CALAMA", "010"),
    ("02302", "OLLAGUE", "300"),
    ("02303", "SAN PEDRO DE ATACAMA", "301"),
    ("03101", "CHANARAL", "011"),
    ("03102", "DIEGO DE ALMAGRO", "012"),
    ("03201", "COPIAPO", "013"),
    ("03202", "CALDERA", "014"),
    ("03203", "TIERRA AMARILLA", "015"),
    ("03301", "VALLENAR", "016"),
    ("03302", "FREIRINA", "017"),
    ("03303", "HUASCO", "018"),
    ("03304", "ALTO DEL CARMEN", "302"),
    ("04101", "LA SERENA", "019"),
    ("04102", "LA HIGUERA", "020"),
    ("04103", "COQUIMBO", "021"),
    ("04104", "ANDACOLLO", "022"),
    ("04105", "VICUNA", "023"),
    ("04106", "PAIHUANO", "024"),
    ("04201", "OVALLE", "025"),
    ("04203", "MONTE PATRIA", "026"),
    ("04204", "PUNITAQUI", "027"),
    ("04205", "COMBARBALA", "029"),
    ("04206", "RIO HURTADO", "028"),
    ("04301", "ILLAPEL", "030"),
    ("04302", "SALAMANCA", "032"),
    ("04303", "LOS VILOS", "033"),
    ("04304", "CANELA", "031"),
    ("05101", "ISLA DE PASCUA", "041"),
    ("05201", "LA LIGUA", "059"),
    ("05202", "PETORCA", "055"),
    ("05203", "CABILDO", "056"),
    ("05204", "ZAPALLAR", "058"),
    ("05205", "PAPUDO", "057"),
    ("05301", "VALPARAISO", "034"),
    ("05302", "VINA DEL MAR", "037"),
    ("05303", "VILLA ALEMANA", "039"),
    ("05304", "QUILPUE", "038"),
    ("05305", "CASABLANCA", "040"),
    ("05306", "QUINTERO", "035"),
    ("05307", "PUCHUNCAVI", "036"),
    ("05308", "JUAN FERNANDEZ", "321"),
    ("05309", "CONCON", "340"),
    ("05401", "SAN ANTONIO", "042"),
    ("05402", "SANTO DOMINGO", "043"),
    ("05403", "CARTAGENA", "046"),
    ("05404", "EL TABO", "047"),
    ("05405", "EL QUISCO", "045"),
    ("05406", "ALGARROBO", "044"),
    ("05501", "QUILLOTA", "048"),
    ("05502", "NOGALES", "052"),
    ("05503", "HIJUELAS", "051"),
    ("05504", "LA CALERA", "050"),
    ("05505", "LA CRUZ", "049"),
    ("05506", "LIMACHE", "053"),
    ("05507", "OLMUE", "054"),
    ("05601", "SAN FELIPE", "060"),
    ("05602", "PANQUEHUE", "062"),
    ("05603", "CATEMU", "063"),
    ("05604", "PUTAENDO", "061"),
    ("05605", "SANTA MARIA", "064"),
    ("05606", "LLAY-LLAY", "065"),
    ("05701", "LOS ANDES", "066"),
    ("05702", "CALLE LARGA", "067"),
    ("05703", "SAN ESTEBAN", "069"),
    ("05704", "RINCONADA", "068"),
    ("06101", "RANCAGUA", "105"),
    ("06102", "MACHALI", "106"),
    ("06103", "GRANEROS", "107"),
    ("06104", "SAN FRANCISCO DE MOSTAZAL", "111"),
    ("06105", "DONIHUE", "112"),
    ("06106", "COLTAUCO", "113"),
    ("06107", "CODEGUA", "110"),
    ("06108", "PEUMO", "115"),
    ("06109", "LAS CABRAS", "116"),
    ("06110", "SAN VICENTE", "117"),
    ("06111", "PICHIDEGUA", "118"),
    ("06112", "RENGO", "121"),
    ("06113", "REQUINOA", "119"),
    ("06114", "OLIVAR", "120"),
    ("06115", "MALLOA", "122"),
    ("06116", "COINCO", "114"),
    ("06117", "QUINTA DE TILCOCO", "123"),
    ("06201", "SAN FERNANDO", "124"),
    ("06202", "CHIMBARONGO", "125"),
    ("06203", "NANCAGUA", "126"),
    ("06204", "PLACILLA", "127"),
    ("06205", "SANTA CRUZ", "128"),
    ("06206", "LOLOL", "129"),
    ("06207", "PALMILLA", "130"),
    ("06208", "PERALILLO", "131"),
    ("06209", "CHEPICA", "132"),
    ("06214", "PUMANQUE", "135"),
    ("06301", "PICHILEMU", "137"),
    ("06302", "NAVIDAD", "138"),
    ("06303", "LITUECHE", "136"),
    ("06304", "LA ESTRELLA", "139"),
    ("06305", "MARCHIGUE", "134"),
    ("06306", "PAREDONES", "133"),
    ("07101", "CURICO", "140"),
    ("07102", "TENO", "142"),
    ("07103", "ROMERAL", "141"),
    ("07104", "RAUCO", "143"),
    ("07105", "LICANTEN", "145"),
    ("07106", "VICHUQUEN", "146"),
    ("07107", "HUALANE", "144"),
    ("07108", "MOLINA", "147"),
    ("07109", "SAGRADA FAMILIA", "148"),
    ("07201", "TALCA", "150"),
    ("07202", "SAN CLEMENTE", "151"),
    ("07203", "PELARCO", "152"),
    ("07204", "RIO CLARO", "149"),
    ("07205", "PENCAHUE", "153"),
    ("07206", "MAULE", "154"),
    ("07207", "CUREPTO", "155"),
    ("07208", "CONSTITUCION", "157"),
    ("07209", "EMPEDRADO", "158"),
    ("07210", "SAN RAFAEL", "341"),
    ("07301", "LINARES", "159"),
    ("07302", "YERBAS BUENAS", "160"),
    ("07303", "COLBUN", "161"),
    ("07304", "LONGAVI", "162"),
    ("07305", "PARRAL", "164"),
    ("07306", "RETIRO", "165"),
    ("07309", "VILLA ALEGRE", "163"),
    ("07310", "SAN JAVIER", "156"),
    ("07401", "CAUQUENES", "166"),
    ("07402", "PELLUHUE", "320"),
    ("07403", "CHANCO", "167"),
    ("08101", "CHILLAN", "168"),
    ("08102", "PINTO", "169"),
    ("08103", "COIHUECO", "170"),
    ("08104", "QUIRIHUE", "172"),
    ("08105", "NINHUE", "174"),
    ("08106", "PORTEZUELO", "171"),
    ("08107", "COBQUECURA", "175"),
    ("08108", "TREHUACO", "173"),
    ("08109", "SAN CARLOS", "176"),
    ("08110", "NIQUEN", "177"),
    ("08111", "SAN FABIAN", "178"),
    ("08112", "SAN NICOLAS", "179"),
    ("08113", "BULNES", "180"),
    ("08114", "SAN IGNACIO", "181"),
    ("08115", "QUILLON", "182"),
    ("08116", "YUNGAY", "183"),
    ("08117", "PEMUCO", "184"),
    ("08118", "EL CARMEN", "185"),
    ("08119", "RANQUIL", "187"),
    ("08120", "COELEMU", "186"),
    ("08121", "CHILLAN VIEJO", "342"),
    ("08201", "CONCEPCION", "188"),
    ("08202", "PENCO", "191"),
    ("08203", "HUALQUI", "192"),
    ("08204", "FLORIDA", "193"),
    ("08205", "TOME", "190"),
    ("08206", "TALCAHUANO", "189"),
    ("08207", "CORONEL", "194"),
    ("08208", "LOTA", "195"),
    ("08209", "SANTA JUANA", "196"),
    ("08210", "SAN PEDRO DE LA PAZ", "343"),
    ("08211", "CHIGUAYANTE", "344"),
    ("08212", "HUALPEN", "346"),
    ("08301", "ARAUCO", "198"),
    ("08302", "CURANILAHUE", "197"),
    ("08303", "LEBU", "199"),
    ("08304", "LOS ALAMOS", "200"),
    ("08305", "CANETE", "201"),
    ("08306", "CONTULMO", "202"),
    ("08307", "TIRUA", "203"),
    ("08401", "LOS ANGELES", "204"),
    ("08402", "SANTA BARBARA", "205"),
    ("08403", "LAJA", "210"),
    ("08404", "QUILLECO", "206"),
    ("08405", "NACIMIENTO", "212"),
    ("08406", "NEGRETE", "213"),
    ("08407", "MULCHEN", "214"),
    ("08408", "QUILACO", "215"),
    ("08409", "YUMBEL", "207"),
    ("08410", "CABRERO", "208"),
    ("08411", "SAN ROSENDO", "211"),
    ("08412", "TUCAPEL", "209"),
    ("08413", "ANTUCO", "303"),
    ("08414", "ALTO BIOBIO", "349"),
    ("09101", "ANGOL", "216"),
    ("09102", "PUREN", "217"),
    ("09103", "LOS SAUCES", "218"),
    ("09104", "RENAICO", "219"),
    ("09105", "COLLIPULLI", "220"),
    ("09106", "ERCILLA", "221"),
    ("09107", "TRAIGUEN", "222"),
    ("09108", "LUMACO", "223"),
    ("09109", "VICTORIA", "224"),
    ("09110", "CURACAUTIN", "225"),
    ("09111", "LONQUIMAY", "226"),
    ("09201", "TEMUCO", "227"),
    ("09202", "VILCUN", "228"),
    ("09203", "FREIRE", "229"),
    ("09204", "CUNCO", "230"),
    ("09205", "LAUTARO", "231"),
    ("09206", "PERQUENCO", "233"),
    ("09207", "GALVARINO", "232"),
    ("09208", "NUEVA IMPERIAL", "234"),
    ("09209", "CARAHUE", "235"),
    ("09210", "SAAVEDRA", "236"),
    ("09211", "PITRUFQUEN", "237"),
    ("09212", "GORBEA", "238"),
    ("09213", "TOLTEN", "239"),
    ("09214", "LONCOCHE", "240"),
    ("09215", "VILLARRICA", "241"),
    ("09216", "PUCON", "242"),
    ("09217", "MELIPEUCO", "304"),
    ("09218", "CURARREHUE", "305"),
    ("09219", "TEODORO SCHMIDT", "306"),
    ("09220", "PADRE LAS CASAS", "345"),
    ("09221", "CHOLCHOL", "348"),
    ("10101", "VALDIVIA", "243"),
    ("10102", "MARIQUINA", "245"),
    ("10103", "LANCO", "249"),
    ("10104", "LOS LAGOS", "247"),
    ("10105", "FUTRONO", "248"),
    ("10106", "CORRAL", "244"),
    ("10107", "MAFIL", "246"),
    ("10108", "PANGUIPULLI", "250"),
    ("10109", "LA UNION", "251"),
    ("10110", "PAILLACO", "252"),
    ("10111", "RIO BUENO", "253"),
    ("10112", "LAGO RANCO", "254"),
    ("10201", "OSORNO", "255"),
    ("10202", "SAN PABLO", "257"),
    ("10203", "PUERTO OCTAY", "258"),
    ("10204", "PUYEHUE", "256"),
    ("10205", "RIO NEGRO", "259"),
    ("10206", "PURRANQUE", "260"),
    ("10207", "SAN JUAN DE LA COSTA", "307"),
    ("10301", "PUERTO MONTT", "261"),
    ("10302", "COCHAMO", "262"),
    ("10303", "PUERTO VARAS", "266"),
    ("10304", "FRESIA", "268"),
    ("10305", "FRUTILLAR", "269"),
    ("10306", "LLANQUIHUE", "267"),
    ("10307", "MAULLIN", "263"),
    ("10308", "LOS MUERMOS", "264"),
    ("10309", "CALBUCO", "265"),
    ("10401", "CASTRO", "270"),
    ("10402", "CHONCHI", "271"),
    ("10403", "QUEILEN", "272"),
    ("10404", "QUELLON", "273"),
    ("10405", "PUQUELDON", "274"),
    ("10406", "ANCUD", "277"),
    ("10407", "QUEMCHI", "278"),
    ("10408", "DALCAHUE", "279"),
    ("10410", "CURACO DE VELEZ", "276"),
    ("10415", "QUINCHAO", "275"),
    ("10501", "CHAITEN", "280"),
    ("10502", "HUALAIHUE", "308"),
    ("10503", "FUTALEUFU", "281"),
    ("10504", "PALENA", "282"),
    ("11101", "AYSEN", "285"),
    ("11102", "CISNES", "286"),
    ("11104", "GUAITECAS", "309"),
    ("11201", "CHILE CHICO", "287"),
    ("11203", "RIO IBANEZ", "288"),
    ("11301", "COCHRANE", "289"),
    ("11302", "OHIGGINS", "310"),
    ("11303", "TORTEL", "311"),
    ("11401", "COYHAIQUE", "284"),
    ("11402", "LAGO VERDE", "312"),
    ("12101", "NATALES", "291"),
    ("12103", "TORRES DEL PAINE", "313"),
    ("12202", "RIO VERDE", "314"),
    ("12204", "SAN GREGORIO", "315"),
    ("12205", "PUNTA ARENAS", "290"),
    ("12206", "LAGUNA BLANCA", "316"),
    ("12301", "PORVENIR", "292"),
    ("12302", "PRIMAVERA", "317"),
    ("12304", "TIMAUKEL", "318"),
    ("12401", "CABO DE HORNOS", "319"),
    ("13101", "SANTIAGO", "070"),
    ("13134", "SANTIAGO OESTE", "073"),
    ("13135", "SANTIAGO SUR", "084"),
    ("13159", "RECOLETA", "329"),
    ("13167", "INDEPENDENCIA", "330"),
    ("14107", "QUINTA NORMAL", "081"),
    ("14109", "MAIPU", "094"),
    ("14111", "PUDAHUEL", "082"),
    ("14113", "RENCA", "077"),
    ("14114", "QUILICURA", "079"),
    ("14127", "CONCHALI", "075"),
    ("14155", "LO PRADO", "325"),
    ("14156", "CERRO NAVIA", "324"),
    ("14157", "ESTACION CENTRAL", "328"),
    ("14158", "HUECHURABA", "334"),
    ("14166", "CERRILLOS", "333"),
    ("14201", "COLINA", "076"),
    ("14202", "LAMPA", "078"),
    ("14203", "TIL-TIL", "080"),
    ("14501", "TALAGANTE", "086"),
    ("14502", "ISLA DE MAIPO", "087"),
    ("14503", "EL MONTE", "089"),
    ("14504", "PENAFLOR", "085"),
    ("14505", "PADRE HURTADO", "339"),
    ("14601", "MELIPILLA", "088"),
    ("14602", "MARIA PINTO", "090"),
    ("14603", "CURACAVI", "083"),
    ("14604", "SAN PEDRO", "108"),
    ("14605", "ALHUE", "109"),
    ("15103", "PROVIDENCIA", "072"),
    ("15105", "NUNOA", "091"),
    ("15108", "LAS CONDES", "071"),
    ("15128", "LA FLORIDA", "093"),
    ("15132", "LA REINA", "092"),
    ("15151", "MACUL", "323"),
    ("15152", "PENALOLEN", "322"),
    ("15160", "VITACURA", "331"),
    ("15161", "LO BARNECHEA", "332"),
    ("16106", "SAN MIGUEL", "095"),
    ("16110", "LA CISTERNA", "096"),
    ("16131", "LA GRANJA", "097"),
    ("16153", "SAN RAMON", "326"),
    ("16154", "LA PINTANA", "327"),
    ("16162", "PEDRO AGUIRRE CERDA", "336"),
    ("16163", "SAN JOAQUIN", "335"),
    ("16164", "LO ESPEJO", "337"),
    ("16165", "EL BOSQUE", "338"),
    ("16301", "PUENTE ALTO", "100"),
    ("16302", "PIRQUE", "101"),
    ("16303", "SAN JOSE DE MAIPO", "102"),
    ("16401", "SAN BERNARDO", "098"),
    ("16402", "CALERA DE TANGO", "099"),
    ("16403", "BUIN", "103"),
    ("16404", "PAINE", "104"),
]
TES2SII = {t: s for s, _, t in COMUNAS}
NOMBRE2SII = {n: s for s, n, _ in COMUNAS}
SII2NOMBRE = {s: n for s, n, _ in COMUNAS}
# Pedido de Álvaro (llamada 13-10-2026): el "rol completo" que se muestra debe usar el
# código INTERNO de Tesorería (ej. Lebu = "199"), no el código del SII (ej. Lebu = "08303").
# Son dos numeraciones distintas para la misma comuna - la tabla COMUNAS ya trae ambas.
SII2TES = {s: t for s, _, t in COMUNAS}

GENERICAS = {"", "s/i", "s/d", "sin informacion", "sin direccion", "null", "none", "nan"}

LOG = []


def decir(msg=""):
    print(msg, flush=True)
    LOG.append(str(msg))


def alerta_fuerte(mensaje):
    """Alerta imposible de no ver en pantalla, para cuando falla una fuente
    marcada en FUENTES_CRITICAS_ALERTA. Nunca detiene el programa."""
    decir("")
    decir("!" * 70)
    decir("!!  ALERTA IMPORTANTE")
    decir("!" * 70)
    for renglon in str(mensaje).split("\n"):
        decir(f"!!  {renglon}")
    decir("!" * 70)
    decir("")
    enviar_correo_alerta(f"[AVISO] remates_v2.py: {mensaje.splitlines()[0]}", mensaje)


def enviar_correo_alerta(asunto, cuerpo):
    if not CORREO_ALERTA_REMITENTE or not CORREO_ALERTA_CONTRASEÑA_APP or not CORREO_ALERTA_DESTINO:
        decir("  (Correo de alerta no configurado - el aviso queda solo en pantalla. "
              "Ver CORREO_ALERTA_* en la sección CONFIGURACIÓN si se quiere activar.)")
        return False
    try:
        import smtplib
        from email.mime.text import MIMEText
        msg = MIMEText(cuerpo)
        msg["Subject"] = asunto
        msg["From"] = CORREO_ALERTA_REMITENTE
        msg["To"] = CORREO_ALERTA_DESTINO
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as servidor:
            servidor.login(CORREO_ALERTA_REMITENTE, CORREO_ALERTA_CONTRASEÑA_APP)
            servidor.sendmail(CORREO_ALERTA_REMITENTE, [CORREO_ALERTA_DESTINO], msg.as_string())
        decir(f"  Correo de alerta enviado a {CORREO_ALERTA_DESTINO}.")
        return True
    except Exception as e:
        decir(f"  No se pudo enviar el correo de alerta: {e}")
        return False


# ------------------------------------------------------------------------------
# UTILIDADES
# ------------------------------------------------------------------------------
def normalizar(texto):
    t = unicodedata.normalize("NFD", str(texto)).encode("ascii", "ignore").decode()
    t = t.upper().replace("'", "")
    return re.sub(r"\s+", " ", t).strip()


def direccion_valida(glosa):
    if glosa is None or (isinstance(glosa, float) and pd.isna(glosa)):
        return False
    t = normalizar(glosa).lower()
    return t not in GENERICAS and len(t) > 3 and re.search(r"[a-z]", t) is not None


def parsear_rol_11(rol):
    """'15004530019' -> ('150', 4530, 19): código Tesorería(3) + manzana(5) + predio(3)."""
    d = re.sub(r"\D", "", str(rol if rol is not None else ""))
    if not d or len(d) > 11:
        return None, None, None
    d = d.zfill(11)
    return d[:3], int(d[3:8]), int(d[8:])


def parsear_rol_formato(rf):
    """'LEBU-00454-009' -> ('LEBU', 454, 9). Admite nombres con guion (LLAY-LLAY).

    Algunos roles (típicamente de deptos/edificios) traen un TERCER numeral al
    final para el número de unidad, ej. 'LEBU-00454-009-003' (manzana 454,
    predio 9, unidad 3). El Catastro del SII se cruza solo por comuna+manzana+
    predio (no tiene un campo de "unidad" propio), así que ese tercer numeral
    se ignora para el cruce - ANTES (hasta el 2026-10-09) el '.+' del nombre
    era "goloso" y se comía el numeral de más, dejando los dos ÚLTIMOS como
    manzana/predio: para 'LEBU-00454-009-003' eso daba manzana=9, predio=3 (en
    vez de manzana=454, predio=9), cruzando la propiedad equivocada contra el
    SII - fue justo lo que reportó Álvaro ("los roles compuestos por tres
    numerales se cruzan mal"). Ahora el nombre es "no goloso" (toma el mínimo
    posible) y siempre se usan los DOS PRIMEROS numerales como manzana/predio,
    descartando cualquier numeral extra al final."""
    m = re.fullmatch(r"(.+?)-(\d+)-(\d+)(?:-\d+)*", str(rf if rf is not None else "").strip())
    if not m:
        return None, None, None
    return m.group(1).strip(), int(m.group(2)), int(m.group(3))


def pesos(n):
    try:
        return f"${int(n):,}".replace(",", ".")
    except Exception:
        return "-"


# ------------------------------------------------------------------------------
# 1. DESCARGA EN VIVO DE LA TGR
# ------------------------------------------------------------------------------
def _headers_tgr():
    # OJO (20-11-2026, hallazgo de Rodrigo con las Herramientas de desarrollador tras la
    # falla del 20-11-2026): la TGR migró su sitio de remates a una aplicación nueva que
    # exige, además de los encabezados normales de navegador, un encabezado propio
    # "X-Api-Key" - sin él, el servidor NO devuelve un error claro, sino la misma página
    # del sitio (por eso antes parecía "Expecting value: line 1 column 1", un JSON vacío/
    # HTML en vez de los datos). Se guarda como secreto (TGR_API_KEY, igual que la
    # contraseña del correo) y NO se escribe en el código en texto plano: aunque la propia
    # TGR se la manda a cualquier visitante de su página pública, mantenerla como secreto
    # evita tener que tocar el código de nuevo si la rotan, y es la misma disciplina que ya
    # se usa para el correo.
    api_key = os.environ.get("TGR_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError(
            "Falta la variable de entorno TGR_API_KEY (encabezado 'X-Api-Key' que la TGR exige "
            "desde su migración del 20-11-2026). Sin ella, la TGR responde 200 pero con la "
            "página en vez de los datos. Configúrala como secreto del repositorio (ver workflow)."
        )
    h = dict(HEADERS)
    h["X-Api-Key"] = api_key
    h["Referer"] = "https://remates.tgr.cl/remates/inicio"
    return h


def descargar_tgr():
    errores = []
    try:
        headers_tgr = _headers_tgr()
    except RuntimeError as e:
        raise RuntimeError(f"No pude leer los remates en vivo de la TGR.\n  - {e}")

    try:
        r = requests.get(URL_TGR, headers=headers_tgr, timeout=60)
        if r.status_code == 200:
            return r.json()
        errores.append(f"requests: la TGR respondió código {r.status_code}")
    except Exception as e:
        errores.append(f"requests: {e}")

    # Segundo intento: imitar un Chrome real (sirve si la TGR bloquea a los programas)
    try:
        try:
            from curl_cffi import requests as cr
        except ImportError:
            decir("  Instalando 'curl_cffi' (solo si la TGR bloquea el primer intento)...")
            instalar("curl_cffi")
            importlib.invalidate_caches()
            from curl_cffi import requests as cr
        r = cr.get(URL_TGR, headers=headers_tgr, impersonate="chrome", timeout=60)
        if r.status_code == 200:
            return r.json()
        errores.append(f"curl_cffi: la TGR respondió código {r.status_code}")
    except Exception as e:
        errores.append(f"curl_cffi: {e}")

    raise RuntimeError("No pude leer los remates en vivo de la TGR.\n  - " + "\n  - ".join(errores) +
                       "\n(Por regla del programa NO se usan datos antiguos de respaldo.)")


def construir_tabla_tgr(payload):
    if not isinstance(payload, dict) or not isinstance(payload.get("data"), list):
        llaves = list(payload)[:10] if isinstance(payload, dict) else type(payload).__name__
        raise ValueError(f"La TGR respondió con un formato inesperado. Llaves: {llaves}")
    filas = []
    for r in payload["data"]:
        tes, man_rol, pred_rol = parsear_rol_11(r.get("rol"))
        nom_rf, man_rf, pred_rf = parsear_rol_formato(r.get("rolFormato"))
        # El ROL con formato puede traer manzana/predio completos; se prefiere ese.
        manzana = man_rf if man_rf is not None else man_rol
        predio = pred_rf if pred_rf is not None else pred_rol
        sii_por_codigo = TES2SII.get(tes) if tes else None
        sii_por_nombre = NOMBRE2SII.get(normalizar(nom_rf)) if nom_rf else None
        comuna_sii = sii_por_codigo or sii_por_nombre
        if sii_por_codigo and sii_por_nombre and sii_por_codigo != sii_por_nombre:
            comuna_estado = "INCONSISTENTE"
        elif comuna_sii:
            comuna_estado = "OK"
        else:
            comuna_estado = "NO RECONOCIDA"
        rol_consistente = None
        if man_rol is not None and man_rf is not None:
            rol_consistente = (man_rol, pred_rol) == (man_rf, pred_rf)
        fila = {
            "fecha_remate": r.get("fechaRemate"),
            "fecha_primera_publicacion": r.get("fechaPrimeraPublicacion"),
            "comuna_sii": comuna_sii,
            "comuna_propiedad": SII2NOMBRE.get(comuna_sii) if comuna_sii else (nom_rf or None),
            "comuna_estado": comuna_estado,
            "rol_formato": r.get("rolFormato"),
            "manzana": manzana,
            "predio": predio,
            "rol_consistente": rol_consistente,
            "direccion_tgr": r.get("direccionRol"),
            "tasacion": r.get("tasacion"),
            "avaluo_tgr": r.get("avaluo"),
            "tipo_deuda": r.get("tipoDeuda"),
            "tribunal": r.get("nombreJuzgado"),
            "comuna_tribunal": r.get("comunaJuzgado"),
            "direccion_tribunal": r.get("direccionJuzgado"),
            "expediente": f"{r.get('nroExpJud')}-{r.get('agnoExpjud')}",
            "cod_demanda": r.get("codDemanda"),
            "modalidad": modalidad_desde_texto(r.get("datosSubasta")),
            "rol_causa": (str(r.get("SK") or "").split("#")[1:2] or [None])[0],
            "fojas": r.get("conservadorFojas"),
            "fojas_numero": r.get("conservadorNumero"),
            "fojas_anio": r.get("conservadorAno"),
            "cbr": r.get("cbr"),
            "datos_subasta": r.get("datosSubasta"),
            # Pedido de Álvaro (llamada 04-11-2026): poder separar 2º/3º aviso (cuando el
            # propio aviso de la TGR dice "segundo remate"/"tercer remate", lo más habitual
            # cuando el remate anterior quedó sin postores). Reusa extraer_n_remate(), ya
            # probado para los avisos de diario, sobre el mismo texto libre "datosSubasta"
            # que entrega la TGR (antes solo se guardaba, nunca se leía para esto).
            "n_remate": extraer_n_remate(r.get("datosSubasta") or ""),
            "demandado_propietario": r.get("nombreDuegno"),
        }
        if INCLUIR_RUT_DEUDOR:
            fila["rut_dueno"] = r.get("rutDuegno")
        filas.append(fila)
    df = pd.DataFrame(filas)
    if df.empty:
        return df
    for c in ("tasacion", "avaluo_tgr"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in ("fecha_remate", "fecha_primera_publicacion"):
        f = pd.to_datetime(df[c], errors="coerce", utc=True)
        df[c] = f.dt.tz_convert("America/Santiago").dt.tz_localize(None)
    df["manzana"] = pd.to_numeric(df["manzana"], errors="coerce").astype("Int64")
    df["predio"] = pd.to_numeric(df["predio"], errors="coerce").astype("Int64")
    return df


# ------------------------------------------------------------------------------
# 2. CATASTRO NACIONAL DEL SII  ->  BASE LOCAL (SQLite)
# ------------------------------------------------------------------------------
# Antes solo reconocía "N" (roles no agrícolas) y "A" (roles agrícolas). El SII también
# publica "NL" y "AL" ("terrenos y construcciones"), que traen superficie construida y año
# de construcción por cada línea de construcción - dato que Álvaro pidió (13-10-2026) y que
# antes se descartaba por completo porque el programa ni siquiera reconocía esos archivos,
# aunque ya estaban descargados en la misma carpeta.
PATRON_ARCHIVO = re.compile(r"^BRORGA\d+([NA]L?)_NAC_(\d{4})_(\d)$")
PATRON_ZIP = re.compile(r"^BRORGA\d+[NA]L?_NAC_.*\.zip$", re.IGNORECASE)


def descomprimir_si_hace_falta():
    """Si bajaste el catastro como .zip, lo abre solo y deja el archivo en la carpeta 'datos'."""
    for carpeta in CARPETAS_BUSQUEDA:
        if not carpeta.is_dir():
            continue
        for z in carpeta.glob("*.zip"):
            if not PATRON_ZIP.match(z.name):
                continue
            try:
                with zipfile.ZipFile(z) as zf:
                    for info in zf.infolist():
                        nombre = Path(info.filename).name
                        if "__MACOSX" in info.filename or nombre.startswith("._"):
                            continue
                        if not PATRON_ARCHIVO.match(nombre):
                            continue
                        destino = DATOS / nombre
                        if destino.exists() and destino.stat().st_size == info.file_size:
                            continue
                        DATOS.mkdir(exist_ok=True)
                        decir(f"  Descomprimiendo {z.name} ({info.file_size / 1e6:,.0f} MB)...")
                        with zf.open(info) as src, open(destino, "wb") as dst:
                            while True:
                                bloque = src.read(8 * 1024 * 1024)
                                if not bloque:
                                    break
                                dst.write(bloque)
            except Exception as e:
                decir(f"  Aviso: no pude abrir {z.name}: {e}")


def buscar_archivos_catastro():
    """Devuelve {'N': (Path, (año, semestre)), 'A': (...)} con la versión más reciente."""
    descomprimir_si_hace_falta()
    hallados = {}
    for carpeta in CARPETAS_BUSQUEDA:
        if not carpeta.is_dir():
            continue
        try:
            for p in carpeta.iterdir():
                m = PATRON_ARCHIVO.match(p.name)
                if m and p.is_file():
                    serie, anio, sem = m.group(1), int(m.group(2)), int(m.group(3))
                    version = (anio, sem)
                    if serie not in hallados or version > hallados[serie][1]:
                        hallados[serie] = (p, version)
        except PermissionError:
            continue
    return hallados


def _firma(p):
    return f"{p.name}|{p.stat().st_size}"


def preparar_catastro(forzar=False):
    """Devuelve la ruta de la base SQLite del catastro (la crea si no existe). None si no hay archivos."""
    hallados = buscar_archivos_catastro()
    if not hallados:
        return None
    version = max(v for _, v in hallados.values())
    db_path = DATOS / f"catastro_{version[0]}_{version[1]}.sqlite"
    firmas = {s: _firma(p) for s, (p, _) in hallados.items()}
    if db_path.exists() and not forzar:
        try:
            con = sqlite3.connect(db_path)
            meta = dict(con.execute("SELECT clave, valor FROM meta").fetchall())
            con.close()
            if meta.get("completo") == "1" and all(meta.get(f"firma_{s}") == f for s, f in firmas.items()):
                decir(f"  Catastro ya preparado: {db_path.name}")
                return db_path
        except Exception:
            pass
    construir_base(hallados, db_path, firmas)
    return db_path


def construir_base(hallados, db_path, firmas):
    DATOS.mkdir(exist_ok=True)
    tmp = db_path.with_suffix(".tmp")
    if tmp.exists():
        tmp.unlink()
    decir("  Preparando la base del catastro (se hace UNA sola vez; puede tardar unos minutos)...")
    con = sqlite3.connect(tmp)
    con.execute("PRAGMA journal_mode=OFF")
    con.execute("PRAGMA synchronous=OFF")
    # "superficie_terreno" (pedido de Álvaro, 13-10-2026): viene en el mismo archivo "N"
    # (roles no agrícolas) que ya se descarga, en una columna que antes no se leía.
    con.execute("""CREATE TABLE predios(
        comuna TEXT, manzana INTEGER, predio INTEGER, direccion TEXT,
        avaluo INTEGER, exento INTEGER, destino TEXT, tipo TEXT, fuente TEXT,
        superficie_terreno INTEGER)""")
    con.execute("CREATE TABLE meta(clave TEXT, valor TEXT)")
    t0 = time.time()
    total = 0
    for serie in ("N", "A"):
        if serie not in hallados:
            continue
        ruta = hallados[serie][0]
        with open(ruta, "r", encoding="latin-1") as f:
            primera = f.readline().rstrip("\n").split("|")
        n_campos = len(primera)
        esperado = (19, 20) if serie == "N" else (9, 10)
        if n_campos not in esperado:
            raise ValueError(f"El archivo {ruta.name} tiene {n_campos} columnas y esperaba {esperado}. "
                             f"El SII pudo cambiar el formato; envíame una captura de este mensaje.")
        # N: tipo U/R en la columna 15, superficie de terreno en la columna 14 (0-based).
        # A (roles agrícolas): no trae superficie de terreno en este archivo.
        if serie == "N":
            usecols = [0, 1, 2, 3, 4, 5, 6, 14, 15]
        else:
            usecols = [0, 1, 2, 3, 4, 5, 6, 8]
        decir(f"  Leyendo {ruta.name} ({ruta.stat().st_size / 1e6:,.0f} MB)...")
        lector = pd.read_csv(ruta, sep="|", header=None, dtype=str, encoding="latin-1",
                             usecols=usecols, index_col=False, chunksize=500_000,
                             na_filter=False)
        for trozo in lector:
            if serie == "N":
                trozo.columns = ["comuna", "manzana", "predio", "direccion", "avaluo", "exento",
                                  "destino", "superficie_terreno", "tipo"]
                trozo["superficie_terreno"] = pd.to_numeric(
                    trozo["superficie_terreno"], errors="coerce").astype("Int64")
            else:
                # El archivo "A" (roles agrícolas) no trae superficie de terreno - se deja en
                # blanco (no en 0) para no decir "0 m²" cuando en realidad es "no disponible".
                trozo.columns = ["comuna", "manzana", "predio", "direccion", "avaluo", "exento",
                                  "destino", "tipo"]
                trozo["superficie_terreno"] = pd.array([None] * len(trozo), dtype="Int64")
            for c in ("manzana", "predio", "avaluo", "exento"):
                trozo[c] = pd.to_numeric(trozo[c], errors="coerce").fillna(0).astype("int64")
            trozo["superficie_terreno"] = trozo["superficie_terreno"].astype(object).where(
                trozo["superficie_terreno"].notna(), None)
            trozo["direccion"] = trozo["direccion"].str.strip()
            trozo["comuna"] = trozo["comuna"].str.strip()
            trozo["fuente"] = serie
            con.executemany(
                "INSERT INTO predios VALUES (?,?,?,?,?,?,?,?,?,?)",
                trozo[["comuna", "manzana", "predio", "direccion", "avaluo", "exento",
                       "destino", "tipo", "fuente", "superficie_terreno"]].itertuples(index=False, name=None))
            total += len(trozo)
            print(f"\r    {total:,} predios cargados...", end="", flush=True)
        print()
    decir("  Creando índice de búsqueda...")
    con.execute("CREATE INDEX ix_rol ON predios(comuna, manzana, predio)")

    # ---- Construcciones (NL / AL): superficie construida y año de construcción ----
    # Pedido de Álvaro (llamada 13-10-2026): "la superficie construida" (sumando todas las
    # líneas de construcción si la propiedad tiene ampliaciones) y "el año de construcción,
    # siempre el más antiguo". El archivo "N"/"A" solo trae el rol y el avalúo; este detalle
    # línea por línea viene en archivos aparte ("NL" = terrenos y construcciones no agrícolas,
    # "AL" = suelos y construcciones agrícolas) que el SII también publica y que YA estaban
    # descargados junto a los otros (confirmado 13-10-2026), pero el programa nunca los leía
    # porque no reconocía esos nombres de archivo.
    con.execute("""CREATE TABLE construcciones_lineas(
        comuna TEXT, manzana INTEGER, predio INTEGER, anio INTEGER, superficie INTEGER)""")
    n_lineas = 0
    for serie in ("NL", "AL"):
        if serie not in hallados:
            continue
        ruta = hallados[serie][0]
        with open(ruta, "r", encoding="latin-1") as f:
            primera = f.readline().rstrip("\n").split("|")
        n_campos = len(primera)
        esperado = (11, 12)
        if n_campos not in esperado:
            decir(f"  AVISO: {ruta.name} tiene {n_campos} columnas (esperaba {esperado}) - "
                  f"me salto la superficie construida/año de ese archivo, el resto sigue igual.")
            continue
        # NL: comuna, manzana, predio, correlativo, material, calidad, AÑO, superficie, destino, condición.
        # AL: comuna, manzana, predio, cod_suelo, superficie_suelo, correlativo, material, calidad,
        #     superficie_construcción, destino, condición (no trae año de construcción).
        if serie == "NL":
            usecols = [0, 1, 2, 6, 7]
        else:
            usecols = [0, 1, 2, 8]
        decir(f"  Leyendo {ruta.name} ({ruta.stat().st_size / 1e6:,.0f} MB)...")
        lector = pd.read_csv(ruta, sep="|", header=None, dtype=str, encoding="latin-1",
                             usecols=usecols, index_col=False, chunksize=500_000,
                             na_filter=False)
        for trozo in lector:
            if serie == "NL":
                trozo.columns = ["comuna", "manzana", "predio", "anio", "superficie"]
            else:
                trozo.columns = ["comuna", "manzana", "predio", "superficie"]
                trozo["anio"] = "0"
            for c in ("manzana", "predio", "anio", "superficie"):
                trozo[c] = pd.to_numeric(trozo[c], errors="coerce").fillna(0).astype("int64")
            trozo["comuna"] = trozo["comuna"].str.strip()
            con.executemany(
                "INSERT INTO construcciones_lineas VALUES (?,?,?,?,?)",
                trozo[["comuna", "manzana", "predio", "anio", "superficie"]].itertuples(index=False, name=None))
            n_lineas += len(trozo)
            print(f"\r    {n_lineas:,} líneas de construcción cargadas...", end="", flush=True)
        print()
    # Se crea siempre (aunque quede vacía) para que el cruce de más abajo (cruzar_con_catastro)
    # no tenga que preguntar si la tabla existe.
    con.execute("""CREATE TABLE construcciones(
        comuna TEXT, manzana INTEGER, predio INTEGER,
        superficie_construida INTEGER, anio_construccion INTEGER)""")
    if n_lineas:
        decir("  Sumando superficie construida y buscando el año más antiguo por propiedad...")
        con.execute("""INSERT INTO construcciones
            SELECT comuna, manzana, predio,
                   SUM(superficie) AS superficie_construida,
                   MIN(CASE WHEN anio > 0 THEN anio END) AS anio_construccion
            FROM construcciones_lineas GROUP BY comuna, manzana, predio""")
    con.execute("CREATE INDEX ix_construcciones ON construcciones(comuna, manzana, predio)")
    con.execute("DROP TABLE construcciones_lineas")

    for s, f in firmas.items():
        con.execute("INSERT INTO meta VALUES (?,?)", (f"firma_{s}", f))
    con.execute("INSERT INTO meta VALUES ('predios', ?)", (str(total),))
    con.execute("INSERT INTO meta VALUES ('lineas_construccion', ?)", (str(n_lineas),))
    con.execute("INSERT INTO meta VALUES ('completo', '1')")
    con.commit()
    con.close()
    if db_path.exists():
        db_path.unlink()
    tmp.rename(db_path)
    decir(f"  Base lista: {total:,} predios, {n_lineas:,} líneas de construcción, "
          f"en {time.time() - t0:,.0f} segundos.")


def cruzar_con_catastro(df, db_path):
    """Agrega dirección y avalúo del SII a cada remate (por comuna SII + manzana + predio)."""
    # superficie_terreno_sii / superficie_construida_sii / anio_construccion_sii: pedido de
    # Álvaro (llamada 13-10-2026). Antes solo se traía dirección y avalúo.
    columnas_nuevas = ["direccion_sii", "avaluo_sii", "exento_sii", "destino_sii", "tipo_sii", "fuente_sii",
                        "superficie_terreno_sii", "superficie_construida_sii", "anio_construccion_sii"]
    for c in columnas_nuevas:
        df[c] = None
    llaves = df.loc[df["comuna_sii"].notna() & df["manzana"].notna() & df["predio"].notna(),
                    ["comuna_sii", "manzana", "predio"]].drop_duplicates()
    encontrados = pd.DataFrame()
    if len(llaves):
        con = sqlite3.connect(db_path)
        con.execute("CREATE TEMP TABLE k(comuna TEXT, manzana INTEGER, predio INTEGER)")
        con.executemany("INSERT INTO k VALUES (?,?,?)",
                        [(str(a), int(b), int(c)) for a, b, c in llaves.itertuples(index=False, name=None)])
        encontrados = pd.read_sql_query(
            """SELECT k.comuna AS comuna_sii, k.manzana, k.predio,
                      p.direccion AS direccion_sii, p.avaluo AS avaluo_sii, p.exento AS exento_sii,
                      p.destino AS destino_sii, p.tipo AS tipo_sii, p.fuente AS fuente_sii,
                      p.superficie_terreno AS superficie_terreno_sii,
                      c.superficie_construida AS superficie_construida_sii,
                      c.anio_construccion AS anio_construccion_sii
               FROM k JOIN predios p
                 ON p.comuna = k.comuna AND p.manzana = k.manzana AND p.predio = k.predio
               LEFT JOIN construcciones c
                 ON c.comuna = k.comuna AND c.manzana = k.manzana AND c.predio = k.predio""", con)
        con.close()
        encontrados = encontrados.drop_duplicates(subset=["comuna_sii", "manzana", "predio"])
    base = df.drop(columns=columnas_nuevas)
    if len(encontrados):
        base["manzana"] = base["manzana"].astype("Int64")
        base["predio"] = base["predio"].astype("Int64")
        encontrados["manzana"] = encontrados["manzana"].astype("Int64")
        encontrados["predio"] = encontrados["predio"].astype("Int64")
        out = base.merge(encontrados, on=["comuna_sii", "manzana", "predio"], how="left")
    else:
        out = base.copy()
        for c in columnas_nuevas:
            out[c] = None

    def estado(fila):
        if fila["comuna_estado"] == "NO RECONOCIDA":
            return "COMUNA NO RECONOCIDA"
        if pd.isna(fila["manzana"]) or pd.isna(fila["predio"]):
            return "SIN ROL (no informado ni deducible)"
        if pd.isna(fila["avaluo_sii"]):
            return "ROL NO ENCONTRADO EN CATASTRO"
        if fila["comuna_estado"] == "INCONSISTENTE":
            return "OK (REVISAR: código y nombre de comuna no coinciden)"
        return "OK"

    out["cruce_estado"] = out.apply(estado, axis=1)
    return out



# ------------------------------------------------------------------------------
# 3. ZONAS (región / provincia) A PARTIR DEL CÓDIGO SII DE LA COMUNA
# ------------------------------------------------------------------------------
REGIONES = {
    "01": "Tarapacá / Arica y Parinacota", "02": "Región de Antofagasta", "03": "Región de Atacama",
    "04": "Región de Coquimbo", "05": "Región de Valparaíso", "06": "Región de O'Higgins",
    "07": "Región del Maule", "08": "Región del Biobío", "09": "Región de La Araucanía",
    "10": "Región de Los Lagos", "11": "Región de Aysén", "12": "Región de Magallanes",
    "13": "Región Metropolitana", "14": "Región Metropolitana", "15": "Región Metropolitana",
    "16": "Región Metropolitana",
}
PROVINCIAS_CONOCIDAS = {
    # Arica y Parinacota / Tarapacá (se mantiene el prefijo histórico "01" del SII)
    "011": "Provincia de Arica", "012": "Provincia de Iquique", "013": "Provincia de Parinacota",
    # Antofagasta
    "021": "Provincia de Tocopilla", "022": "Provincia de Antofagasta", "023": "Provincia de El Loa",
    # Atacama
    "031": "Provincia de Chañaral", "032": "Provincia de Copiapó", "033": "Provincia de Huasco",
    # Coquimbo
    "041": "Provincia de Elqui", "042": "Provincia de Limarí", "043": "Provincia de Choapa",
    # Valparaíso
    "051": "Provincia de Isla de Pascua", "052": "Provincia de Petorca", "053": "Provincia de Valparaíso",
    "054": "Provincia de San Antonio", "055": "Provincia de Quillota",
    "056": "Provincia de San Felipe de Aconcagua", "057": "Provincia de Los Andes",
    # O'Higgins
    "061": "Provincia de Cachapoal", "062": "Provincia de Colchagua", "063": "Provincia de Cardenal Caro",
    # Maule
    "071": "Provincia de Curicó", "072": "Provincia de Talca", "073": "Provincia de Linares",
    "074": "Provincia de Cauquenes",
    # Ñuble / Biobío (se mantiene el prefijo histórico "08" del SII, de antes de que Ñuble
    # se separara como región propia en 2018)
    "081": "Provincia de Ñuble", "082": "Provincia de Concepción", "083": "Provincia de Arauco",
    "084": "Provincia del Biobío",
    # La Araucanía
    "091": "Provincia de Malleco", "092": "Provincia de Cautín",
    # Los Ríos / Los Lagos (se mantiene el prefijo histórico "10" del SII)
    "101": "Provincia de Valdivia", "102": "Provincia de Osorno", "103": "Provincia de Llanquihue",
    "104": "Provincia de Chiloé", "105": "Provincia de Palena",
    # Aysén
    "111": "Provincia de Aysén", "112": "Provincia de General Carrera", "113": "Provincia de Capitán Prat",
    "114": "Provincia de Coyhaique",
    # Magallanes
    "121": "Provincia de Última Esperanza", "122": "Provincia de Magallanes",
    "123": "Provincia de Tierra del Fuego", "124": "Provincia Antártica Chilena",
    # Región Metropolitana (el SII reparte sus comunas en 4 prefijos históricos "13"-"16";
    # la provincia de Santiago queda repartida entre los prefijos 131/141/151/161)
    "131": "Provincia de Santiago", "141": "Provincia de Santiago", "142": "Provincia de Chacabuco",
    "145": "Provincia de Talagante", "146": "Provincia de Melipilla", "151": "Provincia de Santiago",
    "161": "Provincia de Santiago", "163": "Provincia de Cordillera", "164": "Provincia de Maipo",
}


def zona_de(cod_sii):
    """Devuelve (región, provincia, conjunto_de_zonas) para un código SII de comuna."""
    if not cod_sii or not isinstance(cod_sii, str) or len(cod_sii) < 3:
        return None, None, set()
    p2, p3 = cod_sii[:2], cod_sii[:3]
    region = REGIONES.get(p2)
    if p3 == "081":
        region = "Región de Ñuble"
    elif p3 == "101":
        region = "Región de Los Ríos"
    elif p3 in ("011", "013"):
        region = "Región de Arica y Parinacota"
    elif p3 == "012":
        region = "Región de Tarapacá"
    prov = PROVINCIAS_CONOCIDAS.get(p3, f"Provincia (código {p3})")
    zonas = {f"PROV:{p3}", f"REG:{p2}"}
    if p2 in ("13", "14", "15", "16"):
        zonas.add("REG:RM")
    return region, prov, zonas


# ------------------------------------------------------------------------------
# 4. UTILIDADES DE TEXTO Y NÚMEROS
# ------------------------------------------------------------------------------
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7,
         "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}


def a_numero_chileno(s):
    """'83.952.908' -> 83952908 ; '7.785,48' -> 7785.48 ; '5.299' -> 5299"""
    s = str(s).strip().rstrip(".-").strip()
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(".", "")
    try:
        v = float(s)
        return int(v) if v == int(v) else v
    except ValueError:
        return None


def modalidad_desde_texto(texto):
    """REMOTO / PRESENCIAL / MIXTA-REVISAR / NO INDICADA, a partir del texto del remate."""
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return "NO INDICADA"
    t = normalizar(texto).lower()
    remoto = re.search(r"zoom|video ?conferencia|via remota|modalidad remota|forma remota|manera remota|"
                       r"remoto|en linea|plataforma|telematic|meet\.google|teams", t)
    presencial = re.search(r"(forma|manera|modo|modalidad|subasta|remate) presencial|presencialmente|"
                           r"en (las )?dependencias del tribunal|en la sala de remates|sala de audiencias", t)
    if remoto and presencial:
        return "MIXTA/REVISAR"
    if remoto:
        return "REMOTO"
    if presencial:
        return "PRESENCIAL"
    return "NO INDICADA"


# ------------------------------------------------------------------------------
# 5. VALOR DE LA UF  (en vivo desde mindicador.cl; nunca inventado)
# ------------------------------------------------------------------------------
_UF_CACHE = {}


def valor_uf(fecha):
    """Devuelve (valor, nota). nota: 'EXACTA' o 'UF DE HOY (aproximada)'. (None, motivo) si no se pudo."""
    if fecha is None or pd.isna(fecha):
        fecha = dt.datetime.now()
    fecha = pd.Timestamp(fecha).to_pydatetime()
    clave = fecha.strftime("%d-%m-%Y")
    if clave in _UF_CACHE:
        return _UF_CACHE[clave]
    resultado = (None, "no se pudo consultar la UF")
    try:
        r = requests.get(f"https://mindicador.cl/api/uf/{clave}", headers=HEADERS, timeout=30)
        if r.status_code == 200:
            serie = r.json().get("serie") or []
            if serie:
                resultado = (float(serie[0]["valor"]), "EXACTA")
        if resultado[0] is None:
            r = requests.get("https://mindicador.cl/api/uf", headers=HEADERS, timeout=30)
            if r.status_code == 200:
                serie = r.json().get("serie") or []
                for s in serie:
                    if str(s.get("fecha", ""))[:10] == fecha.strftime("%Y-%m-%d"):
                        resultado = (float(s["valor"]), "EXACTA")
                        break
                if resultado[0] is None and serie:
                    resultado = (float(serie[0]["valor"]), "UF DE HOY (aproximada)")
    except Exception as e:
        resultado = (None, f"no se pudo consultar la UF: {e}")
    _UF_CACHE[clave] = resultado
    return resultado


# ------------------------------------------------------------------------------
# 6. DIRECCIÓN  ->  ROL  (búsqueda en el catastro del SII)
# ------------------------------------------------------------------------------
TIPOS_VIA = {"CALLE", "CL", "AV", "AVDA", "AVENIDA", "PJE", "PSJE", "PSJ", "PASAJE", "CAMINO", "CAM", "CNO",
             "RUTA", "DIAGONAL", "DIAG", "CALLEJON", "CJN", "PASEO", "POBL", "POBLACION", "PARCELA"}
# OJO (19-11-2026, caso real "CNO. LA PALOMA 145 DPTO 510" (catastro) vs "LA PALOMA 145"
# (aviso)): "CNO" (abreviatura de "Camino") no estaba en la lista de tipos de vía, así
# que clave_calle() no lo quitaba del nombre - "CNO LA PALOMA" nunca calzaba contra "LA
# PALOMA" (nombres_compatibles exige que todas las palabras del lado corto estén en el
# largo, y "CNO" no aparece en "LA PALOMA"). Se agrega junto a "CAM"/"CAMINO", que ya
# estaban.
# OJO (19-11-2026, caso real "SARGENTO ALDEA 321 DEP 531 ED. 5"): el catastro también
# abrevia "departamento" como "DEP" (sin la O final), que no estaba en la lista - como
# ningún token calzaba con una marca de unidad conocida, el programa nunca cortaba ahí y
# terminaba leyendo "DEP 531 ED" como si fuera parte del NOMBRE de la calle y "5" (el
# número de EDIFICIO) como si fuera el número de la calle, perdiendo la dirección real
# por completo. Se agrega "DEP" como alias de "DEPTO".
# OJO (19-11-2026, caso real "CERRO MORENO 10500 CASA 35"): el catastro a veces escribe
# la palabra completa "CASA" en vez de la abreviatura "CS" - se agrega como alias.
MARCAS_UNIDAD = {"DP", "BX", "BD", "LC", "OF", "ES", "BO", "DPTO", "DEPTO", "DEP", "EST", "CS", "CASA",
                  "BOX", "BOD"}     # departamento, bodega, etc.
# OJO (19-11-2026, caso real "FLEMING 6889 BOX 15" / "NAPOLEON 2905 BOX 16", "NAPOLEON
# 2905 BOD 16"): el catastro también escribe estacionamiento y bodega con la palabra
# completa ("BOX"/"BOD"), no solo las abreviaturas de 2 letras ("BX"/"BD") que ya estaban
# contempladas - son 20.000+ filas en todo el catastro, no casos aislados. Sin esto,
# "BOX 15" se leía como parte del NOMBRE de la calle ("FLEMING 6889 BOX", número 15).
# OJO (19-11-2026, auditoría a fondo del bucket AMBIGUO pedida por Rodrigo): "CS" ya
# estaba en MARCAS_LOTE (se usaba solo para CORTAR el nombre de la calle), pero nunca
# se guardaba el número que trae detrás como un número de unidad comparable - muestra
# real: "LA LAGUNA 18947 CS 1010", "... CS 1012", "... CS 1014"... son CASAS distintas
# dentro del mismo condominio (mismo número de calle, una fila por casa), pero como el
# número de la casa se descartaba, todas esas filas quedaban con el mismo
# (nombre, número, unidad=None) - exactamente lo que vuelve "AMBIGUO" a casos reales
# donde el aviso SÍ dice la casa exacta (ej. "...Avenida Jorge Ross Ossa nº 1553 casa
# 191" -> catastro "...1553 CS 191"): 242 candidatos en vez de uno solo. Al agregar "CS"
# aquí (se sigue buscando primero en este set, antes que en MARCAS_LOTE), el número de
# casa se captura igual que ya se hace con depto/bodega/estacionamiento.
# OJO (12-11-2026, pedido explícito de Rodrigo tras comentario de Álvaro: "las
# publicaciones exigen rol y dirección... la ambigüedad se puede discernir al menos
# por un humano - hay que buscar la forma de automatizarlo"): muestra real de
# "AMBIGUO" mostró varios casos donde el catastro tiene, para el MISMO número de
# unidad, filas de TIPOS distintos (depto, bodega, estacionamiento/box, oficina,
# local) - ej. "COLOMBIA 7000 Nº41": 'DP 41' (depto), 'EST 41' (estacionamiento) y
# 'BD 41' (bodega), las tres con avalúos distintos. Un humano que lee "departamento
# N°41" en el aviso jamás dudaría entre esas tres filas - sabe que busca la fila
# marcada como departamento, no la bodega ni el estacionamiento. El código hasta
# ahora descartaba justo ese dato (qué palabra usó el aviso: "departamento" vs
# "bodega" vs "estacionamiento"...) en vez de aprovecharlo. Este mapeo agrupa las
# marcas del catastro por TIPO para poder cruzarlas contra el tipo que el aviso
# menciona explícitamente.
TIPO_DE_MARCA_UNIDAD = {
    "DP": "DEPTO", "DPTO": "DEPTO", "DEPTO": "DEPTO", "DEP": "DEPTO",
    "BD": "BODEGA", "BO": "BODEGA", "BOD": "BODEGA",
    "BX": "ESTACIONAMIENTO", "ES": "ESTACIONAMIENTO", "EST": "ESTACIONAMIENTO", "BOX": "ESTACIONAMIENTO",
    "OF": "OFICINA",
    "LC": "LOCAL",
    "CS": "CASA", "CASA": "CASA",
}
# Mismo mapeo, pero desde la PALABRA que puede aparecer en el texto libre del aviso
# ("departamento", "bodega", "estacionamiento", "box", "oficina", "local") hacia el
# mismo TIPO - para poder comparar lo que dice el aviso contra lo que trae el catastro.
TIPO_DE_PALABRA_UNIDAD = {
    "departamento": "DEPTO", "departamentos": "DEPTO", "depto": "DEPTO", "deptos": "DEPTO",
    "dpto": "DEPTO", "dptos": "DEPTO", "dp": "DEPTO",
    "bodega": "BODEGA", "bodegas": "BODEGA", "bod": "BODEGA",
    "estacionamiento": "ESTACIONAMIENTO", "estacionamientos": "ESTACIONAMIENTO",
    "box": "ESTACIONAMIENTO", "boxes": "ESTACIONAMIENTO",
    "oficina": "OFICINA", "oficinas": "OFICINA",
    "local": "LOCAL", "locales": "LOCAL",
    # OJO (19-11-2026, caso real "Avenida Jorge Ross Ossa nº 1553 casa 191"): "casa Nº
    # X" es la forma en que estos avisos identifican la vivienda exacta dentro de un
    # condominio de casas (varias casas comparten el mismo número de calle) - mapea al
    # mismo "CS" que ya usa el catastro para esto (ver TIPO_DE_MARCA_UNIDAD/MARCAS_UNIDAD).
    "casa": "CASA", "casas": "CASA",
    # OJO (20-11-2026, auditoría de "AMBIGUO (edificio: varias unidades)", ver OJO junto
    # a RE_UNIDAD más arriba): "unidad Nº X"/"vivienda número X" son la forma en que
    # varios condominios de casas describen la suya - el catastro, para estos mismos
    # casos reales, siempre las trae marcadas como "CS" (el mismo tipo que "casa").
    "unidad": "CASA", "unidades": "CASA", "vivienda": "CASA", "viviendas": "CASA",
}
# OJO (20-11-2026, casos reales "unidad 71 que corresponde al departamento 1201 A de
# la Torre A" / "Unidad Nº 210 correspondiente al departamento Nº A1701"): "unidad N"
# también se usa, en avisos de condominios de EDIFICIOS (no de casas), como un número
# interno/administrativo del condominio que NO es el identificador que trae el
# catastro - ahí mismo, a continuación, el aviso da el número real con un marcador
# específico ("departamento N"), que es el que SÍ calza con el catastro. Antes de
# agregar "unidad"/"vivienda" como marcador (ver OJO junto a RE_UNIDAD), no había
# ambigüedad posible: solo el marcador específico existía. Ahora que "unidad" también
# matchea, hay que decidir cuál de los dos usar cuando AMBOS aparecen - se usa esta
# lista para preferir siempre el marcador específico sobre uno genérico de esta lista.
_MARCADORES_UNIDAD_GENERICOS = {"unidad", "unidades", "vivienda", "viviendas"}
# OJO (auditoría 12-11-2026, pedido de Rodrigo): el catastro del SII usa a veces
# "L" (Lote) y "MA" (Manzana) como abreviatura SUELTA, ej. "TENERIFE 2233 L 71 MA
# 7" - sin "L" y "MA" en este set, el código de más abajo no cortaba ahí y leía
# mal la dirección completa (tomaba "7" como el número de la calle y "TENERIFE
# 2233 L 71 MA" como si fuera el nombre), haciendo que una calle que SÍ estaba en
# el catastro, con el número exacto del aviso, apareciera como "SIN COINCIDENCIA".
MARCAS_LOTE = {"LT", "LO", "L", "MZ", "M", "MA", "ST", "SI", "CA", "CS", "SITIO", "LOTE", "PARCELA", "KM", "MC", "MZA"}  # descriptores de loteo
ABREVIATURAS = {"GRAL": "GENERAL", "GRL": "GENERAL", "CDTE": "COMANDANTE", "PDTE": "PRESIDENTE", "CAP": "CAPITAN",
                "TTE": "TENIENTE", "ALM": "ALMIRANTE", "DR": "DOCTOR", "STA": "SANTA", "STO": "SANTO", "SN": "SAN",
                "SGTO": "SARGENTO", "MCAL": "MARISCAL", "CARD": "CARDENAL", "OBPO": "OBISPO", "AVDA": "AV",
                "PJE": "PJE", "PSJE": "PJE", "PASAJE": "PJE", "MED": "MEDIA",
                # OJO (20-11-2026, auditoría SIN COINCIDENCIA, caso real "Avenida Manuel
                # Rodríguez Norte Nº 37... estacionamiento E17", comuna Santiago): el
                # catastro abrevia los puntos cardinales que califican una calle numerada
                # ("NORTE"/"PONIENTE"/"ORIENTE") a "NTE"/"PTE"/"OTE" en algunas filas pero
                # no en otras de la MISMA calle ("M RODRIGUEZ NTE" vs el aviso "MANUEL
                # RODRIGUEZ NORTE") - sin esta normalización nunca calzaban, aunque
                # nombres_compatibles() ya sabría reconocer "M"="MANUEL" por inicial. Son
                # abreviaturas frecuentes a nivel nacional (NTE ~13.400 filas, PTE ~33.600,
                # OTE ~20.700), no un caso aislado.
                "NTE": "NORTE", "PTE": "PONIENTE", "OTE": "ORIENTE", "PNTE": "PONIENTE",
                # OJO (20-11-2026, mismo tipo de caso, calle "Los Magnolios Poniente
                # 1255"): "PNTE" es otra abreviatura de "PONIENTE" que el catastro usa
                # (~5.100 filas a nivel nacional) además de "PTE" - no es un caso
                # aislado de esa calle.
                # OJO (20-11-2026, auditoría SIN COINCIDENCIA, caso real "Calle 22 1/2
                # Norte A Nº 3643", Talca): el catastro ya normaliza "MED" -> "MEDIA"
                # (línea de arriba) para calles como "22 MED NORTE A", pero el aviso
                # escribe la misma calle con la fracción literal "1/2" en vez de la
                # palabra "media" - sin este mapeo, "1/2" nunca calzaba contra "MEDIA"
                # (son tokens distintos) y la calle quedaba SIN COINCIDENCIA aunque es
                # exactamente la misma calle, solo escrita de otra forma.
                "1/2": "MEDIA"}
NUM_PALABRAS = {"UNO": "1", "UN": "1", "DOS": "2", "TRES": "3", "CUATRO": "4", "CINCO": "5", "SEIS": "6", "SIETE": "7",
                "OCHO": "8", "NUEVE": "9", "DIEZ": "10", "ONCE": "11", "DOCE": "12", "TRECE": "13", "CATORCE": "14",
                "QUINCE": "15", "PRIMERO": "1", "PRIMER": "1", "SEGUNDO": "2", "TERCERO": "3", "TERCER": "3",
                # OJO (19-11-2026, auditoría del ROL explícito vs. catastro, pedido de
                # Rodrigo - caso real "calle Dieciocho de Septiembre" / "calle Veintiuno
                # de Mayo", dos nombres de calle MUY comunes en Chile, con fecha escrita
                # en palabras): el diccionario llegaba solo hasta "QUINCE" (15) - nombres
                # de calle con números más altos escritos en palabras (16 en adelante)
                # nunca se normalizaban, así que "DIECIOCHO DE SEPTIEMBRE" (aviso) nunca
                # calzaba contra "18 DE SEPTIEMBRE" (catastro). Se completa hasta 31
                # (cubre fechas de calendario, el patrón más común: 5 de Abril, 18 de
                # Septiembre, 21 de Mayo, etc.)
                "DIECISEIS": "16", "DIECISIETE": "17", "DIECIOCHO": "18", "DIECINUEVE": "19", "VEINTE": "20",
                "VEINTIUNO": "21", "VEINTIUN": "21", "VEINTIDOS": "22", "VEINTITRES": "23", "VEINTICUATRO": "24",
                "VEINTICINCO": "25", "VEINTISEIS": "26", "VEINTISIETE": "27", "VEINTIOCHO": "28", "VEINTINUEVE": "29",
                "TREINTA": "30", "TREINTAYUNO": "31"}
PALABRAS_COMUNES = {"GENERAL", "DOCTOR", "PRESIDENTE", "SANTA", "SANTO", "SAN", "NORTE", "SUR", "ORIENTE", "PONIENTE",
                    "LOS", "LAS", "DEL", "DE", "LA", "EL", "AV", "PJE", "CALLE", "CAPITAN", "COMANDANTE", "ALMIRANTE",
                    # OJO (20-11-2026, caso real "Calle 22 1/2 Norte A Nº 3643", Talca):
                    # "MEDIA" (ya normalizada desde "MED"/"1/2", ver ABREVIATURAS) es un
                    # calificador de calle tan genérico como NORTE/SUR/ORIENTE/PONIENTE
                    # (aparece en decenas de calles numeradas de ciudades con trazado en
                    # cuadrícula) - además, el catastro mismo la escribe de forma
                    # inconsistente en su texto crudo ("MED" en unas filas, el símbolo
                    # literal "1/2" en otras), así que nunca es un ancla de búsqueda SQL
                    # confiable: usarla como ancla (en vez de, por ejemplo, el número de
                    # la calle contiguo) hacía que la fila real nunca apareciera en el
                    # LIKE, aunque el nombre ya normalizado calzara perfecto.
                    "MEDIA"}

# OJO (auditoría 12-11-2026, pedido urgente de Rodrigo): la mayoría de los avisos
# judiciales redactan el número de la calle EN PALABRAS ("...calle General Mackenna
# número mil quinientos cincuenta y cinco...", "...Avenida Américo Vespucio número
# cuatro mil seiscientos cuarenta y uno...", "...con acceso por Avenida Santa Rosa
# cinco mil setecientos cuarenta y uno..."), no en dígitos. Antes estas dos regex
# solo reconocían el número si venía en dígitos (\d[\d.]*); como la gran mayoría de
# los avisos NO lo trae así, la dirección quedaba en blanco aunque el aviso SÍ la
# tuviera, texto plano, perfectamente legible.
#
# Para aceptar el número en palabras SIN arriesgar que el propio nombre de la calle
# se confunda con un número (ej. "calle Trinidad Ramírez 01010" - "Ramírez" no debe
# poder leerse como si fuera un número), el grupo de abajo solo acepta una racha de
# palabras que están LITERALMENTE en el vocabulario numérico español (uno, dos,
# ..., mil, ciento, quinientos, "y", etc.) - nunca una palabra cualquiera. Así,
# "Ramírez" nunca puede calzar ahí (no está en ese vocabulario) y el motor de regex
# retrocede hasta encontrar el verdadero número (en dígitos o en palabras,
# cualquiera que venga). Esto permite reconocer el número en palabras incluso SIN
# la palabra "número"/"Nº" por delante (ej. "...por Avenida Santa Rosa cinco mil
# setecientos cuarenta y uno, comuna..."), que es el otro patrón real encontrado.
_PALABRA_NUM_TOK = (r"(?:mil|ciento?s?|doscientos|doscientas|trescientos|trescientas|cuatrocientos|"
                     r"cuatrocientas|quinientos|quinientas|seiscientos|seiscientas|setecientos|"
                     r"setecientas|ochocientos|ochocientas|novecientos|novecientas|treinta|cuarenta|"
                     r"cincuenta|sesenta|setenta|ochenta|noventa|cero|uno|un|una|dos|tres|cuatro|cinco|"
                     r"seis|siete|ocho|nueve|diez|once|doce|trece|catorce|quince|diecis[eé]is|"
                     r"diecisiete|dieciocho|diecinueve|veinte|veintiun[o]?|veintid[oó]s|veintitr[eé]s|"
                     r"veinticuatro|veinticinco|veintis[eé]is|veintisiete|veintiocho|veintinueve|y)")
_GRUPO_NUMERO_VIA = (r"(\d[\d.]*|" + _PALABRA_NUM_TOK + r"(?:\s+" + _PALABRA_NUM_TOK + r"){0,6})")
RE_VIA_CON_MARCA = re.compile(
    r"(?i)\b(calle|avenida|avda\.?|av\.?|pasaje|psje\.?|pje\.?|camino|diagonal|callej[oó]n|paseo)\s+"
    # OJO (19-11-2026, auditoría del ROL explícito vs. catastro, caso real "Avenida
    # Irarrázaval NÚMEROS 4.846, 4.852 Y 4.856" - el inmueble abarca varios números
    # seguidos): "número" en PLURAL ("números", cuando el aviso da varios números de
    # calle juntos) no calzaba con el marcador (solo aceptaba singular) - esta regex
    # nunca se activaba y se caía a RE_VIA_SIN_MARCA, que al no tener marcador que
    # cortar, se tragaba la palabra "NUMEROS" completa como si fuera parte del
    # NOMBRE de la calle ("IRARRAZAVAL NUMEROS"), rompiendo la comparación contra el
    # catastro. Se acepta también el plural.
    # OJO (20-11-2026, caso real "ubicado en calle Galvarino n.º 3780"): la RAE
    # abrevia "número" como "n.º" (con el punto ENTRE la "n" y la "º", no después) -
    # una forma tan válida y común como "Nº"/"N°" pegados, pero antes solo se
    # aceptaba el punto DESPUÉS de la marca ("Nº." pero no "n.º"), así que esta
    # variante no cortaba nunca y la "n" quedaba pegada al NOMBRE de la calle
    # ("GALVARINO N" en vez de "GALVARINO"), rompiendo la comparación contra el
    # catastro. Se acepta también el punto ANTES de la marca.
    r"([^,;]{1,55}?)\s*,?\s*(?:N\.?\s*[º°o]\.?\s*|n[uú]meros?\s+|#\s*)" + _GRUPO_NUMERO_VIA)
# OJO (auditoría 12-11-2026): sin la palabra "número"/"Nº" por delante, es solo
# "calle NOMBRE <algo>" - pero como _GRUPO_NUMERO_VIA ya está restringido al
# vocabulario numérico (ver arriba), no hay ambigüedad real: una palabra del
# nombre de la calle que no sea número no puede calzar ahí.
RE_VIA_SIN_MARCA = re.compile(
    r"(?i)\b(calle|avenida|avda\.?|av\.?|pasaje|psje\.?|pje\.?|camino|diagonal|callej[oó]n|paseo)\s+"
    r"([^,;\d]{1,55}?)\s+" + _GRUPO_NUMERO_VIA + r"\b")
# OJO (auditoría 12-11-2026, pedido de Rodrigo: "qué crees tú que sea lo más indicado" -
# muestra real del bloque "NO SE PUDO LEER LA DIRECCION"): varios avisos reales dan la
# dirección completa SIN ninguna de las palabras de arriba por delante - el aviso ya dijo
# "ubicado en"/"con acceso por" y da el nombre de la calle directo, sin repetir "calle" o
# "avenida" (casos reales: "con acceso por Américo Vespucio Nº 0484", "ubicado en Salvador
# Allende Nº 341", "ubicado en Alcalde Miguel Rojas Acuña 0428"). Se agregan dos variantes
# más (con/sin marca de número, igual que arriba) ancladas a esas frases en vez de a un
# tipo de vía - se agregan DESPUÉS de las de arriba en el orden de búsqueda (ver
# extraer_direccion_texto) porque son más genéricas y por lo tanto más arriesgadas: el
# filtro de "es la dirección del TRIBUNAL, no de la propiedad" que ya existe (ver más abajo)
# sigue aplicando igual, y es el que evita que esto capture frases como "el Juzgado...,
# ubicado en Rengifo Nº 240" (la oficina del tribunal, no la propiedad) - verificado con
# una prueba real que ya existía (AVISO_PRUEBA_1).
# OJO (12-11-2026, muestra real de "NO SE PUDO LEER LA DIRECCION"): caso real
# "...con acceso general por AV..." - el "general" no estaba contemplado (solo
# "principal" u omitido), así que este aviso se perdía entero aunque la
# dirección SÍ estaba escrita de forma reconocible.
# OJO (19-11-2026, caso real "...el departamento Nº 641... ubicados en Condominio Lo
# Curro, José Manuel Balmaceda 825, Reñaca, Viña del Mar"): cuando el nombre del
# condominio/edificio/villa va ANTES de la calle real, separado por una coma, el grupo
# de la calle (que excluye comas a propósito, para no comerse basura) nunca llegaba a
# "José Manuel Balmaceda 825" porque la coma lo cortaba antes. Se agrega una cláusula
# opcional que salta justo ese prefijo ("Condominio/Edificio/Villa/Conjunto/Block/
# Población/Loteo/Parque NOMBRE, ") antes de capturar la calle real - solo para esas
# palabras conocidas, para no arriesgar capturar basura como si fuera un prefijo.
_PREFIJO_COMPLEJO_OPC = (r"(?:(?:Condominio|Edificio|Villa|Conjunto(?:\s+Habitacional)?|"
                         r"Block|Poblaci[oó]n|Loteo|Parque)\s+[^,;\d]{1,40},\s*)?")
RE_VIA_UBICADO_CON_MARCA = re.compile(
    r"(?i)\b(ubicad[oa]s?\s+(?:principalmente\s+)?(?:en\s+)?|con\s+acceso(?:\s+(?:principal|general))?\s+(?:por|a)\s+)"
    + _PREFIJO_COMPLEJO_OPC +
    # OJO (20-11-2026, ver RE_VIA_CON_MARCA más arriba para el porqué): misma
    # variante "n.º" (punto antes de la marca, no después).
    r"([^,;\d]{1,55}?)\s*,?\s*(?:N\.?\s*[º°o]\.?\s*|n[uú]meros?\s+|#\s*)" + _GRUPO_NUMERO_VIA)
RE_VIA_UBICADO_SIN_MARCA = re.compile(
    r"(?i)\b(ubicad[oa]s?\s+(?:principalmente\s+)?(?:en\s+)?|con\s+acceso(?:\s+(?:principal|general))?\s+(?:por|a)\s+)"
    + _PREFIJO_COMPLEJO_OPC +
    r"([^,;\d]{1,55}?)\s+" + _GRUPO_NUMERO_VIA + r"\b")
# OJO (19-11-2026, caso real "Inmueble ubicado Manuel Rodríguez N° 123" - auditoría NO
# SE PUDO LEER): "ubicado" sin la palabra "en" después (sin ese "en" que las dos regex
# de arriba exigían) también es una forma real de redactarlo - se deja "en" como
# opcional en vez de obligatorio, sin tocar la rama "con acceso... por/a" que ya exige
# su propia preposición.
# OJO (19-11-2026, casos reales "inmueble Teniente Ponce Nº 2170" y "rematar inmueble
# Saturnino Epulef Nº 346" - mismos auditoría): ni siquiera traen "calle"/"avenida" ni
# "ubicado" - el nombre de la calle sigue DIRECTO a la palabra que describe la
# propiedad ("inmueble"/"propiedad"/"vivienda"). Se agrega esta variante, la más
# genérica y arriesgada de todas (por eso va AL FINAL del orden de búsqueda, ver
# extraer_direccion_texto) - exige SIEMPRE la marca "Nº"/"número" explícita (nunca la
# variante "sin marca") para no confundir cualquier frase con un número suelto con una
# dirección real, y se excluyen palabras que casi siempre preceden a un lote/parcela/
# registro/tribunal en vez de a una calle (ver _EXCLUIR_INMUEBLE_DIRECTO), para no
# gastar búsquedas en el catastro con nombres que de entrada no son calles.
_EXCLUIR_INMUEBLE_DIRECTO = re.compile(
    r"(?i)^(lote|parcela|sitio|rol|fojas|registro|juzgado|tribunal|causa|secretar[ií]a|"
    r"notar[ií]a|conservador|conjunto|condominio|villa|poblaci[oó]n|loteo|proyecto|"
    r"sector|hijuela|fundo|t[ií]tulo|cooperativa|manzana|block|torre|edificio|depto|"
    r"departamento|bodega|estacionamiento|unidad|casa|cuenta|resto|derecho)")
RE_VIA_INMUEBLE_DIRECTO = re.compile(
    r"(?i:\b(inmueble|propiedad|vivienda)\s+)"
    # OJO: a diferencia de las otras regex de esta familia, ESTA se deja a propósito
    # case-SENSITIVE para el nombre de la calle (solo el gatillo "inmueble/propiedad/
    # vivienda" y el número son case-insensitive, con (?i:...) por partes) - un nombre
    # propio real (de calle o de persona) siempre empieza con mayúscula, aun en avisos
    # TODO EN MAYÚSCULAS ("SAN MARTÍN") - exigir mayúscula de verdad es lo que impide
    # que una frase de relleno en minúscula ("inmueble consistente en Lote Nº 21") se
    # cuele como si fuera un nombre de calle (con (?i) global esa frase SÍ se colaba -
    # se detectó con una prueba real antes de subir esto).
    r"([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑa-záéíóúñ]*(?:\s+[A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑa-záéíóúñ]*){0,3})\s*,?\s*"
    # OJO (20-11-2026, ver RE_VIA_CON_MARCA más arriba para el porqué): misma
    # variante "n.º" (punto antes de la marca, no después).
    r"(?i:N\.?\s*[º°o]\.?\s*|n[uú]mero\s+)"
    r"(\d[\d.]*|(?i:" + _PALABRA_NUM_TOK + r"(?:\s+" + _PALABRA_NUM_TOK + r"){0,6}))")
# Palabras numéricas españolas (hasta 999.999) para "traducir" un número de calle
# escrito en palabras a un entero - ver a_numero_chileno_o_palabras() más abajo.
_UNIDADES_PALABRA = {"cero": 0, "uno": 1, "un": 1, "una": 1, "dos": 2, "tres": 3, "cuatro": 4, "cinco": 5,
                      "seis": 6, "siete": 7, "ocho": 8, "nueve": 9, "diez": 10, "once": 11, "doce": 12,
                      "trece": 13, "catorce": 14, "quince": 15, "dieciseis": 16, "diecisiete": 17,
                      "dieciocho": 18, "diecinueve": 19, "veinte": 20, "veintiuno": 21, "veintiun": 21,
                      "veintidos": 22, "veintitres": 23, "veinticuatro": 24, "veinticinco": 25,
                      "veintiseis": 26, "veintisiete": 27, "veintiocho": 28, "veintinueve": 29}
_DECENAS_PALABRA = {"treinta": 30, "cuarenta": 40, "cincuenta": 50, "sesenta": 60, "setenta": 70,
                     "ochenta": 80, "noventa": 90}
_CENTENAS_PALABRA = {"cien": 100, "ciento": 100, "doscientos": 200, "doscientas": 200, "trescientos": 300,
                      "trescientas": 300, "cuatrocientos": 400, "cuatrocientas": 400, "quinientos": 500,
                      "quinientas": 500, "seiscientos": 600, "seiscientas": 600, "setecientos": 700,
                      "setecientas": 700, "ochocientos": 800, "ochocientas": 800, "novecientos": 900,
                      "novecientas": 900}


def _parsear_centena_palabras(toks, i):
    """Desde toks[i], lee [centena] [decena [y unidad] | unidad] (0-999). Devuelve (valor, i_siguiente)."""
    valor = 0
    if i < len(toks) and toks[i] in _CENTENAS_PALABRA:
        valor += _CENTENAS_PALABRA[toks[i]]
        i += 1
    if i < len(toks) and toks[i] in _DECENAS_PALABRA:
        valor += _DECENAS_PALABRA[toks[i]]
        i += 1
        if i + 1 < len(toks) and toks[i] == "y" and toks[i + 1] in _UNIDADES_PALABRA and _UNIDADES_PALABRA[toks[i + 1]] <= 9:
            valor += _UNIDADES_PALABRA[toks[i + 1]]
            i += 2
    elif i < len(toks) and toks[i] in _UNIDADES_PALABRA:
        valor += _UNIDADES_PALABRA[toks[i]]
        i += 1
    return valor, i


def _numero_desde_palabras(texto):
    """'cuatro mil seiscientos cuarenta y uno' -> 4641. Lee solo el PREFIJO reconocible
    del texto (se detiene en la primera palabra que no es parte de un número: así
    "...cuarenta y uno guión A" entrega 41, no falla por el "guión A" que sigue).
    Devuelve None si ni la primera palabra es un número reconocido."""
    toks = normalizar(texto).lower().replace("-", " ").split()
    i = 0
    total = 0
    consumido = 0
    val_miles, j = _parsear_centena_palabras(toks, 0)
    if j < len(toks) and toks[j] == "mil":
        total += (val_miles if val_miles else 1) * 1000
        i = j + 1
        consumido = i
    val_resto, k = _parsear_centena_palabras(toks, i)
    if k > i:
        total += val_resto
        consumido = k
    if consumido == 0:
        return None
    return total


def a_numero_chileno_o_palabras(s):
    """Como a_numero_chileno(), pero si no son dígitos intenta leerlo como número
    escrito en palabras ("mil quinientos cincuenta y cinco" -> 1555)."""
    v = a_numero_chileno(s)
    if v is not None:
        return v
    return _numero_desde_palabras(s)
# OJO (llamada Álvaro 12-11-2026): "departamentoS 1704" (plural) también es una
# variante real, no solo "departamento" singular.
# OJO (12-11-2026, misma auditoría de TIPO_DE_MARCA_UNIDAD): antes esta regex SOLO
# reconocía "departamento/depto/dpto/dp" - si el aviso decía "bodega Nº41" o
# "estacionamiento Nº8", ese dato se perdía por completo (ni siquiera quedaba
# guardado para comparar contra el catastro). Se agregan bodega/estacionamiento/
# box/oficina/local como alternativas, y se nombra el grupo que las captura
# ("tipo") para poder distinguir cuál palabra fue la que calzó.
# OJO (19-11-2026, caso real "el local número cuarenta... calle Merced número
# ochocientos treinta y dos"): "locales?" como estaba escrito significa literalmente
# "locale" o "locales" (la "e" es parte del literal, no del sufijo plural) - por eso
# NUNCA calzaba con la forma singular "local", que es la más común en los avisos.
# Se corrige a "local(?:es)?" para que matchee tanto "local" como "locales".
# OJO (20-11-2026, auditoría de "AMBIGUO (edificio: hay varias unidades)" - 15 casos
# reales revisados uno por uno, pedido de Rodrigo: "busca tus propios criterios...
# audítate"): en la gran mayoría de estos 15, el aviso SÍ decía la unidad exacta, pero
# esta regex no la encontraba por 3 motivos reales distintos (nunca por falta de
# información, siempre por un formato no contemplado - justo el tipo de caso
# "inadmisible" que hay que corregir):
#  1) "unidad"/"vivienda" como palabra-marca NUNCA estaban en el grupo "tipo" (solo
#     departamento/bodega/estacionamiento/oficina/local/casa) - casos reales "la unidad
#     o vivienda Nº 66", "vivienda número cuarenta y cinco", "la Unidad número
#     doscientos ochenta y uno". Se agregan ambas (mapean a "CASA", el mismo tipo que ya
#     usa el catastro con la marca "CS" para estos condominios de casas/viviendas - así
#     lo confirman los candidatos reales de catastro de estos mismos casos).
#  2) la letra de la unidad, cuando viene ANTES del número, exigía un GUIÓN entre
#     medio ("A-146") - pero en los avisos reales viene pegada sin separador ("D54",
#     "b2004") o con solo un espacio y sin guión ("B ciento doce", "A 146"). Se hace el
#     guión opcional (ya no obligatorio) en ambas posiciones del número.
#  3) "unidad signada con el Nº 129" - a veces hay 1 a 3 palabras de relleno entre la
#     palabra-marca y el "Nº"/"número" (antes se exigía que vinieran pegados). Se
#     permite ese relleno acotado, SIN relajar la exigencia de que el "Nº"/"número"
#     explícito siga apareciendo (nunca se infiere un número solo por cercanía).
RE_UNIDAD = re.compile(r"(?i)\b(?P<tipo>departamentos?|deptos?\.?|dptos?\.?|dp\.?|"
                       r"bodegas?|bod\.?|estacionamientos?|boxe?s?|oficinas?|local(?:es)?|casas?|"
                       r"unidad(?:es)?|viviendas?)"
                       r"(?:\s*(?:n[º°o.]*\s*|n[uú]mero\s+)?|(?:\s+\w+){1,3}\s+(?:n[º°o.]*\s*|n[uú]mero\s+))"
                       r"(?P<num>(?:[A-Za-z]\s?-?\s?)?(?:\d{1,5}|" + _PALABRA_NUM_TOK + r"(?:\s+" + _PALABRA_NUM_TOK +
                       r"){0,6})(?:\s?-?\s?[A-Za-z]\b|[A-Za-z]\b)?)")


def _buscar_unidad_preferida(ventana):
    """Como RE_UNIDAD.search(ventana), pero si hay varios calces en la misma ventana
    (caso real: "unidad 71 que corresponde al departamento 1201 A") prefiere el
    marcador específico (departamento/bodega/estacionamiento/box/oficina/local/casa)
    sobre uno genérico (unidad/vivienda, ver _MARCADORES_UNIDAD_GENERICOS) - el
    genérico solo se usa cuando es el único presente."""
    especifico, generico = None, None
    for cand in RE_UNIDAD.finditer(ventana):
        if cand.group("tipo").lower().rstrip(".") in _MARCADORES_UNIDAD_GENERICOS:
            if generico is None:
                generico = cand
        elif especifico is None:
            especifico = cand
        if especifico is not None:
            break
    return especifico if especifico is not None else generico
# OJO (19-11-2026, caso real "departamento nº 203, edificio o escalera nº j Condominio
# San Pablo"): cuando un edificio grande repite el mismo número de depto en varias
# escaleras/torres (ej. "SAN PABLO 1825 ESC M DEPTO 203", "...ESC N DEPTO 203"...), la
# letra de la escalera es el dato que distingue una unidad real de otra - y el aviso
# SÍ la dice, con todas sus letras, justo al lado del depto. Antes esto se perdía por
# completo (no había ninguna regex que lo buscara), dejando 18 candidatos idénticos en
# vez de uno solo. Se busca por separado (no es parte del número de depto) y, si se
# encuentra, se usa como la "letra" de la unidad - mismo campo que ya existe para
# cuando la letra viene pegada al número ("1207-C").
RE_ESCALERA = re.compile(r"(?i)\b(?:escalera|torre)\s*(?:n[º°o.]*\s*|n[uú]mero\s+)?([A-Za-z])\b")
# OJO (19-11-2026, auto-corrección: caso real "edificio o escalera nº j"): "edificio"
# se descarta como palabra-gatillo (muy genérica, y en frases como "edificio o
# escalera nº J" capturaba la "o" - la conjunción, no la letra real) - "escalera" y
# "torre" son mucho más específicas y no tienen ese problema.
# Mismo dato, del lado del catastro: "SAN PABLO 1825 ESC M DEPTO 203" trae la letra de
# escalera como token suelto "ESC M" ANTES de la marca de unidad (DEPTO/BD/...) - hoy se
# perdía igual que del lado del aviso (ver RE_ESCALERA más arriba).
_RE_ESC_CATASTRO = re.compile(r"\bESC\.?\s*([A-Z])\b")
PALABRAS_PROPIEDAD = re.compile(r"(?i)inmueble|propiedad|departamento|depto|casa|sitio|lote|vivienda|"
                                r"bien ra[ií]z|parcela|local comercial|unidad")
# OJO (20-11-2026, auditoría AMBIGUO, caso real "Notaría de don Álvaro Valdebenito,
# ubicada en calle Hochstetter Nº 560... el inmueble ubicado en calle Corvalán Nº
# 1336"): el remate ante juez árbitro partidor a veces se celebra en una NOTARÍA, no en
# un tribunal - esa dirección tampoco es la de la propiedad, pero "notaría" no estaba
# en la lista y la dirección de la notaría se tomaba por error como si fuera la del
# inmueble, dejando la dirección real (más adelante en el mismo texto) sin usar.
# OJO (20-11-2026, auditoría SIN COINCIDENCIA, caso real "...en dependencias del
# oficio del notario Carlos Cristóbal Aylwin Domingo, Av. Alessandri 1609... se
# rematará... bien raíz ubicado en la comuna de Rinconada..."): "notaría" (la
# institución) ya estaba en la lista, pero no "notario" (la persona) - un redactado
# tan común como el otro para referirse al mismo lugar ("oficio del notario X") y
# con el mismo problema: la dirección del notario se tomaba por la del inmueble.
# OJO (20-11-2026, mismo caso real): el MISMO aviso repite la dirección del notario
# una segunda vez más adelante en el texto ("...quedando el documento en custodia
# del actuario del proceso, don Carlos Cristóbal Aylwin Domingo, en su oficio de
# Avenida Alessandri N°1609...") sin la palabra "notario" cerca - esta vez dice
# "actuario" (otro cargo del tribunal/notaría que también puede tener oficio
# propio). Como la búsqueda prueba varias formas de regex en orden y la primera
# que no se descarta gana, esta segunda mención (sin "notario" cerca) se aceptaba
# igual aunque la primera mención de la misma dirección sí se había descartado.
PALABRAS_TRIBUNAL = re.compile(r"(?i)juzgado|tribunal|secretar[ií]a|domicilio|notar[ií]a|notario|actuario")


# OJO (auditoría 12-11-2026, pedido de Rodrigo: "qué crees tú que debiera ocurrir
# para acercarnos al 90%"): probé una comparación por similitud de texto genérica como
# alternativa a seguir agregando reglas una por una, pero medida contra pares reales de
# la muestra de hoy, NO es segura: el caso real que SÍ es la misma calle ("EL PERAL" vs
# "LOS PERALES", similitud 0.74) queda DENTRO del rango de varios casos que son calles
# distintas de verdad ("CORONEL SOUPER" vs "CORONEL BUERAS", similitud 0.79 - MÁS alta
# que el caso real) - no hay un umbral que los separe sin crear falsos positivos (asignar
# un ROL equivocado es peor que no asignar ninguno). Se descarta esa vía. En su lugar,
# el caso real sí se explica EN PARTE con un ajuste puntual y seguro: los artículos
# genéricos (el/la/los/las/del/de) no distinguen una calle de otra, y el catastro y los
# avisos no siempre coinciden en cuál usar ("EL VALLE" = "DEL VALLE") - se ignoran SOLO
# al comparar en nombres_compatibles() (nunca en clave_calle(), que también genera el
# texto que se MUESTRA al usuario en el Excel - ahí "Pasaje El Sauco" debe seguir
# diciendo "El Sauco", no "Sauco": se detectó con una prueba que ya existía, que
# confirmó justo esto). OJO: esto NO alcanza a resolver el caso "EL PERAL" vs "LOS
# PERALES" completo - ahí además cambia el plural con "-ES" (no solo "-S", que es lo
# único que ya simplifica clave_calle), y agregar esa regla a ciegas arriesga falsos
# positivos con apellidos reales que terminan en "-ES" (Cortés, Valdés, Reyes...) - se
# deja sin resolver a propósito en vez de adivinar.
ARTICULOS = {"EL", "LA", "LOS", "LAS", "DEL", "DE"}


def clave_calle(nombre):
    """Normaliza el nombre de una calle: sin tipo (PJE, AV...), abreviaturas expandidas,
    números en palabras como dígitos y plurales simplificados (Garrochas = Garrocha).
    OJO: conserva artículos (el/la/los/las/del/de) porque este texto también se muestra
    al usuario - ver nombres_compatibles() para la comparación que sí los ignora."""
    toks = normalizar(nombre).replace(".", " ").split()
    while toks and toks[0] in TIPOS_VIA:
        toks = toks[1:]
    out = []
    for t in toks:
        t = ABREVIATURAS.get(t, t)
        t = NUM_PALABRAS.get(t, t)
        if len(t) > 4 and t.endswith("S") and not t.isdigit():
            t = t[:-1]
        out.append(t)
    nombre_out = " ".join(out)
    # OJO (20-11-2026, auditoría comuna "Avenida Padre Hurtado 621, Maipú" - caso real
    # "Condominio Altos de San Martín... de Avenida Padre Hurtado 621"): el aviso dice
    # "Padre Hurtado" (el nombre popular del sacerdote, hoy canonizado San Alberto
    # Hurtado), pero el catastro registra las unidades de ese mismo condominio bajo su
    # nombre completo "San Alberto Hurtado" (verificado con el catastro real de Maipú:
    # los números de la calle coinciden exactamente entre ambas variantes - 402, 590,
    # 695 - y son el mismo condominio, solo que el lote matriz quedó con "Padre Hurtado"
    # y cada depto individual con "San Alberto Hurtado"). Se repite en otras 13 comunas
    # del catastro completo con el mismo patrón (una grafía predomina, la otra aparece
    # suelta) - no son dos calles distintas, es la misma calle con dos nombres usados
    # indistintamente. Se canonizan ambas a "PADRE HURTADO" (aplica por igual al nombre
    # del aviso y al del catastro, como el resto de esta función).
    nombre_out = re.sub(r"\bSAN ALBERTO HURTADO\b", "PADRE HURTADO", nombre_out)
    return nombre_out


def nombres_compatibles(a, b):
    """Igual, o iguales salvo iniciales ('C GOYENECHEA' = 'CANDELARIA GOYENECHEA'), o uno contenido en el otro (>=2 palabras)."""
    if a == b:
        return True
    # Artículos genéricos (el/la/los/las/del/de): no distinguen una calle de otra, y el
    # catastro y los avisos no siempre coinciden en cuál usar ("EL VALLE" vs "DEL VALLE").
    # Se ignoran SOLO aquí, para la comparación - nunca en clave_calle(), que también
    # genera el texto que se muestra al usuario (ahí "El Sauco" debe seguir diciendo
    # "El Sauco", no "Sauco").
    sa = [t for t in a.split() if t not in ARTICULOS] or a.split()
    sb = [t for t in b.split() if t not in ARTICULOS] or b.split()
    a, b = " ".join(sa), " ".join(sb)
    if a == b:
        return True
    ta, tb = a.split(), b.split()
    if len(ta) == len(tb) and all(x == y or (len(x) == 1 and y.startswith(x)) or (len(y) == 1 and x.startswith(y))
                                  for x, y in zip(ta, tb)):
        return True
    corto, largo = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    if len(corto) >= 2 and all(w in largo for w in corto):
        return True
    # OJO (auditoría 12-11-2026, pedido de Rodrigo - caso real "GUSTAVO CABELLO OLGUIN"
    # (aviso) vs "P GUSTAVO CABELLO" (catastro)): el catastro a veces antepone una sola
    # letra suelta que clave_calle() no reconoce como tipo de vía (aquí "P", probablemente
    # de "Pasaje"), lo que deja el nombre desalineado (una palabra de más al inicio Y una
    # de menos al final) aunque el total de palabras sea igual - la contención de arriba
    # no lo detecta porque compara contra la lista SIN recortar. Se repite SOLO la
    # contención (nunca la regla de la última palabra sola, que exige una señal más fuerte)
    # quitando una posible letra suelta al inicio de cualquiera de los dos lados. Esto NO
    # se aplica cuando AMBOS lados quedarían reducidos a una sola palabra (ej. "A
    # GONZALEZ" vs "B GONZALEZ" -> "GONZALEZ"="GONZALEZ"): ahí la letra inicial es la
    # única información que distingue dos calles distintas, así que igualarlas sería un
    # falso positivo real, no una variante de escritura.
    ta2 = ta[1:] if len(ta) > 1 and len(ta[0]) == 1 else ta
    tb2 = tb[1:] if len(tb) > 1 and len(tb[0]) == 1 else tb
    if (ta2, tb2) != (ta, tb) and not (len(ta2) == 1 and len(tb2) == 1):
        corto2, largo2 = (ta2, tb2) if len(ta2) <= len(tb2) else (tb2, ta2)
        if len(corto2) >= 2 and all(w in largo2 for w in corto2):
            return True
    # OJO (llamada Álvaro 12-11-2026, caso real "Jaime Guzmán Errázuriz" / catastro SII
    # que solo trae "Errázuriz"): el catastro a veces trunca nombres de calle largos,
    # dejando solo la ÚLTIMA palabra. Se permite ese caso puntual - una sola palabra,
    # larga y distintiva (>=7 letras), que coincida con la última palabra del nombre
    # completo (así es como trunca realmente el SII, no una palabra cualquiera al azar) -
    # para no abrir la puerta a falsos positivos con palabras cortas o genéricas.
    if len(corto) == 1 and len(corto[0]) >= 7 and largo and corto[0] == largo[-1]:
        return True
    # OJO (13-11-2026, pedido explícito de Rodrigo: revisar a fondo "SIN COINCIDENCIA" y
    # distinguir casos donde la información SÍ está en el aviso pero no se está leyendo bien,
    # de casos genuinamente irresolubles). Al revisar con el catastro real y los avisos reales
    # completos, un patrón concreto y repetido: el catastro SII a veces junta las iniciales de
    # DOS o TRES nombres de pila seguidos en un solo token pegado ("JM CARRERA" = "JOSE MIGUEL
    # CARRERA"; "JP ALESSANDRI" = "JOSE PEDRO ALESSANDRI") - distinto del caso de una sola
    # letra suelta por palabra que ya se maneja arriba. Se exige que el resto de las palabras
    # (antes y después de las iniciales) calcen exactas, y que el token de iniciales no sea una
    # palabra real conocida (PALABRAS_COMUNES) para no confundir "SAN"/"LOS"/etc. con iniciales.
    def _iniciales_combinadas(corto2, largo2):
        li = 0
        for tok in corto2:
            if li < len(largo2) and (tok == largo2[li] or (len(tok) == 1 and largo2[li].startswith(tok))):
                li += 1
                continue
            if 2 <= len(tok) <= 3 and tok.isalpha() and tok not in PALABRAS_COMUNES:
                calzo = False
                for span in (2, 3):
                    if li + span <= len(largo2) and "".join(w[0] for w in largo2[li:li + span]) == tok:
                        li += span
                        calzo = True
                        break
                if calzo:
                    continue
            return False
        return li == len(largo2)
    if _iniciales_combinadas(ta, tb) or _iniciales_combinadas(tb, ta):
        return True
    return False


def parsear_unidad(txt):
    """'1207-C' / 'C-403' / '101 -A' -> ('1207','C') ; sin letra -> ('803','') ;
    'dos mil setecientos trece' -> ('2713', '') ; 'B ciento doce' -> ('112', 'B')"""
    nums = [x.lstrip("0") for x in re.findall(r"\d+", txt or "")]
    nums = [x for x in nums if x]
    if not nums:
        # OJO (llamada Álvaro 12-11-2026, casos Inglaterra/San Isidro): el número de
        # departamento también puede venir ÍNTEGRAMENTE en palabras ("departamento
        # número dos mil setecientos trece"), sin ningún dígito - se intenta convertir
        # la frase completa con el mismo traductor ya usado para el número de calle.
        t = (txt or "").strip()
        # OJO (20-11-2026, auditoría "AMBIGUO (edificio: varias unidades)", caso real
        # "Bodega B ciento doce"): cuando ADEMÁS hay una letra de unidad pegada al número
        # en palabras (antes o después), _numero_desde_palabras() recibía la letra
        # mezclada con las palabras del número y fallaba por completo (ninguna palabra
        # numérica reconocida empieza con "B ciento..." como frase única) - se perdía
        # la unidad entera por un dato que SÍ estaba, solo que acompañado de su letra.
        # Se separa la letra (al principio o al final, pegada a un espacio) ANTES de
        # traducir el resto como número en palabras.
        letra_prefijo = ""
        m_letra = re.match(r"(?i)^([A-Za-z])\s+(.*)$", t)
        if m_letra:
            letra_prefijo, t = m_letra.group(1).upper(), m_letra.group(2)
        else:
            m_letra = re.match(r"(?i)^(.*)\s+([A-Za-z])$", t)
            if m_letra:
                t, letra_prefijo = m_letra.group(1), m_letra.group(2).upper()
        v = _numero_desde_palabras(t)
        if v is None:
            return None
        return (str(v), letra_prefijo)
    letras = "".join(re.findall(r"[A-Za-z]", txt or "")).upper()
    return (nums[0], letras[:2])


def extraer_ubicacion_cruda(texto):
    """Cuando extraer_direccion_texto() no logra reconocer una dirección con calle y
    número (ej. parcelas/lotes rurales como "Lote 21 de la subdivisión de la Parcela
    15 del Proyecto de Parcelación..."), se guarda igual un fragmento crudo de cómo el
    aviso describe la ubicación, en vez de dejar la celda completamente vacía. Pedido
    explícito de Álvaro (llamada 12-11-2026, caso San Fernando): "no llegar al rol,
    pero sí como copiar y pegar eso"."""
    if "Detalle:" in texto:
        texto = texto.split("Detalle:", 1)[1]
    m = PALABRAS_PROPIEDAD.search(texto)
    if not m:
        return None
    inicio = texto.rfind(".", 0, m.start())
    inicio = inicio + 1 if inicio != -1 else max(0, m.start() - 40)
    fragmento = re.sub(r"\s+", " ", texto[inicio:m.start() + 220]).strip(" .,")
    return fragmento[:220] or None


def extraer_direccion_texto(texto):
    """Busca una calle y número de la PROPIEDAD en un texto libre (descarta la dirección del tribunal).
    Devuelve dict(nombre, numero, unidad) o None."""
    # OJO (auditoría 12-11-2026, pedido urgente de Rodrigo): el formato "Publicación
    # Martillero" (liquidaciones, concursal) trae SIEMPRE, antes de describir el
    # inmueble real, la "Dirección del Remate" - que es la OFICINA del liquidador
    # donde se transmite el remate (ej. "Avenida del Valle Sur 577 oficina 503,
    # Huechuraba"), NO la ubicación de la propiedad. El inmueble real se describe
    # recién después de la palabra "Detalle:". Sin este filtro, se capturaba la
    # dirección de la oficina del liquidador como si fuera la de la propiedad -
    # y como el liquidador es el MISMO para muchos avisos distintos, esa misma
    # dirección equivocada terminaba repetida en propiedades de comunas totalmente
    # distintas (Colina, San Joaquín, Quintero, Huasco...). "Detalle:" no aparece
    # en ningún otro formato de aviso real (verificado sobre los 792 avisos
    # reales), así que este recorte es seguro.
    if "Detalle:" in texto:
        texto = texto.split("Detalle:", 1)[1]
    for regex in (RE_VIA_CON_MARCA, RE_VIA_SIN_MARCA, RE_VIA_UBICADO_CON_MARCA, RE_VIA_UBICADO_SIN_MARCA,
                  RE_VIA_INMUEBLE_DIRECTO):
        for m in regex.finditer(texto):
            if regex is RE_VIA_INMUEBLE_DIRECTO:
                if _EXCLUIR_INMUEBLE_DIRECTO.match(m.group(2).strip()):
                    continue        # "inmueble Lote Nº 21", "inmueble Rol Nº..." - no es una calle
                # OJO (19-11-2026): el filtro de "es la dirección del tribunal" de abajo
                # mira el texto ANTES del inicio del match - pero en esta regex el match
                # empieza justo en la palabra "inmueble"/"propiedad"/"vivienda", que ya
                # es por sí sola una palabra de PALABRAS_PROPIEDAD. Sin saltarse el
                # filtro aquí, un caso real como "...JUZGADO CIVIL, EL INMUEBLE SAN
                # MARTIN Nº 950..." quedaba descartado como si fuera la dirección del
                # tribunal, aunque la propia palabra "inmueble" ya distingue que no lo es.
                pass
            else:
                ctx = texto[max(0, m.start() - 110):m.start()]
                ult = None
                for t in PALABRAS_TRIBUNAL.finditer(ctx):
                    ult = t.end()
                if ult is not None and not PALABRAS_PROPIEDAD.search(ctx[ult:]):
                    continue        # es la dirección del tribunal, no de la propiedad
            numero = a_numero_chileno_o_palabras(m.group(3))
            nombre = clave_calle(m.group(2))
            if numero is None or not nombre:
                continue
            # OJO (19-11-2026, auditoría del bucket "SIN COMUNA CANDIDATA" pedida por
            # Rodrigo): los 7 casos reales de ese bucket son todos remates ante Juez
            # Árbitro/Partidor (juicios de partición) - un formato de aviso distinto al
            # de los Juzgados, que no usa "Juzgado"/"Tribunal" (así que ni TRIBUNAL ni
            # CBR encuentran nada) y da la comuna SUELTA, pegada a la dirección, sin
            # "comuna de" por delante (ej. "...Nº 3823, Villa Los Zapadores, Recoleta,").
            # Se guarda el texto que sigue inmediatamente a la dirección YA encontrada
            # (nunca el texto completo del aviso - eso sería arriesgado: el caso real
            # "Miraflores Nº 249, oficina 51A, Santiago" muestra la ciudad del
            # LIQUIDADOR, no la de la propiedad, en otra parte del mismo aviso) para que
            # resolver_avisos() pueda buscar ahí una comuna suelta como último recurso,
            # solo cuando ninguna otra señal haya encontrado nada.
            cola_cerca_direccion = texto[m.end():m.end() + 90]
            # DESPUÉS de la calle - a veces el aviso describe primero el inmueble
            # ("consistente en departamento 1704 del piso 17 de la Torre B...") y
            # recién más adelante da la dirección de acceso ("...ubicado en la calle
            # Juan de Barro 3885"). Se amplía la ventana "hacia atrás" (70->220) para
            # cubrir ese orden real, sin tocar la ventana "hacia adelante" (la más
            # común) que se sigue intentando primero.
            # OJO (19-11-2026, caso real "Juan de Barros 3885" - auditoría AMBIGUO/no
            # leída): "departamento 1704, del piso 17, de la Torre B, denominada
            # indistintamente también como edificio Los Nogales, del condominio...
            # ...ubicado en calle Juan de Barros" mide 291 caracteres entre el número
            # de depto y la calle - más que la ventana de 220 ya ampliada una vez.
            # El dato SÍ estaba escrito de forma clara, solo que la ventana se quedaba
            # corta. Se amplía a 350 (con margen) en vez de a la medida justa de este
            # caso, para no tener que repetir este mismo ajuste con el próximo aviso
            # un poco más largo.
            ventana = texto[m.end():m.end() + 80]
            u = _buscar_unidad_preferida(ventana)
            if not u:
                ventana = texto[max(0, m.start() - 350):m.end() + 80]
                u = _buscar_unidad_preferida(ventana)
            unidad = None
            if u:
                num_letras = parsear_unidad(u.group("num"))
                if num_letras:
                    tipo = TIPO_DE_PALABRA_UNIDAD.get(u.group("tipo").lower().rstrip("."))
                    letras = num_letras[1]
                    if not letras:
                        esc = RE_ESCALERA.search(ventana)
                        if esc:
                            letras = esc.group(1).upper()
                    unidad = (num_letras[0], letras, tipo)
            return {"nombre": nombre, "numero": int(numero), "unidad": unidad,
                    "cola_cerca_direccion": cola_cerca_direccion}
    return None


def parsear_dir_catastro(direccion):
    """'SANTA ISABEL 171 199 DP 801' -> ('SANTA ISABEL', 171, 199, ({'801'}, '')). 'PJE 9 SUR 3486' -> ('9 SUR', 3486, 3486, None)"""
    # OJO (auditoría 12-11-2026, pedido de Rodrigo - caso real "PJE.SAGRADA FAMILIA 2503
    # LT- 145"): el catastro a veces pega el guión del marcador de lote directo a la
    # palabra ("LT-" en vez de "LT -" o "LT"), y como MARCAS_LOTE solo reconoce el token
    # exacto "LT" (sin guión), el corte nunca se activaba - el programa leía "2503 LT-"
    # como si fuera parte del NOMBRE de la calle y "145" (el número de lote) como si
    # fuera el número de la calle, perdiendo el número real (2503) por completo. Se
    # reemplaza el guión por espacio ANTES de tokenizar (igual que ya se hace con "." y
    # ","), para que "LT-" se lea como el token suelto "LT" y el corte funcione.
    toks = normalizar(direccion).replace(".", " ").replace(",", " ").replace("-", " ").split()
    # OJO (19-11-2026, caso real "FLEMING 7665 TOR 3 DP 36", aviso dice "...depto
    # 36, Torre 3..."): a veces el catastro escribe el número de TORRE como palabra
    # completa ("TOR"/"TORRE" + número suelto), no como letra pegada ("TA"/"TB", ya
    # contemplado arriba) - y ese número de torre puede caer ANTES del marcador de
    # unidad (contaminando el NÚMERO DE CALLE: "FLEMING 7665 TOR 3" se leía como
    # calle "FLEMING 7665 TOR" número "3", perdiendo el 7665 real) o DESPUÉS
    # (contaminando el conjunto de números de la unidad, ej. "BD 0043 TORRE 3" sumaba
    # un "3" falso a los números de bodega posibles). Se quita ese par de tokens
    # ("TOR"/"TORRE" + número) de la dirección completa ANTES de cualquier otro
    # procesamiento, porque hoy no se usa el número de torre para nada (solo la
    # letra pegada "TA"/"TB" se usa como desambiguador).
    toks_sin_torre = []
    i = 0
    # OJO (19-11-2026, caso real "SAN ISIDRO 154 EX 164 DP 1719", aviso dice "...
    # departamento 1719..."): el catastro también usa "EX <número>" (numeración
    # ANTERIOR/"ex" de la calle, antes de una renumeración municipal) de la misma forma
    # que "TOR <número>" - un par de tokens suelto ANTES del marcador de unidad que
    # contamina el número de calle ("SAN ISIDRO 154 EX" + número "164" en vez de "SAN
    # ISIDRO" + "154"). Se quita igual que "TOR"/"TORRE".
    # OJO (19-11-2026, caso real "WAYRA 1710 EDIF 2 DP 324 PISO 3"): mismo problema con
    # el número de EDIFICIO escrito como palabra completa ANTES del marcador de unidad -
    # "ED <número>" ya se quitaba DENTRO de la ventana después de la marca (ver más
    # abajo), pero no si caía ANTES, contaminando el número de calle igual que
    # "TOR"/"EX" ("WAYRA 1710 EDIF" + número "2" en vez de "WAYRA" + "1710").
    while i < len(toks):
        if toks[i] in ("TOR", "TORRE", "EX", "ED", "EDIF", "EDIFICIO") and i + 1 < len(toks) and toks[i + 1].isdigit():
            i += 2
            continue
        toks_sin_torre.append(toks[i])
        i += 1
    toks = toks_sin_torre
    unidad = None
    corte = len(toks)
    for i, t in enumerate(toks):
        # OJO (19-11-2026, caso real "JUAN DE BARROS 3885 DPA 1704", aviso dice "...
        # departamento 1704 B..."): el catastro a veces pega la letra de la unidad
        # DIRECTO al marcador "DP" sin espacio ("DPA"/"DPB"/"DPC"/"DPD"), que no calzaba
        # con ningún token de MARCAS_UNIDAD (ni "DP" ni "DPTO"). Se reconoce ese patrón
        # aparte, y la letra pegada se usa como "letras" de una vez (con prioridad, igual
        # que el marcador de torre).
        letra_pegada = None
        if t not in MARCAS_UNIDAD and t.startswith("DP") and len(t) == 3 and t[2].isalpha():
            letra_pegada = t[2]
        # OJO (20-11-2026, auditoría SIN COINCIDENCIA, caso real "Avenida Manuel
        # Rodríguez Norte Nº 37... estacionamiento E17/E18", comuna Santiago): el
        # catastro trae esta misma unidad como "M RODRIGUEZ NTE 37 - 41 BXE 17" -
        # "BXE" (variante de "BX"/bodega-estacionamiento) no estaba en MARCAS_UNIDAD,
        # así que el corte nunca se activaba y "BXE" se leía como parte del NOMBRE de
        # la calle, perdiendo el número real. Al revisar el catastro completo se
        # encontraron decenas de miles de filas con esta misma familia de marcas no
        # contempladas ("BXE" sola: ~20.200 filas; "BDB", variante de "BD"/bodega:
        # ~19.700 filas; más una larga cola de sufijos como "BXC"/"BXMOTO"/"BDA" para
        # sub-tipos de bodega o estacionamiento) - demasiadas variantes puntuales para
        # agregar una por una. Se reconoce de forma genérica cualquier token que
        # EMPIECE con "BX" o "BD" seguido solo de letras (nunca uno que ya esté en
        # MARCAS_UNIDAD, para no pisar "BD"/"BX"/"BOD"/"BOX" ya reconocidos tal cual).
        marca_bx_bd = None
        if t not in MARCAS_UNIDAD and not letra_pegada:
            if re.fullmatch(r"BX[A-Z]{1,6}", t):
                marca_bx_bd = "ESTACIONAMIENTO"
            elif re.fullmatch(r"BD[A-Z]{1,6}", t):
                marca_bx_bd = "BODEGA"
        if (t in MARCAS_UNIDAD or letra_pegada or marca_bx_bd) and i > 0:
            corte = i
            resto = " ".join(toks[i + 1:i + 5])
            # OJO (19-11-2026, mismo caso real "...DEP 531 ED. 5"): "ED 5" (número de
            # EDIFICIO, no de la unidad) puede caer dentro de esta ventana de 4 tokens
            # después de la marca - sin este filtro, el "5" de "ED. 5" se contaba como si
            # fuera OTRO número de depto posible para esta fila, ensuciando el conjunto de
            # comparación. Se descarta "ED <número>" antes de extraer los números reales.
            # OJO (19-11-2026, caso real "GRAL.MACKENNA 1555 DP 903 TA P 9", aviso dice
            # "...Torre A, con acceso por calle General Mackenna número 1555..."): "P 9"
            # (número de PISO, no de la unidad) también puede caer en esta ventana - igual
            # que "ED 5" (edificio), se descarta antes de extraer los números reales para
            # no ensuciar el conjunto de comparación con el número de piso.
            resto_sin_edificio = re.sub(r"\bED\s+\d+\b", " ", resto)
            # OJO (19-11-2026, caso real "WAYRA 1710 EDIF 2 DP 324 PISO 3"): "PISO
            # <número>" (palabra completa) cae en la misma ventana y ensucia el conjunto
            # de números igual que "P <número>" (abreviado) ya contemplado - se descarta
            # también.
            resto_sin_edificio = re.sub(r"\bPISO\s+\d+\b", " ", resto_sin_edificio)
            resto_sin_edificio = re.sub(r"\bP\s+\d+\b", " ", resto_sin_edificio)
            nums = [x.lstrip("0") for x in re.findall(r"\d+", resto_sin_edificio)]
            nums = [x for x in nums if x]
            # OJO (mismo caso real): la letra de TORRE viene pegada como "TA"/"TB" (un solo
            # token de 2 letras, no una letra suelta) - antes de buscar una letra suelta
            # (que en este caso agarraba la "P" de "P 9", el piso, por error), se busca
            # primero ese patrón "T<letra>" y se usa esa letra con prioridad.
            if letra_pegada:
                letras = letra_pegada
            else:
                m_torre = re.search(r"\bT([A-Z])\b", resto)
                if m_torre:
                    letras = m_torre.group(1)
                else:
                    letras = "".join(re.findall(r"\b([A-Z])\b", re.sub(r"\bP\s+\d+\b", " ", resto)))
            # OJO (12-11-2026, desambiguación de AMBIGUO por tipo de unidad): se guarda
            # también el TIPO de marca (depto/bodega/estacionamiento/oficina/local) que
            # trajo el catastro para esta fila, para poder comparar contra el tipo que
            # el aviso menciona explícitamente (ver TIPO_DE_MARCA_UNIDAD).
            tipo = marca_bx_bd or TIPO_DE_MARCA_UNIDAD.get("DP" if letra_pegada else t)
            letras = letras[:2]
            # OJO (19-11-2026, caso real "SAN PABLO 1825 ESC M DEPTO 203"): si el depto
            # no trae su propia letra (nada en "DP 203 A"), pero la dirección SÍ trae
            # "ESC <letra>" en algún lugar (normalmente antes de la marca de unidad), esa
            # letra es la que distingue una escalera de otra para el MISMO número de
            # depto - se usa como "letras" de la unidad, igual que ya se hace con
            # "DP 203 A". Nunca pisa una letra que el depto ya trae consigo.
            if not letras:
                esc = _RE_ESC_CATASTRO.search(normalizar(direccion))
                if esc:
                    letras = esc.group(1)
            # OJO (19-11-2026, caso real "CANAL SARMIENTO 6081 -F DP- 304"): la letra de
            # EDIFICIO a veces va pegada al número de la calle, ANTES de la marca de
            # unidad ("-F" antes de "DP-"), no después como el caso de "DP 203 A" que ya
            # se contemplaba - como la búsqueda de letras solo miraba el texto DESPUÉS de
            # la marca (resto), esa "F" nunca se leía y todos los edificios (A, B, C...)
            # quedaban indistinguibles para el mismo número de depto. Se usa el token
            # suelto justo ANTES de la marca, si es una sola letra, como último fallback.
            if not letras and i > 0 and len(toks[i - 1]) == 1 and toks[i - 1].isalpha():
                letras = toks[i - 1]
            unidad = (set(nums), letras, tipo) if nums else (set(), letras, tipo)
            break
    for i, t in enumerate(toks[:corte]):
        if t in MARCAS_LOTE and i > 1 and any(x.isdigit() for x in toks[:i]):
            corte = i
            break
    cabeza = toks[:corte]
    while len(cabeza) > 1 and len(cabeza[-1]) == 1 and cabeza[-1].isalpha() and cabeza[-2].isdigit():
        cabeza = cabeza[:-1]            # '1141 A' -> '1141'
    # OJO (12-11-2026, muestra real de "SIN COINCIDENCIA" con el diagnóstico detallado):
    # casos reales como "COQUIMBO 157 CHGTE" o "SANTA LUCIA 199 PLAZA NEPTUNO" - el
    # catastro agrega una palabra descriptiva DESPUÉS del número (abreviatura de
    # "chalet", el nombre del loteo, etc.), que no es ni una marca de unidad conocida
    # (MARCAS_UNIDAD) ni una marca de lote conocida (MARCAS_LOTE) - así que antes, como
    # el ÚLTIMO token no era un dígito, el programa se rendía por completo (devolvía
    # None) aunque el número SÍ estuviera ahí, solo que no al final. Se quitan esas
    # palabras finales sueltas, mientras quede al menos un número más atrás en el texto
    # (si no hay NINGÚN dígito en toda la dirección, es un nombre de calle puramente en
    # palabras y de verdad no hay número que leer - no se toca ese caso).
    while len(cabeza) > 1 and not cabeza[-1].isdigit() and any(t.isdigit() for t in cabeza):
        cabeza = cabeza[:-1]
    nums = []
    while cabeza and cabeza[-1].isdigit() and len(nums) < 2:
        nums.insert(0, int(cabeza.pop()))
    if not nums:
        return None
    nombre = clave_calle(" ".join(cabeza))
    # OJO (12-11-2026, caso real "GUSTAVO CABELLO OLGUIN 944" - diagnóstico detallado de
    # "SIN COINCIDENCIA" lo expuso): cuando el catastro escribe dos números seguidos SIN
    # ninguna marca de unidad ("DP"/"BX"/etc) por delante, hasta ahora esto SIEMPRE se leía
    # como un RANGO de numeración de la calle (ej. "SANTA ISABEL 171 199" = frontis que va
    # del 171 al 199) - correcto cuando el segundo número es MAYOR (171 < 199, un rango
    # ascendente real). Pero "P GUSTAVO CABELLO 944 103" no es un rango: es calle 944,
    # depto 103, sin la palabra "DP" escrita - y como un rango real nunca baja (no existe
    # "del 944 al 103"), un segundo número MENOR es la señal de que en realidad es
    # calle+unidad sin marca, no un rango. Se trata así SOLO en ese caso (nums[0] > nums[1]
    # y no hay ya una marca de unidad de otra fuente) - un rango ascendente real nunca se ve
    # afectado.
    if unidad is None and len(nums) == 2 and nums[0] > nums[1]:
        return nombre, nums[0], nums[0], ({str(nums[1])}, "", None)
    return nombre, nums[0], nums[-1], unidad


def buscar_rol_por_direccion(con, comuna_sii, dir_tx):
    """dir_tx = dict(nombre, numero, unidad). Devuelve (estado, candidatos[(manzana,predio,direccion,avaluo,destino)])."""
    palabras = [p for p in dir_tx["nombre"].split() if len(p) >= 3 and not p.isdigit()]
    utiles = [p for p in palabras if p not in PALABRAS_COMUNES] or palabras or dir_tx["nombre"].split()
    if not utiles:
        return "SIN DIRECCION UTIL", []
    def _recortar(palabra):
        return palabra[:-1] if len(palabra) > 5 and palabra.endswith("S") else palabra
    ancla = _recortar(max(utiles, key=len))
    # OJO (20-11-2026, caso real "calle Arturo Prat Nº 955, Temuco" - auditoría SIN
    # COINCIDENCIA): el catastro trae esta misma calle como "A PRAT 955..." - abrevia el
    # NOMBRE DE PILA a su sola inicial (no es una abreviatura de diccionario como
    # "GRAL"->"GENERAL", es específica de cada nombre propio, imposible de prever). La
    # ancla elegida arriba es la palabra MÁS LARGA ("ARTURO", 6 letras) - que es
    # justamente la que el catastro trunca a una sola letra: el LIKE SÍ encuentra filas
    # (otras calles que también contienen "ARTURO" en algún lado), pero nunca la fila
    # real, aunque nombres_compatibles() SÍ sabría reconocer "A PRAT" como compatible
    # con "ARTURO PRAT" (ya tiene esa regla) - el problema es que esa fila real nunca
    # llega a compararse porque el filtro SQL, con esa ancla, la descarta antes. Por eso
    # no basta con reintentar solo cuando la primera búsqueda viene vacía (sí hay
    # filas, solo que ninguna es la correcta): se busca SIEMPRE también por la ÚLTIMA
    # palabra útil (normalmente el apellido, que el catastro no trunca) además de la
    # más larga, y se combinan - nunca al revés (la primera palabra de un nombre
    # compuesto es la más expuesta a quedar reducida a una inicial en el catastro).
    anclas = {ancla}
    if len(utiles) > 1:
        anclas.add(_recortar(utiles[-1]))
    filas = []
    vistos = set()
    for anc in anclas:
        for fila in con.execute(
                "SELECT manzana, predio, direccion, avaluo, destino FROM predios "
                "WHERE comuna=? AND REPLACE(direccion,'Ñ','N') LIKE ?", (comuna_sii, f"%{anc}%")):
            clave = (fila[0], fila[1])
            if clave not in vistos:
                vistos.add(clave)
                filas.append(fila)
    # OJO (auditoría 12-11-2026, muestra real de "AMBIGUO"): el catastro del SII a veces
    # trae la MISMA fila (idéntica manzana y predio - el verdadero identificador único de
    # un predio) repetida más de una vez. Antes esto se contaba como "2 candidatos" (o
    # más) y se dejaba sin ROL aunque en realidad hubiera una sola propiedad real - caso
    # real: "AMERICO VESPUCIO 484" mostraba el mismo "AV. A. VESPUCIO 0484 DP 101" dos
    # veces. Se deduplica por (manzana, predio) ANTES de decidir si es ambiguo, porque dos
    # filas con la misma manzana y predio son, por definición, el mismo predio - nunca dos
    # propiedades distintas.
    filas = list({(man, pre): (man, pre, d, av, dest) for man, pre, d, av, dest in filas}.values())
    cands = []
    for man, pre, d, av, dest in filas:
        if pre >= 90000 or dest == "K":
            continue            # rol "matriz" del condominio (avalúo de todo el edificio): no es una unidad
        p = parsear_dir_catastro(d)
        if not p:
            continue
        nombre, n1, n2, unidad = p
        if nombres_compatibles(nombre, dir_tx["nombre"]) and n1 <= dir_tx["numero"] <= max(n1, n2):
            cands.append((man, pre, d, av, dest, unidad, nombre))
    # OJO (19-11-2026, caso real "...Camino de Cintura 1458, depto 103..."): el propio
    # catastro escribe la MISMA calle de forma inconsistente entre filas distintas de un
    # mismo edificio ("CAMINO DE CINTURA 1458 DP 104" en una fila, "CAMINO CINTURA 1458
    # DP 103" -sin "DE"- en otra) - antes, la preferencia por "nombre EXACTO" se aplicaba
    # ANTES de filtrar por unidad, así que si la fila con nombre idéntico no era la que
    # tenía el número de depto que pedía el aviso, esa fila con nombre "parecido" (pero
    # con el depto correcto) quedaba descartada por completo, aunque fuera la única que
    # en verdad calzaba. Se mueve esta preferencia para aplicarse DESPUÉS del filtro de
    # unidad (ver más abajo), nunca antes - así nunca descarta la unidad correcta.
    # OJO (19-11-2026, caso real "sitio y casa nº 11 manzana E, ubicado Pasaje Mozart nº
    # 1.103"): cuando el catastro trae UNA SOLA fila física para esta calle+número (no
    # está desglosado en unidades, "PJE. MOZART 1103" sin ninguna marca DP/CS/etc.), el
    # filtro de unidad de abajo la descartaba igual porque esa fila no tiene unidad que
    # comparar - aunque no hay NINGUNA ambigüedad posible (es la única fila que existe
    # para esa dirección). Si el aviso menciona una unidad pero el catastro solo tiene un
    # candidato y ese candidato no trae desglose de unidad, se acepta igual: no hay con
    # qué confundirlo.
    exactos_iniciales = [c for c in cands if c[6] == dir_tx["nombre"]]
    cands_todos = cands
    if exactos_iniciales:
        cands = exactos_iniciales    # preferencia por nombre idéntico, pero no definitiva - ver abajo
    if dir_tx.get("unidad") and len(cands) == 1 and cands[0][5] is None:
        return "UNICO", [cands[0][:5]]
    if dir_tx.get("unidad"):
        d, letras, tipo = dir_tx["unidad"]
        # OJO (19-11-2026, caso real "CASTILLA 124 DEPTO 904 C", catastro tiene 3 filas
        # idénticas "CASTILLA 124 DP 904" SIN ninguna letra escrita): si el aviso trae una
        # letra de unidad ("904 C") pero la fila del catastro para ese MISMO número de
        # depto no trae letra alguna (ni esa ni otra - "letras" de esa fila queda vacío al
        # parsear), eso no significa que el catastro diga "es la unidad SIN letra, letra
        # distinta a C" - significa que el catastro simplemente no registró el dato. Antes
        # esto se trataba igual que una letra EXPLÍCITAMENTE distinta y se descartaba la
        # fila por completo, perdiendo el único candidato real. Se acepta la fila cuando
        # SU letra está vacía (como ya se hace con el tipo de marca, más abajo) - solo se
        # descarta cuando el catastro SÍ trae una letra y es distinta a la del aviso.
        cands = [c for c in cands if c[5] is not None and d in c[5][0] and (not letras or not c[5][1] or letras == c[5][1])]
        if not cands and exactos_iniciales:
            # El nombre "exacto" no tenía la unidad que pide el aviso - se reintenta con
            # el conjunto COMPLETO de nombres "parecidos" (ver OJO más arriba), en vez de
            # rendirse: puede que la fila con la unidad correcta sea una de las que el
            # catastro escribió de forma levemente distinta.
            cands = [c for c in cands_todos if c[5] is not None and d in c[5][0] and (not letras or not c[5][1] or letras == c[5][1])]
        # OJO (12-11-2026, pedido de Rodrigo tras comentario de Álvaro - ver
        # TIPO_DE_MARCA_UNIDAD más arriba): si el aviso dice explícitamente "departamento
        # Nº41" y el catastro trae, para ese mismo número, una fila de depto Y una de
        # bodega Y una de estacionamiento (cada una con su propio avalúo), un humano no
        # dudaría: se queda con la fila marcada como depto. Esto SOLO descarta candidatos
        # cuyo tipo de marca es CONOCIDO y DISTINTO al que dice el aviso - un candidato
        # cuyo tipo no se pudo determinar (tipo=None, ej. "calle+depto sin marca DP") NUNCA
        # se descarta por esto, porque no hay evidencia de que esté mal, solo que no se
        # sabe. Y si NINGÚN candidato tiene el tipo que el aviso menciona (ej. el aviso
        # dice "departamento" pero el catastro solo tiene bodega/estacionamiento para ese
        # número - señal de que el depto real tiene otro número que esta búsqueda no
        # encontró), no se fuerza nada: se deja la lista como estaba, para no reemplazar
        # una ambigüedad real por una elección adivinada.
        if tipo:
            con_tipo = [c for c in cands if c[5][2] is None or c[5][2] == tipo]
            if con_tipo:
                cands = con_tipo
    else:
        sin_unidad = [c for c in cands if c[5] is None]
        if sin_unidad or not cands:
            cands = sin_unidad
        else:
            # OJO (12-11-2026, muestra real de "AMBIGUO"): si TODOS los candidatos de un
            # edificio comparten exactamente el mismo avalúo fiscal (p. ej. "AV GENERAL
            # BULNES 85" - 45 unidades, las 45 con el mismo avalúo), la ambigüedad de CUÁL
            # fila exacta del catastro corresponde no cambia el dato que de verdad importa
            # para el negocio (el avalúo fiscal, que es lo que usa el cálculo de
            # oportunidad) - se resuelve igual, aunque no sepamos la unidad exacta. Si hay
            # más de un avalúo distinto entre los candidatos, sigue siendo una ambigüedad
            # real (no se adivina).
            if cands and len({c[3] for c in cands}) == 1:
                return "UNICO", [cands[0][:5]]
            return "AMBIGUO (edificio: hay varias unidades)", [c[:5] for c in cands[:6]]
    if not cands:
        return "SIN COINCIDENCIA", []
    if len(cands) == 1:
        return "UNICO", [cands[0][:5]]
    if len({c[3] for c in cands}) == 1:   # mismo razonamiento: mismo avalúo en todos, se resuelve igual
        return "UNICO", [cands[0][:5]]
    return f"AMBIGUO ({len(cands)} candidatos)", [c[:5] for c in cands[:6]]


def resolver_roles_macal(df, db_path):
    """Auditoría 2026-10-09 (pedido explícito de Álvaro: "se trabajaba en una instancia con
    un rol y en otra con otro rol, para la misma propiedad - eso no puede pasar"): cuando una
    ficha de Macal trae MÁS DE UN rol de avalúo (ej. terreno + construcción por separado, o
    varias unidades en la misma publicación), tabla_macal() usa el PRIMERO de la lista para
    cruzar contra el catastro del SII - sin comprobar que sea el que de verdad corresponde a
    la dirección publicada. Si el rol "equivocado" de los varios listados queda elegido, la
    propiedad se muestra con la dirección/avalúo de OTRO predio - exactamente el tipo de
    cruce incorrecto que preocupa. Acá se verifica: para cada rol candidato se consulta su
    dirección real en el catastro y se compara contra la dirección que Macal publicó; si
    exactamente uno calza, se usa ese (aunque no sea el primero de la lista); si no hay uno
    solo que calce con certeza, NO se adivina - queda una alerta para revisar a mano."""
    if df.empty or db_path is None:
        return df
    for c in ("avaluo_roles_total", "n_roles_encontrados"):
        if c not in df.columns:
            df[c] = None
    if "roles_lista" not in df.columns:
        return df
    objetivo = df.index[(df["fuente"] == "MACAL") &
                        df["roles_lista"].map(lambda r: isinstance(r, list) and len(r) > 1)]
    if len(objetivo) == 0:
        return df
    con = sqlite3.connect(db_path)
    n_verificados = n_sin_confirmar = 0
    for i in objetivo:
        roles = df.at[i, "roles_lista"]
        comuna_sii = df.at[i, "comuna_sii"]
        dtx = extraer_direccion_texto(str(df.at[i, "direccion_texto_busqueda"] or ""))
        if not comuna_sii or not dtx:
            df.at[i, "rol_origen"] = "MACAL CON VARIOS ROLES, SIN DIRECCION PARA VERIFICAR (revisar a mano)"
            n_sin_confirmar += 1
            continue
        calzan, tot, enc = [], 0, 0
        for man, pre in roles:
            r = con.execute("SELECT direccion, avaluo FROM predios WHERE comuna=? AND manzana=? AND predio=?",
                            (comuna_sii, man, pre)).fetchone()
            if not r:
                continue
            enc += 1
            tot += r[1]
            p = parsear_dir_catastro(r[0])
            if p and nombres_compatibles(p[0], dtx["nombre"]) and p[1] <= dtx["numero"] <= max(p[1], p[2]):
                calzan.append((man, pre))
        df.at[i, "avaluo_roles_total"] = tot if enc else None
        df.at[i, "n_roles_encontrados"] = enc
        if len(calzan) == 1:
            man, pre = calzan[0]
            df.at[i, "manzana"], df.at[i, "predio"] = man, pre
            df.at[i, "rol_formato"] = f"{man}-{pre}"
            df.at[i, "rol_origen"] = "INFORMADO POR LA FUENTE (macal, verificado por dirección)"
            n_verificados += 1
        else:
            df.at[i, "rol_origen"] = ("MACAL CON VARIOS ROLES SIN UNO CLARO (revisar a mano)" if not calzan
                                      else "MACAL CON VARIOS ROLES, MÁS DE UNO COINCIDE (revisar a mano)")
            n_sin_confirmar += 1
    con.close()
    if n_verificados or n_sin_confirmar:
        decir(f"  [MACAL] fichas con más de un rol de avalúo: {n_verificados} verificadas por dirección, "
              f"{n_sin_confirmar} sin poder confirmar cuál corresponde (quedan marcadas para revisar a mano).")
    df["manzana"] = pd.to_numeric(df["manzana"], errors="coerce").astype("Int64")
    df["predio"] = pd.to_numeric(df["predio"], errors="coerce").astype("Int64")
    return df


def resolver_roles_faltantes(df, db_path):
    """Para filas sin ROL pero con comuna y dirección, busca el ROL en el catastro.
    Solo se asigna cuando la coincidencia es ÚNICA; si hay dudas, se listan candidatos y NO se asigna."""
    for c in ("rol_origen", "rol_candidatos", "estado_busqueda_direccion"):
        if c not in df.columns:
            df[c] = None
    df.loc[df["manzana"].notna() & df["rol_origen"].isna(), "rol_origen"] = "INFORMADO POR LA FUENTE"
    if db_path is None:
        return df
    con = sqlite3.connect(db_path)
    n_ok = n_amb = n_no = 0
    for i, f in df[df["manzana"].isna() & df["comuna_sii"].notna() & (df["fuente"] != "AVISO")].iterrows():
        txt = f.get("direccion_texto_busqueda")
        dtx = extraer_direccion_texto(txt) if isinstance(txt, str) and txt else None
        if dtx is None and isinstance(f.get("direccion_tgr"), str):
            dtx = extraer_direccion_texto("calle " + f["direccion_tgr"] + " ")  # intento básico
        if dtx is None:
            df.at[i, "estado_busqueda_direccion"] = "NO SE PUDO LEER LA DIRECCION"
            n_no += 1
            continue
        estado, cands = buscar_rol_por_direccion(con, f["comuna_sii"], dtx)
        df.at[i, "estado_busqueda_direccion"] = estado
        if estado == "UNICO":
            df.at[i, "manzana"] = cands[0][0]
            df.at[i, "predio"] = cands[0][1]
            df.at[i, "rol_origen"] = "DEDUCIDO POR DIRECCION (verificar)"
            n_ok += 1
        else:
            df.at[i, "rol_candidatos"] = "; ".join(f"{m}-{p} ({d})" for m, p, d, _, _ in cands) or None
            n_amb += 1 if cands else 0
            n_no += 0 if cands else 1
    con.close()
    decir(f"  ROL deducido por dirección: {n_ok} únicos | {n_amb} ambiguos (no se asignan) | {n_no} sin coincidencia/lectura")
    df["manzana"] = pd.to_numeric(df["manzana"], errors="coerce").astype("Int64")
    df["predio"] = pd.to_numeric(df["predio"], errors="coerce").astype("Int64")
    return df


# ------------------------------------------------------------------------------
# 7. FUENTE MACAL  (barrido completo del sitio macal.cl)
# ------------------------------------------------------------------------------
RE_LINK_FICHA = re.compile(r"(/venta/[A-Za-z0-9%_\-./]+?/P\d+-\d+)")
ETIQUETAS_MACAL = ["Precio mínimo", "Tipo", "Superficie útil", "Superficie total", "Dormitorios", "Baños",
                   "Estado de ocupación", "Uso", "Rol avalúo", "Plazo de pago", "Vendedor",
                   "Fecha de Subasta", "Subasta", "Garantía Requerida"]


class LectorWeb:
    """Descarga páginas; si el sitio exige un navegador real, usa Playwright (se instala solo)."""

    def __init__(self):
        self.s = requests.Session()
        self.s.headers.update({"User-Agent": HEADERS["User-Agent"], "Accept": "text/html,*/*"})
        self.navegador = None
        self.pw = None
        self.page = None

    def get(self, url):
        ultimo = None
        for intento in range(3):
            try:
                if self.page is not None:
                    self.page.goto(url, wait_until="networkidle", timeout=60000)
                    return self.page.content()
                r = self.s.get(url, timeout=45)
                if r.status_code == 200:
                    return r.text
                ultimo = f"código {r.status_code}"
            except Exception as e:
                ultimo = str(e)
            time.sleep(1.5 * (intento + 1))
        raise RuntimeError(f"No pude leer {url}: {ultimo}")

    def activar_navegador(self):
        if self.page is not None:
            return
        decir("  Macal pide un navegador real: instalando/abriendo Playwright (solo la primera vez)...")
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            instalar("playwright")
            importlib.invalidate_caches()
            from playwright.sync_api import sync_playwright
        subprocess.call([sys.executable, "-m", "playwright", "install", "chromium"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        self.pw = sync_playwright().start()
        self.navegador = self.pw.chromium.launch(headless=True)
        self.page = self.navegador.new_page()

    def cerrar(self):
        try:
            if self.navegador:
                self.navegador.close()
            if self.pw:
                self.pw.stop()
        except Exception:
            pass


# ==============================================================================
# PODER JUDICIAL DE CHILE (oficinajudicialvirtual.pjud.cl) - "Consulta Unificada
# de Causas". Es PUBLICA, GRATUITA y no pide login ni captcha (verificado a
# mano el 07-10-2026; confirmado también contra las Condiciones de Uso del sitio,
# que no restringen este tipo de consulta para causas civiles no reservadas).
#
# Para cada propiedad del TOP del ranking (no todas las analizadas - solo las
# mejores, porque cada consulta real toma cerca de 30-40 segundos) que tenga
# tribunal + rol de causa, se entra al sitio y se lee: estado del procedimiento,
# etapa, y el link al PDF de "Texto Demanda" si está disponible.
#
# Mientras se está probando que todo funcione bien, LIMITE_PRUEBA_TOP limita la
# consulta a solo esta cantidad de propiedades (las primeras del ranking, las
# de mayor oportunidad). Cuando ya se confíe en que anda bien, cambiar este
# número a 50 (o a None para "todas las del TOP, sin límite") y listo - no hay
# que tocar nada más en el resto del programa.
# ==============================================================================
CARPETA_DEBUG_PJUD = DATOS.parent / "debug_pjud"

URL_PJUD_INICIO = "https://oficinajudicialvirtual.pjud.cl/indexN.php"

LIMITE_PRUEBA_TOP = 5

# ---- Holgura para que cargue la página de inicio del Poder Judicial ----
# La nube (GitHub Actions) es más lenta/compartida que un Mac, así que el
# sitio puede tardar más en mostrar el botón "Consulta causas". Ajustado el
# 2026-10-09 porque en la nube las 5 consultas fallaron por timeout.
PJUD_TIMEOUT_BOTON_MS = 45_000      # antes: 25.000 ms
PJUD_TIMEOUT_CARGA_INICIAL_MS = 90_000   # antes: 60.000 ms
PJUD_REINTENTOS_PAGINA_INICIO = 4   # antes: 3
PJUD_PAUSA_ENTRE_REINTENTOS_MS = 6_000   # antes: 4.000 ms


_PJUD_ORDINALES_EN_PALABRAS = {
    "PRIMER": "1", "PRIMERO": "1",
    "SEGUNDO": "2",
    "TERCER": "3", "TERCERO": "3",
    "CUARTO": "4",
    "QUINTO": "5",
    "SEXTO": "6",
    "SEPTIMO": "7", "SETIMO": "7",
    "OCTAVO": "8",
    "NOVENO": "9",
    "DECIMO": "10",
}


def _pjud_normalizar(texto):
    """Quita tildes, pasa a mayúsculas y unifica símbolos de grado (° vs º),
    para poder comparar nombres de tribunal aunque estén escritos distinto.
    Además, convierte un ordinal escrito en palabras al inicio del texto
    (ej. 'Segundo Juzgado...') a su número (ej. '2 Juzgado...'), porque el
    sitio del Poder Judicial siempre usa el número, pero los datos de origen
    (TGR, avisos de diario) a veces traen el ordinal escrito en palabras -
    eso fue justo lo que pasó con 'Segundo Juzgado de Letras de Quilpué'."""
    if not texto:
        return ""
    texto = texto.replace("º", "°").replace("deg", "°")
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"\s+", " ", texto).strip().upper()
    primera_palabra = texto.split(" ", 1)[0] if texto else ""
    if primera_palabra in _PJUD_ORDINALES_EN_PALABRAS:
        resto = texto[len(primera_palabra):].lstrip()
        texto = f"{_PJUD_ORDINALES_EN_PALABRAS[primera_palabra]} {resto}".strip()
    return texto


def _pjud_elegir_opcion_similar(select_locator, texto_buscado):
    """Un <select> HTML normal, pero no sabemos si el nombre del tribunal está
    escrito EXACTAMENTE igual en el menú desplegable (tildes, º/°, etc.). Esta
    función mira todas las opciones disponibles y elige la más parecida al
    texto que buscamos, en vez de exigir una coincidencia exacta."""
    opciones = select_locator.locator("option").all_text_contents()
    objetivo = _pjud_normalizar(texto_buscado)
    mejor = None
    for op in opciones:
        if _pjud_normalizar(op) == objetivo:
            mejor = op
            break
    if mejor is None:
        for op in opciones:
            if objetivo in _pjud_normalizar(op) or _pjud_normalizar(op) in objetivo:
                mejor = op
                break
    if mejor is None:
        raise ValueError(
            f"No encontré una opción parecida a '{texto_buscado}' en el menú. "
            f"Opciones disponibles (primeras 15): {opciones[:15]}"
        )
    select_locator.select_option(label=mejor)
    return mejor


def _pjud_campo_despues_de(pagina, etiqueta, tipo="select"):
    """Busca el campo (select o input) que viene justo después del texto de su
    etiqueta (ej. 'Competencia', 'Rol'), sin depender de ids internos que no
    conocemos. Para <input>, además ignora los que estén escondidos
    (type=hidden), o que sean radio/checkbox de OTRA sección de la página que
    no se ve pero que igual existe en el HTML."""
    etiqueta_loc = pagina.locator(f"text={etiqueta}").first
    if tipo == "input":
        xpath = ("xpath=following::input["
                 "not(@type='hidden') and not(@type='radio') and not(@type='checkbox')]")
    else:
        xpath = f"xpath=following::{tipo}"
    candidatos = etiqueta_loc.locator(xpath)
    total = candidatos.count()
    for i in range(total):
        c = candidatos.nth(i)
        if c.is_visible():
            return c
    return candidatos.first


def _pjud_consultar_una_causa(pw, tribunal, rol, anio):
    """Devuelve un diccionario con el resultado de consultar UNA causa. Abre un
    NAVEGADOR COMPLETAMENTE NUEVO (no solo una pestaña) para esta causa, y lo
    cierra al terminar - el sitio frena las consultas seguidas desde el mismo
    navegador, y un navegador nuevo cada vez imita mejor a una persona distinta
    entrando a consultar una causa puntual."""
    CARPETA_DEBUG_PJUD.mkdir(exist_ok=True)
    resultado = {
        "tribunal_buscado": tribunal, "rol": rol, "anio": anio,
        "encontrada": False, "error": "", "estado_proc": "", "etapa": "",
        "caratulado": "", "historia_resumen": "", "link_demanda_pdf": "",
    }
    navegador = pw.chromium.launch(
        headless=True,
        args=["--disable-blink-features=AutomationControlled"],
    )
    contexto = navegador.new_context(
        user_agent=("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"),
        viewport={"width": 1440, "height": 900},
        locale="es-CL",
    )
    contexto.add_init_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    )
    pagina = contexto.new_page()
    pagina_trabajo = pagina
    try:
        pagina.goto(URL_PJUD_INICIO, wait_until="domcontentloaded", timeout=PJUD_TIMEOUT_CARGA_INICIAL_MS)
        pagina.wait_for_timeout(3000)

        boton_listo = False
        ultimo_error = None
        for intento in range(1, PJUD_REINTENTOS_PAGINA_INICIO + 1):
            try:
                pagina.wait_for_selector("text=Consulta causas", timeout=PJUD_TIMEOUT_BOTON_MS)
                boton_listo = True
                break
            except Exception as e:
                ultimo_error = e
                pagina.screenshot(path=str(CARPETA_DEBUG_PJUD / f"0_inicio_lento_intento{intento}_{rol}.png"))
                pagina.wait_for_timeout(PJUD_PAUSA_ENTRE_REINTENTOS_MS)
                pagina.goto(URL_PJUD_INICIO, wait_until="domcontentloaded", timeout=PJUD_TIMEOUT_CARGA_INICIAL_MS)
                pagina.wait_for_timeout(3000)
        if not boton_listo:
            resultado["error"] = (
                f"La página de inicio no cargó el botón 'Consulta causas' tras "
                f"{PJUD_REINTENTOS_PAGINA_INICIO} intentos. Último error: {ultimo_error}"
            )
            return resultado

        pestanas_antes = len(contexto.pages)
        pagina.get_by_text("Consulta causas", exact=False).first.click()
        pagina.wait_for_timeout(3000)
        if len(contexto.pages) > pestanas_antes:
            pagina_trabajo = contexto.pages[-1]
            pagina_trabajo.wait_for_timeout(2000)
        pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"1_entrada_{rol}.png"))

        try:
            pagina_trabajo.wait_for_selector("text=Competencia", timeout=20000)
        except Exception:
            pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"1b_formulario_no_aparecio_{rol}.png"))
            resultado["error"] = (
                "El formulario de búsqueda no apareció después de 20 segundos "
                "(pantalla en blanco). Revisar captura 1b_formulario_no_aparecio."
            )
            return resultado

        sel_competencia = _pjud_campo_despues_de(pagina_trabajo, "Competencia")
        sel_competencia.select_option(label="Civil", timeout=15000)
        pagina_trabajo.wait_for_timeout(1000)

        sel_corte = _pjud_campo_despues_de(pagina_trabajo, "Corte")
        _pjud_elegir_opcion_similar(sel_corte, "Todos")

        # ---- Al elegir Corte="Todos", el sitio recarga por AJAX la lista de
        # TODOS los tribunales del país en el menú "Tribunal" - esa lista es
        # grande y a veces tarda varios segundos en llegar completa. Si
        # buscamos el tribunal apenas se selecciona "Todos", puede que el
        # menú todavía tenga cargada solo una lista parcial (ej. solo los
        # tribunales del norte) y entonces no lo encuentre, aunque el
        # tribunal sí exista en la lista completa. Por eso reintentamos
        # varias veces con pausas, en vez de intentarlo una sola vez. ----
        sel_tribunal = _pjud_campo_despues_de(pagina_trabajo, "Tribunal")
        ultimo_error_tribunal = None
        for intento_tribunal in range(1, 6):
            try:
                _pjud_elegir_opcion_similar(sel_tribunal, tribunal)
                ultimo_error_tribunal = None
                break
            except ValueError as e:
                ultimo_error_tribunal = e
                pagina_trabajo.wait_for_timeout(2000)
                sel_tribunal = _pjud_campo_despues_de(pagina_trabajo, "Tribunal")
        if ultimo_error_tribunal is not None:
            raise ultimo_error_tribunal
        pagina_trabajo.wait_for_timeout(500)

        sel_libro = _pjud_campo_despues_de(pagina_trabajo, "Libro/Tipo")
        _pjud_elegir_opcion_similar(sel_libro, "C")

        campo_rol = _pjud_campo_despues_de(pagina_trabajo, "Rol", tipo="input")
        campo_rol.fill(str(rol))

        campo_anio = _pjud_campo_despues_de(pagina_trabajo, "Año", tipo="input")
        campo_anio.fill(str(anio))

        pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"2_formulario_lleno_{rol}.png"))

        pagina_trabajo.get_by_role("button", name="Buscar").click()
        pagina_trabajo.wait_for_timeout(3000)
        pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"3_resultado_busqueda_{rol}.png"))

        texto_pagina = pagina_trabajo.inner_text("body")
        if "Total de registros: 0" in texto_pagina or f"C-{rol}-{anio}" not in texto_pagina.replace(" ", ""):
            resultado["error"] = "No apareció ningún resultado para ese Rol/Año/Tribunal."
            return resultado

        fila = pagina_trabajo.locator("tr", has_text=str(rol)).first
        fila.locator("td").first.click()
        pagina_trabajo.wait_for_timeout(2500)
        pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"4_detalle_{rol}.png"))

        resultado["encontrada"] = True
        detalle_texto = pagina_trabajo.inner_text("body")

        m = re.search(r"Estado Proc\.?:?\s*(.+?)(?:\s{2,}|\s+Etapa:|\s+Tribunal:|$)", detalle_texto)
        if m:
            resultado["estado_proc"] = m.group(1).strip()
        m = re.search(r"\bEtapa:?\s*(.+?)(?:\s{2,}|\s+Tribunal:|$)", detalle_texto)
        if m:
            resultado["etapa"] = m.group(1).strip()

        filas_historia = pagina_trabajo.locator("table tr").all_text_contents()
        resultado["historia_resumen"] = " | ".join(
            re.sub(r"\s+", " ", f.strip()) for f in filas_historia[1:8] if f.strip()
        )

        try:
            with pagina_trabajo.expect_popup(timeout=5000) as popup_info:
                pagina_trabajo.get_by_text("Texto Demanda", exact=False).first.click()
            nueva_pagina = popup_info.value
            nueva_pagina.wait_for_timeout(1500)
            resultado["link_demanda_pdf"] = nueva_pagina.url
            nueva_pagina.close()
        except Exception:
            pass

    except Exception as e:
        resultado["error"] = f"{type(e).__name__}: {e}"
        try:
            pagina_trabajo.screenshot(path=str(CARPETA_DEBUG_PJUD / f"ERROR_{rol}.png"))
        except Exception:
            pass

    finally:
        try:
            contexto.close()
        except Exception:
            pass
        try:
            navegador.close()
        except Exception:
            pass

    return resultado


def _pjud_separar_rol_causa(rol_causa):
    """'C-1586-2025' -> ('1586', '2025'). Si no tiene el formato esperado,
    devuelve (None, None) y esa fila simplemente no se consulta."""
    if not rol_causa:
        return None, None
    m = re.match(r"^[A-Za-z]{1,2}-([\d.]+)-(\d{4})$", str(rol_causa).strip())
    if not m:
        return None, None
    return m.group(1).replace(".", ""), m.group(2)


def agregar_info_poder_judicial(df, decir=print, pausa_entre_causas_seg=20):
    """Para las propiedades del TOP que tengan 'tribunal' y 'rol_causa', agrega
    un link directo al buscador del Poder Judicial (link_poder_judicial) y una
    instrucción corta (instruccion_poder_judicial) con el tribunal/rol/año ya
    listos para copiar y pegar.

    ANTES esta función entraba sola (con un robot/Playwright) al sitio del
    Poder Judicial a buscar el estado de la causa. Se sacó esa parte el
    2026-10-09: el sitio bloquea las consultas automáticas que vienen desde la
    nube (GitHub Actions) con una pantalla de "Su número de soporte es..." -
    un firewall de seguridad (no es un problema de lentitud ni de reintentos,
    se confirmó mirando las capturas de pantalla de varios intentos fallidos).
    Como el Poder Judicial SÍ funciona normal para una persona real navegando
    desde Chile, la solución es que el reporte entregue el link + los datos
    para que la propia persona (Rodrigo o Álvaro) haga la búsqueda a mano en
    10-15 segundos por causa - son solo 5 a 10 causas por reporte, así que no
    es mucho trabajo, y evita por completo el bloqueo (nadie necesita pelear
    contra el firewall ni pagar un servicio de proxy)."""
    for col in ("link_poder_judicial", "instruccion_poder_judicial"):
        if col not in df.columns:
            df[col] = None

    candidatas = df[df.get("EN_TOP", False) == True]
    if "tribunal" in df.columns and "rol_causa" in df.columns:
        candidatas = candidatas[candidatas["tribunal"].notna() & candidatas["rol_causa"].notna()]
    else:
        decir("  [PODER_JUDICIAL] el df no tiene columnas 'tribunal'/'rol_causa' - no hay nada que marcar.")
        return df

    total = 0
    for i, fila in candidatas.iterrows():
        rol, anio = _pjud_separar_rol_causa(fila["rol_causa"])
        if not rol:
            continue
        total += 1
        df.at[i, "link_poder_judicial"] = URL_PJUD_INICIO
        df.at[i, "instruccion_poder_judicial"] = (
            f"Entra al link, aprieta 'Consulta causas', elige Competencia=Civil, "
            f"Corte=Todos, Tribunal='{fila['tribunal']}', Libro/Tipo=C, "
            f"Rol={rol}, Año={anio}, y Buscar."
        )

    decir(f"  [PODER_JUDICIAL] {total} causas del TOP con link + instrucción para buscar a mano "
          f"(ya no se intenta entrar de forma automática - el sitio bloquea las consultas "
          f"que vienen desde la nube).")
    return df


def macal_links_desde_html(html):
    vistos, orden = set(), []
    for m in RE_LINK_FICHA.finditer(html.replace("\\u002F", "/").replace("\\/", "/")):
        u = m.group(1)
        if u not in vistos:
            vistos.add(u)
            orden.append(u)
    return orden


def macal_descubrir_fichas(lector):
    """Recorre el listado (?pagina=1,2,3...) hasta que no aparezcan fichas nuevas."""
    todas, vistos = [], set()
    for pag in range(1, MACAL_MAX_PAGINAS + 1):
        html = lector.get(f"{MACAL_BASE}/venta?pagina={pag}")
        links = macal_links_desde_html(html)
        if not links and pag == 1 and lector.page is None:
            lector.activar_navegador()
            html = lector.get(f"{MACAL_BASE}/venta?pagina={pag}")
            links = macal_links_desde_html(html)
        nuevos = [u for u in links if u not in vistos]
        if not nuevos:
            break
        for u in nuevos:
            vistos.add(u)
            todas.append(u)
        time.sleep(MACAL_PAUSA_SEG)
    return todas


def _texto_lineas(html):
    from bs4 import BeautifulSoup
    sopa = BeautifulSoup(html, "html.parser")
    for t in sopa(["script", "style", "noscript"]):
        t.decompose()
    lineas = [re.sub(r"\s+", " ", x).strip() for x in sopa.get_text("\n").split("\n")]
    return [x for x in lineas if x], (sopa.find("h1").get_text(" ", strip=True) if sopa.find("h1") else None)


def _valor_etiqueta(lineas, etiqueta):
    """Busca 'Etiqueta: valor' en una línea, o 'Etiqueta' en una línea y el valor en la siguiente."""
    e = normalizar(etiqueta)
    for i, l in enumerate(lineas):
        nl = normalizar(l)
        if nl.startswith(e):
            resto = l[len(etiqueta):].lstrip(" :-–").strip() if normalizar(l[:len(etiqueta)]) == e else ""
            if resto:
                return resto
            if i + 1 < len(lineas):
                return lineas[i + 1]
    return None


def parsear_precio(txt):
    """'UF 450' -> (450, 'UF') ; '$ 45.000.000' -> (45000000, 'CLP')"""
    if not txt:
        return None, None
    m = re.search(r"(?i)UF\s*([\d.]+(?:,\d+)?)", txt)
    if m:
        return a_numero_chileno(m.group(1)), "UF"
    m = re.search(r"\$\s*([\d.]+)", txt)
    if m:
        return a_numero_chileno(m.group(1)), "CLP"
    return None, None


def parsear_ficha_macal(html, url):
    lineas, h1 = _texto_lineas(html)
    texto = "\n".join(lineas)
    r = {"url": MACAL_BASE + url if url.startswith("/") else url}
    m = re.search(r"(P\d+-\d+)\s*$", url)
    r["id_fuente"] = m.group(1) if m else url
    r["titulo"] = h1 or (lineas[0] if lineas else None)
    ub = re.search(r"([^\n,]{3,40}),\s*Regi[oó]n\s+([^\n]{1,40})", texto)
    r["comuna_texto"] = ub.group(1).strip() if ub else None
    r["region_texto"] = ub.group(2).strip() if ub else None
    v = {e: _valor_etiqueta(lineas, e) for e in ETIQUETAS_MACAL}
    r["minimo_valor"], r["minimo_unidad"] = parsear_precio(v["Precio mínimo"])
    r["tipo_propiedad"] = v["Tipo"]
    r["superficie_util_m2"] = a_numero_chileno(re.sub(r"[^\d.,]", "", v["Superficie útil"] or "")) if v["Superficie útil"] else None
    r["superficie_total_m2"] = a_numero_chileno(re.sub(r"[^\d.,]", "", v["Superficie total"] or "")) if v["Superficie total"] else None
    r["dormitorios"] = v["Dormitorios"]
    r["banos"] = v["Baños"]
    r["ocupacion"] = v["Estado de ocupación"]
    r["plazo_pago"] = v["Plazo de pago"]
    r["vendedor"] = v["Vendedor"]
    fs = v["Fecha de Subasta"] or v["Subasta"]
    fecha = None
    if fs:
        mm = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", fs)
        if mm:
            try:
                fecha = dt.datetime(int(mm.group(3)), int(mm.group(2)), int(mm.group(1)))
            except ValueError:
                fecha = None
    r["fecha_remate"] = fecha
    r["garantia_pesos"], _ = parsear_precio(v["Garantía Requerida"])
    roles = []
    for a, b in re.findall(r"(\d{1,5})\s*-\s*(\d{1,4})", v["Rol avalúo"] or ""):
        roles.append((int(a), int(b)))
    r["roles"] = roles
    return r


def descargar_macal():
    lector = LectorWeb()
    try:
        links = macal_descubrir_fichas(lector)
        if not links:
            raise RuntimeError("No encontré ninguna ficha en el listado de Macal (¿cambió el sitio?)")
        decir(f"  Macal: {len(links)} fichas encontradas en el listado. Leyendo cada una...")
        fichas, fallos = [], []
        for k, u in enumerate(links, 1):
            try:
                html = lector.get(MACAL_BASE + u)
                f = parsear_ficha_macal(html, u)
                if f["minimo_valor"] is None and lector.page is None and k == 1:
                    lector.activar_navegador()
                    f = parsear_ficha_macal(lector.get(MACAL_BASE + u), u)
                fichas.append(f)
            except Exception as e:
                fallos.append((u, str(e)))
            if k % 25 == 0:
                print(f"\r    {k}/{len(links)} fichas...", end="", flush=True)
            time.sleep(MACAL_PAUSA_SEG)
        print()
        if fallos:
            decir(f"  AVISO Macal: {len(fallos)} fichas no se pudieron leer (se informan en RESUMEN).")
        return fichas, fallos
    finally:
        lector.cerrar()


def tabla_macal(fichas):
    filas = []
    for f in fichas:
        nom = normalizar(f["comuna_texto"]) if f.get("comuna_texto") else None
        sii = NOMBRE2SII.get(nom) if nom else None
        titulo = f.get("titulo") or ""
        busq = titulo if re.match(r"(?i)\s*(calle|avenida|avda|av\.?|pasaje|psje|pje|camino|diagonal|paseo)\b", titulo) \
            else "calle " + titulo
        man, pre = (f["roles"][0] if f.get("roles") else (None, None))
        filas.append({
            "fuente": "MACAL", "id_fuente": f["id_fuente"], "url": f["url"], "fecha_remate": f["fecha_remate"],
            "comuna_sii": sii, "comuna_propiedad": SII2NOMBRE.get(sii) if sii else f.get("comuna_texto"),
            "comuna_estado": "OK" if sii else "NO RECONOCIDA",
            "manzana": man, "predio": pre,
            # Lista COMPLETA de roles (no solo el primero) - la usa resolver_roles_macal()
            # para verificar, cuando una publicación trae más de un rol (ej. terreno +
            # construcción, o varias unidades), CUÁL de ellos corresponde de verdad a la
            # dirección publicada, en vez de asumir a ciegas que es el primero de la lista.
            "roles_lista": f.get("roles", []),
            "rol_formato": f"{man}-{pre}" if man is not None else None,
            "direccion_tgr": titulo, "direccion_texto_busqueda": busq + " ",
            "minimo_valor": f["minimo_valor"], "minimo_unidad": f["minimo_unidad"],
            # Álvaro marcó esto (09-10-2026): en Macal esto NUNCA es un tribunal, es el
            # mandante/acreedor (banco, inmobiliaria o persona natural) que vende el
            # remate privado - no hay juicio ni tribunal involucrado. Antes se guardaba
            # bajo la misma columna "tribunal" que usan TGR/Avisos para el juzgado real,
            # mezclando dos cosas distintas bajo un mismo encabezado. Ahora va en su
            # propia columna "mandante_acreedor" y "tribunal" queda vacío para Macal.
            "modalidad": "NO INDICADA", "mandante_acreedor": f.get("vendedor"),
            "tipo_juicio": "REMATE PRIVADO (Macal)", "tipo_propiedad": f.get("tipo_propiedad"),
            "superficie_util_m2": f.get("superficie_util_m2"), "superficie_total_m2": f.get("superficie_total_m2"),
            "dormitorios": f.get("dormitorios"), "banos": f.get("banos"), "ocupacion": f.get("ocupacion"),
            "plazo_pago": f.get("plazo_pago"), "garantia_pesos": f.get("garantia_pesos"),
            "roles_texto": ", ".join(f"{a}-{b}" for a, b in f.get("roles", [])),
            "n_roles": len(f.get("roles", [])),
        })
    df = pd.DataFrame(filas)
    if not df.empty:
        df["manzana"] = pd.to_numeric(df["manzana"], errors="coerce").astype("Int64")
        df["predio"] = pd.to_numeric(df["predio"], errors="coerce").astype("Int64")
        df["fecha_remate"] = pd.to_datetime(df["fecha_remate"], errors="coerce")
    return df


# ------------------------------------------------------------------------------
# 8. FUENTE AVISOS  (.docx de resúmenes semanales de avisos de remate)
# ------------------------------------------------------------------------------
NOMBRES_COMUNA_NORM = sorted({n for _, n, _ in COMUNAS}, key=len, reverse=True)
_ALT_COMUNAS = "|".join(re.escape(n) for n in NOMBRES_COMUNA_NORM)
RE_MARCA_COMUNA = re.compile(
    # OJO (llamada Álvaro 12-11-2026, caso "Los Crisantemos"): hay avisos que escriben
    # "Comuna Maipú" (SIN la preposición "de") - antes esto no calzaba con ninguna
    # variante y el programa terminaba asumiendo la comuna del tribunal, que puede ser
    # (y en este caso era) una comuna totalmente distinta a la real de la propiedad.
    # Se agrega "COMUNA" suelto (sin "DE") como alternativa adicional - es seguro porque
    # el nombre que sigue solo puede calzar contra la lista cerrada de comunas reales
    # (_ALT_COMUNAS), así que no genera falsos positivos nuevos.
    r"(?:COMUNA(?: Y CIUDAD| DE LA CIUDAD)? DE|CIUDAD Y COMUNA DE|UBICAD[OA]S? EN(?: LA)?(?: CIUDAD| COMUNA)?(?: DE)?|"
    r"SITO EN|SITA EN|EN ESTA CIUDAD DE|, DE|COMUNA)\s+(" + _ALT_COMUNAS + r")\b")
RE_CBR = re.compile(r"(?:CONSERVADOR(?: DE BIENES RAICES)?|CBR) DE\s+(" + _ALT_COMUNAS + r")\b")
# OJO (19-11-2026, auditoría del bucket "SIN COMUNA CANDIDATA" pedida por Rodrigo): los
# 7 casos reales son remates ante Juez Árbitro/Partidor (juicios de partición) - un
# formato que no dice "Juzgado"/"Tribunal" ni "comuna de", así que ninguna señal de
# arriba encuentra nada. La comuna real SÍ está, pero suelta, pegada a la dirección con
# solo una coma ("...Nº 3823, Villa Los Zapadores, Recoleta,"). A propósito, esta regex
# SOLO se usa (ver resolver_avisos) sobre el fragmento de texto que sigue INMEDIATAMENTE
# a la dirección de la propiedad YA encontrada - nunca sobre el aviso completo: una
# búsqueda sin ese límite es insegura (caso real "Miraflores Nº 249, oficina 51A,
# Santiago" - "Santiago" ahí es la ciudad del LIQUIDADOR, no de la propiedad, y
# aparece ANTES de la dirección real en el mismo aviso).
RE_COMUNA_SUELTA_CERCA = re.compile(r",\s*(" + _ALT_COMUNAS + r")\s*[,.]")
# OJO (12-11-2026, caso real encontrado al revisar "Inglaterra 1144" en SIN
# COINCIDENCIA): el formato "Publicación Martillero" (liquidaciones), cuando remata
# VARIOS inmuebles en un mismo aviso, a veces identifica cada rol con la palabra del
# tipo de unidad en el medio - "Rol de Avalúo Departamento: 2152-233 Independencia,
# Rol de Avalúo Bodega: 2152-309 Independencia" - antes la regex esperaba el número
# justo después de "avalúo" (con o sin "N°"/"número"), así que esa palabra en el
# medio ("Departamento"/"Bodega") cortaba el calce por completo y extraer_roles()
# no encontraba NINGÚN rol en todo el aviso, aunque los roles estuvieran ahí mismo,
# escritos con toda claridad.
# OJO (13-11-2026, mismo caso "Inglaterra 1144" al verificar la separación de avisos
# con varios inmuebles): el inmueble 1 y el inmueble 3 de ESE MISMO aviso escriben el
# rol como "Rol de Avalúo: 693-531" - el símbolo ":" va PEGADO justo después de
# "Avalúo", sin "Nº"/"número" y sin espacio entre "Avalúo" y ":". Antes, "(?:AVALUOS?\s+)?"
# exigía un espacio después de "AVALUO", así que con el ":" pegado esa palabra no se
# podía saltar y la regex no encontraba el rol (a diferencia del inmueble 2, que sí
# tenía espacio: "Avalúo Departamento:"). Se cambia ese "\s+" por "\s*" para que
# "AVALUO" se pueda saltar aunque no haya espacio después.
RE_ROL_AVALUO = re.compile(
    r"\bROLE?S?\s+(?:DE\s+)?(?:AVALUOS?\s*)?(?:DEPARTAMENTOS?|BODEGAS?|ESTACIONAMIENTOS?|LOCALES?|OFICINAS?)?\s*"
    r"(?:FISCAL(?:ES)?\s+)?(?:N\s*|NUMERO\s*|NRO\.?\s*|NO\s+)?[:\s]*"
    r"((?:\d{1,5}\s*-\s*\d{1,4}\b[\s,;]*(?:Y\s+|E\s+)?)+)")
RE_PRIMERA_PALABRA_TRIB = r"(?:\d{1,2}\s*[ºO°]?|PRIMER|SEGUND|TERCER|CUART|QUINT|SEXT|SEPTIM|OCTAV|NOVEN|DECIM|VIGESIM)\w*"
RE_TRIBUNAL = re.compile(
    r"(?i)((?:\d{1,2}\s*[º°o]?\s*|(?:primer|segund|tercer|cuart|quint|sext|s[eé]ptim|octav|noven|d[eé]cim|vig[eé]sim)\w*\s+)?"
    r"juzgado\s+(?:civil|de\s+letras|letras|de\s+garant[ií]a|de\s+familia|de\s+cobranza)?[^,.;()“\"]{0,60})")
CORTES_TRIBUNAL = re.compile(r"(?i)\s+(ubicado|en causa|causa|rol|rematar|rematara|ordeno|ha |se |autos|que |dictada|sobre|"
                             r"juicio|domicilio|con domicilio|de fecha|fijado|ante)\b")
MESES_UP = {k.upper(): v for k, v in MESES.items()}
RE_FECHA = re.compile(r"(\d{1,2})\s+(?:DE\s+)?(" + "|".join(MESES_UP) + r")\s+(?:DEL?\s+)?(?:ANO\s+)?(\d{4})")
RE_HORA = re.compile(r"(?:(\d{1,2})\s*[:.]\s*(\d{2})\s*(?:HORAS|HRS|H\b))|(?:A LAS\s+(\d{1,2})\s*(?:HORAS|HRS))")
RE_MINIMO = re.compile(r"(?i)m[ií]nimo\b([^$]{0,90}?)(\$\s?[\d.]+(?:,\d+)?|UF\s?[\d.]+(?:,\d+)?)")
ORDINALES = {"PRIMER": 1, "PRIMERO": 1, "PRIMERA": 1, "1": 1, "SEGUNDO": 2, "SEGUNDA": 2, "2": 2,
             "TERCER": 3, "TERCERO": 3, "TERCERA": 3, "3": 3, "CUARTO": 4, "CUARTA": 4, "4": 4}


def cabecera_fecha(texto):
    m = re.fullmatch(r"\s*(\d{1,2})\s+DE\s+([A-ZÁÉÍÓÚÑ]+)\s*", texto.upper())
    if m and normalizar(m.group(2)).lower() in MESES:
        return int(m.group(1)), MESES[normalizar(m.group(2)).lower()]
    return None


def extraer_tribunal(texto):
    m = RE_TRIBUNAL.search(texto)
    if not m:
        if re.search(r"(?i)juez\s+(partidor|[aá]rbitro)|jueza\s+(partidora|[aá]rbitro)", texto):
            return "JUEZ PARTIDOR / ARBITRO"
        return None
    t = m.group(1)
    c = CORTES_TRIBUNAL.search(t)
    if c:
        t = t[:c.start()]
    return re.sub(r"\s+", " ", t).strip(" ,.;")


def extraer_fecha_hora(texto_norm, cab):
    """Devuelve (datetime|None, nota)."""
    fechas = [(m, int(m.group(1)), MESES_UP[m.group(2)], int(m.group(3))) for m in RE_FECHA.finditer(texto_norm)]
    for m in re.finditer(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", texto_norm):
        if 1 <= int(m.group(2)) <= 12:
            fechas.append((m, int(m.group(1)), int(m.group(2)), int(m.group(3))))
    fechas = sorted([f for f in fechas if 2024 <= f[3] <= 2035], key=lambda f: f[0].start())
    elegida = None
    if cab:
        for f in fechas:
            if (f[1], f[2]) == cab:
                elegida = f
                break
    if elegida is None:
        for f in fechas:
            pre = texto_norm[max(0, f[0].start() - 120):f[0].start()]
            if re.search(r"REMAT|SUBAST", pre):
                elegida = f
                break
    if elegida is None and fechas:
        elegida = fechas[0]
    if elegida is None:
        return None, "SIN FECHA EN EL TEXTO"
    m = elegida[0]
    h = RE_HORA.search(texto_norm[m.end():m.end() + 90])
    hh, mm = 0, 0
    nota = "FECHA SIN HORA"
    if h:
        if h.group(1):
            hh, mm = int(h.group(1)), int(h.group(2))
        else:
            hh = int(h.group(3))
        nota = "OK"
    try:
        return dt.datetime(elegida[3], elegida[2], elegida[1], hh, mm), nota
    except ValueError:
        return None, "FECHA INVALIDA"


def extraer_roles(texto_norm):
    roles = []
    for m in RE_ROL_AVALUO.finditer(texto_norm):
        for a, b in re.findall(r"(\d{1,5})\s*-\s*(\d{1,4})", m.group(1)):
            if len(b) == 4 and 1990 <= int(b) <= 2035:
                continue            # parece un año (rol de causa), no un predio
            par = (int(a), int(b))
            if par not in roles:
                roles.append(par)
    return roles


def extraer_minimo(texto):
    """Devuelve (valor, unidad, n_distintos). Ignora la garantía ('10% del mínimo, esto es $...')."""
    vistos = []
    for m in RE_MINIMO.finditer(texto):
        antes = texto[max(0, m.start() - 45):m.start()].lower()
        if re.search(r"10\s*%|diez por ciento|garant|consign|vale vista|dep[oó]sito", antes):
            continue
        if re.search(r"(?i)esto es|10\s*%|garant", m.group(1)) and "equivalente a la tasaci" not in m.group(1).lower():
            continue
        if re.search(r"\.\s+[A-ZÁÉÍÓÚ]", m.group(1)):
            continue
        val = m.group(2)
        unidad = "UF" if val.upper().startswith("UF") else "CLP"
        num = a_numero_chileno(re.sub(r"(?i)uf|\$", "", val))
        if num is not None and (num, unidad) not in vistos:
            vistos.append((num, unidad))
    if not vistos:
        return None, None, 0
    return vistos[0][0], vistos[0][1], len(vistos)


def extraer_tipo_juicio(texto):
    t = normalizar(texto)
    if re.search(r"PARTIDOR|PARTICION|ARBITRO|COMUNIDAD|LIQUIDACION DE (LA )?(COMUNIDAD|SOCIEDAD CONYUGAL)", t):
        return "PARTICIONAL"
    if re.search(r"QUIEBRA|LIQUIDACION CONCURSAL|CONCURSAL|INSOLVENCIA|REORGANIZACION", t):
        return "CONCURSAL"
    if re.search(r"EJECUTIV|DESPOSEIMIENTO|HIPOTECARI|PRENDARI|COBRO", t):
        return "CIVIL - EJECUTIVO"
    return "NO INDICADO"


def extraer_n_remate(texto):
    t = normalizar(texto)
    m = re.search(r"\b(PRIMER[OA]?|SEGUND[OA]|TERCER[OA]?|CUART[OA]|1|2|3|4)\s*[º°O]?\s+(?:REMATE|SUBASTA|LLAMADO)\b", t)
    if m:
        return ORDINALES.get(m.group(1))
    m = re.search(r"\b(?:REMATE|SUBASTA|LLAMADO)\s+(?:N\s*|NUMERO\s*)?[º°O]?\s*([1-4])\b", t)
    return int(m.group(1)) if m else None


def extraer_fojas(texto):
    m = re.search(r"(?i)\b(?:fojas|fs\.?)\s*([\d.]+)\s*(vta\.?|vuelta)?\s*(?:n[º°o.]*|n[uú]mero)\s*([\d.]+)", texto)
    if not m:
        return None, None, None, None
    anio = None
    ma = re.search(r"(?i)(?:a[ñn]o\s*)?\b(19\d{2}|20[0-3]\d)\b", texto[m.end():m.end() + 160])
    if ma:
        anio = int(ma.group(1))
    cbr = None
    mc = RE_CBR.search(normalizar(texto[m.end():m.end() + 260]))
    if mc:
        cbr = mc.group(1)
    return a_numero_chileno(m.group(1)), a_numero_chileno(m.group(3)), anio, cbr


def candidatos_comuna(texto):
    """Lista ordenada de (comuna_sii, origen). Prioriza lo que el aviso dice de la PROPIEDAD."""
    tn = normalizar(texto)
    cands = []

    def agregar(nombre, origen):
        sii = NOMBRE2SII.get(nombre)
        if sii and sii not in [c for c, _ in cands]:
            cands.append((sii, origen))

    for m in RE_MARCA_COMUNA.finditer(tn):
        ctx = tn[max(0, m.start() - 110):m.start()]
        ult = None
        for t in re.finditer(r"JUZGADO|TRIBUNAL|SECRETARIA|DOMICILIO", ctx):
            ult = t.end()
        if ult is not None and not re.search(r"INMUEBLE|PROPIEDAD|DEPARTAMENTO|CASA|SITIO|LOTE|VIVIENDA|BIEN RAIZ|PARCELA", ctx[ult:]):
            continue
        agregar(m.group(1), "TEXTO")
    for m in RE_ROL_AVALUO.finditer(tn):
        cola = tn[m.end():m.end() + 60]
        mm = re.match(r"[\s,.]*(?:COMUNA DE|DE LA COMUNA DE|DE)\s+(" + _ALT_COMUNAS + r")\b", cola)
        if not mm:
            # OJO (20-11-2026, caso real "...se rematará inmueble rol 7038-2,
            # Peñalolén, ubicado en Pasaje El Golfo 6271..." - juicio de partición):
            # aquí la comuna va suelta, pegada con solo una coma justo después del
            # rol, sin "comuna de"/"de" y ANTES de la dirección de la propiedad -
            # antes esto no calzaba con nada (solo se reconocía "rol N-N DE comuna")
            # y el aviso quedaba "SIN COMUNA CANDIDATA" aun cuando la comuna estaba
            # dicha con toda claridad en el texto, pegada al propio rol de la
            # propiedad (nunca al tribunal/notaría, que están lejos de esta posición).
            mm = re.match(r"[\s,.]*(" + _ALT_COMUNAS + r")\s*,", cola)
        if mm:
            agregar(mm.group(1), "ROL")
    for m in RE_CBR.finditer(tn):
        agregar(m.group(1), "CBR")
    trib = extraer_tribunal(texto)
    if trib:
        for n in NOMBRES_COMUNA_NORM:
            if re.search(r"\b" + re.escape(n) + r"\b", normalizar(trib)):
                agregar(n, "TRIBUNAL")
                break
    # OJO (13-11-2026, revisión a fondo de "SIN COINCIDENCIA" con el catastro real completo,
    # pedido de Rodrigo): el SII guarda la comuna de Santiago repartida en 3 códigos propios
    # DENTRO de la misma lista oficial de 347 comunas que ya usa este programa - "SANTIAGO"
    # (13101), "SANTIAGO OESTE" (13134) y "SANTIAGO SUR" (13135) - no son comunas distintas
    # (verificado: ninguna otra comuna de Chile tiene este patrón de repartirse en varios
    # códigos SII), son subdivisiones catastrales internas de la MISMA comuna/municipio.
    # Cuando un aviso dice "comuna de Santiago" (o cualquier otra señal que resuelva a
    # 13101), hoy solo se prueba 13101 y, si el catastro tiene esa propiedad archivada bajo
    # 13134/13135, queda "SIN COINCIDENCIA" aunque la dirección y la comuna real estén
    # perfectamente bien dichas en el aviso - no es un caso ambiguo (no se agrega si el
    # aviso YA menciona otra comuna distinta de Santiago), por eso es seguro agregarlos
    # siempre como respaldo de menor prioridad, nunca como primera opción.
    if any(sii == "13101" for sii, _ in cands):
        for sii_extra in ("13134", "13135"):
            if sii_extra not in [c for c, _ in cands]:
                cands.append((sii_extra, "SANTIAGO_SUBCODIGO_SII"))
    return cands


# ---- Nombre del demandado/propietario (pedido de Álvaro por WhatsApp, 12-11-2026:
# "muestra el nombre del demandado o propietario!!!", "de los avisos se está omitiendo
# mucha información... son datos obligatorios en cualquier aviso") ----
# Tres formatos reales distintos encontrados en los avisos de diario, probados de más
# a menos confiable:
#   1) "Publicación Martillero" (liquidaciones): trae un campo "Deudor: NOMBRE." limpio,
#      separado del resto - el más confiable de los tres.
#   2) "...inscrito/a a nombre de[l ejecutado] don/doña NOMBRE COMPLETO..." - el dueño
#      inscrito en el Conservador de Bienes Raíces, normalmente el nombre completo.
#   3) "caratulado(s)/autos ejecutivos caratulados/expediente: DEMANDANTE con DEMANDADO"
#      (a veces sin comillas, a veces con "/" en vez de "con") - solo el apellido o
#      razón social del demandado, sin el nombre completo.
# Con un texto de prueba de los 4 informes reales (792 avisos), esto encuentra el
# demandado/propietario en el 62% de los avisos - el resto simplemente no lo menciona
# en un formato reconocible (texto mal redactado, OCR, etc.), y queda en blanco en vez
# de adivinar.
RE_DEUDOR_MARTILLERO = re.compile(r"(?i)\bDeudor\s*:\s*([^.]{3,90}?)\.\s*Deudor\s*Rut")
RE_NOMBRE_INSCRITO = re.compile(
    # OJO (auditoría 12-11-2026): "inscrito a nombre DEL DEMANDADO DE AUTOS, don Fulano"
    # es una variante real que no traía la palabra "ejecutado" (la única que ya se
    # saltaba) - sin esto, "demandado de autos" se colaba como si fuera el nombre.
    # "inscrito ACTUALMENTE a nombre..." también es real (antes se perdía porque el
    # regex esperaba "inscrito a nombre" pegado, sin ninguna palabra en medio).
    r"(?i)inscrit[oa]\s+(?:actualmente\s+)?a\s+nombre\s+(?:del?\s+)?"
    r"(?:ejecutad[oa]|demandad[oa](?:\s+de\s+autos)?)?\s*,?\s*"
    r"(?:don|do[nñ]a)?\s*"
    r"([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ a-záéíóúñ'.\-]{4,70}?)"
    r"\s*(?:,|\.\s|a\s+f(?:oja|s)|a\s+fs\b|fs\.|bajo\s+el\s+n|del\s+registro|rol\b|$)"
)
# OJO (auditoría 12-11-2026): variante real distinta a "inscrito a nombre de...":
# "De propiedad NOMBRE." / "Inmueble de propiedad de la demandada doña NOMBRE" /
# "derechos propiedad demandado NOMBRE" - mismo dato (el dueño/demandado), otra
# forma de redactarlo.
RE_DE_PROPIEDAD = re.compile(
    # OJO (auditoría 12-11-2026): "Registro DE PROPIEDAD del Conservador de Bienes
    # Raíces..." es una frase que aparece en PRÁCTICAMENTE TODOS los avisos (nada que
    # ver con el demandado) y antes calzaba igual con esta regex, capturando
    # "Conservador de Bienes Raíces de tal comuna" como si fuera el nombre del
    # demandado. Se agrega esta exclusión explícita justo después de "de propiedad".
    # Variante real adicional: "...documentos anexos del Registro de Propiedad DEL
    # AÑO mil novecientos ochenta y dos" - mismo problema (es el "Registro de
    # Propiedad" del conservador, no el demandado), pero aquí lo que sigue es "del
    # año ..." en vez de "del conservador/registro". Se agrega "año" a la exclusión
    # y, en forma más general y robusta, un lookbehind que impide calzar del todo
    # cuando lo que precede a "de propiedad" es la palabra "registro" (fijo en
    # ancho, como exige Python para lookbehind).
    r"(?i)(?<!registro\s)\bde\s+propiedad\s+(?!del?\s+(?:conservador|registro|a[ñn]o)\b)"
    r"(?:de\s+la\s+|del\s+)?(?:demandad[oa]|ejecutad[oa])?\s*,?\s*"
    r"(?:don|do[nñ]a)?\s*"
    r"([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ a-záéíóúñ'.\-]{4,70}?)"
    r"\s*(?:,|\.\s|\s+en\s+el\s+registro|\s+inscrit[oa]|\s+a\s+f(?:oja|s)|$)"
)
# OJO (auditoría 12-11-2026): el caratulado a veces aparece ENTRE COMILLAS sin que la
# palabra "caratulado" aparezca cerca (ej. RIT/RUC de Cobranza Laboral: '"FERNANDEZ
# CON JADUE"'). Como anda entre comillas, el riesgo de falso positivo es bajo - un
# texto libre rara vez pone textualmente "ALGUIEN con ALGUIEN" entre comillas por
# otro motivo.
RE_CARATULADO_ENTRE_COMILLAS = re.compile(r"[“\"]([^”\"]*\s+con\s+[^”\"]+)[”\"]", re.IGNORECASE)
# OJO (auditoría 12-11-2026): el punto "." es el límite natural de frase para cortar
# el caratulado, pero las razones sociales chilenas lo usan todo el tiempo dentro del
# propio nombre ("S.A.", "Ltda.", "E.I.R.L.", "S.p.A."). Antes de buscar el caratulado,
# esas abreviaturas se "protegen" cambiando su punto por "§" (un carácter que nunca
# aparece en un aviso real), así el corte en "." de más abajo no parte el nombre de la
# empresa a la mitad; al final se revierte "§" por "." en el resultado.
_RE_ABREVIATURAS = re.compile(r"\b(S\.A|S\.p\.A|E\.I\.R\.L|Ltda|Cía|Soc|Hnos)\.", re.IGNORECASE)


def _proteger_abreviaturas(texto):
    return _RE_ABREVIATURAS.sub(lambda m: m.group(0).replace(".", "§"), texto)


RE_ANCLA_CARATULADO = re.compile(
    r"(?i)(?:autos\s+(?:ejecutivos\s+)?caratulados|caratulad[oa]s?(?:\s+en\s+autos)?|expediente\s*[:;])\s*[:;,]?\s*"
    r"[“\"“]?([^”\"”.;\n]{4,120})"
)
# Marcas de que lo capturado se pasó de la raya y agarró parte del resto del aviso
# (el rol de la causa, la modalidad del remate, un link de Zoom, el pie de firma del
# tribunal) en vez de terminar justo en el nombre del demandado. Se usan en dos
# momentos: primero para CORTAR ahí mismo (se usa lo que viene antes), y si aun así
# el resultado final sigue viéndose mal, para DESCARTARLO del todo (ver más abajo).
_RE_CONTINUACION = re.compile(
    r"(?i)\s*,?\s*(?:rol\b|n[º°]\s*c-|subastar[áa]|rematar[áa]|se\s+rematar|se\s+ha\s|se\s+dispuso|"
    r"ha\s+ordenado|el\s+d[ií]a\b|con\s+fecha\b|a\s+las\s+\d|juicio\b|ejecutivo\b|extracto\b)"
)
# Si, aun después de cortar con lo de arriba, el nombre sigue teniendo pinta de
# basura (un link, un correo, un teléfono, el pie de firma), se descarta entero en
# vez de entregar un nombre a medias o con basura pegada.
_BASURA_DEMANDADO = re.compile(
    r"(?i)http|www\.|\.cl\b|\.com\b|@|zoom|secretari|tribunal|pjud|consulta\s+unificada|"
    r"id\s+de\s+reuni[oó]n|c[oó]digo\s+de\s+acceso|oficina\s+judicial|whatsapp|\+?56\s*9|"
    r"conservador|registro\s+de\s+propiedad|cuaderno\s+de\s+apremio|bienes\s+ra[ií]ces"
)
# OJO (auditoría 12-11-2026): "inscrito a nombre DEL EJECUTADO a Fojas..." (sin decir
# el nombre de nuevo, porque ya salió antes en el caratulado) hacía que la propia
# palabra "ejecutado"/"demandado" quedara capturada COMO SI fuera el nombre - no es
# un nombre, es el rol de la persona en el juicio. Se descarta y, en ese caso,
# extraer_demandado() sigue probando el método siguiente (el caratulado), que para
# estos avisos normalmente sí trae el apellido real.
_RE_SOLO_ROL_GENERICO = re.compile(
    r"(?i)^(?:de\s+)?(?:la\s+|el\s+|los\s+|las\s+)?(?:parte\s+)?"
    r"(?:ejecutad[oa]s?|demandad[oa]s?|propietari[oa]s?)"
    r"(?:\s*,?\s*de\s+autos|\s+solidari[oa]s?)?$"
)


# Limpieza cosmética: "la ejecutada doña Gloria X" -> "Gloria X" (el rol ya se sabe
# por la columna "fuente"/"tipo_juicio" - no hace falta repetirlo en el nombre), y
# "Fulano e" -> "Fulano" (conjunción "e"/"y" que quedó pegada porque el aviso seguía
# con "... e Inscrito a fojas..." justo después del nombre).
_RE_PREFIJO_ROL = re.compile(
    r"(?i)^(?:de\s+)?(?:el\s+|la\s+|los\s+|las\s+)?(?:parte\s+)?"
    r"(?:ejecutad[oa]s?|demandad[oa]s?|propietari[oa]s?)\s*,?\s*(?:de\s+autos\s*,?\s*)?"
    r"(?:don|do[nñ]a)?\s*"
)
# OJO (auditoría 12-11-2026): variante real donde "de autos" queda pegado al
# principio del nombre SIN que haya una palabra de rol justo antes (p.ej. porque la
# palabra de rol ya fue consumida más arriba en el propio regex de extracción, y lo
# que queda capturado es literalmente "de autos JORGE LEONARDO ROJAS BRIONES"). Es
# un prefijo independiente del de arriba, por eso se limpia por separado.
_RE_PREFIJO_DE_AUTOS = re.compile(r"(?i)^de\s+autos\s*,?\s*(?:don|do[nñ]a)?\s*")
_RE_SUFIJO_CONJUNCION = re.compile(r"(?i)\s+[eéy]$")


def _validar_y_limpiar(nombre):
    """Punto único de limpieza/validación para CUALQUIER método de extracción: recorta
    prefijos de rol ("la ejecutada doña ") y conjunciones sueltas al final, y rechaza
    (devuelve None) cualquier cosa que no tenga pinta real de nombre de persona o
    empresa - mejor no decir nada que entregar basura."""
    if not nombre:
        return None
    nombre = nombre.strip(" .\"“”,")
    nombre = _RE_PREFIJO_ROL.sub("", nombre).strip(" .,") or nombre
    nombre = _RE_PREFIJO_DE_AUTOS.sub("", nombre).strip(" .,") or nombre
    nombre = _RE_SUFIJO_CONJUNCION.sub("", nombre).strip(" .,")
    if not nombre or not (2 <= len(nombre) <= 90):
        return None
    if _RE_SOLO_ROL_GENERICO.match(nombre) or _BASURA_DEMANDADO.search(nombre):
        return None
    return nombre


def _separar_demandado_de_caratulado(frag):
    """De un fragmento 'DEMANDANTE con DEMANDADO' o 'DEMANDANTE/DEMANDADO', se queda
    con la parte del DEMANDADO (la segunda) - el demandante casi siempre es el banco o
    acreedor, que ya se puede inferir de la sección del informe (BCI, BBVA, etc.)."""
    frag = frag.strip(" .\"“”,")
    partes = re.split(r"(?i)\s+con\s+|\s*/\s*", frag, maxsplit=1)
    if len(partes) == 2 and partes[1].strip():
        demandado = partes[1].strip(" .\"“”,")
        demandado = _RE_CONTINUACION.split(demandado)[0].strip(" .,")
        return demandado or None
    return None


def extraer_demandado(texto):
    """Nombre del demandado/propietario de un aviso, o None si no viene en un
    formato reconocible (no se adivina). Nunca entrega basura: si el resultado
    tiene pinta de haber agarrado parte de otra cosa (un link, la modalidad del
    remate, el pie de firma del tribunal), prefiere no decir nada."""
    m = RE_DEUDOR_MARTILLERO.search(texto)
    if m:
        r = _validar_y_limpiar(m.group(1))
        if r:
            return r
    m = RE_NOMBRE_INSCRITO.search(texto)
    if m:
        r = _validar_y_limpiar(m.group(1))
        if r:
            return r
    m = RE_DE_PROPIEDAD.search(texto)
    if m:
        r = _validar_y_limpiar(m.group(1))
        if r:
            return r
    m = RE_ANCLA_CARATULADO.search(_proteger_abreviaturas(texto))
    if m:
        demandado = _separar_demandado_de_caratulado(m.group(1))
        if demandado:
            r = _validar_y_limpiar(demandado.replace("§", "."))
            if r:
                return r
    m = RE_CARATULADO_ENTRE_COMILLAS.search(texto)
    if m:
        demandado = _separar_demandado_de_caratulado(m.group(1))
        if demandado:
            r = _validar_y_limpiar(demandado)
            if r:
                return r
    return None


# OJO (13-11-2026, pedido explícito de Rodrigo tras revisar el caso real
# "Inglaterra 1144"): el formato "Publicación Martillero" (liquidación) a veces
# remata VARIOS inmuebles distintos en un solo aviso, numerados "1.- ...",
# "2.- ...", "3.- ..." dentro de "Detalle: Se rematan LOS SIGUIENTES
# INMUEBLES:". Cada número es una propiedad distinta (calle distinta, rol de
# avalúo distinto, a veces comuna distinta) y hasta ahora todo el aviso se
# procesaba como una sola fila - por diseño, todas las funciones de extracción
# (extraer_direccion_texto, extraer_roles, etc.) sólo encuentran la PRIMERA
# coincidencia en el texto completo, así que los inmuebles 2, 3, etc. se
# perdían en silencio. Instrucción textual de Rodrigo: "Sí, deberían separarse
# porque, claro, es un mismo aviso, pero son tres remates. Si son tres
# remates, entonces son tres publicaciones distintas."
_TIPO_INMUEBLE_RX = (r"(?:Departamento|Depto\.?|Casa|Sitio|Lote|Parcela|Local(?:es)?|"
                     r"Oficinas?|Bodegas?|Inmuebles?|Vivienda|Terreno|Derechos?|"
                     r"Estacionamientos?|Resto\s+de|Bien\s+Ra[íi]z)")
# OJO (19-11-2026, pedido explícito de Rodrigo: "mide cuántos tienen ese patrón y
# después estima el costo... y esboza una solución"): el lookahead no exige que la
# palabra de tipo de inmueble venga INMEDIATAMENTE después del marcador - se permite
# hasta 20 caracteres de distancia (caso real "2) 33,33% casa Santa Elena...", donde
# el porcentaje se intercala entre el número y la palabra "casa").
_TIPO_INMUEBLE_LOOKAHEAD = r"(?=.{0,20}?" + _TIPO_INMUEBLE_RX + r"\b)"

RE_ITEM_MULTI_INMUEBLE = re.compile(
    r"\b([1-9])\s*\.\s*-\s*" + _TIPO_INMUEBLE_LOOKAHEAD, re.IGNORECASE)
# OJO (19-11-2026, caso real "1) Casa José Tomás Ramos..., 2) 33,33% casa Santa
# Elena..." - juicio de partición con 11 inmuebles, Valparaíso): mismo patrón que el de
# arriba pero numerado con paréntesis en vez de punto-guión - formato usado por otro
# juez/notaría.
RE_ITEM_MULTI_INMUEBLE_PARENTESIS = re.compile(
    r"\b([1-9])\s*\)\s*" + _TIPO_INMUEBLE_LOOKAHEAD, re.IGNORECASE)
# OJO (19-11-2026, caso real "separada... los siguientes bienes a) Resto de la
# propiedad ubicada en calle Manuel Rodríguez... b) Derechos en sitio número 12...",
# remate ante juez partidor, Talagante): formato con letras en vez de números -
# también muy usado en particiones judiciales. A diferencia de los otros marcadores,
# aquí la letra se exige en MINÚSCULA (sin IGNORECASE para ese grupo, aunque la palabra
# de tipo de inmueble que sigue sí es insensible a mayúsculas vía el "(?i:...)" interno
# de _TIPO_INMUEBLE_LOOKAHEAD_MIN): en los casos reales encontrados, los marcadores en
# MAYÚSCULA "A.-"/"A)" resultaron ser casi siempre un solo inmueble con componentes
# unidos (terreno + derechos de agua, depto + bodega), nunca remates realmente
# separados - la minúscula fue, en la práctica, la señal que sí distinguía bien.
_TIPO_INMUEBLE_LOOKAHEAD_MIN = r"(?=.{0,20}?(?i:" + _TIPO_INMUEBLE_RX + r")\b)"
RE_ITEM_MULTI_INMUEBLE_LETRA = re.compile(
    r"\b([a-h])\s*\)\s*" + _TIPO_INMUEBLE_LOOKAHEAD_MIN)
# OJO (19-11-2026, caso real "LOTE A — OFICINAS HUECHURABA • Oficina Nº 601... •
# Oficina Nº 602...", liquidación con varios lotes agrupados): formato con viñetas.
RE_ITEM_MULTI_INMUEBLE_VINETA = re.compile(
    r"([•●▪·])\s*" + _TIPO_INMUEBLE_LOOKAHEAD, re.IGNORECASE)
# OJO (19-11-2026, intento de agregar un 5º formato con guiones de lista "- Tipo...",
# descartado tras la prueba contra los 809 avisos completos): las cifras en pesos en
# estos avisos casi siempre se escriben con la notación chilena "$116.569.235.-" (punto
# más guión = "exactos"), así que CUALQUIER punto seguido de guión en el texto - que
# aparece decenas de veces por aviso, en cualquier monto - terminaba disparando
# separaciones falsas en avisos de un solo inmueble. Se deja research_del_caso real
# documentado (ver auditoría 19-11-2026) para una futura vuelta más cuidadosa (exigiendo
# además la frase "siguientes inmuebles" cerca), pero no se incluye en esta versión.

# OJO (19-11-2026, caso real "Lote A... y Lote B..." con "en un mismo acto de remate,
# conjuntamente como una unidad económica" / "resultante de la fusión de los siguientes
# inmuebles" / "se rematarán como un todo"): estas frases SEÑALAN explícitamente que,
# aunque el texto liste 2+ ítems con su propio rol, es (o fue) UN SOLO inmueble/venta -
# nunca remates separados. Si cualquiera de estas frases aparece ANTES del primer
# marcador encontrado, no se separa nada (se antepone a los 5 esquemas de arriba).
RE_VENTA_UNICA_PESE_A_LISTA = re.compile(
    r"(?i)\bcomo un (?:solo )?todo\b|unidad\s+econ[oó]mica|resultante\s+de\s+la\s+fusi[oó]n|"
    r"fusi[oó]n\s+de\s+los\s+siguientes")


def _dividir_por_marcadores(texto, matches):
    """Dada una lista de re.Match ya validada (cada uno con su grupo 1 en el
    punto exacto donde debe empezar ese ítem), corta el texto en piezas: el
    preámbulo común (todo lo anterior al primer marcador) más, para cada
    ítem, SOLO el tramo de texto entre su marcador y el del siguiente ítem
    (o el final del texto, para el último). Si el preámbulo (todo lo
    anterior al primer marcador) contiene alguna de las frases de
    RE_VENTA_UNICA_PESE_A_LISTA ("como un todo", "unidad económica",
    "resultante de la fusión"...), no separa nada - es, por diseño del
    propio aviso, un solo inmueble/venta aunque se liste en varios ítems."""
    primer_corte = matches[0].start(1)
    if RE_VENTA_UNICA_PESE_A_LISTA.search(texto[:primer_corte]):
        return [texto]
    cortes = [m.start(1) for m in matches]
    preambulo = texto[:cortes[0]]
    piezas = []
    for i, c in enumerate(cortes):
        fin = cortes[i + 1] if i + 1 < len(cortes) else len(texto)
        piezas.append(preambulo + texto[c:fin])
    return piezas


def dividir_aviso_multi_inmueble(texto):
    """Si el aviso remata varios inmuebles distintos enumerados en un solo
    texto, lo separa en una lista de textos - uno por inmueble, cada uno con
    el preámbulo común (incluyendo todo lo anterior a "Detalle:", que ya
    filtra correctamente la dirección del liquidador) más SOLO la
    descripción de ese ítem. Si el aviso no trae ninguno de los patrones de
    lista reconocidos (el caso normal, un solo inmueble), o si trae alguna
    de las frases de RE_VENTA_UNICA_PESE_A_LISTA que señalan que en
    realidad es un solo inmueble/venta, devuelve [texto] sin modificarlo.

    Se probaron, en orden, los 4 formatos de lista vistos en los datos
    reales que resultaron confiables (ver OJOs de cada regex arriba):
    numerado con punto-guión "1.- Tipo...", numerado con paréntesis
    "1) Tipo...", con letras minúsculas "a) Tipo..." y con viñetas
    "• Tipo...". Nunca se mezclan dos formatos dentro del mismo aviso: se
    usa el PRIMER formato que encuentre un patrón válido y se detiene ahí.

    Para los dos formatos con secuencia (números o letras) se exige que
    sean exactamente la secuencia ascendente y consecutiva 1, 2, 3... o a,
    b, c... (mínimo 2) antes de separar algo - así un aviso que solo
    menciona "1.- " una vez de pasada (ej. "conforme al artículo 1.- Las
    partes acuerdan...") nunca se corta por error: para eso necesitaría
    además un "2.-" (o "b)") y así siguiendo, cada uno seguido (a no más de
    20 caracteres) de una palabra de tipo de inmueble. Para viñetas, al no
    tener una "secuencia" que validar, se exige un mínimo de 2
    coincidencias, cada una ya anclada a su propia palabra de tipo de
    inmueble cercana - igual de específico en la práctica."""
    matches = list(RE_ITEM_MULTI_INMUEBLE.finditer(texto))
    numeros = [int(m.group(1)) for m in matches]
    if len(matches) >= 2 and numeros == list(range(1, len(matches) + 1)):
        return _dividir_por_marcadores(texto, matches)

    matches = list(RE_ITEM_MULTI_INMUEBLE_PARENTESIS.finditer(texto))
    numeros = [int(m.group(1)) for m in matches]
    if len(matches) >= 2 and numeros == list(range(1, len(matches) + 1)):
        return _dividir_por_marcadores(texto, matches)

    matches = list(RE_ITEM_MULTI_INMUEBLE_LETRA.finditer(texto))
    letras = [m.group(1).lower() for m in matches]
    if len(matches) >= 2 and letras == [chr(ord("a") + i) for i in range(len(letras))]:
        return _dividir_por_marcadores(texto, matches)

    matches = list(RE_ITEM_MULTI_INMUEBLE_VINETA.finditer(texto))
    if len(matches) >= 2:
        return _dividir_por_marcadores(texto, matches)

    return [texto]


def parsear_aviso(texto, cab=None):
    tn = normalizar(texto)
    fecha, nota_fecha = extraer_fecha_hora(tn, cab)
    val, uni, n_min = extraer_minimo(texto)
    roles = extraer_roles(tn)
    fojas, numero, anio, cbr = extraer_fojas(texto)
    # OJO (auditoría 12-11-2026): se agrega ":?" después de "rol"/"causa" - formatos
    # como "Rol: C-1006-2024" (con dos puntos) antes no calzaban y la causa quedaba
    # sin rol_causa, aunque el aviso sí lo traía escrito de forma perfectamente clara.
    # OJO (llamada Álvaro 12-11-2026, pedido explícito y reiterado: "si no tengo el rol
    # del juicio completo, no me sirve de nada"): se agrega "expediente" como sinónimo de
    # "rol"/"causa" - variante real ("Demás antecedentes en expediente C-11725-2023...")
    # que antes dejaba rol_causa vacío aunque el aviso sí lo traía clarísimo. Además
    # (caso Cerrillos que mencionó Álvaro): a veces entre la palabra y el código se
    # intercala el tipo de juicio ("expediente Juicio Ejecutivo C-601-2023") - se
    # permite hasta 3 palabras cortas de relleno entre medio (no greedy, para no
    # saltar a un código muy lejano que no tenga relación).
    mrc = re.search(r"(?i)\b(?:rol|causa|expediente)\b(?:\s+[a-záéíóúñ]{2,15}){0,3}?\s*:?\s*(?:n[º°o.]*\s*)?"
                    r"([A-Z]{1,2})\s*[-–]\s*([\d.]+)\s*[-–]\s*(\d{4})", texto)
    rol_causa = f"{mrc.group(1).upper()}-{mrc.group(2).replace('.', '')}-{mrc.group(3)}" if mrc else None
    alertas = []
    # Pedido de Álvaro (llamada 13-10-2026): "cuando diga derechos, cualquier remate... fuera,
    # motivo de descarte, no me interesa en esta etapa meterme a derechos" - instrucción
    # amplia (antes el patrón solo cazaba frases específicas como "derechos inscritos" o
    # "derechos equivalentes"; ahora cualquier mención de "derecho(s)" descarta el remate,
    # igual que "cuota", "proindiviso" o fracciones tipo "3/8 avas").
    if re.search(r"(?i)\b(derechos?|cuota|proindiviso|\d+\s*/\s*\d+\s+avas?)\b", texto):
        alertas.append("DERECHOS_PARCIALES_O_CUOTA")
    if re.search(r"(?i)aprovechamiento de aguas?|derechos de agua", texto):
        alertas.append("INCLUYE_DERECHOS_DE_AGUA")
    if re.search(r"(?i)\b(estacionamiento|bodega)\b", texto) and re.search(r"(?i)\bdepartamento\b", texto):
        alertas.append("VARIAS_UNIDADES")
    if len(roles) > 1:
        alertas.append("VARIOS_ROLES")
    if n_min > 1:
        alertas.append("MULTIPLES_MINIMOS")
    if re.search(r"(?i)rural|parcela|hijuela|hect[aá]rea|\bfundo\b", texto):
        alertas.append("POSIBLE_PREDIO_RURAL")
    return {
        "tribunal": extraer_tribunal(texto), "modalidad": modalidad_desde_texto(texto),
        "fecha_remate": fecha, "nota_fecha": nota_fecha, "rol_causa": rol_causa,
        "tipo_juicio": extraer_tipo_juicio(texto), "n_remate": extraer_n_remate(texto),
        "fojas": fojas, "fojas_numero": numero, "fojas_anio": anio, "cbr": cbr,
        "minimo_valor": val, "minimo_unidad": uni, "roles": roles,
        "candidatos": candidatos_comuna(texto), "alertas_aviso": alertas,
        "demandado_propietario": extraer_demandado(texto),
    }


def leer_avisos_docx(ruta, cache_ia_path=None):
    import docx
    d = docx.Document(str(ruta))
    cab = None
    filas = []
    n = 0
    for p in d.paragraphs:
        tx = p.text.strip()
        if not tx:
            continue
        c = cabecera_fecha(tx)
        if c:
            cab = c
            continue
        if len(tx) < 150 or not re.search(r"(?i)remat|subast", tx):
            continue
        n += 1
        # Si el aviso remata varios inmuebles numerados (ver comentario de
        # dividir_aviso_multi_inmueble), se procesa cada uno como su propia
        # publicación/fila - "n_aviso" se le agrega un ".N" para que cada
        # inmueble tenga su propio id_fuente y nunca se mezclen entre sí.
        piezas = dividir_aviso_multi_inmueble(tx)
        for i, tx_pieza in enumerate(piezas):
            a = parsear_aviso(tx_pieza, cab)
            # Rescate con IA (pedido de Rodrigo, 11-11-2026): el regex sigue siendo
            # el método principal; esto SOLO se intenta si este aviso puntual se
            # quedó sin ningún ROL. Sin ANTHROPIC_API_KEY configurada, avisos_ia
            # no hace nada y el comportamiento queda idéntico al de siempre. Ver
            # avisos_ia.py para el porqué y las validaciones que igual se aplican
            # después (cruce contra el catastro) aunque el ROL venga de la IA.
            if not a["roles"] and AVISOS_IA_DISPONIBLE:
                rescate = avisos_ia.rescatar(tx_pieza, cache_db_path=cache_ia_path)
                if rescate and rescate["roles"]:
                    a["roles"] = rescate["roles"]
                    a["alertas_aviso"] = a["alertas_aviso"] + ["RESCATADO_CON_IA"]
                    if rescate.get("comuna") and not a["candidatos"]:
                        sii = NOMBRE2SII.get(normalizar(rescate["comuna"]))
                        if sii:
                            a["candidatos"] = [(sii, "IA")]
            n_aviso = n if len(piezas) == 1 else f"{n}.{i + 1}"
            a.update({"texto": tx_pieza, "archivo": Path(ruta).name, "n_aviso": n_aviso})
            filas.append(a)
    return filas


# OJO (12-11-2026, pedido de Rodrigo): hasta ahora, el rescate con IA de
# avisos_ia.py no dejaba ningún rastro visible cuando funcionaba bien - solo
# se imprimía algo si fallaba. _ESTADISTICAS_IA_AVISOS guarda el resumen real
# de la última corrida (ver avisos_ia.resumen_estadisticas()) para que quede
# en el RESUMEN del Excel y en el log de consola, sea cual sea el resultado.
_ESTADISTICAS_IA_AVISOS = {}
# Mismo propósito que _ESTADISTICAS_IA_AVISOS, para el rescate de DIRECCIONES con IA
# (ver avisos_ia.rescatar_direccion) - se llena dentro de resolver_avisos() mismo.
_ESTADISTICAS_IA_DIRECCION = {}


def _reportar_ia_avisos():
    """Se llama justo después de tabla_avisos() en main(). Imprime y guarda
    el resumen real de qué hizo (o no hizo) el rescate con IA esta corrida."""
    global _ESTADISTICAS_IA_AVISOS
    _ESTADISTICAS_IA_AVISOS = {}
    if not AVISOS_IA_DISPONIBLE:
        decir("  [IA-AVISOS] el módulo avisos_ia no está disponible en esta corrida (no se pudo importar).")
        return
    st = avisos_ia.resumen_estadisticas()
    _ESTADISTICAS_IA_AVISOS = st
    intentos_reales = st["nuevo_con_rol"] + st["nuevo_vacio"] + st["fallido"]
    if st["sin_cliente"] and not intentos_reales and not st["cache_con_rol"] and not st["cache_vacio"]:
        decir(f"  [IA-AVISOS] no se intentó ningún rescate esta corrida: no hay ANTHROPIC_API_KEY disponible "
              f"(o no se pudo preparar el cliente) para {st['sin_cliente']} aviso(s) que lo habrían necesitado.")
    else:
        decir(f"  [IA-AVISOS] resumen real de esta corrida: "
              f"rescatados con ROL (llamada nueva): {st['nuevo_con_rol']} | "
              f"consultados, sin ROL de verdad (llamada nueva): {st['nuevo_vacio']} | "
              f"fallidos (error técnico, se reintenta la próxima vez): {st['fallido']} | "
              f"ya en caché con ROL (de otra corrida): {st['cache_con_rol']} | "
              f"ya en caché sin ROL (de otra corrida): {st['cache_vacio']} | "
              f"sin cliente disponible: {st['sin_cliente']}")


def buscar_docx_avisos():
    carpeta = BASE / AVISOS_CARPETA_NOMBRE
    rutas = []
    if carpeta.is_dir():
        rutas += [p for p in carpeta.glob("*.docx") if not p.name.startswith("~$")]
    for c in CARPETAS_BUSQUEDA:          # también resúmenes sueltos llamados RESUMEN*.docx
        if c.is_dir() and c != carpeta:
            rutas += [p for p in c.glob("*RESUMEN*.docx") if not p.name.startswith("~$")]
    unicas = {}
    for p in rutas:
        unicas[p.resolve()] = p
    return sorted(unicas.values())


def tabla_avisos(rutas, cache_ia_path=None):
    if AVISOS_IA_DISPONIBLE:
        avisos_ia.reiniciar_estadisticas()
    filas = []
    for r in rutas:
        for a in leer_avisos_docx(r, cache_ia_path=cache_ia_path):
            filas.append({
                "fuente": "AVISO", "id_fuente": f"{a['archivo']}#{a['n_aviso']}", "archivo_aviso": a["archivo"], "url": None,
                "fecha_remate": a["fecha_remate"], "modalidad": a["modalidad"], "tribunal": a["tribunal"],
                "rol_causa": a["rol_causa"], "tipo_juicio": a["tipo_juicio"], "n_remate": a["n_remate"],
                "fojas": a["fojas"], "fojas_numero": a["fojas_numero"], "fojas_anio": a["fojas_anio"], "cbr": a["cbr"],
                "minimo_valor": a["minimo_valor"], "minimo_unidad": a["minimo_unidad"],
                "roles_lista": a["roles"], "candidatos_comuna": a["candidatos"],
                "alertas_fuente": "; ".join(a["alertas_aviso"]), "nota_fecha": a["nota_fecha"],
                "direccion_texto_busqueda": a["texto"], "texto_aviso": a["texto"],
                "roles_texto": ", ".join(f"{x}-{y}" for x, y in a["roles"]), "n_roles": len(a["roles"]),
                "manzana": None, "predio": None, "comuna_sii": None, "comuna_estado": "NO RECONOCIDA",
                "demandado_propietario": a.get("demandado_propietario"),
            })
    df = pd.DataFrame(filas)
    if not df.empty:
        df["fecha_remate"] = pd.to_datetime(df["fecha_remate"], errors="coerce")
    return df


_MUESTRA_SIN_COINCIDENCIA = {"n": 0, "casos": []}
# OJO (auditoría 12-11-2026, pedido de Rodrigo - siguiente bloque a investigar después de
# arreglar el bug de sobrescritura de comuna): "AMBIGUO" significa que la calle SÍ se
# encontró en el catastro (a diferencia de "SIN COINCIDENCIA"), pero hay más de un predio
# que calza - ya sea porque el edificio tiene varias unidades y no se pudo leer el depto
# del aviso, o porque hay varios números/predios distintos que calzan. Es, en teoría, el
# bloque MÁS recuperable de todos (la dirección SÍ está, solo falta desambiguar), así que
# se deja una muestra para ver, con el texto real del aviso, por qué no se pudo desambiguar.
_MUESTRA_AMBIGUO = {"n": 0, "casos": []}
# OJO (Rodrigo 12-11-2026, 21:21: "esto es un total y completo desastre... basura
# empaquetada en un Excel", mirando la pestaña AVISO): la pestaña AVISO del Excel NO
# muestra todos los avisos del día - por diseño (pedido de Álvaro), el filtro histórico
# "ya visto sin cambios" (ver calcular()) saca de ahí cualquier aviso que ya se mostró
# antes sin cambios, para no repetir. El problema es que eso es una trampa visual: los
# avisos que SÍ se resuelven bien (con rol y dirección) desaparecen de la pestaña después
# de aparecer una vez, mientras que los que NUNCA se resuelven (sin rol y sin dirección)
# vuelven a aparecer TODOS los días, porque no tienen una clave estable para marcarlos
# como "ya vistos" (ver advertencia en calcular()). Entonces la pestaña AVISO, día a día,
# se ve cada vez peor, aunque la cobertura REAL sobre el total de avisos leídos esté
# mejorando. Para no seguir generando esa impresión falsa, se guarda aquí la cobertura
# real sobre TODOS los avisos de la corrida (antes del filtro histórico) y se deja
# explícita en la pestaña RESUMEN de cada Excel, sin depender de qué quedó en AVISO.
_COBERTURA_REAL_AVISOS = {}
_MUESTRA_NO_SE_PUDO_LEER = {"n": 0, "casos": []}


def resolver_avisos(df, db_path):
    """Para cada aviso: elige la comuna y el ROL (explícito o deducido por dirección). Sin catastro: solo comuna."""
    if df.empty:
        return df
    _MUESTRA_SIN_COINCIDENCIA["n"] = 0
    _MUESTRA_SIN_COINCIDENCIA["casos"] = []
    _MUESTRA_AMBIGUO["n"] = 0
    _MUESTRA_AMBIGUO["casos"] = []
    _MUESTRA_NO_SE_PUDO_LEER["n"] = 0
    _MUESTRA_NO_SE_PUDO_LEER["casos"] = []
    if AVISOS_IA_DISPONIBLE:
        avisos_ia.reiniciar_estadisticas_direccion()
    for c in ("rol_origen", "rol_candidatos", "estado_busqueda_direccion", "verif_direccion_catastro",
              "avaluo_roles_total", "n_roles_encontrados", "ubicacion_texto_crudo",
              "motivo_exclusion_denominador"):
        if c not in df.columns:
            df[c] = None
    con = sqlite3.connect(db_path) if db_path else None
    for i, f in df[df["fuente"] == "AVISO"].iterrows():
        cands = f["candidatos_comuna"] or []
        roles = f["roles_lista"] or []
        dtx = extraer_direccion_texto(f["texto_aviso"])
        # OJO (12-11-2026, pedido urgente de Rodrigo - "necesito velocidad, pero
        # además de velocidad necesito eficacia"): mismo patrón ya probado del
        # rescate de ROLES con IA (avisos_ia.py), esta vez para la DIRECCIÓN. Se
        # intenta SOLO cuando el regex de direcciones no encontró nada - nunca
        # reemplaza una dirección que el regex SÍ encontró. El resultado se arma
        # como si fuera del regex (mismo dict nombre/numero/unidad) y pasa por las
        # MISMAS validaciones contra el catastro de siempre más abajo - si la IA
        # lee mal la calle o el número, el cruce lo detecta igual (SIN
        # COINCIDENCIA), nunca se inventa un ROL a partir de una dirección mala.
        if dtx is None and not roles and AVISOS_IA_DISPONIBLE:
            rescate_dir = avisos_ia.rescatar_direccion(f["texto_aviso"], cache_db_path=DATOS / "precio_mercado.db")
            if rescate_dir:
                _num_letras_ia = parsear_unidad(rescate_dir["unidad"]) if rescate_dir.get("unidad") else None
                dtx = {"nombre": clave_calle(rescate_dir["nombre"]), "numero": rescate_dir["numero"],
                       # tipo=None: la IA solo extrae número/letra de la unidad, no el tipo
                       # (depto/bodega/...) - se mantiene la misma forma de 3-tupla que usa
                       # el resto del código (ver TIPO_DE_MARCA_UNIDAD) sin inventar un tipo.
                       "unidad": (_num_letras_ia[0], _num_letras_ia[1], None) if _num_letras_ia else None}
                df.at[i, "alertas_fuente"] = "; ".join(
                    x for x in [str(df.at[i, "alertas_fuente"] or "").strip("; "), "DIRECCION_RESCATADA_CON_IA"] if x)
                if not cands and rescate_dir.get("comuna"):
                    sii_dir = NOMBRE2SII.get(normalizar(rescate_dir["comuna"]))
                    if sii_dir:
                        cands = [(sii_dir, "IA")]
        # OJO (19-11-2026, auditoría "SIN COMUNA CANDIDATA"): último recurso, solo
        # cuando NINGUNA otra señal (texto, rol, CBR, tribunal, IA) encontró comuna -
        # ver RE_COMUNA_SUELTA_CERCA más arriba para el porqué de buscar solo cerca
        # de la dirección, nunca en el aviso completo.
        # OJO (20-11-2026, caso real "...de la Torre II, del Condominio Altos de San
        # Martín... de Avenida Padre Hurtado 621, Maipú, y derechos en bienes
        # comunes..."): esto antes solo se probaba cuando "cands" quedaba VACÍO, pero
        # aquí "cands" NO estaba vacío - traía SIEMPRE la comuna del TRIBUNAL
        # (Vigésimo Tercer Juzgado Civil "De Santiago") más sus 2 subcódigos SII, que
        # es la comuna del tribunal, no necesariamente la de la propiedad. Esa
        # candidata "de relleno" bloqueaba por completo esta búsqueda cerca de la
        # dirección, aunque la comuna real (Maipú) estuviera dicha con toda claridad
        # justo después del número. Se amplía la condición para que, cuando las ÚNICAS
        # candidatas existentes sean de origen TRIBUNAL (o su subcódigo de Santiago),
        # igual se intente esta búsqueda y, si encuentra algo, se agregue ANTES (más
        # prioridad) que la mera suposición del tribunal - no se reemplaza "cands" por
        # completo para no perder el respaldo del tribunal si la dirección falla.
        if dtx and dtx.get("cola_cerca_direccion") and (
                not cands or all(o in ("TRIBUNAL", "SANTIAGO_SUBCODIGO_SII") for _, o in cands)):
            m_com = RE_COMUNA_SUELTA_CERCA.search(normalizar(dtx["cola_cerca_direccion"]))
            if m_com:
                sii_cerca = NOMBRE2SII.get(m_com.group(1))
                if sii_cerca and sii_cerca not in [c for c, _ in cands]:
                    cands = [(sii_cerca, "TEXTO_CERCA_DIRECCION")] + cands
        elegido = None
        if roles and con is not None:
            man, pre = roles[0]
            aciertos = []
            for sii, origen in cands:
                r = con.execute("SELECT direccion, avaluo FROM predios WHERE comuna=? AND manzana=? AND predio=?",
                                (sii, man, pre)).fetchone()
                if r:
                    ok_calle = None
                    if dtx:
                        p = parsear_dir_catastro(r[0])
                        ok_calle = bool(p and nombres_compatibles(p[0], dtx["nombre"]))
                    aciertos.append((sii, origen, ok_calle))
            elegido = next((a for a in aciertos if a[2]), None)
            if elegido is None and len(aciertos) == 1:
                elegido = aciertos[0]
            if elegido is None and aciertos and aciertos[0][1] in ("TEXTO", "ROL"):
                elegido = aciertos[0]
            if elegido:
                sii, origen, ok_calle = elegido
                df.at[i, "comuna_sii"], df.at[i, "manzana"], df.at[i, "predio"] = sii, man, pre
                df.at[i, "rol_origen"] = "INFORMADO POR LA FUENTE (aviso)"
                df.at[i, "verif_direccion_catastro"] = ("COINCIDE" if ok_calle else
                                                        "NO COINCIDE" if ok_calle is False else "SIN DATO")
                tot, enc = 0, 0
                for (m2, p2) in roles:
                    rr = con.execute("SELECT avaluo FROM predios WHERE comuna=? AND manzana=? AND predio=?",
                                     (sii, m2, p2)).fetchone()
                    if rr:
                        tot += rr[0]
                        enc += 1
                df.at[i, "avaluo_roles_total"] = tot if enc else None
                df.at[i, "n_roles_encontrados"] = enc
        if elegido is None:
            # sin ROL utilizable: intentar por dirección en cada comuna candidata
            if con is not None and dtx and cands:
                # OJO (llamada Álvaro 12-11-2026, caso Inglaterra): antes, cuando ninguna
                # comuna candidata daba "UNICO", se guardaba el resultado de la ÚLTIMA
                # comuna probada - normalmente la de origen menos confiable (CBR/TRIBUNAL),
                # que suele dar "SIN COINCIDENCIA" sin más. Eso TAPABA un resultado más
                # informativo de una comuna anterior más confiable (origen TEXTO): el caso
                # Inglaterra sí encontraba el edificio en la comuna correcta (Independencia,
                # vía TEXTO) pero quedaba registrado como "SIN COINCIDENCIA" de Santiago
                # (vía CBR, la comuna del Conservador, no la de la propiedad), porque
                # Santiago se probaba después y pisaba el resultado anterior. Ahora se
                # recuerda el MEJOR resultado de todos los intentos (cualquier estado
                # informativo le gana a "SIN COINCIDENCIA", que es el menos útil de todos)
                # en vez de quedarse con el último probado sin más.
                mejor = None  # (sii, origen, estado, cs)
                for sii, origen in cands:
                    estado, cs = buscar_rol_por_direccion(con, sii, dtx)
                    if estado == "UNICO":
                        df.at[i, "comuna_sii"], df.at[i, "manzana"], df.at[i, "predio"] = sii, cs[0][0], cs[0][1]
                        df.at[i, "rol_origen"] = "DEDUCIDO POR DIRECCION (verificar)"
                        df.at[i, "estado_busqueda_direccion"] = "UNICO"
                        elegido = (sii, origen, None)
                        mejor = None
                        break
                    if mejor is None or (mejor[2] == "SIN COINCIDENCIA" and estado != "SIN COINCIDENCIA"):
                        mejor = (sii, origen, estado, cs)
                    # OJO (auditoría 12-11-2026, pedido de Rodrigo): "SIN COINCIDENCIA" es,
                    # con mucho, el motivo más frecuente de que un aviso con dirección se
                    # quede sin ROL - pero por sí solo no dice SI la calle existe en el
                    # catastro con otro número (número de la propiedad fuera del rango que
                    # tiene el catastro para esa calle) o si la calle ni siquiera aparece
                    # (nombre distinto/mal escrito). Se deja una muestra en el log con esa
                    # comparación, para poder distinguir ambos motivos reales. Ampliado de
                    # 6 a 60 (pedido de Álvaro/Rodrigo 12-11-2026): con solo 6 no alcanzaba
                    # para medir, a escala, cuánto de este bloque es realmente recuperable
                    # (nombres truncados/abreviados en el catastro) vs. un límite real del
                    # catastro del SII (calle que de verdad no está catastrada).
                    if estado == "SIN COINCIDENCIA" and _MUESTRA_SIN_COINCIDENCIA["n"] < 60:
                        _MUESTRA_SIN_COINCIDENCIA["n"] += 1
                        palabras = [p for p in dtx["nombre"].split() if len(p) >= 3 and not p.isdigit()]
                        ancla = max(palabras, key=len) if palabras else dtx["nombre"]
                        # OJO (12-11-2026, pedido de Rodrigo - "necesito eficacia, no solo
                        # velocidad"): antes esto solo mostraba el texto crudo del catastro,
                        # sin decir POR QUÉ cada fila fue descartada - obligaba a adivinar si
                        # el problema era el nombre, el número, o el filtro de "rol matriz".
                        # Ahora se explica cada fila, para encontrar bugs reales sin tener que
                        # repetir corridas a ciegas (caso real que esto debería exponer:
                        # "GUSTAVO CABELLO OLGUIN 944" calza en nombre Y número contra el
                        # catastro, pero igual queda SIN COINCIDENCIA - hay que ver cuál de
                        # los tres filtros lo está descartando).
                        filas_calle = con.execute(
                            "SELECT predio, direccion, destino FROM predios WHERE comuna=? AND "
                            "REPLACE(direccion,'Ñ','N') LIKE ? LIMIT 8", (sii, f"%{ancla}%")).fetchall()
                        detalle = []
                        for pre_f, d_f, dest_f in filas_calle:
                            pz = parsear_dir_catastro(d_f)
                            if not pz:
                                detalle.append(f"{d_f} [no se pudo leer el número de esta dirección del catastro]")
                                continue
                            nombre_f, n1_f, n2_f, _unidad_f = pz
                            if pre_f >= 90000 or dest_f == "K":
                                detalle.append(f"{d_f} [excluido: rol matriz/condominio (predio={pre_f}, destino={dest_f})]")
                                continue
                            if not nombres_compatibles(nombre_f, dtx["nombre"]):
                                detalle.append(f"{d_f} [nombre no calza: '{nombre_f}' vs '{dtx['nombre']}']")
                                continue
                            if not (n1_f <= dtx["numero"] <= max(n1_f, n2_f)):
                                detalle.append(f"{d_f} [número {dtx['numero']} fuera del rango {n1_f}-{n2_f}]")
                                continue
                            detalle.append(f"{d_f} [nombre y número SÍ calzan - revisar a mano por qué quedó fuera]")
                        _MUESTRA_SIN_COINCIDENCIA["casos"].append(
                            (f"{dtx['nombre']} {dtx['numero']}", sii, detalle))
                    # Muestra de "AMBIGUO": la calle SÍ se encontró, pero no se pudo elegir
                    # un único predio - se guarda el texto real del aviso completo para ver
                    # si el depto/unidad estaba ahí y el programa no lo leyó, o si de verdad
                    # el aviso no lo informa (en cuyo caso no es recuperable sin más datos).
                    if estado.startswith("AMBIGUO") and _MUESTRA_AMBIGUO["n"] < 40:
                        _MUESTRA_AMBIGUO["n"] += 1
                        _MUESTRA_AMBIGUO["casos"].append(
                            (f"{dtx['nombre']} {dtx['numero']}" + (f" (unidad leída: {dtx['unidad']})" if dtx.get("unidad") else " (sin unidad leída)"),
                             sii, estado, [f"{d} (avalúo {av})" for _, _, d, av, _ in cs]))
                if mejor is not None:
                    _, _, estado, cs = mejor
                    df.at[i, "estado_busqueda_direccion"] = estado
                    if cs:
                        df.at[i, "rol_candidatos"] = "; ".join(f"{m}-{p} ({d})" for m, p, d, _, _ in cs)
                    # Pedido de Rodrigo (12-11-2026, respuesta sobre el denominador del 90%):
                    # "contarlos, pero hacer dos métricas distintas, con y sin. Hay que ver
                    # bien qué pasa en cada uno y llevárselos a Álvaro". Un AMBIGUO donde el
                    # aviso SÍ dio un número de unidad pero el catastro trae varios candidatos
                    # para ese número es un caso potencialmente arreglable (ambigüedad real
                    # de datos). Un AMBIGUO donde el aviso NO dio ningún número de unidad -
                    # el edificio entero queda como "candidato" porque no hay forma de saber
                    # cuál departamento/sitio es - es estructuralmente distinto: no es un bug
                    # del parser, es que el aviso mismo nunca informó ese dato. Se marca por
                    # separado para la segunda métrica y para la lista que revisa Álvaro.
                    if estado.startswith("AMBIGUO") and not dtx.get("unidad"):
                        df.at[i, "motivo_exclusion_denominador"] = (
                            "AMBIGUO SIN NÚMERO DE UNIDAD EN EL AVISO (el edificio/condominio tiene "
                            "varias unidades y el aviso no informa cuál)")
            elif dtx is None:
                df.at[i, "estado_busqueda_direccion"] = "NO SE PUDO LEER LA DIRECCION"
                df.at[i, "motivo_exclusion_denominador"] = (
                    "SIN CALLE Y NÚMERO EN EL TEXTO DEL AVISO (probable parcela/lote rural u otro "
                    "formato de ubicación que no es dirección urbana)")
                # Muestra de "NO SE PUDO LEER LA DIRECCION" (pedido de Rodrigo 12-11-2026,
                # 21:33 - "necesito velocidad... pero además de velocidad necesito
                # eficacia"): este bloque (94 de 343 avisos sin rol) nunca se había
                # muestreado con texto real, a diferencia de SIN COINCIDENCIA y AMBIGUO -
                # no se sabía cuánto es parcela rural genuina (sin calle+número, ya
                # cubierta por el texto crudo de ubicacion_texto_crudo) y cuánto es un
                # patrón de redacción que el parser simplemente no reconoce todavía. Se
                # guarda el fragmento de texto donde se describe el inmueble (mismo punto
                # de partida que usa extraer_ubicacion_cruda) para decidir el próximo
                # arreglo con datos reales, no a ciegas.
                if _MUESTRA_NO_SE_PUDO_LEER["n"] < 40:
                    _MUESTRA_NO_SE_PUDO_LEER["n"] += 1
                    _MUESTRA_NO_SE_PUDO_LEER["casos"].append(
                        (extraer_ubicacion_cruda(f["texto_aviso"]) or "(sin fragmento de ubicación identificable)"))
            elif not cands:
                # OJO (auditoría 12-11-2026, pedido de Rodrigo: "por qué muchos quedan con
                # dirección pero sin rol"): si no se identificó NINGUNA comuna candidata
                # para el aviso (ni por texto, ni por el tribunal), antes esto quedaba en
                # blanco sin dejar rastro - parecía "no se encontró nada" cuando en
                # realidad nunca se llegó a INTENTAR buscar el rol por falta de comuna.
                df.at[i, "estado_busqueda_direccion"] = "SIN COMUNA CANDIDATA (no se pudo intentar)"
        if elegido is None and cands:
            sii, origen = cands[0]
            df.at[i, "comuna_sii"] = sii
            if origen == "TRIBUNAL":
                df.at[i, "estado_busqueda_direccion"] = (str(df.at[i, "estado_busqueda_direccion"] or "")
                                                          + " | COMUNA ASUMIDA DEL TRIBUNAL")
        sii_final = df.at[i, "comuna_sii"]
        if sii_final:
            df.at[i, "comuna_estado"] = "OK"
            df.at[i, "comuna_propiedad"] = SII2NOMBRE.get(sii_final)
        if dtx:
            df.at[i, "direccion_tgr"] = f"{dtx['nombre']} {dtx['numero']}" + (f" (unidad {dtx['unidad'][0]}{dtx['unidad'][1]})" if dtx["unidad"] else "")
        else:
            # Pedido de Álvaro (llamada 12-11-2026, caso San Fernando): si no se pudo
            # reconocer una dirección estructurada (calle+número), igual dejar a la
            # vista cómo el aviso describe la ubicación, en vez de una celda vacía.
            df.at[i, "ubicacion_texto_crudo"] = extraer_ubicacion_cruda(f["texto_aviso"])
        df.at[i, "rol_formato"] = (f"{df.at[i, 'manzana']}-{df.at[i, 'predio']}"
                                   if pd.notna(df.at[i, "manzana"]) else None)
    if con is not None:
        con.close()
    df["manzana"] = pd.to_numeric(df["manzana"], errors="coerce").astype("Int64")
    df["predio"] = pd.to_numeric(df["predio"], errors="coerce").astype("Int64")
    sub = df[df["fuente"] == "AVISO"]
    decir(f"  Avisos: {len(sub)} leídos | con ROL: {int(sub['manzana'].notna().sum())} "
          f"(informado: {int((sub['rol_origen'] == 'INFORMADO POR LA FUENTE (aviso)').sum())}, "
          f"deducido por dirección: {int((sub['rol_origen'] == 'DEDUCIDO POR DIRECCION (verificar)').sum())})")
    # Cobertura REAL sobre TODOS los avisos de la corrida, calculada AQUÍ (antes del
    # filtro histórico "ya visto sin cambios" en calcular()) para que la pestaña RESUMEN
    # del Excel no quede a merced de ese filtro (ver nota en _COBERTURA_REAL_AVISOS).
    _COBERTURA_REAL_AVISOS.clear()
    if len(sub):
        con_rol = int(sub["manzana"].notna().sum())
        con_dir = int(sub["direccion_tgr"].notna().sum())
        con_ambos = int((sub["manzana"].notna() & sub["direccion_tgr"].notna()).sum())
        _COBERTURA_REAL_AVISOS.update({
            "total": len(sub), "con_rol": con_rol, "con_direccion": con_dir, "con_ambos": con_ambos,
        })
        # Segunda métrica (pedido explícito de Rodrigo 12-11-2026: "contarlos, pero
        # hacer dos métricas distintas, con y sin"): excluye del denominador los avisos
        # marcados en motivo_exclusion_denominador - parcelas/lotes rurales sin calle+
        # número, y edificios/condominios AMBIGUOS donde el aviso nunca informó el
        # número de unidad. Ninguno de los dos es un problema del programa: es
        # información que el aviso mismo no trae. La métrica "estricta" mide el
        # desempeño sobre avisos que SÍ son del tipo resoluble por dirección.
        sub_estricto = sub[sub["motivo_exclusion_denominador"].isna()]
        if len(sub_estricto):
            _COBERTURA_REAL_AVISOS.update({
                "total_estricto": len(sub_estricto),
                "con_rol_estricto": int(sub_estricto["manzana"].notna().sum()),
                "con_direccion_estricto": int(sub_estricto["direccion_tgr"].notna().sum()),
                "con_ambos_estricto": int((sub_estricto["manzana"].notna() & sub_estricto["direccion_tgr"].notna()).sum()),
                "n_excluidos": len(sub) - len(sub_estricto),
            })
    # OJO (auditoría 12-11-2026, pedido de Rodrigo: "¿por qué tantos avisos quedan con
    # dirección pero sin rol, si el programa debería cruzarlos contra el SII?"): antes
    # no quedaba registro de POR QUÉ falló cada intento de deducir el rol por dirección
    # - solo se sabía el resultado final (con/sin rol), no la causa. Este desglose lo
    # deja explícito en el log de cada corrida real.
    sin_rol = sub[sub["manzana"].isna()]
    if len(sin_rol):
        conteo = sin_rol["estado_busqueda_direccion"].fillna("(sin intentar: sin dirección ni comuna)").value_counts()
        decir(f"  Avisos sin ROL ({len(sin_rol)}) - motivo de por qué no se pudo deducir por dirección:")
        for motivo, n in conteo.items():
            decir(f"    {n:>3} | {motivo}")
    if _MUESTRA_SIN_COINCIDENCIA["casos"]:
        decir("  Muestra de \"SIN COINCIDENCIA\" (la dirección del aviso contra lo que SÍ hay en el "
              "catastro para esa calle, en esa comuna - para ver si la calle existe con otro número, "
              "o si no existe del todo):")
        for direccion_aviso, comuna, filas_catastro in _MUESTRA_SIN_COINCIDENCIA["casos"]:
            decir(f"    aviso: {direccion_aviso!r} (comuna SII {comuna}) "
                  f"| catastro para esa calle: {filas_catastro or '(la calle no aparece del todo)'}")
    if _MUESTRA_AMBIGUO["casos"]:
        decir("  Muestra de \"AMBIGUO\" (la calle SÍ está en el catastro, pero hay más de un "
              "predio que calza - para ver si el depto/unidad estaba en el aviso y no se leyó):")
        for direccion_aviso, comuna, estado, candidatos in _MUESTRA_AMBIGUO["casos"]:
            decir(f"    aviso: {direccion_aviso!r} (comuna SII {comuna}) [{estado}] "
                  f"| candidatos en catastro: {candidatos}")
    if _MUESTRA_NO_SE_PUDO_LEER["casos"]:
        decir("  Muestra de \"NO SE PUDO LEER LA DIRECCION\" (fragmento real de cómo el aviso "
              "describe el inmueble - para saber cuánto es parcela rural genuina vs. un patrón "
              "de redacción que el parser todavía no reconoce):")
        for fragmento in _MUESTRA_NO_SE_PUDO_LEER["casos"]:
            decir(f"    {fragmento!r}")
    if AVISOS_IA_DISPONIBLE:
        std = avisos_ia.resumen_estadisticas_direccion()
        global _ESTADISTICAS_IA_DIRECCION
        _ESTADISTICAS_IA_DIRECCION = std
        decir(f"  [IA-DIRECCION] resumen real de esta corrida: "
              f"rescatadas con dirección (llamada nueva): {std['nuevo_con_direccion']} | "
              f"consultadas, sin dirección de verdad (llamada nueva): {std['nuevo_vacio']} | "
              f"fallidas (error técnico, se reintenta la próxima vez): {std['fallido']} | "
              f"ya en caché con dirección: {std['cache_con_direccion']} | "
              f"ya en caché sin dirección: {std['cache_vacio']} | sin cliente disponible: {std['sin_cliente']}")
    return df


# ------------------------------------------------------------------------------
# 9. UNIFICACIÓN, VALORES Y OPORTUNIDAD
# ------------------------------------------------------------------------------
BLOQUEANTES = {
    "DERECHOS_PARCIALES_O_CUOTA": "derechos parciales/cuota: el avalúo del predio completo no es comparable",
    "MULTIPLES_MINIMOS": "el aviso trae más de un mínimo (p.ej. inmueble y derechos de agua)",
    "UF_SIN_CONVERTIR": "no se pudo convertir el mínimo en UF a pesos",
    "ROLES_PARCIALES": "hay varios roles y no todos se encontraron en el catastro",
    "DIRECCION_NO_COINCIDE": "la calle del aviso no coincide con la del catastro para ese ROL",
    "RATIO_TASACION_AVALUO_ANORMAL": "tasación/avalúo de la TGR fuera de lo normal (1,3)",
    "ROL_ES_MATRIZ_DE_CONDOMINIO": "el ROL es la matriz del condominio (avalúo de todo el edificio), no una unidad",
    "OPORTUNIDAD_SOSPECHOSA": "ratio sobre el máximo plausible: probable error de dato",
}
PRIORIDAD_FUENTE = {"AVISO": 0, "MACAL": 1, "TGR": 2}


def cargar_valores_mercado():
    """Gancho para precios de mercado. Si existe datos/valores_mercado.csv
    (columnas: comuna_sii,manzana,predio,valor_mercado_pesos) se usa; si no, no hay valor de mercado.
    Aquí es donde se conectaría un proveedor automático (p.ej. Portal Inmobiliario o Data Inmobiliaria)."""
    ruta = DATOS / "valores_mercado.csv"
    if not ruta.exists():
        return None
    v = pd.read_csv(ruta, dtype={"comuna_sii": str})
    v["manzana"] = pd.to_numeric(v["manzana"], errors="coerce").astype("Int64")
    v["predio"] = pd.to_numeric(v["predio"], errors="coerce").astype("Int64")
    return v[["comuna_sii", "manzana", "predio", "valor_mercado_pesos"]].drop_duplicates(
        ["comuna_sii", "manzana", "predio"])


def aplicar_minimos(df):
    """Mínimo en pesos: REAL en todos los casos, convirtiendo UF con la UF en
    vivo cuando corresponde. Para la TGR, el mínimo real es el campo que la
    TGR llama "tasacion" en su aviso (rótulo equivocado de la propia TGR,
    confirmado por Álvaro el 04-11-2026) - no se le aplica ningún factor ni
    estimación."""
    df["minimo_pesos"] = pd.NA
    df["minimo_nota"] = None
    df["tipo_minimo"] = "NO DISPONIBLE"
    df["minimo_pesos"] = df["minimo_pesos"].astype("object")
    for i, f in df.iterrows():
        val, uni = f.get("minimo_valor"), f.get("minimo_unidad")
        if pd.notna(val) and uni == "CLP":
            df.at[i, "minimo_pesos"] = float(val)
            df.at[i, "tipo_minimo"] = "REAL (publicado en la fuente)"
        elif pd.notna(val) and uni == "UF":
            uf, nota = valor_uf(f.get("fecha_remate"))
            df.at[i, "tipo_minimo"] = "REAL (publicado en la fuente)"
            if uf is None:
                df.at[i, "minimo_nota"] = "UF_SIN_CONVERTIR"
            else:
                df.at[i, "minimo_pesos"] = float(val) * uf
                df.at[i, "minimo_nota"] = "UF_APROXIMADA" if "aprox" in nota else "UF_EXACTA"
        elif f["fuente"] == "TGR" and pd.notna(f.get("tasacion")):
            df.at[i, "minimo_pesos"] = float(f["tasacion"])
            df.at[i, "tipo_minimo"] = "REAL (publicado en el aviso de la TGR)"
    df["minimo_pesos"] = pd.to_numeric(df["minimo_pesos"], errors="coerce")
    return df


def tabla_precio_por_region_tipo(tabla_precio_mercado):
    """Junta la tabla de precio de mercado (que calcula precio_mercado.py por
    COMUNA) a nivel de REGIÓN, para usar como respaldo cuando una comuna
    puntual se queda corta de publicaciones propias (algo normal: muchas
    comunas chicas nunca van a juntar 15-30 publicaciones solas, pero su
    región sí). Usa las mismas 16 regiones que ya usa el resto del ranking
    (REGIONES / zona_de), así que calza exacto con la columna 'region' del
    resto del programa - no hay que mantener una lista de regiones aparte."""
    acumulado = {}  # (region, tipo) -> [suma_ponderada_por_n_publicaciones, suma_n]
    for fila in tabla_precio_mercado:
        cod_sii = NOMBRE2SII.get(str(fila["comuna"]).strip().upper())
        region, _prov, _zonas = zona_de(cod_sii) if cod_sii else (None, None, set())
        if not region:
            continue
        clave = (region, fila["tipo_propiedad"])
        n = fila["n_publicaciones"]
        if clave not in acumulado:
            acumulado[clave] = [0.0, 0]
        acumulado[clave][0] += fila["precio_m2_estimado"] * n
        acumulado[clave][1] += n

    resultado = {}
    for (region, tipo), (suma_pond, suma_n) in acumulado.items():
        if suma_n <= 0:
            continue
        resultado[(region, tipo)] = {
            "precio_m2_estimado": suma_pond / suma_n,
            "n_publicaciones": suma_n,
            "confianza_mercado": precio_mercado.nivel_confianza(suma_n) if PRECIO_MERCADO_DISPONIBLE else "BAJA",
        }
    return resultado


def estimar_valor_mercado_por_comuna_tipo(df, tabla_precio_mercado):
    """Para propiedades sin un valor de mercado EXACTO por ROL (datos/valores_mercado.csv),
    estima uno aproximado usando el precio promedio del m2 que calculó precio_mercado.py,
    multiplicado por la superficie de la propiedad. Se intenta primero por COMUNA+tipo
    (más preciso); si esa comuna no tiene suficientes publicaciones propias (confianza
    BAJA o SIN DATOS SUFICIENTES, o directamente no hay ninguna publicación de esa comuna),
    se usa como respaldo el promedio de toda la REGIÓN+tipo (tabla_precio_por_region_tipo).
    Solo se usa un valor si su confianza es MEDIA o ALTA (nunca BAJA ni SIN DATOS
    SUFICIENTES, para no meter ruido al ranking con estimaciones poco sólidas)."""
    df["valor_mercado_estimado_m2_pesos"] = pd.NA
    df["confianza_mercado_m2"] = None
    df["n_publicaciones_mercado_m2"] = pd.NA
    df["nivel_mercado_m2"] = None  # "COMUNA" o "REGION", para que quede claro de dónde salió
    if not tabla_precio_mercado:
        return df

    indice_comuna = {}
    for fila in tabla_precio_mercado:
        if fila["confianza_mercado"] in ("ALTA", "MEDIA"):
            indice_comuna[(str(fila["comuna"]).strip().lower(), fila["tipo_propiedad"])] = fila

    indice_region = {
        (region, tipo): fila
        for (region, tipo), fila in tabla_precio_por_region_tipo(tabla_precio_mercado).items()
        if fila["confianza_mercado"] in ("ALTA", "MEDIA")
    }

    def _tipo_desde_destino(f):
        # Traducción simple del tipo de propiedad del SII/fuente al vocabulario del
        # módulo de precio de mercado. Se puede refinar con el tiempo.
        # OJO (auditoría 2026-10-20): si tipo_propiedad es NaN de pandas, el "or"
        # nunca caía a destino_desc (un NaN es "truthy" en Python) - en esta
        # corrida no cambió ningún resultado porque ninguna de las filas con
        # tipo_propiedad vacío tenía destino_desc disponible, pero es el mismo
        # tipo de bug que el de "alertas" más arriba y conviene dejarlo bien.
        tp = f.get("tipo_propiedad")
        tp = tp if isinstance(tp, str) and tp.strip() else None
        dd = f.get("destino_desc")
        dd = dd if isinstance(dd, str) and dd.strip() else None
        d = (tp or dd or "").lower()
        if "depart" in d or "depto" in d:
            return "departamento"
        if "casa" in d:
            return "casa"
        if "sitio" in d or "parcela" in d or "terreno" in d or "rural" in d:
            return "sitio_eriazo_rural"
        return None

    for i, f in df.iterrows():
        comuna_nombre = SII2NOMBRE.get(f.get("comuna_sii")) if isinstance(f.get("comuna_sii"), str) else None
        tipo = _tipo_desde_destino(f)
        if not tipo:
            continue
        superficie = f.get("superficie_util_m2") or f.get("superficie_total_m2")
        if not superficie or pd.isna(superficie) or superficie <= 0:
            continue

        nivel = None
        hallazgo = indice_comuna.get((comuna_nombre.strip().lower(), tipo)) if comuna_nombre else None
        if hallazgo:
            nivel = "COMUNA"
        else:
            region_propiedad = f.get("region")
            if region_propiedad:
                hallazgo = indice_region.get((region_propiedad, tipo))
                if hallazgo:
                    nivel = "REGION"
        if not hallazgo:
            continue

        df.at[i, "valor_mercado_estimado_m2_pesos"] = hallazgo["precio_m2_estimado"] * float(superficie)
        df.at[i, "confianza_mercado_m2"] = hallazgo["confianza_mercado"]
        df.at[i, "n_publicaciones_mercado_m2"] = hallazgo["n_publicaciones"]
        df.at[i, "nivel_mercado_m2"] = nivel
    return df


def calcular(df, hay_catastro, tabla_precio_mercado=None, aplicar_dedup=True):
    for c in ("minimo_valor", "minimo_unidad", "alertas_fuente", "ocupacion", "rol_origen", "minimo_nota",
              "verif_direccion_catastro", "estado_busqueda_direccion", "direccion_tgr", "fuente_sii", "tipo_sii",
              "destino_sii", "cruce_estado", "tipo_propiedad", "superficie_util_m2", "superficie_total_m2",
              "superficie_terreno_sii", "superficie_construida_sii", "anio_construccion_sii",
              "demandado_propietario"):
        if c not in df.columns:
            df[c] = None
    df["minimo_valor"] = pd.to_numeric(df["minimo_valor"], errors="coerce")
    if not hay_catastro:
        df["cruce_estado"] = "SIN CATASTRO CARGADO"
        for c in ("direccion_sii", "avaluo_sii", "exento_sii", "destino_sii", "tipo_sii", "fuente_sii",
                  "superficie_terreno_sii", "superficie_construida_sii", "anio_construccion_sii"):
            df[c] = None
    for c in ("avaluo_sii", "tasacion", "avaluo_tgr", "avaluo_roles_total", "n_roles_encontrados", "n_roles"):
        if c not in df.columns:
            df[c] = None
        df[c] = pd.to_numeric(df[c], errors="coerce")
    z = df["comuna_sii"].map(lambda c: zona_de(c) if isinstance(c, str) else (None, None, set()))
    df["region"] = z.map(lambda t: t[0])
    df["provincia"] = z.map(lambda t: t[1])
    df["zonas"] = z.map(lambda t: t[2])
    df["direccion_final"] = df.apply(
        lambda f: f["direccion_sii"] if direccion_valida(f["direccion_sii"]) else f.get("direccion_tgr"), axis=1)
    df["origen_direccion"] = df.apply(
        lambda f: "SII" if direccion_valida(f["direccion_sii"])
        else ("FUENTE" if direccion_valida(f.get("direccion_tgr")) else "SIN DIRECCION"), axis=1)
    df["destino_desc"] = df["destino_sii"].map(
        lambda d: DESTINOS_CONFIRMADOS.get(d, f"(código {d})") if isinstance(d, str) and d else None)
    # Pedido de Álvaro (llamada 13-10-2026): "tipo de propiedad" se llenaba solo para Macal
    # (viene directo del aviso); para TGR quedaba vacío aunque el destino ya se sacaba del
    # catastro del SII para otra columna (destino_desc). Se usa ese mismo dato como relleno.
    df["tipo_propiedad"] = df["tipo_propiedad"].where(
        df["tipo_propiedad"].notna() & (df["tipo_propiedad"] != ""), df["destino_desc"])
    # Pedido de Álvaro (llamada 13-10-2026): superficie de terreno y superficie construida
    # (sumando todas las líneas de construcción) para TGR, que antes solo venían para Macal.
    df["superficie_total_m2"] = pd.to_numeric(df["superficie_total_m2"], errors="coerce")
    df["superficie_total_m2"] = df["superficie_total_m2"].where(
        df["superficie_total_m2"].notna(), pd.to_numeric(df["superficie_terreno_sii"], errors="coerce"))
    df["superficie_util_m2"] = pd.to_numeric(df["superficie_util_m2"], errors="coerce")
    df["superficie_util_m2"] = df["superficie_util_m2"].where(
        df["superficie_util_m2"].notna(), pd.to_numeric(df["superficie_construida_sii"], errors="coerce"))
    df["anio_construccion"] = pd.to_numeric(df["anio_construccion_sii"], errors="coerce").astype("Int64")
    # Pedido de Álvaro (llamada 13-10-2026): el rol que se muestra debe usar el código INTERNO
    # de Tesorería (ej. Lebu = "199"), no el código del SII (ej. Lebu = "08303") - son dos
    # numeraciones distintas para la misma comuna. Si por algún motivo una comuna no está en
    # la tabla de conversión, se deja el código del SII para no perder el rol por completo.
    df["rol_completo"] = df.apply(
        lambda f: f"{SII2TES.get(f['comuna_sii'], f['comuna_sii'])}-{int(f['manzana'])}-{int(f['predio'])}"
        if pd.notna(f["manzana"]) and pd.notna(f["predio"]) and f["comuna_sii"] else None, axis=1)
    # OJO (auditoría 2026-10-28, mismo motivo que la oportunidad más abajo):
    # avaluo_sii y avaluo_tgr pueden venir en 0 o faltantes para muchas filas
    # (TGR sin cruce con el SII, por ejemplo). Se evita dividir por un 0
    # literal reemplazándolo por NaN antes, así nunca revienta con
    # "ZeroDivisionError" (antes pandas lo toleraba dando infinito; con la
    # versión instalada ahora, ya no).
    avaluo_sii_div = df["avaluo_sii"].where(df["avaluo_sii"] > 0, other=float("nan"))
    avaluo_tgr_div = df["avaluo_tgr"].where(df["avaluo_tgr"] > 0, other=float("nan"))
    df["dif_avaluo_tgr_vs_sii_pct"] = (df["avaluo_tgr"] / avaluo_sii_div - 1) * 100
    df["ratio_tasacion_avaluo_tgr"] = df["tasacion"] / avaluo_tgr_div
    df["fecha_remate"] = pd.to_datetime(df["fecha_remate"], errors="coerce")
    # Pedido de Álvaro (09-10-2026): fecha y hora en columnas separadas, en vez de una
    # sola celda "2026-10-28 00:00" (que además confundía porque el 00:00 no siempre es
    # una hora real: Macal no entrega hora de la subasta, así que queda en 00:00 por
    # defecto y eso NO significa "a medianoche").
    df["hora_remate"] = df["fecha_remate"].apply(
        lambda f: f.strftime("%H:%M") if pd.notna(f) and not (f.hour == 0 and f.minute == 0)
        else ("(no indicada)" if pd.notna(f) else None))

    # ---- Deduplicación: la misma propiedad y fecha en varias fuentes/demandas -> una fila ----
    antes = len(df)
    df["_prio"] = df["fuente"].map(PRIORIDAD_FUENTE).fillna(9) + df["minimo_valor"].isna().astype(int) * 10
    df = df.sort_values(["_prio"]).reset_index(drop=True)

    def _clave_dedup(f):
        # OJO (bug real, detectado 11-11-2026 con el informe de avisos del lunes
        # 06 al 08-11): para un AVISO, el ROL (rol_completo) puede venir de un
        # rescate por regex o IA que no quedó verificado contra el catastro - no
        # es identidad suficiente para FUSIONAR dos avisos en una sola fila.
        # Antes, varios departamentos DISTINTOS de un mismo edificio (misma causa,
        # unidades 707/507/607/813/1907/1307) o varios avisos con un ROL mal leído
        # terminaban colapsados en 1 sola fila, perdiendo los demás EN SILENCIO -
        # de 139 avisos del informe, solo 61 llegaban a aparecer. Ahora: para un
        # AVISO, el ROL solo se usa como identidad entre filas cuando la dirección
        # del aviso quedó verificada contra el catastro (verif_direccion_catastro
        # == "COINCIDE"); si no, cada aviso queda con su propia fila - más vale
        # mostrar de más que perder una propiedad real por error. Esto no cambia
        # nada para TGR/MACAL (su ROL viene siempre de un dato estructurado, no de
        # texto libre).
        rol = f["rol_completo"]
        if not rol:
            return f"unico|{f.name}"
        if f["fuente"] == "AVISO" and f.get("verif_direccion_catastro") != "COINCIDE":
            return f"unico|{f.name}"
        fecha = f["fecha_remate"].date() if pd.notna(f["fecha_remate"]) else "sf"
        return f"{rol}|{fecha}"

    if aplicar_dedup:
        df["_clave"] = df.apply(_clave_dedup, axis=1)
        # OJO (segunda parte del mismo bug real, detectado 11-11-2026): el requisito
        # de "COINCIDE" de arriba no basta. Dos AVISOS DISTINTOS (dos remates
        # distintos, confirmado por Rodrigo: "no hay avisos repetidos, cada aviso es
        # un remate o una propiedad distinta") pueden terminar compartiendo el MISMO
        # rol_completo con la dirección "coincidiendo" igual, por dos motivos reales
        # encontrados en el informe del lunes 06 al 08-11:
        #   (a) varios departamentos distintos de un mismo edificio/causa (ej. causa
        #       C-11447-2025: deptos 707/507/607/813/1907/1307) resuelven al ROL
        #       "matriz" del condominio completo, que es el mismo para todas las
        #       unidades;
        #   (b) la dirección que se lee del texto del aviso es, por error, la del
        #       TRIBUNAL (ej. "Huérfanos 1409", donde están casi todos los Juzgados
        #       Civiles de Santiago) en vez de la de la propiedad, y esa dirección sí
        #       coincide con algún predio real del catastro en esa comuna - así,
        #       avisos de causas totalmente distintas quedaban fusionados en 1 sola
        #       fila. Esto fue lo que hizo desaparecer la mayoría de los 78 avisos
        #       perdidos (139 -> 61) de ese informe.
        # La regla ahora es: dos filas de fuente "AVISO" NUNCA se fusionan entre sí,
        # pase lo que pase con el ROL o la dirección - solo un AVISO puede fusionarse
        # con una fila de TGR o MACAL (ahí sí interesa, es la misma propiedad vista
        # por 2 fuentes distintas y confiables). Más vale mostrar de más que perder
        # una propiedad real por error.
        # "tambien_en"/"n_demandas" sí deben reflejar la fusión legítima entre
        # fuentes distintas (ej. un AVISO que también apareció en la TGR) - eso
        # se calcula con la clave normal, ANTES de separar los avisos entre sí.
        df["tambien_en"] = df.groupby("_clave")["fuente"].transform(lambda s: ", ".join(sorted(set(s))))
        df["n_demandas"] = df.groupby("_clave")["fuente"].transform("size")
        # Pero para decidir qué filas sobreviven (drop_duplicates) se usa una
        # clave aparte: si 2 o más AVISOS comparten la misma clave, cada uno
        # conserva su propia fila (el TGR/MACAL que haya compartido esa clave se
        # sigue fusionando con uno de ellos, por el orden de _prio).
        es_aviso = df["fuente"] == "AVISO"
        n_avisos_en_clave = df.groupby("_clave")["fuente"].transform(lambda s: (s == "AVISO").sum())
        hay_que_separar = es_aviso & (n_avisos_en_clave > 1)
        df["_clave_sobrevive"] = df["_clave"]
        df.loc[hay_que_separar, "_clave_sobrevive"] = "unico_aviso|" + df.loc[hay_que_separar].index.astype(str)
        df = df.drop_duplicates("_clave_sobrevive", keep="first").drop(
            columns=["_prio", "_clave", "_clave_sobrevive"]).reset_index(drop=True)
    else:
        # Pedido de Rodrigo (11-11-2026): para el reporte de "informe fijo sin
        # histórico", tampoco se quiere esta deduplicación - se pidió ver TODOS
        # los avisos de un informe puntual, uno por fila, sin que ninguno se
        # fusione con otro aunque comparta ROL verificado.
        df["tambien_en"] = df["fuente"]
        df["n_demandas"] = 1
        df = df.drop(columns=["_prio"]).reset_index(drop=True)
    decir(f"  Filas recibidas: {antes:,} | propiedades únicas (misma propiedad y fecha): {len(df):,}")

    df = aplicar_minimos(df)

    # ---- Fiscal vs. Territorial (pedido de Álvaro, llamada 04-11-2026) ----
    # La TGR ya trae esto en su API (campo "tipoDeuda"), capturado como
    # "tipo_deuda" pero hasta ahora oculto. Revisado con datos reales en vivo
    # el 05-11-2026: solo trae dos valores limpios, "FISCAL" o "TERRITORIAL"
    # (nunca viene para Macal/avisos, que no tienen esa distinción). Se deja
    # con mayúscula inicial nomás para que se lea mejor en el Excel.
    _tipo_deuda = df["tipo_deuda"] if "tipo_deuda" in df.columns else pd.Series(None, index=df.index, dtype=object)
    df["fiscal_o_territorial"] = _tipo_deuda.map(
        lambda v: v.strip().capitalize() if isinstance(v, str) and v.strip() else None)

    # ---- No repetir en NINGUNA hoja (TODAS/CANDIDATAS/REVISAR/TOP_CONSOLIDADO,
    # no solo TOP_NUEVO) lo que ya se entregó en un informe anterior sin
    # cambios relevantes (pedido de Álvaro, llamada 09-11-2026): este Excel
    # alimenta un sistema propio suyo, y antes una propiedad que seguía
    # publicada igual en la TGR o en MACAL (sin remate aún) volvía a aparecer
    # corrida tras corrida en TODAS/CANDIDATAS/REVISAR (solo TOP_NUEVO filtraba
    # por histórico) - eso la duplicaba en su sistema cada vez. Se compara
    # TODO el universo (no solo las candidatas elegibles) contra su propio
    # historial (universo_historico, separado de candidatas_historico para no
    # tocar el mecanismo ya existente de TOP_NUEVO/reporte_acumulado.py). Se
    # hace ACÁ, antes de calcular elegibilidad y antes de armar el Top 50, para
    # que el Top 50 se elija directamente sobre el universo ya "limpio" y
    # pueda llenar sus cupos con oportunidades de verdad nuevas o cambiadas,
    # en vez de gastar cupos en repetidas que después se sacarían igual.
    #
    # "Igual que la vez anterior" = mismo rol (o misma dirección si no hay
    # rol) + misma fecha de remate + mismo mínimo + misma fuente (TGR/MACAL/
    # AVISO). Si cualquiera de esos cuatro cambia, se considera información
    # nueva y SÍ debe volver a aparecer (pedido explícito de Rodrigo: un
    # cambio de fecha, de mínimo, o que pase de aviso de diario a remate de la
    # TGR confirmado, amerita avisar de nuevo).
    #
    # Ojo de seguridad: si una fila no tiene ROL completo NI dirección (no hay
    # forma confiable de identificarla como "la misma" de una corrida a otra),
    # nunca se excluye - se prefiere mostrarla de más a esconderla por error
    # (mismo criterio ya usado para TOP_NUEVO más abajo).
    def _clave_universo(f):
        if pd.notna(f.get("rol_completo")) and f.get("rol_completo"):
            return f["rol_completo"]
        d = f.get("direccion_final")
        if isinstance(d, str) and d.strip():
            return d
        # OJO (20-11-2026, pedido explícito de Rodrigo tras ver, con el Excel real
        # de esa fecha, que la hoja INCOMPLETO (96 filas) superaba por mucho a la
        # hoja AVISO (31 filas) pese a que, SIN este filtro histórico, el programa
        # en realidad resuelve más avisos completos que incompletos): hasta acá, un
        # aviso sin rol de Tesorería y sin dirección final nunca tenía clave (None),
        # así que el filtro de "ya visto sin cambios" de más abajo NUNCA lo excluía -
        # semana tras semana se iba acumulando TODO lo incompleto en la hoja
        # INCOMPLETO, mientras que la hoja AVISO sí se iba vaciando con cada aviso
        # que lograba resolverse. Esto solo aplica a avisos de diario (fuente
        # "AVISO"; la TGR y Macal siempre traen un rol estructurado, nunca llegan
        # acá sin clave): se usa el propio texto del aviso (texto_aviso) como
        # identidad - si la MISMA notificación, con el mismo texto exacto, ya se
        # vio antes sin cambios, se excluye igual que cualquier otro aviso ya
        # visto; si el texto cambia aunque sea un poco (porque es otra publicación,
        # o porque este sí trae datos nuevos), se trata como nueva. Mismo criterio
        # de "mostrar de más antes que esconder por error" que ya rige en el resto
        # del programa - un hash de un texto distinto NUNCA colisiona con el de
        # otro por error, así que no hay riesgo de esconder un aviso nuevo.
        if f.get("fuente") == "AVISO":
            t = f.get("texto_aviso")
            if isinstance(t, str) and t.strip():
                return "texto_aviso|" + hashlib.sha1(t.strip().encode("utf-8")).hexdigest()
        return None

    def _fila_universo(f):
        clave = f["_clave_univ"]
        if not clave:
            return None
        fecha = f["fecha_remate"].date().isoformat() if pd.notna(f["fecha_remate"]) else "sf"
        minimo = float(f["minimo_pesos"]) if pd.notna(f.get("minimo_pesos")) else None
        return (clave, fecha, minimo, f.get("fuente"))

    df["_clave_univ"] = df.apply(_clave_universo, axis=1)
    if PRECIO_MERCADO_DISPONIBLE and len(df) > 0:
        try:
            filas_univ = [t for t in df.apply(_fila_universo, axis=1) if t is not None]
            nuevos_o_cambiados = precio_mercado.marcar_universo_visto(DATOS, filas_univ)
            mascara = df["_clave_univ"].isna() | df["_clave_univ"].isin(nuevos_o_cambiados)
            # Caso límite de seguridad: si TODO lo de hoy ya se había visto sin
            # cambios, no se deja la tabla en 0 filas (el resto del cálculo más
            # abajo no está pensado para operar sobre una tabla vacía, y
            # entregar un informe completamente vacío tampoco sirve) - se
            # muestra el universo completo igual esta vez, con aviso.
            if mascara.any():
                antes_univ = len(df)
                df = df[mascara].reset_index(drop=True)
                decir(f"  [HISTORICO] {antes_univ - len(df):,} propiedades ya vistas antes sin cambios se excluyen "
                      f"de este informe (quedan {len(df):,} nuevas o con cambios).")
            else:
                decir("  [HISTORICO] todas las propiedades de esta corrida ya se habían visto antes sin cambios; "
                      "para no entregar un informe vacío, esta vez se muestran igual.")
        except Exception as e:
            decir(f"  [HISTORICO] no pude comparar con informes anteriores ({e}); se muestra todo "
                  f"(nunca se esconde nada por error).")
    df = df.drop(columns=["_clave_univ"])

    # ---- Valor de referencia ----
    # Orden de preferencia: 1) valor de mercado EXACTO por ROL (datos/valores_mercado.csv,
    # si existe) > 2) estimado por comuna+tipo a partir de lo que recorrió precio_mercado.py
    # (solo si confianza MEDIA o ALTA) > 3) avalúo fiscal del SII.
    df["valor_mercado_pesos"] = pd.NA
    vm = cargar_valores_mercado()
    if vm is not None:
        df = df.drop(columns=["valor_mercado_pesos"]).merge(vm, on=["comuna_sii", "manzana", "predio"], how="left")
    df["valor_mercado_pesos"] = pd.to_numeric(df["valor_mercado_pesos"], errors="coerce")

    df = estimar_valor_mercado_por_comuna_tipo(df, tabla_precio_mercado)

    multi_ok = (df["n_roles"] > 1) & (df["n_roles_encontrados"] == df["n_roles"]) & df["avaluo_roles_total"].notna()
    avaluo_ref = df["avaluo_sii"].where(~multi_ok, df["avaluo_roles_total"])

    valor_mercado_final = df["valor_mercado_pesos"].fillna(df["valor_mercado_estimado_m2_pesos"])
    df["valor_ref_pesos"] = valor_mercado_final.fillna(avaluo_ref)

    def _origen_valor_ref(f):
        if pd.notna(f["valor_mercado_pesos"]):
            return "MERCADO (exacto por ROL)"
        if pd.notna(f["valor_mercado_estimado_m2_pesos"]):
            return (f"MERCADO (estimado por m2 - {f['nivel_mercado_m2']}, "
                    f"confianza {f['confianza_mercado_m2']})")
        if pd.notna(f["avaluo_sii"]) or pd.notna(f.get("avaluo_roles_total")):
            return "AVALUO FISCAL SII"
        return None

    df["base_valor_ref"] = df.apply(_origen_valor_ref, axis=1)

    # ---- Oportunidad (general: usa lo mejor disponible - mercado si hay, si no avalúo) ----
    # OJO (auditoría 2026-10-28): "costo" puede venir en 0 para algunas filas
    # (dato faltante o erróneo de la fuente). Antes "valor_ref_pesos / costo"
    # con costo=0 simplemente daba infinito (pandas lo toleraba) y la línea
    # de abajo ("df.loc[~(costo > 0), ...] = None") lo limpiaba después. Con
    # la versión de pandas instalada ahora, esa misma división por 0 hace que
    # el programa se caiga con "ZeroDivisionError: float division by zero" en
    # vez de dar infinito - se detuvo toda la corrida por esto. Se evita
    # directamente: se reemplaza el costo no positivo por NaN ANTES de
    # dividir, así la división nunca encuentra un 0 de verdad.
    costo = df["minimo_pesos"]
    df["margen_pesos"] = df["valor_ref_pesos"] - costo
    costo_para_dividir = costo.where(costo > 0, other=float("nan"))
    df["oportunidad_pct"] = (df["valor_ref_pesos"] / costo_para_dividir - 1) * 100
    df.loc[~(costo > 0), ["oportunidad_pct", "margen_pesos"]] = None
    df["oportunidad_pct"] = pd.to_numeric(df["oportunidad_pct"], errors="coerce")
    df["margen_pesos"] = pd.to_numeric(df["margen_pesos"], errors="coerce")

    # ---- Oportunidad SEPARADA por tipo de referencia, para el doble ranking ----
    # Ranking A: siempre contra el avalúo fiscal del SII (como funcionaba hasta ahora).
    df["margen_fiscal_pesos"] = avaluo_ref - costo
    df["oportunidad_fiscal_pct"] = (avaluo_ref / costo_para_dividir - 1) * 100
    df.loc[~(costo > 0) | avaluo_ref.isna(), ["oportunidad_fiscal_pct", "margen_fiscal_pesos"]] = None
    df["oportunidad_fiscal_pct"] = pd.to_numeric(df["oportunidad_fiscal_pct"], errors="coerce")
    df["margen_fiscal_pesos"] = pd.to_numeric(df["margen_fiscal_pesos"], errors="coerce")

    # Ranking B: solo contra un precio de mercado (exacto por ROL, o estimado con confianza ALTA/MEDIA).
    df["margen_mercado_pesos"] = valor_mercado_final - costo
    df["oportunidad_mercado_pct"] = (valor_mercado_final / costo_para_dividir - 1) * 100
    df.loc[~(costo > 0) | valor_mercado_final.isna(), ["oportunidad_mercado_pct", "margen_mercado_pesos"]] = None
    df["oportunidad_mercado_pct"] = pd.to_numeric(df["oportunidad_mercado_pct"], errors="coerce")
    df["margen_mercado_pesos"] = pd.to_numeric(df["margen_mercado_pesos"], errors="coerce")

    # ---- Alertas ----
    hoy = pd.Timestamp(dt.date.today())

    def alertas(f):
        # OJO (auditoría 2026-10-20, detectado en el PDF): si alertas_fuente es
        # NaN de pandas, "NaN or ''" da NaN (un NaN es "truthy" en Python, no
        # cae en el `or ""`) y str(NaN) es el texto "nan" - eso se colaba como
        # si fuera una alerta real ("nan; MINIMO_ESTIMADO_TGR", etc.), visible
        # en el PDF entregado hoy. Mismo tipo de bug que ya se corrigió en
        # enviar_correo.py (función v()) y en generar_pdf.py (función _vacio()).
        af = f.get("alertas_fuente")
        af = af if isinstance(af, str) else ""
        a = [x for x in af.split("; ") if x]
        # Pedido de Álvaro (llamada 04-11-2026, caso "El Maitén"): el filtro de
        # "derechos de propiedad" (DERECHOS_PARCIALES_O_CUOTA) antes solo se
        # aplicaba al TEXTO LIBRE de los avisos de diario (parsear_aviso), así
        # que un remate de MACAL cuyo propio campo estructurado "Tipo" dice
        # literalmente "Derechos de propiedad" (o "cuota", "proindiviso", una
        # fracción tipo "3/8 avas", etc.) se colaba sin ser descartado. Se
        # revisa aquí el mismo patrón, pero sobre "tipo_propiedad", para que
        # corra para CUALQUIER fuente (hoy día relevante para MACAL).
        if isinstance(f.get("tipo_propiedad"), str) and "DERECHOS_PARCIALES_O_CUOTA" not in a \
                and re.search(r"(?i)\b(derechos?|cuota|proindiviso|\d+\s*/\s*\d+\s+avas?)\b", f["tipo_propiedad"]):
            a.append("DERECHOS_PARCIALES_O_CUOTA")
        if f["fuente"] == "TGR":
            # OJO (corrección 05-11-2026, confirmada por Álvaro): el mínimo de
            # la TGR ya NO es estimado, es el valor real publicado en el aviso
            # (ver aplicar_minimos) - por eso ya no se agrega ninguna alerta
            # de tipo "MINIMO_ESTIMADO_TGR" aquí.
            r = f.get("ratio_tasacion_avaluo_tgr")
            if pd.notna(r) and abs(r - 1.3) > 0.05:
                a.append("RATIO_TASACION_AVALUO_ANORMAL")
        if f.get("rol_origen") == "DEDUCIDO POR DIRECCION (verificar)":
            a.append("ROL_DEDUCIDO_POR_DIRECCION")
        if str(f.get("rol_origen") or "").startswith("MACAL CON VARIOS ROLES"):
            a.append("MACAL_ROLES_SIN_CONFIRMAR")
        if f.get("minimo_nota") in ("UF_APROXIMADA", "UF_SIN_CONVERTIR"):
            a.append(f["minimo_nota"])
        if pd.isna(f.get("avaluo_sii")):
            a.append("SIN_AVALUO_SII")
        if f.get("fuente_sii") == "A" or f.get("tipo_sii") == "R":
            a.append("RURAL_O_AGRICOLA")
        if isinstance(f.get("ocupacion"), str) and re.search(r"(?i)\bocupad", f["ocupacion"]) \
                and not re.search(r"(?i)desocup", f["ocupacion"]):
            a.append("OCUPADA")
        if f.get("destino_sii") == "K" or (pd.notna(f.get("predio")) and f["predio"] >= 90000):
            a.append("ROL_ES_MATRIZ_DE_CONDOMINIO")
        if f.get("verif_direccion_catastro") == "NO COINCIDE":
            a.append("DIRECCION_NO_COINCIDE")
        if "COMUNA ASUMIDA" in str(f.get("estado_busqueda_direccion") or ""):
            a.append("COMUNA_ASUMIDA_DEL_TRIBUNAL")
        if f.get("n_roles", 0) and f["n_roles"] > 1 and f.get("n_roles_encontrados") != f["n_roles"]:
            a.append("ROLES_PARCIALES")
        if pd.isna(f["fecha_remate"]):
            a.append("SIN_FECHA")
        elif f["fecha_remate"].normalize() < hoy:
            a.append("REMATE_YA_REALIZADO_O_VENCIDO")
        if pd.notna(f.get("oportunidad_pct")) and f["oportunidad_pct"] > OPORTUNIDAD_MAX_PCT:
            a.append("OPORTUNIDAD_SOSPECHOSA")
        vistos = []
        for x in a:
            if x not in vistos:
                vistos.append(x)
        return vistos

    df["_alertas"] = df.apply(alertas, axis=1)
    df["alertas"] = df["_alertas"].map(lambda l: "; ".join(l))

    def confianza(f):
        if pd.isna(f["oportunidad_pct"]):
            return "NO EVALUABLE"
        al = set(f["_alertas"])
        base = str(f["base_valor_ref"] or "")
        es_mercado_exacto = base == "MERCADO (exacto por ROL)"
        es_mercado_estimado_alta = base.startswith("MERCADO (estimado por m2") and "ALTA" in base
        if (es_mercado_exacto or es_mercado_estimado_alta) and not (al & {"ROL_DEDUCIDO_POR_DIRECCION", "UF_APROXIMADA"}):
            return "ALTA"
        if base.startswith("MERCADO (estimado por m2") and "MEDIA" in base \
                and not (al & {"ROL_DEDUCIDO_POR_DIRECCION", "UF_APROXIMADA"}):
            return "MEDIA"
        # OJO (llamada Álvaro 12-11-2026, pedido REITERADO: "le pedí que nunca fuera
        # espejo la estimación del valor de la propiedad con el avalúo fiscal"): antes,
        # cuando el valor de referencia terminaba siendo puro avalúo fiscal (sin ningún
        # valor de mercado real) pero no coincidía con otra alerta puntual, la confianza
        # quedaba en "MEDIA" - como si fuera casi tan confiable como un valor de mercado
        # de verdad. Se fuerza "BAJA" SIEMPRE que el origen sea solo avalúo fiscal, sin
        # excepción, para que nunca quede "escondido" como si fuera una estimación de
        # mercado validada.
        if base == "AVALUO FISCAL SII":
            return "BAJA"
        if f["tipo_minimo"].startswith("ESTIMADO") or al & {"ROL_DEDUCIDO_POR_DIRECCION", "RURAL_O_AGRICOLA",
                                                              "UF_APROXIMADA", "COMUNA_ASUMIDA_DEL_TRIBUNAL",
                                                              "MACAL_ROLES_SIN_CONFIRMAR"}:
            return "BAJA"
        return "MEDIA"

    df["confianza"] = df.apply(confianza, axis=1)

    def motivo(f):
        m = []
        if SOLO_VIGENTES and ("REMATE_YA_REALIZADO_O_VENCIDO" in f["_alertas"] or "SIN_FECHA" in f["_alertas"]):
            m.append("remate vencido o sin fecha")
        if pd.isna(f["oportunidad_pct"]):
            m.append("no evaluable (falta mínimo o avalúo)")
        for k, txt in BLOQUEANTES.items():
            if k in f["_alertas"]:
                m.append(txt)
        # Estacionamientos/bodegas sueltos: SÍ se incluyen (pedido de Álvaro, llamada
        # 09-11-2026) - ver EXCLUIR_DESTINOS_TOP_HISTORICO más abajo.
        if pd.notna(f["valor_ref_pesos"]) and f["valor_ref_pesos"] < VALOR_MINIMO_REF:
            m.append("valor de referencia bajo el mínimo configurado")
        # % de oportunidad mínimo: YA NO se exige (pedido de Álvaro, llamada 09-11-2026) -
        # ver OPORTUNIDAD_MIN_PCT_HISTORICO más abajo. Antes se descartaba una propiedad
        # si el mínimo del remate no era al menos 1% más barato que el valor de
        # referencia; ahora eso queda visible en la columna oportunidad_pct (incluso en
        # 0% o negativo) para que se decida a mano, en vez de ocultarse del todo.
        if EXIGIR_CRUCE_SII and not str(f.get("cruce_estado", "")).startswith("OK"):
            m.append("sin verificación en catastro SII")
        return "; ".join(m)

    df["motivo_no_elegible"] = df.apply(motivo, axis=1)
    df["ELEGIBLE"] = df["motivo_no_elegible"] == ""

    # ---- Elegibilidad SEPARADA para el doble ranking (mismos bloqueos de fondo,
    # pero cada ranking evalúa su propia oportunidad/valor de referencia) ----
    def _motivo_generico(f, oportunidad_pct, valor_ref):
        m = []
        if SOLO_VIGENTES and ("REMATE_YA_REALIZADO_O_VENCIDO" in f["_alertas"] or "SIN_FECHA" in f["_alertas"]):
            m.append("remate vencido o sin fecha")
        if pd.isna(oportunidad_pct):
            m.append("no evaluable (falta mínimo o valor de referencia)")
        for k, txt in BLOQUEANTES.items():
            if k in f["_alertas"]:
                m.append(txt)
        # Mismos dos cambios que en motivo() más arriba (pedido de Álvaro, 09-11-2026):
        # estacionamientos/bodegas sueltos ya no se excluyen, y ya no se exige un % de
        # oportunidad mínimo - ver OPORTUNIDAD_MIN_PCT_HISTORICO y
        # EXCLUIR_DESTINOS_TOP_HISTORICO más abajo.
        if pd.notna(valor_ref) and valor_ref < VALOR_MINIMO_REF:
            m.append("valor de referencia bajo el mínimo configurado")
        if EXIGIR_CRUCE_SII and not str(f.get("cruce_estado", "")).startswith("OK"):
            m.append("sin verificación en catastro SII")
        return "; ".join(m)

    df["motivo_no_elegible_fiscal"] = df.apply(
        lambda f: _motivo_generico(f, f["oportunidad_fiscal_pct"], avaluo_ref.loc[f.name]), axis=1)
    df["ELEGIBLE_FISCAL"] = df["motivo_no_elegible_fiscal"] == ""

    df["motivo_no_elegible_mercado"] = df.apply(
        lambda f: _motivo_generico(f, f["oportunidad_mercado_pct"], valor_mercado_final.loc[f.name]), axis=1)
    df["ELEGIBLE_MERCADO"] = df["motivo_no_elegible_mercado"] == ""
    return df.drop(columns=["_alertas"])


# ------------------------------------------------------------------------------
# 10. SELECCIÓN DE LAS MEJORES (con cupos por zona)
# ------------------------------------------------------------------------------
def seleccionar_top(df, n_top=None, cupos=None):
    n_top = N_TOP if n_top is None else n_top
    cupos = CUPOS if cupos is None else cupos
    df = df.copy()
    df["ranking_nacional"] = pd.NA
    df["razon_seleccion"] = None
    df["EN_TOP"] = False
    el = df[df["ELEGIBLE"]].sort_values(["oportunidad_pct", "margen_pesos"], ascending=False)
    for k, i in enumerate(el.index, 1):
        df.at[i, "ranking_nacional"] = k
    elegidos = []
    faltantes = []
    for zona, n in cupos.items():
        cand = el[el["zonas"].map(lambda z: zona in z) & ~el.index.isin(elegidos)].head(n)
        for k, i in enumerate(cand.index, 1):
            df.at[i, "razon_seleccion"] = f"CUPO {NOMBRE_ZONA.get(zona, zona)} (#{k} de la zona)"
            elegidos.append(i)
        if len(cand) < n:
            faltantes.append(f"{NOMBRE_ZONA.get(zona, zona)}: solo {len(cand)} de {n} cupos (no hay más elegibles)")
    for i in el.index:
        if len(elegidos) >= n_top:
            break
        if i not in elegidos:
            df.at[i, "razon_seleccion"] = f"RANKING NACIONAL (#{int(df.at[i, 'ranking_nacional'])})"
            elegidos.append(i)
    df.loc[elegidos, "EN_TOP"] = True
    df["ranking_nacional"] = pd.to_numeric(df["ranking_nacional"], errors="coerce").astype("Int64")
    return df, faltantes


def _llenar_con_cupos_por_zona(candidatas, cupos, objetivo, ya_elegidos, etiqueta_ranking):
    """Toma primero los cupos por zona, y después completa con las siguientes mejores
    (sin importar zona) hasta llegar a 'objetivo'. 'candidatas' debe venir YA ordenada
    de mejor a peor oportunidad. Devuelve (lista_de_indices_elegidos, razones, faltantes)."""
    elegidos, razones, faltantes = [], {}, []
    disponibles = candidatas[~candidatas.index.isin(ya_elegidos)]
    for zona, n in cupos.items():
        cand = disponibles[disponibles["zonas"].map(lambda z: zona in z) & ~disponibles.index.isin(elegidos)].head(n)
        for k, i in enumerate(cand.index, 1):
            razones[i] = f"{etiqueta_ranking} - CUPO {NOMBRE_ZONA.get(zona, zona)} (#{k} de la zona)"
            elegidos.append(i)
        if len(cand) < n:
            faltantes.append(f"{etiqueta_ranking} - {NOMBRE_ZONA.get(zona, zona)}: solo {len(cand)} de {n} cupos")
    for i in disponibles.index:
        if len(elegidos) >= objetivo:
            break
        if i not in elegidos:
            razones[i] = f"{etiqueta_ranking} (ranking #{len(elegidos) + 1})"
            elegidos.append(i)
    if len(elegidos) < objetivo:
        faltantes.append(f"{etiqueta_ranking}: solo {len(elegidos)} de {objetivo} elegibles en total")
    return elegidos, razones, faltantes


def _forzar_cuota_tgr(df, elegidos, razones, universo_elegible, minimo_tgr, minimo_tgr_con_causa):
    """Garantiza que el TOP tenga al menos 'minimo_tgr' propiedades de la TGR, y que al
       menos 'minimo_tgr_con_causa' de esas tengan tribunal + rol de causa (= carpeta
       judicial disponible para el Poder Judicial). Si el ranking normal no las trae
       solas, se cambian las propiedades NO-TGR (o TGR sin causa) con peor oportunidad
       por las mejores candidatas de la TGR que falten. El TOP nunca cambia de tamaño:
       solo se intercambian cupos, uno por uno."""
    elegidos = list(elegidos)
    razones = dict(razones)
    faltantes = []

    def tiene_causa(i):
        return pd.notna(df.at[i, "tribunal"]) and pd.notna(df.at[i, "rol_causa"])

    def oportunidad(i):
        v = df.at[i, "oportunidad_pct"]
        return v if pd.notna(v) else -1

    def candidatos_tgr(con_causa=None):
        pool = [i for i in universo_elegible if i not in elegidos and df.at[i, "fuente"] == "TGR"]
        if con_causa is True:
            pool = [i for i in pool if tiene_causa(i)]
        elif con_causa is False:
            pool = [i for i in pool if not tiene_causa(i)]
        return sorted(pool, key=oportunidad, reverse=True)

    def peor_no_tgr():
        no_tgr = [i for i in elegidos if df.at[i, "fuente"] != "TGR"]
        return min(no_tgr, key=oportunidad) if no_tgr else None

    # ---- Paso 1: al menos 'minimo_tgr' propiedades de la TGR en el TOP ----
    faltan = minimo_tgr - sum(1 for i in elegidos if df.at[i, "fuente"] == "TGR")
    for nuevo in candidatos_tgr():
        if faltan <= 0:
            break
        peor = peor_no_tgr()
        if peor is None:
            faltantes.append("Cuota mínima de la TGR: no quedan propiedades no-TGR que reemplazar en el TOP.")
            break
        elegidos.remove(peor)
        razones.pop(peor, None)
        elegidos.append(nuevo)
        razones[nuevo] = f"FORZADO: cuota mínima de la TGR (al menos {minimo_tgr} en el TOP)"
        faltan -= 1
    if faltan > 0:
        faltantes.append(f"Cuota mínima de la TGR: solo se alcanzaron {minimo_tgr - faltan} de {minimo_tgr} "
                          f"(no hay más propiedades elegibles de la TGR esta semana).")

    # ---- Paso 2: de esas, al menos 'minimo_tgr_con_causa' con tribunal + rol de causa ----
    con_causa = sum(1 for i in elegidos if df.at[i, "fuente"] == "TGR" and tiene_causa(i))
    faltan_causa = minimo_tgr_con_causa - con_causa
    for nuevo in candidatos_tgr(con_causa=True):
        if faltan_causa <= 0:
            break
        tgr_sin_causa = [i for i in elegidos if df.at[i, "fuente"] == "TGR" and not tiene_causa(i)]
        peor = min(tgr_sin_causa, key=oportunidad) if tgr_sin_causa else peor_no_tgr()
        if peor is None:
            faltantes.append("Cuota de carpetas judiciales de la TGR: no hay más propiedades que reemplazar.")
            break
        elegidos.remove(peor)
        razones.pop(peor, None)
        elegidos.append(nuevo)
        razones[nuevo] = (f"FORZADO: cuota mínima de la TGR con carpeta judicial "
                           f"(al menos {minimo_tgr_con_causa} con tribunal + rol de causa)")
        faltan_causa -= 1
    if faltan_causa > 0:
        faltantes.append(f"Cuota de carpetas judiciales de la TGR: solo se alcanzaron "
                          f"{minimo_tgr_con_causa - faltan_causa} de {minimo_tgr_con_causa} "
                          f"(no hay más propiedades de la TGR con tribunal + rol de causa esta semana).")

    return elegidos, razones, faltantes


def _forzar_top_avisos_nuevos(df, elegidos, razones, universo_elegible, archivos_nuevos, minimo_avisos):
    """Si esta semana llegó(ron) archivo(s) NUEVO(s) de avisos (.docx de resúmenes
    semanales, nunca vistos en una corrida anterior - ver 'archivos_avisos_nuevos'),
    garantiza que al menos las 'minimo_avisos' mejores oportunidades de esos avisos
    NUEVOS entren al TOP, con su carpeta judicial (tribunal + rol de causa) si el
    aviso la trae. Si NO hay ningún archivo nuevo esta semana, esta regla simplemente
    no hace nada (no fuerza ni avisa nada - pedido explícito de Rodrigo). Nunca
    deshace la cuota de la TGR: no reemplaza propiedades de la TGR ni las ya
    forzadas por otra cuota."""
    if not archivos_nuevos:
        return elegidos, razones, []

    elegidos = list(elegidos)
    razones = dict(razones)
    faltantes = []

    def oportunidad(i):
        v = df.at[i, "oportunidad_pct"]
        return v if pd.notna(v) else -1

    def candidatos_avisos_nuevos():
        pool = [i for i in universo_elegible
                if i not in elegidos and df.at[i, "fuente"] == "AVISO"
                and df.at[i, "archivo_aviso"] in archivos_nuevos]
        return sorted(pool, key=oportunidad, reverse=True)

    def peor_reemplazable():
        # nunca se le quita el cupo a la TGR ni a algo que otra cuota ya forzó
        candidatos = [i for i in elegidos if df.at[i, "fuente"] != "TGR"
                      and not str(razones.get(i, "")).startswith("FORZADO")]
        return min(candidatos, key=oportunidad) if candidatos else None

    ya_en_top = sum(1 for i in elegidos if df.at[i, "fuente"] == "AVISO"
                     and df.at[i, "archivo_aviso"] in archivos_nuevos)
    faltan = minimo_avisos - ya_en_top
    for nuevo in candidatos_avisos_nuevos():
        if faltan <= 0:
            break
        peor = peor_reemplazable()
        if peor is None:
            faltantes.append("Top 3 de avisos nuevos: no quedan propiedades que reemplazar en el TOP.")
            break
        elegidos.remove(peor)
        razones.pop(peor, None)
        elegidos.append(nuevo)
        razones[nuevo] = (f"FORZADO: top {minimo_avisos} del aviso semanal nuevo "
                           f"({df.at[nuevo, 'archivo_aviso']})")
        faltan -= 1
    if faltan > 0:
        faltantes.append(f"Top {minimo_avisos} de avisos nuevos: el/los archivo(s) nuevo(s) solo tenían "
                          f"{minimo_avisos - faltan} de {minimo_avisos} oportunidades elegibles.")

    return elegidos, razones, faltantes


def seleccionar_top_dual(df, n_fiscal=None, n_mercado=None, n_comodin=None, cupos=None,
                          archivos_avisos_nuevos=None):
    """Doble ranking acordado con Rodrigo:
       - hasta 20 mejores por oportunidad vs. AVALÚO FISCAL (Ranking A)
       - hasta 20 mejores por oportunidad vs. PRECIO DE MERCADO (Ranking B)
       - hasta 10 'comodín': las mejores que queden, de cualquiera de los dos
       - máximo 50 en total; si el Ranking B no llega a su cupo, el Ranking A
         se queda con los cupos que sobraron.
       - la cuota por zona (2 Concepción, 2 RM, 2 Valparaíso) se exige por
         separado en el Ranking A y en el Ranking B."""
    n_fiscal = N_TOP_FISCAL if n_fiscal is None else n_fiscal
    n_mercado = N_TOP_MERCADO if n_mercado is None else n_mercado
    n_comodin = N_TOP_COMODIN if n_comodin is None else n_comodin
    cupos = CUPOS if cupos is None else cupos

    df = df.copy()
    df["razon_seleccion"] = None
    df["EN_TOP"] = False
    df["ranking_fiscal"] = pd.NA
    df["ranking_mercado"] = pd.NA

    cand_fiscal = df[df["ELEGIBLE_FISCAL"]].sort_values(
        ["oportunidad_fiscal_pct", "margen_fiscal_pesos"], ascending=False)
    for k, i in enumerate(cand_fiscal.index, 1):
        df.at[i, "ranking_fiscal"] = k

    cand_mercado = df[df["ELEGIBLE_MERCADO"]].sort_values(
        ["oportunidad_mercado_pct", "margen_mercado_pesos"], ascending=False)
    for k, i in enumerate(cand_mercado.index, 1):
        df.at[i, "ranking_mercado"] = k

    faltantes = []

    # ---- Ranking B primero (precio de mercado) ----
    elegidos_b, razones_b, falt_b = _llenar_con_cupos_por_zona(
        cand_mercado, cupos, n_mercado, [], "OPORTUNIDAD VS. MERCADO")
    faltantes += falt_b
    cupos_prestados_a_fiscal = n_mercado - len(elegidos_b)
    if cupos_prestados_a_fiscal > 0:
        faltantes.append(
            f"El Ranking de mercado solo llenó {len(elegidos_b)} de {n_mercado} cupos; "
            f"los {cupos_prestados_a_fiscal} que faltaron se le prestaron al Ranking de avalúo fiscal.")

    # ---- Ranking A (avalúo fiscal), con los cupos propios + lo que le prestó B ----
    objetivo_a = n_fiscal + cupos_prestados_a_fiscal
    elegidos_a, razones_a, falt_a = _llenar_con_cupos_por_zona(
        cand_fiscal, cupos, objetivo_a, elegidos_b, "OPORTUNIDAD VS. AVALUO FISCAL")
    faltantes += falt_a

    ya_elegidos = set(elegidos_b) | set(elegidos_a)

    # ---- Comodín: las mejores que queden, de cualquiera de los dos rankings ----
    restantes = df[df.index.isin(set(cand_fiscal.index) | set(cand_mercado.index)) & ~df.index.isin(ya_elegidos)]
    # para comparar oportunidades de distinta naturaleza, se usa la mejor disponible de cada una (oportunidad_pct general)
    restantes = restantes.sort_values(["oportunidad_pct", "margen_pesos"], ascending=False)
    elegidos_comodin = list(restantes.index)[:n_comodin]
    if len(elegidos_comodin) < n_comodin:
        faltantes.append(f"Comodín: solo {len(elegidos_comodin)} de {n_comodin} cupos (no quedan más elegibles)")

    razones = {}
    for i in elegidos_b:
        razones[i] = razones_b[i]
    for i in elegidos_a:
        razones[i] = razones_a[i]
    for k, i in enumerate(elegidos_comodin, 1):
        razones[i] = f"COMODIN (mejor oportunidad disponible, #{k})"

    todos_elegidos = elegidos_b + elegidos_a + elegidos_comodin
    universo_elegible = set(cand_fiscal.index) | set(cand_mercado.index)
    todos_elegidos, razones, faltantes_tgr = _forzar_cuota_tgr(
        df, todos_elegidos, razones, universo_elegible,
        MINIMO_TGR_EN_TOP, MINIMO_TGR_CON_CAUSA_EN_TOP)
    faltantes += faltantes_tgr

    todos_elegidos, razones, faltantes_avisos = _forzar_top_avisos_nuevos(
        df, todos_elegidos, razones, universo_elegible,
        archivos_avisos_nuevos, MINIMO_AVISOS_NUEVOS_EN_TOP)
    faltantes += faltantes_avisos

    for i, razon in razones.items():
        df.at[i, "razon_seleccion"] = razon

    df.loc[todos_elegidos, "EN_TOP"] = True
    df["ranking_fiscal"] = pd.to_numeric(df["ranking_fiscal"], errors="coerce").astype("Int64")
    df["ranking_mercado"] = pd.to_numeric(df["ranking_mercado"], errors="coerce").astype("Int64")
    return df, faltantes


# ------------------------------------------------------------------------------
# 11. EXPORTACIÓN
# ------------------------------------------------------------------------------
# Recortado de 96 a ~41 columnas, a pedido de Rodrigo (2026-10-09): demasiadas
# columnas, nadie las lee todas. Las primeras 17 son "de vitrina" (lo que se ve
# de un vistazo); el resto hasta ~41 es nivel técnico-medio, por si alguien
# quiere profundizar. Todo lo que no está aquí (columnas de auditoría interna:
# verificación de direcciones, cruces con el SII, notas de depuración, etc.)
# se saca por completo del Excel - sigue existiendo internamente mientras
# corre el programa, solo que ya no se exporta.
# Columnas agrupadas por categoría - pedido explícito de Álvaro (llamada 04-11-2026):
# "todo lo que es de descripción de la propiedad, agrupado... todo lo que es de la
# cuestión judicial, agrupado... y después todo lo económico" (antes dormitorios/baños
# quedaban mezclados entre columnas de plata, "queda como desordenado"). También de esa
# llamada: se sacan mandante_acreedor, link_poder_judicial e instruccion_poder_judicial
# ("no me aportan nada"), provincia ("chao") y origen_direccion ("no aportan nada") y
# ocupación ("sácalo, eso no te entrega") - quedan en COLUMNAS_OCULTAS. Dormitorios y
# baños SÍ se mantienen ("si está ahí no lo saque"), igual que región ("ya déjala").
COLUMNAS_TOP = [
    # ---- vitrina/selección (lo primero que se ve) ----
    "razon_seleccion",            # por qué quedó seleccionada (dice "FORZADO: ..." cuando se forzó una cuota)
    "nuevo_hoy",                  # True si no estaba en un reporte anterior (o le cambió la fecha/% de oportunidad)

    # ---- descripción de la propiedad ----
    # rol_completo = código de Tesorería-manzana-predio (pedido de Álvaro, 13-10-2026: antes
    # mostraba el código del SII, que es una numeración distinta). "rol_formato" se saca de la
    # vitrina (pedido del 13-10-2026: "no me interesa tener dos columnas") - sigue existiendo
    # internamente, por si hace falta para depurar, pero no se exporta.
    "rol_completo", "direccion_final", "comuna_propiedad", "region",
    # latitud/longitud: pedido de Rodrigo (2026-10-27), repetido por Álvaro el
    # 05-11-2026 (lo quiere siempre en el archivo de resultado). Se calculan
    # para TOP_CONSOLIDADO y TOP_NUEVO (ver geocodificar_top_nuevo en
    # generar_pdf.py); en las demás hojas (CANDIDATAS, REVISAR, TODAS, etc.)
    # no se calculan (serían cientos de direcciones, demasiado lento) y
    # ordenar_columnas simplemente las omite ahí, sin error.
    "latitud", "longitud", "tipo_propiedad", "destino_desc",
    # superficie construida (útil) y superficie de terreno (total), lado a lado y
    # tituladas sin ambigüedad - pedido de Álvaro (09-10-2026). Desde el 13-10-2026 también
    # se llenan para TGR (antes solo Macal), sacadas del catastro del SII.
    "superficie_util_m2", "superficie_total_m2",
    # año de construcción: pedido de Álvaro (13-10-2026), siempre el MÁS ANTIGUO de todas las
    # líneas de construcción de la propiedad (ver calcular()).
    "anio_construccion", "dormitorios", "banos",

    # ---- cuestión judicial / del remate ----
    "fuente", "fecha_remate", "hora_remate", "modalidad",
    # fecha_primera_publicacion: pedido de Álvaro (13-10-2026) para poder ubicar el aviso
    # directamente por fecha en vez de tener que buscarlo a mano. Por ahora solo viene de la
    # TGR (Macal no publica una fecha de aviso propia en su sitio, solo la de la subasta).
    "fecha_primera_publicacion",
    # "tribunal" = juzgado real (solo TGR/Avisos, remates judiciales); rol_causa = causa
    # judicial (Macal, remates privados sin juicio, nunca lo tiene).
    "tribunal", "rol_causa", "tipo_juicio", "n_remate", "fojas", "cbr",
    # fiscal_o_territorial: pedido de Álvaro (llamada 04-11-2026) para distinguir, en los
    # remates de la TGR, si la deuda es FISCAL o TERRITORIAL (dato que la propia API de la
    # TGR ya entrega, confirmado con datos reales el 05-11-2026: solo esos dos valores).
    # Viene vacío para Macal/avisos, que no tienen esa distinción.
    "fiscal_o_territorial", "url",

    # ---- económico: mínimo, avalúo, ratios y plata, todo junto ----
    "minimo_pesos", "tipo_minimo", "avaluo_sii", "valor_ref_pesos", "oportunidad_pct",
    "margen_pesos", "garantia_pesos", "oportunidad_fiscal_pct", "oportunidad_mercado_pct",
    # Auditoría 2026-10-09: antes estas 3 columnas se calculaban pero se ocultaban del
    # Excel (estaban en COLUMNAS_OCULTAS). Un % de oportunidad alto, por sí solo, no dice
    # si está bien respaldado - esto muestra CON QUÉ se calculó el valor de mercado:
    # "nivel_mercado_m2" = COMUNA (más preciso) o REGION (se usó como respaldo porque la
    # comuna no tenía suficientes publicaciones propias); "n_publicaciones_mercado_m2" =
    # cuántos avisos hay detrás del precio/m2 (mientras menos, menos confiable);
    # "confianza_mercado_m2" = ALTA/MEDIA (nunca se usa un valor en BAJA, pero igual puede
    # ser MEDIA con pocas publicaciones). Así una oportunidad rara se puede chequear a
    # ojo en vez de que parezca un error del programa.
    "nivel_mercado_m2", "n_publicaciones_mercado_m2", "confianza_mercado_m2", "confianza",

    # ---- meta ----
    "alertas", "motivo_no_elegible",
]
COLUMNAS_OCULTAS = {
    "zonas", "texto_aviso", "direccion_texto_busqueda", "roles_lista", "candidatos_comuna",
    "datos_subasta", "archivo_aviso",
    # banderas internas (ya se usaron para armar las hojas antes de llegar aquí)
    "EN_TOP", "ELEGIBLE", "ELEGIBLE_FISCAL", "ELEGIBLE_MERCADO",
    # columnas de auditoría interna: cruces de datos, cálculos intermedios, etc.
    "ranking_fiscal", "ranking_mercado", "tambien_en", "rol_origen", "base_valor_ref",
    "margen_fiscal_pesos", "margen_mercado_pesos", "fojas_numero", "fojas_anio", "plazo_pago",
    "id_fuente", "comuna_sii", "comuna_estado", "manzana", "predio",
    "rol_consistente", "direccion_tgr", "tasacion", "avaluo_tgr", "tipo_deuda", "comuna_tribunal",
    "direccion_tribunal", "expediente", "cod_demanda", "minimo_valor", "minimo_unidad",
    "roles_texto", "n_roles", "rol_candidatos", "estado_busqueda_direccion", "verif_direccion_catastro",
    "avaluo_roles_total", "n_roles_encontrados", "direccion_sii", "exento_sii", "destino_sii",
    "tipo_sii", "fuente_sii", "cruce_estado", "alertas_fuente", "minimo_nota",
    "dif_avaluo_tgr_vs_sii_pct", "ratio_tasacion_avaluo_tgr", "n_demandas",
    "valor_mercado_pesos", "valor_mercado_estimado_m2_pesos",
    "motivo_no_elegible_fiscal", "motivo_no_elegible_mercado",
    # Pedido de Álvaro (13-10-2026): sacar "rol_formato" de la vitrina, solo "rol_completo".
    "rol_formato",
    # Datos crudos del cruce con el SII que ya quedaron copiados a columnas públicas
    # (superficie_util_m2, superficie_total_m2, anio_construccion, tipo_propiedad) - se
    # ocultan para no duplicar la misma información dos veces.
    "superficie_terreno_sii", "superficie_construida_sii", "anio_construccion_sii",
    # Pedido de Álvaro (llamada 04-11-2026): "no me aportan nada" / "chao" / "sácalo".
    "mandante_acreedor", "link_poder_judicial", "instruccion_poder_judicial",
    "provincia", "origen_direccion", "ocupacion",
}

# Nombres "bonitos" para mostrar en el Excel/CSV en vez del nombre interno de la columna -
# pedido de Álvaro (llamada 04-11-2026, "avalúo fiscal"). Se aplica SOLO al momento de
# escribir cada hoja (ver renombrar_para_mostrar), nunca antes - así todo el resto del
# programa (cálculos, pruebas, dar_formato) sigue usando el nombre interno de siempre.
RENOMBRES_DISPLAY = {
    "avaluo_sii": "Avalúo fiscal",
    "fiscal_o_territorial": "Fiscal / Territorial",
    # Pedido de Álvaro (planilla "definitiva" que mandó, 09-11-2026): estos 4
    # nombres son los que él quiere ver en el Excel que alimenta su software.
    "superficie_util_m2": "CONST.m2",
    "superficie_total_m2": "Terreno m2",
    "anio_construccion": "AÑO CONST.",
    "hora_remate": "hora",
    "ubicacion_texto_crudo": "Ubicación (texto del aviso, sin dirección estructurada)",
}


def renombrar_para_mostrar(df):
    return df.rename(columns=RENOMBRES_DISPLAY)


def ordenar_columnas(df):
    primeras = [c for c in COLUMNAS_TOP if c in df.columns]
    resto = [c for c in df.columns if c not in primeras and c not in COLUMNAS_OCULTAS]
    return df[primeras + resto]


# ---- Formato "definitivo" pedido por Álvaro (planilla que mandó el 09-11-2026) ----
# Son las 20 columnas que él se quedó después de borrar todas las columnas internas
# de trabajo (oportunidad_pct, confianza, alertas, motivo_no_elegible, región,
# dormitorios/baños, url, fojas, cbr, etc.) - su Excel va a alimentar su propio
# software, y esas columnas de diagnóstico interno no le sirven ahí, solo
# ensucian el insumo. Confirmado con Rodrigo (09-11-2026): se aplica a TODAS las
# hojas del archivo, con 2 excepciones puntuales para no perder utilidad de
# revisión humana (ver "extra" en ordenar_columnas_alvaro): TOP_CONSOLIDADO y
# TOP_NUEVO mantienen "oportunidad_pct" (si no, no se entendería el ranking) y
# REVISAR mantiene "alertas"/"motivo_no_elegible" (si no, no se entendería por
# qué una propiedad quedó ahí en vez de pasar como elegible).
COLUMNAS_FORMATO_ALVARO = [
    "fuente", "rol_completo", "direccion_final",
    # Pedido de Álvaro (llamada 12-11-2026, caso San Fernando - parcela rural sin
    # calle ni número): cuando no se pudo armar una dirección estructurada, mostrar
    # igual la descripción cruda de la ubicación tal como aparece en el aviso, en vez
    # de dejar la fila sin ningún rastro de dónde queda la propiedad.
    "ubicacion_texto_crudo", "comuna_propiedad", "tipo_propiedad",
    "superficie_util_m2", "superficie_total_m2", "anio_construccion",
    "fecha_remate", "hora_remate", "modalidad", "tribunal", "rol_causa", "tipo_juicio",
    # Pedido de Álvaro (WhatsApp, 12-11-2026): "muestra el nombre del demandado o
    # propietario!!!" - dato obligatorio en cualquier aviso, antes no se mostraba.
    "demandado_propietario",
    "fiscal_o_territorial", "minimo_pesos", "avaluo_sii", "valor_ref_pesos",
    "margen_pesos", "garantia_pesos",
]


def ordenar_columnas_alvaro(df, extra=()):
    base = [c for c in COLUMNAS_FORMATO_ALVARO if c in df.columns]
    extra = [c for c in extra if c in df.columns and c not in base]
    return df[base + extra]


def resumen_texto(df, db_path, hay_catastro, estado_fuentes, faltantes, n_incompleto=0):
    top = df[df["EN_TOP"]]
    n_de_mercado = int(top["razon_seleccion"].str.startswith("OPORTUNIDAD VS. MERCADO", na=False).sum())
    n_de_fiscal = int(top["razon_seleccion"].str.startswith("OPORTUNIDAD VS. AVALUO FISCAL", na=False).sum())
    n_comodin = int(top["razon_seleccion"].str.startswith("COMODIN", na=False).sum())
    filas = [
        ("Fecha y hora de la ejecución", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Propiedades únicas analizadas", len(df)),
        ("Elegibles - ranking avalúo fiscal", int(df["ELEGIBLE_FISCAL"].sum())),
        ("Elegibles - ranking precio de mercado", int(df["ELEGIBLE_MERCADO"].sum())),
        (f"En el consolidado final (máx. {N_TOP_MAXIMO})", len(top)),
        (f"  - de los cuales, por avalúo fiscal", n_de_fiscal),
        (f"  - de los cuales, por precio de mercado", n_de_mercado),
        (f"  - de los cuales, comodín (mejor disponible)", n_comodin),
        ("Catastro SII usado", db_path.name if (hay_catastro and db_path) else "NO HAY CATASTRO CARGADO"),
        ("Cupos por zona (se exigen por separado en cada ranking)",
         "; ".join(f"{NOMBRE_ZONA.get(k, k)}={v}" for k, v in CUPOS.items())),
        ("Mínimo TGR", "REAL - publicado en el aviso de remate de la TGR (campo rotulado \"tasación\" por "
                       "la propia TGR, pero corresponde al mínimo real; corregido el 05-11-2026)"),
        ("Valor de referencia", "Ranking A: avalúo fiscal SII siempre. Ranking B: precio de mercado "
                                "(exacto por ROL, o estimado por comuna/tipo con confianza ALTA/MEDIA)."),
    ]
    for f, e in estado_fuentes.items():
        filas.append((f"Fuente {f}", e))
    for fu, n in df["fuente"].value_counts().items():
        filas.append((f"Filas de {fu}", int(n)))
    # OJO (23-11-2026, pedido de Rodrigo y de Álvaro): desde que INCOMPLETO pasó a
    # cubrir las 3 fuentes y a excluirse de TGR/MACAL/AVISO/CANDIDATAS/TOP/REVISAR,
    # se deja esta línea para que quede a la vista cuántas propiedades quedaron
    # fuera de todo lo anterior por falta de rol o de dirección.
    if n_incompleto:
        filas.append(("Filas de INCOMPLETO (excluidas de TGR/MACAL/AVISO/CANDIDATAS/TOP/REVISAR "
                       "por falta de rol o de dirección)", int(n_incompleto)))
    # OJO (Rodrigo 12-11-2026, 21:21, viendo la pestaña AVISO cada vez más vacía de
    # resultados buenos día a día: "esto es un total y completo desastre"): la pestaña
    # AVISO NO es representativa de la cobertura real, porque el filtro histórico "ya
    # visto sin cambios" saca de ahí los avisos que SÍ se resolvieron bien (ya se
    # mostraron una vez) y deja sobre-representados los que nunca se resuelven (vuelven
    # a aparecer todos los días). Esta línea muestra la cobertura sobre TODOS los avisos
    # de la corrida de hoy, sin ese filtro, para que se pueda juzgar el progreso real.
    if _COBERTURA_REAL_AVISOS:
        cra = _COBERTURA_REAL_AVISOS
        tot = cra["total"] or 1
        filas.append(("COBERTURA REAL DE AVISOS (todos los de hoy, sin el filtro de "
                       "'ya visto sin cambios' que aplica solo a la pestaña AVISO)",
                       f"{cra['total']} avisos | con ROL: {cra['con_rol']} ({cra['con_rol']/tot*100:.1f}%) | "
                       f"con dirección: {cra['con_direccion']} ({cra['con_direccion']/tot*100:.1f}%) | "
                       f"con AMBOS (rol y dirección): {cra['con_ambos']} ({cra['con_ambos']/tot*100:.1f}%)"))
        # Segunda métrica, pedida explícitamente por Rodrigo (12-11-2026): "contarlos,
        # pero hacer dos métricas distintas, con y sin" - excluye del denominador los
        # avisos que no son del tipo resoluble por dirección (parcelas/lotes rurales sin
        # calle+número, y edificios/condominios AMBIGUOS donde el aviso nunca informó el
        # número de unidad). Ver hoja INCOMPLETO para el detalle de CADA caso excluido
        # (y de cualquier otro aviso sin rol o sin dirección, no solo estos dos motivos)
        # - Álvaro debe revisarlos uno por uno antes de decidir si esta exclusión se
        # adopta como la métrica oficial.
        if "total_estricto" in cra:
            cre = cra["total_estricto"] or 1
            filas.append(("COBERTURA ESTRICTA (excluye avisos donde el aviso mismo nunca dio el dato "
                           "necesario - ver hoja INCOMPLETO)",
                           f"{cra['total_estricto']} avisos de {cra['total']} ({cra['n_excluidos']} excluidos) | "
                           f"con ROL: {cra['con_rol_estricto']} ({cra['con_rol_estricto']/cre*100:.1f}%) | "
                           f"con dirección: {cra['con_direccion_estricto']} ({cra['con_direccion_estricto']/cre*100:.1f}%) | "
                           f"con AMBOS: {cra['con_ambos_estricto']} ({cra['con_ambos_estricto']/cre*100:.1f}%)"))
    # OJO (12-11-2026, pedido de Rodrigo): antes no había forma de saber, mirando
    # el Excel, si el rescate con IA de avisos sin ROL (avisos_ia.py) hizo algo
    # esta corrida o no - un rescate exitoso no dejaba ningún rastro. Esta línea
    # muestra el resumen real, sea cual sea el resultado.
    if _ESTADISTICAS_IA_AVISOS:
        st = _ESTADISTICAS_IA_AVISOS
        if not any(st.values()):
            filas.append(("RESCATE CON IA DE AVISOS SIN ROL (avisos_ia.py)",
                           "no hubo ningún aviso sin ROL que requiriera intentarlo esta corrida"))
        else:
            filas.append(("RESCATE CON IA DE AVISOS SIN ROL (avisos_ia.py)",
                           f"rescatados con ROL (llamada nueva): {st['nuevo_con_rol']} | "
                           f"consultados, sin ROL de verdad: {st['nuevo_vacio']} | "
                           f"fallidos (error técnico): {st['fallido']} | "
                           f"ya en caché con ROL: {st['cache_con_rol']} | ya en caché sin ROL: {st['cache_vacio']} | "
                           f"sin cliente disponible (sin API key válida): {st['sin_cliente']}"))
    # Mismo propósito, para el rescate de DIRECCIONES con IA (12-11-2026, pedido
    # urgente de Rodrigo - extensión del mismo sistema ya pagado y ya probado).
    if _ESTADISTICAS_IA_DIRECCION:
        std = _ESTADISTICAS_IA_DIRECCION
        if not any(std.values()):
            filas.append(("RESCATE CON IA DE DIRECCIONES NO RECONOCIDAS (avisos_ia.py)",
                           "no hubo ningún aviso sin dirección que requiriera intentarlo esta corrida"))
        else:
            filas.append(("RESCATE CON IA DE DIRECCIONES NO RECONOCIDAS (avisos_ia.py)",
                           f"rescatadas con dirección (llamada nueva): {std['nuevo_con_direccion']} | "
                           f"consultadas, sin dirección de verdad: {std['nuevo_vacio']} | "
                           f"fallidas (error técnico): {std['fallido']} | "
                           f"ya en caché con dirección: {std['cache_con_direccion']} | "
                           f"ya en caché sin dirección: {std['cache_vacio']} | "
                           f"sin cliente disponible (sin API key válida): {std['sin_cliente']}"))
    for estado, n in df["cruce_estado"].value_counts().items():
        filas.append((f"Cruce SII: {estado}", int(n)))
    for k, n in df["confianza"].value_counts().items():
        filas.append((f"Confianza {k}", int(n)))
    sin_senal = int(pd.to_numeric(df["oportunidad_pct"], errors="coerce").abs().lt(1).sum())
    if sin_senal:
        filas.append(("SIN SEÑAL", f"{sin_senal} propiedades tienen mínimo = avalúo fiscal (oportunidad 0%): "
                                   "con avalúo no se pueden distinguir; se necesita precio de mercado."))
    for t in faltantes:
        filas.append(("AVISO DE CUPO", t))
    filas.append(("NOTA 1", "La oportunidad compara el valor de referencia con el mínimo de entrada. "
                            "Con avalúo fiscal NO es precio de mercado: es una señal para revisar, no una tasación."))
    filas.append(("NOTA 2", "El mínimo de TODAS las fuentes (Macal, avisos y TGR) es REAL, publicado por la "
                            "propia fuente. En el aviso de la TGR el campo viene rotulado \"tasación\" por un "
                            "error de nomenclatura de la propia TGR, pero es el mínimo real de la subasta."))
    return pd.DataFrame(filas, columns=["concepto", "valor"])


def exportar(df, db_path, hay_catastro, estado_fuentes, faltantes):
    SALIDAS.mkdir(exist_ok=True)

    # OJO (23-11-2026, pedido explícito de Rodrigo y de Álvaro: "necesito que sean
    # excluyentes porque contaminan la información"): hasta acá, una propiedad sin
    # rol de avalúo o sin dirección confirmada podía aparecer en más de un lado a
    # la vez - en su hoja de fuente (TGR/MACAL/AVISO) Y en REVISAR, o de plano sin
    # ningún filtro en TGR y MACAL, que nunca tuvieron la separación que sí tenía
    # AVISO desde el 20-11-2026 (esa separación quedaba limitada a AVISO, usando
    # columnas de esa fuente nomás - "manzana"/"direccion_tgr" - en vez del rol y
    # la dirección YA RESUELTOS que valen para las 3 fuentes por igual). Ahora se
    # separa ACÁ, antes de armar cualquier hoja, de forma pareja para TGR, MACAL y
    # AVISO: toda propiedad sin rol_completo O sin direccion_final (los dos datos
    # ya 100% resueltos, cruzados contra el catastro) queda en
    # "df_incompleto_todas_fuentes" y SALE del resto del Excel entero (TGR, MACAL,
    # AVISO, CANDIDATAS, TOP_CONSOLIDADO, TOP_NUEVO, REVISAR y los conteos del
    # RESUMEN) - cada propiedad cae en UNA sola hoja, nunca en dos. Con esto,
    # REVISAR queda reservado solo para propiedades YA completas que no resultan
    # ser una buena oportunidad económica (su sentido original); lo incompleto por
    # falta de dato se concentra entero en la hoja INCOMPLETO.
    # "df_todas" conserva el universo completo (completos + incompletos) solo para
    # el respaldo técnico interno (todas_las_propiedades.csv), que Álvaro no ve.
    df_todas = df
    _tiene_rol_exportar = df["rol_completo"].notna() & (df["rol_completo"].astype(str).str.strip() != "")
    _tiene_dir_exportar = df["direccion_final"].notna() & (df["direccion_final"].astype(str).str.strip() != "")
    df_incompleto_todas_fuentes = df[~(_tiene_rol_exportar & _tiene_dir_exportar)].copy()
    df = df[_tiene_rol_exportar & _tiene_dir_exportar].copy()

    # ---- Coordenadas (pedido de Rodrigo, 2026-10-27, repetido por Álvaro el
    # 05-11-2026: "siempre en el archivo de resultado" - NO solo en
    # TOP_CONSOLIDADO/TOP_NUEVO, ampliado el 30-11-2026 a pedido explícito de
    # Rodrigo y Álvaro para que TGR/MACAL/AVISO completas también las traigan).
    # Se calcula ACÁ, sobre "df" completo (ya filtrado a solo propiedades con
    # rol Y dirección - geocodificar una sin dirección no tiene sentido), ANTES
    # de armar cualquier hoja - así top/cand/rev/todas_tgr/todas_macal/
    # todas_aviso, que son recortes de este mismo "df", heredan las columnas
    # "latitud"/"longitud" automáticamente, sin tener que volver a geocodificar
    # cada una por separado.
    # Caché PERSISTENTE entre corridas (precio_mercado.geocodificacion_cache,
    # vive en la misma base que ya se sincroniza sola con la nube): Nominatim
    # permite máximo 1 consulta por segundo, así que sin esta caché cada
    # corrida tendría que re-geocodificar TODO de nuevo. Si falla (sin
    # internet, caché no disponible, etc.), la corrida sigue igual, solo que
    # sin coordenadas - nunca debe tumbar nada.
    _cache_geo = {}
    if PRECIO_MERCADO_DISPONIBLE:
        try:
            _cache_geo = precio_mercado.cargar_cache_geo(DATOS)
        except Exception as e:
            decir(f"  [COORDENADAS] no pude cargar la caché persistente ({e}); empiezo sin ella esta vez.")
    _claves_antes_geo = set(_cache_geo.keys())
    try:
        import generar_pdf
        df = generar_pdf.geocodificar_top_nuevo(df, _cache_geo)
    except Exception as e:
        decir(f"  [COORDENADAS] no se pudieron calcular coordenadas esta vez ({e}); "
              f"las hojas se entregan sin ellas.")
    if PRECIO_MERCADO_DISPONIBLE:
        try:
            _cache_geo_nuevo = {k: v for k, v in _cache_geo.items() if k not in _claves_antes_geo}
            precio_mercado.guardar_cache_geo(DATOS, _cache_geo_nuevo)
        except Exception as e:
            decir(f"  [COORDENADAS] no pude guardar la caché persistente ({e}); "
                  f"la próxima corrida va a tener que calcular de nuevo lo de hoy.")

    # Importante: las filas se filtran ANTES de recortar columnas (ordenar_columnas
    # saca columnas internas como EN_TOP/ELEGIBLE_FISCAL/ELEGIBLE_MERCADO que se
    # necesitan aquí mismo para separar las hojas).
    # Orden pedido por Álvaro (2026-10-09): la hoja del TOP se ordena por fecha
    # de remate (la más próxima primero), no por % de oportunidad - así se ve
    # de un vistazo qué hay que decidir primero. Dentro de una misma fecha, se
    # desempata por mejor oportunidad.
    top = df[df["EN_TOP"]].sort_values(["fecha_remate", "oportunidad_pct"], ascending=[True, False]).copy()
    cand = df[df["ELEGIBLE_FISCAL"] | df["ELEGIBLE_MERCADO"]].sort_values(["oportunidad_pct"], ascending=False)
    rev = df[~df["ELEGIBLE"] & df["motivo_no_elegible"].ne("")].copy()
    rev = rev[~rev["motivo_no_elegible"].str.contains("vencido", na=False)]
    resumen = resumen_texto(df, db_path, hay_catastro, estado_fuentes, faltantes,
                             n_incompleto=len(df_incompleto_todas_fuentes))

    # ---- Marcar qué es NUEVO respecto a reportes anteriores (pedido de Rodrigo,
    # 2026-10-09; rediseñado el 2026-10-20 a pedido de Rodrigo y Álvaro):
    # "nuevo" ya NO es "nunca estuvo en el Top 50" (eso es relativo: una propiedad
    # puede llevar semanas afuera y subir de posición solo porque otras se cayeron
    # del ranking, sin ser una oportunidad nueva de verdad). Ahora es "nunca se vio
    # antes en TODO el universo de candidatas elegibles", comparando por la
    # PROPIEDAD real (rol de Tesorería + fecha de remate), no por el id_fuente -
    # así, si la misma propiedad pasa de estar reportada por la TGR a estarlo por
    # un aviso de diario, se sigue reconociendo como "la misma". Si algo falla al
    # revisar el histórico, se asume que todo es nuevo (nunca se esconde nada por
    # error). ----
    def _clave_real(f):
        if pd.notna(f.get("rol_completo")) and f.get("rol_completo"):
            fecha = f["fecha_remate"].date() if pd.notna(f["fecha_remate"]) else "sf"
            return f"{f['rol_completo']}|{fecha}"
        fecha = f["fecha_remate"].date() if pd.notna(f["fecha_remate"]) else "sf"
        return f"{f.get('direccion_final')}|{fecha}"

    # OJO (acordado con Rodrigo el 2026-10-20): "nuevo" se calcula sobre TODO el
    # universo de candidatas elegibles (cand), no solo sobre las que ya alcanzaron
    # el Top 50. Antes TOP_NUEVO era "del Top, las que son nuevas" - eso dejaba
    # afuera oportunidades nuevas que todavía no entraban al Top por cupos de zona
    # u otros criterios de la selección, aunque sí fueran candidatas nuevas de
    # verdad. Los ~30 que Rodrigo y Álvaro acordaron como ejemplo (19 TGR + 8
    # AVISO + 3 MACAL) salieron de comparar CANDIDATAS completo contra el
    # histórico, no del Top - así que TOP_NUEVO y el PDF usan esa misma base.
    cand = cand.copy()
    cand["clave_real"] = cand.apply(_clave_real, axis=1)
    top["clave_real"] = top.apply(_clave_real, axis=1)
    cand["nuevo_hoy"] = True
    nuevos = set()
    if PRECIO_MERCADO_DISPONIBLE:
        try:
            # Se registra TODO el universo de candidatas (no solo el Top), para que
            # una propiedad que hoy está en el puesto #80 quede marcada como "ya
            # vista" y, si sube al Top la próxima semana, no se muestre como nueva.
            filas_cand = list(zip(cand["clave_real"], cand["oportunidad_pct"]))
            nuevos = precio_mercado.marcar_candidatas_nuevas(DATOS, filas_cand)
            cand["nuevo_hoy"] = cand["clave_real"].isin(nuevos)
        except Exception as e:
            decir(f"  [TOP_NUEVO] no pude comparar con reportes anteriores ({e}); se muestra todo como nuevo.")
    # El Top 50 también queda marcado (columna "nuevo_hoy" visible en TOP_CONSOLIDADO)
    # con el MISMO set "nuevos" ya calculado arriba - no se vuelve a registrar en la
    # base de datos (eso duplicaría el registro histórico de esas mismas claves).
    top["nuevo_hoy"] = top["clave_real"].isin(nuevos) if nuevos else True
    top = top.drop(columns=["clave_real"])
    cand = cand.drop(columns=["clave_real"])
    top_nuevo = cand[cand["nuevo_hoy"]].sort_values(["fecha_remate", "oportunidad_pct"], ascending=[True, False])

    # (Las coordenadas de top/top_nuevo ya vienen heredadas de "df" - ver el
    # bloque "Coordenadas" más arriba, justo después de separar completo/
    # incompleto - no hace falta geocodificar de nuevo acá.)

    # ---- Hojas separadas para 2º/3º aviso (pedido de Álvaro, llamada 04-11-2026) ----
    # "n_remate" (1=primer remate, 2=segundo, 3=tercero...) ya se extraía del texto libre
    # de los avisos de diario; desde el 05-11-2026 también se extrae del propio texto libre
    # que entrega la TGR ("datosSubasta"), cuando el aviso dice explícitamente "segundo
    # remate"/"tercer remate" (lo habitual cuando el remate anterior quedó sin postores).
    # Se arman sobre "cand" (candidatas elegibles), igual que TOP_NUEVO, no solo sobre el Top.
    segundos_avisos = cand[cand["n_remate"] == 2] if "n_remate" in cand.columns else cand.iloc[0:0]
    terceros_avisos = cand[cand["n_remate"] >= 3] if "n_remate" in cand.columns else cand.iloc[0:0]

    # El CSV "todas_las_propiedades.csv" se deja con TODAS las columnas (incluida
    # la auditoría interna) - es el respaldo técnico completo, no lo ve Álvaro.
    # Respaldo técnico completo (completos + incompletos) - Álvaro no ve este CSV.
    df_todas.drop(columns=["EN_TOP"]).to_csv(SALIDAS / "todas_las_propiedades.csv", index=False, encoding="utf-8-sig")
    renombrar_para_mostrar(ordenar_columnas(top)).to_csv(
        SALIDAS / "TOP_OPORTUNIDADES.csv", index=False, encoding="utf-8-sig")
    # ---- "TODAS" se reemplaza por 3 hojas independientes por fuente (pedido de
    # Álvaro, llamada 09-11-2026: "mejor segmentar, hasta mejor. TGR y Macal y
    # avisos todos independientes... así se facilita la vista"). Dentro de cada
    # una NO se reordena nada - queda en el mismo orden en que "df" ya las trae,
    # que para AVISO es el orden real de aparición en el aviso (pedido también en
    # esa llamada: "que el orden que entrega la planilla sea el mismo orden del
    # aviso"), porque las filas se construyen leyendo el aviso de principio a fin. ----
    # "df" ya quedó filtrado arriba a solo propiedades completas (rol Y dirección
    # resueltos), así que estas 3 hojas por fuente quedan limpias automáticamente -
    # ya no hace falta volver a filtrar por completitud acá (antes solo AVISO lo
    # hacía; ahora TGR y MACAL quedan igual de limpias, sin cambiar nada más de su
    # lógica).
    todas_tgr = df[df["fuente"] == "TGR"]
    todas_macal = df[df["fuente"] == "MACAL"]
    todas_aviso = df[df["fuente"] == "AVISO"]

    # OJO (20-11-2026, ampliado el 23-11-2026 a pedido explícito de Rodrigo y de
    # Álvaro - "necesito que sean excluyentes porque contaminan la información"):
    # esta hoja reúne TODAS las propiedades incompletas, de las 3 fuentes por
    # igual (antes solo cubría AVISO) - el rol de la CAUSA judicial ("rol_causa") y
    # el tribunal, cuando el aviso los trae, se muestran igual aunque la propiedad
    # en sí no se haya podido resolver.
    cols_revision = [c for c in ("fuente", "id_fuente", "tribunal", "rol_causa", "comuna_propiedad",
                                  "direccion_tgr", "ubicacion_texto_crudo", "estado_busqueda_direccion",
                                  "motivo_exclusion_denominador", "rol_candidatos",
                                  "fecha_remate") if c in df_incompleto_todas_fuentes.columns]
    incompleto_aviso = df_incompleto_todas_fuentes[cols_revision]

    ruta = SALIDAS / "OPORTUNIDADES.xlsx"
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        # RESUMEN no pasa por renombrar_para_mostrar: es una tabla concepto/valor aparte,
        # no tiene columnas "avaluo_sii"/"fiscal_o_territorial" que renombrar.
        # Las demás hojas usan el formato "definitivo" de Álvaro (ordenar_columnas_alvaro):
        # sus 20 columnas siempre, más las 2 excepciones puntuales de cada hoja (ver
        # comentario de COLUMNAS_FORMATO_ALVARO más arriba).
        # OJO (30-11-2026, pedido explícito de Rodrigo y de Álvaro): "latitud"/
        # "longitud" quedaban calculadas pero NUNCA llegaban a verse en ningún
        # Excel - ordenar_columnas_alvaro() solo deja pasar las columnas de
        # COLUMNAS_FORMATO_ALVARO más las que se le pasen explícitas en
        # "extra", y ninguna de las dos listas las traía (ni siquiera en
        # TOP_CONSOLIDADO/TOP_NUEVO, pese al comentario de arriba). Ahora se
        # agregan a las 5 hojas pedidas: TOP_CONSOLIDADO, TOP_NUEVO (se
        # arregla el bug) y TGR/MACAL/AVISO completas (pedido nuevo).
        # CANDIDATAS, REVISAR e INCOMPLETO quedan igual que antes - no se
        # pidieron coordenadas ahí.
        hojas = [("TOP_CONSOLIDADO", renombrar_para_mostrar(ordenar_columnas_alvaro(
                      top, extra=["oportunidad_pct", "latitud", "longitud"]))),
                 ("TOP_NUEVO", renombrar_para_mostrar(ordenar_columnas_alvaro(
                      top_nuevo, extra=["oportunidad_pct", "latitud", "longitud"]))),
                 # CANDIDATAS mantiene oportunidad_pct aunque no sea una de las excepciones
                 # "de revisión humana" - reporte_acumulado.py vuelve a leer esta misma hoja
                 # y necesita esa columna para ordenar el reporte acumulado por oportunidad.
                 ("CANDIDATAS", renombrar_para_mostrar(ordenar_columnas_alvaro(cand, extra=["oportunidad_pct"]))),
                 ("SEGUNDOS_AVISOS", renombrar_para_mostrar(ordenar_columnas_alvaro(segundos_avisos))),
                 ("TERCEROS_AVISOS", renombrar_para_mostrar(ordenar_columnas_alvaro(terceros_avisos))),
                 ("REVISAR", renombrar_para_mostrar(ordenar_columnas_alvaro(rev, extra=["alertas", "motivo_no_elegible"]))),
                 ("TGR", renombrar_para_mostrar(ordenar_columnas_alvaro(todas_tgr, extra=["latitud", "longitud"]))),
                 ("MACAL", renombrar_para_mostrar(ordenar_columnas_alvaro(todas_macal, extra=["latitud", "longitud"]))),
                 ("AVISO", renombrar_para_mostrar(ordenar_columnas_alvaro(todas_aviso, extra=["latitud", "longitud"]))),
                 ("INCOMPLETO", incompleto_aviso),
                 ("RESUMEN", resumen)]
        for nombre, d in hojas:
            d.to_excel(w, sheet_name=nombre, index=False)
            dar_formato(w.sheets[nombre])

    # ---- PDF con ficha por propiedad (pedido de Rodrigo y Álvaro, 2026-10-20):
    # una ficha por página, estilo "informe de propiedad" (como el de avaluos.cl
    # que compartió Rodrigo), con mapa de ubicación. Se arma SOLO con lo nuevo
    # (top_nuevo), para no repetirle a Álvaro cada semana lo mismo. Si algo falla
    # (sin internet para el mapa, biblioteca faltante, etc.) el Excel de todas
    # formas se entrega igual - el PDF nunca debe tumbar la corrida completa. ----
    try:
        import generar_pdf
        generar_pdf.construir_pdf(top_nuevo, SALIDAS / "OPORTUNIDADES.pdf")
    except Exception as e:
        decir(f"  [PDF] no se pudo generar el PDF esta vez ({e}); el Excel se entrega igual.")

    return ruta


def dar_formato(ws):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    relleno = PatternFill("solid", fgColor="1F3864")
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = relleno
        celda.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"
    if ws.max_row > 1 and ws.max_column > 0:
        ws.auto_filter.ref = ws.dimensions
    dinero = {"tasacion", "avaluo_tgr", "avaluo_sii", "exento_sii", "valor_ref_pesos", "minimo_pesos",
              "margen_pesos", "garantia_pesos", "avaluo_roles_total", "valor_mercado_pesos",
              "margen_fiscal_pesos", "margen_mercado_pesos", "valor_mercado_estimado_m2_pesos",
              # nombre "bonito" de avaluo_sii al exportar (ver RENOMBRES_DISPLAY) - tiene que
              # seguir reconociéndose como columna de plata aunque cambie el título.
              "Avalúo fiscal"}
    anchos45 = {"direccion_final", "direccion_tgr", "direccion_sii", "tribunal", "mandante_acreedor", "valor",
                "concepto", "alertas", "razon_seleccion", "motivo_no_elegible", "url", "rol_candidatos"}
    for i, celda in enumerate(ws[1], start=1):
        nombre = str(celda.value or "")
        ws.column_dimensions[get_column_letter(i)].width = 45 if nombre in anchos45 else max(12, min(30, len(nombre) + 4))
        fmt = None
        if nombre in dinero:
            fmt = "#,##0"
        elif nombre == "fecha_remate":
            fmt = "yyyy-mm-dd"   # la hora ahora va en su propia columna "hora_remate"
        elif nombre in ("oportunidad_pct", "oportunidad_fiscal_pct", "oportunidad_mercado_pct",
                        "dif_avaluo_tgr_vs_sii_pct", "ratio_tasacion_avaluo_tgr"):
            fmt = "0.0"
        if fmt:
            for fila in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                fila[0].number_format = fmt


# ------------------------------------------------------------------------------
# 12. PROGRAMA PRINCIPAL
# ------------------------------------------------------------------------------
def guardar_log():
    try:
        SALIDAS.mkdir(exist_ok=True)
        (SALIDAS / "log_ultima_ejecucion.txt").write_text("\n".join(LOG), encoding="utf-8")
    except Exception:
        pass


def reunir_fuentes():
    """Barre las fuentes activadas. Devuelve (lista_de_tablas, estado_por_fuente,
    tabla_precio_mercado, archivos_avisos_nuevos)."""
    tablas, estado = [], {}
    SALIDAS.mkdir(exist_ok=True)
    sello = dt.datetime.now().strftime("%Y%m%d_%H%M")
    archivos_avisos_nuevos = set()

    if FUENTES.get("TGR"):
        decir("\n  [TGR] descargando remates EN VIVO...")
        ultimo_error_tgr = None
        exito_tgr = False
        for intento in range(1, TGR_MAXIMO_INTENTOS + 1):
            try:
                decir(f"    Intento {intento}/{TGR_MAXIMO_INTENTOS}...")
                payload = descargar_tgr()
                (SALIDAS / f"tgr_respuesta_{sello}.json").write_text(
                    json.dumps(payload, ensure_ascii=False), encoding="utf-8")
                t = construir_tabla_tgr(payload)
                if t.empty:
                    raise RuntimeError("La TGR respondió, pero sin ningún remate.")
                t["fuente"] = "TGR"
                t["id_fuente"] = t["cod_demanda"].astype(str)
                tablas.append(t)
                estado["TGR"] = f"OK ({len(t):,} registros, {dt.datetime.now():%H:%M})"
                decir(f"  [TGR] OK: {len(t):,} registros")
                exito_tgr = True
                break
            except Exception as e:
                ultimo_error_tgr = str(e)
                decir(f"    -> Falló: {ultimo_error_tgr}")
                if intento < TGR_MAXIMO_INTENTOS:
                    time.sleep(TGR_ESPERA_ENTRE_INTENTOS_SEG)
        if not exito_tgr:
            estado["TGR"] = f"FALLÓ tras {TGR_MAXIMO_INTENTOS} intentos: {ultimo_error_tgr}"
            decir(f"  [TGR] FALLÓ tras {TGR_MAXIMO_INTENTOS} intentos. El programa SIGUE con las demás fuentes.")
            if "TGR" in FUENTES_CRITICAS_ALERTA:
                alerta_fuerte(
                    f"La fuente CRITICA 'TGR' no pudo obtener datos hoy, tras {TGR_MAXIMO_INTENTOS} intentos.\n"
                    f"Motivo: {ultimo_error_tgr}\n"
                    f"El programa SIGUE funcionando con las demas fuentes (Macal, Avisos, Precio de Mercado),\n"
                    f"pero los resultados de hoy NO incluyen remates de la TGR.\n"
                    f"Revisa si el sitio de la TGR cambio o esta caido."
                )
            if "TGR" in FUENTES_OBLIGATORIAS:
                raise RuntimeError(ultimo_error_tgr)
    if FUENTES.get("MACAL"):
        decir("\n  [MACAL] barrido completo de macal.cl...")
        try:
            fichas, fallos = descargar_macal()
            t = tabla_macal(fichas)
            tablas.append(t)
            estado["MACAL"] = (f"OK ({len(t)} fichas leídas, {len(fallos)} con error, {dt.datetime.now():%H:%M})")
            if fallos:
                estado["MACAL (fichas con error)"] = "; ".join(u for u, _ in fallos[:20])
            decir(f"  [MACAL] OK: {len(t)} propiedades")
        except Exception as e:
            estado["MACAL"] = f"FALLÓ: {e}"
            decir(f"  [MACAL] FALLÓ (el programa sigue con las demás fuentes): {e}")
            if "MACAL" in FUENTES_OBLIGATORIAS:
                raise
    if FUENTES.get("AVISOS"):
        decir("\n  [AVISOS] leyendo resúmenes .docx...")
        try:
            rutas = buscar_docx_avisos()
            if not rutas:
                estado["AVISOS"] = f"SIN ARCHIVOS: deja los .docx en {BASE / AVISOS_CARPETA_NOMBRE}"
                decir(f"  [AVISOS] no hay .docx en {BASE / AVISOS_CARPETA_NOMBRE}")
            else:
                t = tabla_avisos(rutas, cache_ia_path=DATOS / "precio_mercado.db")
                tablas.append(t)
                estado["AVISOS"] = f"OK ({len(t)} avisos de {len(rutas)} archivo(s): " + ", ".join(p.name for p in rutas) + ")"
                decir(f"  [AVISOS] OK: {len(t)} avisos")
                _reportar_ia_avisos()
                if PRECIO_MERCADO_DISPONIBLE:
                    try:
                        archivos_avisos_nuevos = precio_mercado.registrar_avisos_procesados(DATOS, rutas)
                        if archivos_avisos_nuevos:
                            decir(f"  [AVISOS] archivo(s) NUEVO(s) esta semana (no en una corrida anterior): "
                                  + ", ".join(sorted(archivos_avisos_nuevos)))
                        else:
                            decir("  [AVISOS] ningún archivo nuevo esta semana (ya se usaron todos en una corrida "
                                  "anterior) - no se fuerza el top 3 de avisos.")
                    except Exception as e:
                        decir(f"  [AVISOS] no pude revisar si hay archivos nuevos ({e}); no se fuerza el top 3.")
        except Exception as e:
            estado["AVISOS"] = f"FALLÓ: {e}"
            decir(f"  [AVISOS] FALLÓ: {e}")
            if "AVISOS" in FUENTES_OBLIGATORIAS:
                raise

    tabla_precio_mercado = None
    if FUENTES.get("PRECIO_MERCADO"):
        decir("\n  [PRECIO_MERCADO] actualizando base propia de precios de mercado...")
        if not PRECIO_MERCADO_DISPONIBLE:
            estado["PRECIO_MERCADO"] = "NO DISPONIBLE: falta el archivo precio_mercado.py en esta carpeta"
            decir("  [PRECIO_MERCADO] no encontré 'precio_mercado.py' en la carpeta. Sigo sin precio de mercado "
                  "(se usará solo el avalúo fiscal del SII como referencia).")
        else:
            try:
                tabla_precio_mercado, estado_proveedores = precio_mercado.actualizar_precio_mercado(DATOS, decir=decir)
                estado.update(estado_proveedores)
                estado["PRECIO_MERCADO"] = f"OK ({len(tabla_precio_mercado)} combinaciones comuna/tipo con datos)"
            except Exception as e:
                estado["PRECIO_MERCADO"] = f"FALLÓ: {e}"
                decir(f"  [PRECIO_MERCADO] FALLÓ por completo (el programa sigue sin precio de mercado): {e}")
    return tablas, estado, tabla_precio_mercado, archivos_avisos_nuevos


def procesar(tablas, db_path, tabla_precio_mercado=None, aplicar_dedup=True):
    hay_catastro = db_path is not None
    df = pd.concat([t for t in tablas if t is not None and not t.empty], ignore_index=True, sort=False)
    df = resolver_avisos(df, db_path)
    df = resolver_roles_macal(df, db_path)
    df = resolver_roles_faltantes(df, db_path)
    if hay_catastro:
        df = cruzar_con_catastro(df, db_path)
    df = calcular(df, hay_catastro, tabla_precio_mercado, aplicar_dedup=aplicar_dedup)
    return df, hay_catastro


def principal():
    decir("=" * 70)
    decir(" REMATES EN CHILE: BARRIDO COMPLETO + OPORTUNIDADES (v2)")
    decir("=" * 70)
    decir("\nPaso 1 de 4: catastro nacional del SII")
    db_path = preparar_catastro()
    if db_path is None:
        decir("  No encontré el archivo del catastro (BRORGA...N_NAC_...).")
        decir(f"  Déjalo (o su .zip) en: {DATOS}")
        decir("  Sigo SIN catastro: no habrá avalúo SII ni ROL por dirección (las oportunidades quedarán 'no evaluables').")
    decir("\nPaso 2 de 4: barrido en vivo de las fuentes")
    tablas, estado, tabla_precio_mercado, archivos_avisos_nuevos = reunir_fuentes()
    if not tablas:
        raise RuntimeError("Ninguna fuente entregó datos.")
    decir("\nPaso 3 de 4: ROL, avalúo SII, mínimos, oportunidad y selección")
    df, hay_catastro = procesar(tablas, db_path, tabla_precio_mercado)
    df, faltantes = seleccionar_top_dual(df, archivos_avisos_nuevos=archivos_avisos_nuevos)
    for estado_c, n in df["cruce_estado"].value_counts().items():
        decir(f"    Cruce SII - {estado_c}: {n:,}")

    decir("\n  [PODER_JUDICIAL] consultando el estado de la causa de cada propiedad del TOP...")
    try:
        df = agregar_info_poder_judicial(df, decir=decir)
        estado["PODER_JUDICIAL"] = "OK"
    except Exception as e:
        estado["PODER_JUDICIAL"] = f"FALLÓ: {e}"
        decir(f"  [PODER_JUDICIAL] FALLÓ por completo (el programa sigue, solo sin esta info): {e}")

    decir("\nPaso 4 de 4: guardando archivos")
    ruta = exportar(df, db_path, hay_catastro, estado, faltantes)
    decir(f"\nLISTO. En el consolidado final (máx. {N_TOP_MAXIMO}): {int(df['EN_TOP'].sum())} propiedades | "
          f"elegibles fiscal: {int(df['ELEGIBLE_FISCAL'].sum())} | elegibles mercado: {int(df['ELEGIBLE_MERCADO'].sum())} "
          f"de {len(df):,} analizadas")
    for t in faltantes:
        decir(f"  AVISO: {t}")
    for f, e in estado.items():
        decir(f"  Fuente {f}: {e}")
    decir(f"  Archivos en: {SALIDAS}")
    decir(f"  Excel: {ruta.name}")
    guardar_log()


# ------------------------------------------------------------------------------
# 13. PRUEBAS SIN INTERNET  (python remates_v2.py --prueba)
# ------------------------------------------------------------------------------
FICHA_MACAL_PRUEBA = """<html><body><h1>Trinidad Ramírez 01010, Depto. 1207-C</h1>
<div>La Cisterna, Región RM</div><div>Precio mínimo</div><div>UF 450</div>
<ul><li>Tipo: Departamento</li><li>Superficie útil: 43 m²</li><li>Superficie total: 46 m²</li>
<li>Dormitorios: 3</li><li>Baños: 1</li><li>Estado de ocupación: DESOCUPADA</li>
<li>Rol avalúo: 3046-690</li><li>Plazo de pago: 30 días</li></ul>
<p>Vendedor: Banco BCI</p><p>Fecha de Subasta: 14-10-2026</p><p>Garantía Requerida: $4.000.000</p>
<script>var x = "ruido";</script></body></html>"""

AVISO_PRUEBA_1 = ("AVISO DE REMATE. El 2º Juzgado de Letras La Serena, ubicado en Rengifo Nº 240, rematará el 14 de "
                  "septiembre de 2026, a las 12:00 hrs., inmueble ubicado en La Serena, Pasaje El Sauco Nº 5.299, del "
                  "Loteo Altos de La Florida VI. Inscrito a fojas 4829 Nº 3439 del Registro de Propiedad del CBR de La "
                  "Serena del año 2016. Rol de avalúo Nº 3106-87, de La Serena. Mínimo para la subasta $83.952.908.- "
                  "Garantía: vale vista equivalente al 10% del mínimo, esto es $8.395.290. Demás condiciones autos "
                  "“BANCO X con PEREZ”, Rol C-434-2026, del tribunal citado. Subasta presencial en el tribunal.")
AVISO_PRUEBA_2 = ("Remate. Primer Juzgado Civil de Santiago, Huérfanos 1409, en causa Rol C-1283-2025, juicio ejecutivo, "
                  "se rematará por videoconferencia, mediante plataforma Zoom, el día 14 de septiembre de 2026, a las "
                  "13:40 horas, el departamento 803 del piso 8, con acceso por calle David Arellano Nº 1810, comuna de "
                  "Independencia, y la bodega Nº 12. Mínimo para las posturas UF 3.200,50. Segundo remate. Garantía 10% "
                  "del mínimo.")


def prueba():
    fallas = []

    def comprobar(nombre, condicion):
        decir(f"  [{'OK ' if condicion else 'FALLA'}] {nombre}")
        if not condicion:
            fallas.append(nombre)

    decir("PRUEBAS DE LÓGICA (no usan internet)")
    comprobar("ROL con formato", parsear_rol_formato("LEBU-00454-009") == ("LEBU", 454, 9))
    comprobar("ROL con guion en la comuna", parsear_rol_formato("LLAY-LLAY-00010-002") == ("LLAY-LLAY", 10, 2))
    comprobar("ROL compuesto (depto/unidad) usa manzana/predio reales, no los últimos 2 números",
              parsear_rol_formato("LEBU-00454-009-003") == ("LEBU", 454, 9))
    comprobar("ROL compuesto con comuna con guion + unidad",
              parsear_rol_formato("LLAY-LLAY-00010-002-015") == ("LLAY-LLAY", 10, 2))
    comprobar("ROL de 11 dígitos", parsear_rol_11("19900454009") == ("199", 454, 9))
    comprobar("Tesorería 188 es Concepción (SII 08201)", TES2SII.get("188") == "08201")
    comprobar("347 comunas cargadas", len(COMUNAS) == 347)
    comprobar("Número chileno 83.952.908.-", a_numero_chileno("83.952.908.-") == 83952908)
    comprobar("Número chileno 7.785,48", a_numero_chileno("7.785,48") == 7785.48)
    comprobar("Zona: Concepción 08201 -> PROV:082", "PROV:082" in zona_de("08201")[2])
    comprobar("Zona: San Fernando 06201 -> Provincia de Colchagua (no el texto feo 'Provincia (código...)')",
              zona_de("06201")[1] == "Provincia de Colchagua")
    _sin_provincia = sorted({c[:3] for c, _, _ in COMUNAS if zona_de(c)[1].startswith("Provincia (código")})
    comprobar(f"TODAS las comunas tienen su provincia real (ninguna cae en el texto feo "
              f"'Provincia (código...)'); faltan: {_sin_provincia}", not _sin_provincia)
    comprobar("Zona: Providencia (15xxx) es Región Metropolitana", "REG:RM" in zona_de("15108")[2])
    comprobar("Zona: Viña del Mar es REG:05", "REG:05" in zona_de("05109")[2])
    comprobar("Modalidad REMOTO", modalidad_desde_texto("Subasta por plataforma Zoom ID 99") == "REMOTO")
    comprobar("Modalidad PRESENCIAL", modalidad_desde_texto("se hará de forma presencial en el tribunal") == "PRESENCIAL")

    # --- Avisos ---
    a1 = parsear_aviso(AVISO_PRUEBA_1, (14, 9))
    comprobar("Aviso: mínimo REAL $83.952.908 (no la garantía $8.395.290)",
              a1["minimo_valor"] == 83952908 and a1["minimo_unidad"] == "CLP")
    comprobar("Aviso: rol de avalúo 3106-87", a1["roles"] == [(3106, 87)])
    comprobar("Aviso: rol de causa C-434-2026", a1["rol_causa"] == "C-434-2026")
    comprobar("Aviso: fecha y hora 2026-09-14 12:00", a1["fecha_remate"] == dt.datetime(2026, 9, 14, 12, 0))
    comprobar("Aviso: fojas 4829 número 3439 año 2016 CBR LA SERENA",
              (a1["fojas"], a1["fojas_numero"], a1["fojas_anio"], a1["cbr"]) == (4829, 3439, 2016, "LA SERENA"))
    comprobar("Aviso: juzgado leído", a1["tribunal"] and "Juzgado de Letras La Serena" in a1["tribunal"])
    comprobar("Aviso: modalidad PRESENCIAL", a1["modalidad"] == "PRESENCIAL")
    comprobar("Aviso: comuna La Serena detectada", a1["candidatos"] and a1["candidatos"][0][0] == NOMBRE2SII["LA SERENA"])
    d1 = extraer_direccion_texto(AVISO_PRUEBA_1)
    # OJO (19-11-2026): se compara solo nombre/numero/unidad, no el diccionario
    # completo - desde esta fecha extraer_direccion_texto() también devuelve
    # "cola_cerca_direccion" (ver RE_COMUNA_SUELTA_CERCA), que no es lo que esta
    # prueba puntual quiere verificar.
    comprobar("Aviso: dirección de la PROPIEDAD (El Sauco 5299), no la del tribunal (Rengifo)",
              d1 and d1["nombre"] == "EL SAUCO" and d1["numero"] == 5299 and d1["unidad"] is None)
    a2 = parsear_aviso(AVISO_PRUEBA_2, (14, 9))
    comprobar("Aviso 2: mínimo en UF 3200,50", a2["minimo_valor"] == 3200.5 and a2["minimo_unidad"] == "UF")
    comprobar("Aviso 2: remoto, juicio ejecutivo, segundo remate",
              a2["modalidad"] == "REMOTO" and a2["tipo_juicio"] == "CIVIL - EJECUTIVO" and a2["n_remate"] == 2)
    comprobar("Aviso 2: alerta de varias unidades", "VARIAS_UNIDADES" in a2["alertas_aviso"])
    comprobar("Aviso 2: comuna = Independencia (no la del tribunal)",
              a2["candidatos"] and a2["candidatos"][0][0] == NOMBRE2SII["INDEPENDENCIA"])
    comprobar("Aviso partición detectado",
              extraer_tipo_juicio("ante el juez partidor se rematará") == "PARTICIONAL")
    comprobar("Un rol de causa sin letra no se confunde con rol de avalúo", extraer_roles("ROL 2583-2023 DEL JUZGADO") == [])

    # Caso real (13-11-2026, mismo bulto "SIN COINCIDENCIA" - pedido de Rodrigo de revisar si
    # la comuna mal asignada es un problema real): el SII reparte Santiago en 3 códigos
    # propios (13101 Santiago, 13134 Santiago Oeste, 13135 Santiago Sur) - NO son comunas
    # distintas, son subdivisiones catastrales de la MISMA comuna. Verificado contra el
    # catastro real completo: "Cueto 1207, comuna de Santiago" está archivado en el SII bajo
    # 13134, no bajo 13101 - antes del arreglo quedaba "SIN COINCIDENCIA" aunque el aviso
    # decía la comuna real correctamente.
    cands_santiago = candidatos_comuna(normalizar(
        "Se rematará el departamento ubicado en calle Cueto número mil doscientos siete, "
        "Comuna de Santiago, Región Metropolitana."))
    comprobar("'Comuna de Santiago' agrega también los sub-códigos SII Santiago Oeste y Santiago Sur como respaldo",
              [c for c, _ in cands_santiago] == ["13101", "13134", "13135"])
    cands_otra_comuna = candidatos_comuna(normalizar(
        "Se rematará el departamento ubicado en calle Pedro de Valdivia número 100, "
        "Comuna de Providencia, Región Metropolitana."))
    comprobar("Una comuna que NO es Santiago no agrega los sub-códigos de Santiago",
              "13134" not in [c for c, _ in cands_otra_comuna] and "13135" not in [c for c, _ in cands_otra_comuna])

    # Casos reales (13-11-2026, revisión a fondo de "SIN COINCIDENCIA" con el catastro real
    # completo, pedido explícito de Rodrigo): el catastro SII a veces junta las iniciales de
    # dos o tres nombres de pila en un solo token pegado, en vez de poner una letra sola por
    # palabra (ya cubierto). "JOSE MIGUEL CARRERA" (como lo escribe el aviso) aparece en el
    # catastro real como "JM CARRERA"; "JOSE PEDRO ALESSANDRI" aparece como "JP ALESSANDRI".
    comprobar("Iniciales combinadas de 2 nombres de pila: 'JM CARRERA' = 'JOSE MIGUEL CARRERA'",
              nombres_compatibles("JM CARRERA", "JOSE MIGUEL CARRERA"))
    comprobar("Iniciales combinadas de 2 nombres de pila: 'JP ALESSANDRI' = 'JOSE PEDRO ALESSANDRI'",
              nombres_compatibles("JP ALESSANDRI", "JOSE PEDRO ALESSANDRI"))
    comprobar("'SAN' no se confunde con iniciales combinadas (es una palabra real, no 3 iniciales)",
              not nombres_compatibles("SAN CARLOS", "SEBASTIAN ANTONIO NUNEZ CARLOS"))
    comprobar("Dos calles realmente distintas (coincidencia de una sola palabra) siguen sin calzar",
              not nombres_compatibles("CORONEL SOUPER", "CORONEL GODOY"))
    # Caso real (12-11-2026, hallado al revisar "Inglaterra 1144" en SIN COINCIDENCIA):
    # "Publicación Martillero" con varios inmuebles en un mismo aviso identifica cada
    # rol con la palabra del tipo de unidad en el medio - antes esto no calzaba y
    # extraer_roles() no encontraba NINGÚN rol en todo el aviso.
    comprobar("Rol de Avalúo con la palabra del tipo de unidad en el medio (Departamento/Bodega) sí se lee",
              extraer_roles(normalizar("Rol de Avalúo Departamento: 2152-233 Independencia, Rol de Avalúo "
                                        "Bodega: 2152-309 Independencia.")) == [(2152, 233), (2152, 309)])

    # Caso real completo (13-11-2026, pedido explícito de Rodrigo: "si son tres
    # remates, entonces son tres publicaciones distintas") - mismo aviso "Inglaterra
    # 1144", esta vez probando que se separa en 3 inmuebles distintos y que cada uno
    # recupera SU PROPIA dirección y SU PROPIO rol (antes, todo el aviso completo
    # colapsaba en una sola fila con solo los datos del primer inmueble).
    AVISO_MULTI_INMUEBLE_PRUEBA = (
        "Publicación Martillero. Fecha del Remate: 19/11/2026 12:00. Tipo Procedimiento: "
        "Liquidación voluntaria simplificada. Rol Causa: C-925-2026. Tribunal: 1º Juzgado de "
        "Letras de San Fernando. Deudor: ROMINA ALEJANDRA ZAPATA PÉREZ. Deudor Rut: 16022923-3. "
        "Liquidador: MARÍA FERNANDA CROSS LUCERO. Dirección del Remate Región: Región "
        "Metropolitana. Comuna: QUILICURA Dirección: Av. Américo Vespucio 1560, Quilicura 100% "
        "ONLINE. Detalle: Se rematan LOS SIGUIENTES INMUEBES: 1.- Departamento A-2918, ubicado en "
        "Coronel Souper 4060, comuna de Estación Central, inscrito a fojas 47862 Nº 68792 del "
        "Registro de Propiedad del año 2017 del Conservador de Bienes Raíces de Santiago. Rol de "
        "Avalúo: 693-531 Estación Central. MÍNIMO $55.000.000. 2.- Departamento 1708 del piso 17 "
        "del Edificio A, y bodega B 23 Edificio A, ubicados en Inglaterra 1144, comuna de "
        "Independencia, inscritos a fojas 32575 Nº 46875 del Registro de Propiedad del año 2017 "
        "del Conservador de Bienes Raíces de Santiago. Rol de Avalúo Departamento: 2152-233 "
        "Independencia, Rol de Avalúo Bodega: 2152-309 Independencia. MÍNIMO $50.500.000. 3.- "
        "Departamento 1613, ubicado en Santa Petronila 38, comuna de Estación Central, inscrito a "
        "fojas 25302 Nº 36538 del Registro de Propiedad del año 2019 del Conservador de Bienes "
        "Raíces de Santiago. Rol de Avalúo: 7041-321 Estación Central. MÍNIMO $27.000.000. Valor "
        "Mínimo (pesos): $132.500.000. Comisión: 2,00%."
    )
    piezas_multi = dividir_aviso_multi_inmueble(AVISO_MULTI_INMUEBLE_PRUEBA)
    comprobar("Aviso con 3 remates numerados se separa en 3 textos", len(piezas_multi) == 3)
    roles_multi = [extraer_roles(normalizar(p)) for p in piezas_multi]
    comprobar("Inmueble 1 (Coronel Souper) recupera solo su propio rol",
              roles_multi[0] == [(693, 531)])
    comprobar("Inmueble 2 (Inglaterra 1144) recupera sus 2 propios roles (depto y bodega), sin mezclar con los otros 2",
              roles_multi[1] == [(2152, 233), (2152, 309)])
    comprobar("Inmueble 3 (Santa Petronila) recupera solo su propio rol",
              roles_multi[2] == [(7041, 321)])
    dir_multi = [extraer_direccion_texto(p) for p in piezas_multi]
    comprobar("Inmueble 1 recupera su propia dirección (Coronel Souper), no la del liquidador",
              dir_multi[0] is not None and "SOUPER" in dir_multi[0]["nombre"] and dir_multi[0]["numero"] == 4060)
    comprobar("Inmueble 2 recupera su propia dirección (Inglaterra 1144), no la del inmueble 1 ni la del liquidador",
              dir_multi[1] is not None and "INGLATERRA" in dir_multi[1]["nombre"] and dir_multi[1]["numero"] == 1144)
    comprobar("Inmueble 3 recupera su propia dirección (Santa Petronila), no la de los otros 2",
              dir_multi[2] is not None and "PETRONILA" in dir_multi[2]["nombre"] and dir_multi[2]["numero"] == 38)
    comprobar("Aviso normal (un solo inmueble, sin numeración 1.-/2.-/3.-) no se separa",
              dividir_aviso_multi_inmueble(AVISO_PRUEBA_1) == [AVISO_PRUEBA_1])
    comprobar("Un '1.-' suelto sin seguir con '2.-' Departamento/Casa/etc. no gatilla una separación falsa",
              dividir_aviso_multi_inmueble("Conforme al artículo 1.- Las partes acuerdan lo siguiente, "
                                            "se rematará el inmueble ubicado en Calle Falsa 123.") ==
              ["Conforme al artículo 1.- Las partes acuerdan lo siguiente, se rematará el inmueble "
               "ubicado en Calle Falsa 123."])

    # OJO (19-11-2026, pedido de Rodrigo: extensión a otros 4 formatos de lista vistos
    # en los datos reales, ver OJOs junto a cada regex arriba). Pruebas con textos
    # basados directamente en los avisos reales encontrados en la auditoría.
    AVISO_LETRA_PRUEBA = (
        "1º Juzgado de Letras de Linares, Rol Nº C-369-2023, rematará presencialmente, "
        "el día 28 de octubre de 2026, separadamente, los siguientes inmuebles: "
        "a) Lote 10-C, resultante de la subdivisión del Lote 10, comuna de Linares. "
        "Rol de avalúo Nº 563-829, comuna de Linares. Mínimo para la subasta: $14.032.528; "
        "b) Lote 10-K, de los en que se subdividió el resto del Lote 10, comuna de Linares. "
        "Rol de avalúo Nº 8013-8, comuna de Linares. Mínimo para la subasta: $20.314.075."
    )
    piezas_letra = dividir_aviso_multi_inmueble(AVISO_LETRA_PRUEBA)
    comprobar("Aviso con 2 inmuebles en formato 'a) ... b) ...' se separa en 2 textos",
              len(piezas_letra) == 2)
    comprobar("Inmueble a (Lote 10-C) recupera solo su propio rol",
              extraer_roles(normalizar(piezas_letra[0])) == [(563, 829)])
    comprobar("Inmueble b (Lote 10-K) recupera solo su propio rol, sin mezclar con el a)",
              extraer_roles(normalizar(piezas_letra[1])) == [(8013, 8)])

    AVISO_PARENTESIS_PRUEBA = (
        "Juez árbitro partidor, Rol Nº C-4079-2023, rematará presencialmente el 27 de "
        "octubre de 2026, inmuebles: 1) Casa José Tomás Ramos Nº 254, Valparaíso, rol "
        "2158-3, mínimo 5.937,07 UF; 2) 33,33% casa Santa Elena Nº 332, Valparaíso, rol "
        "5073-4, mínimo 2.183,21 UF; 3) Casa Yerbas Buenas Nº 580, Valparaíso, rol "
        "4019-43, mínimo 1.946,60 UF."
    )
    piezas_parentesis = dividir_aviso_multi_inmueble(AVISO_PARENTESIS_PRUEBA)
    comprobar("Aviso con 3 inmuebles en formato '1) ... 2) ... 3) ...' se separa en 3 textos",
              len(piezas_parentesis) == 3)
    comprobar("Inmueble 2) (33,33% casa Santa Elena, con texto intercalado antes de 'casa') "
              "recupera solo su propio rol",
              extraer_roles(normalizar(piezas_parentesis[1])) == [(5073, 4)])
    comprobar("Inmueble 3) recupera solo su propio rol, sin mezclar con los otros 2",
              extraer_roles(normalizar(piezas_parentesis[2])) == [(4019, 43)])

    AVISO_VINETA_PRUEBA = (
        "Liquidación forzosa. Rol Causa: C-22181-2024. Detalle: Los inmuebles se rematarán "
        "agrupados: LOTE A — OFICINAS HUECHURABA • Oficina Nº 601 del sexto piso, Huechuraba, "
        "inscrita a fojas 77440. Rol de avalúo Nº 6058-48. • Oficina Nº 602 del sexto piso, "
        "inscrita a fojas 77441. Rol de avalúo Nº 6058-49."
    )
    piezas_vineta = dividir_aviso_multi_inmueble(AVISO_VINETA_PRUEBA)
    comprobar("Aviso con 2 inmuebles en formato con viñetas '•' se separa en 2 textos",
              len(piezas_vineta) == 2)
    comprobar("Oficina 601 recupera solo su propio rol",
              extraer_roles(normalizar(piezas_vineta[0])) == [(6058, 48)])
    comprobar("Oficina 602 recupera solo su propio rol, sin mezclar con la 601",
              extraer_roles(normalizar(piezas_vineta[1])) == [(6058, 49)])

    comprobar("Letras 'a)'/'b)' usadas en un contexto legal genérico, sin palabra de tipo de "
              "inmueble cerca, no gatillan una separación falsa",
              dividir_aviso_multi_inmueble(
                  "Según lo dispuesto en los incisos a) y b) del artículo 491, se procederá "
                  "conforme a derecho, rematándose el inmueble ubicado en Calle Falsa 123.") ==
              ["Según lo dispuesto en los incisos a) y b) del artículo 491, se procederá "
               "conforme a derecho, rematándose el inmueble ubicado en Calle Falsa 123."])
    comprobar("Letras en MAYÚSCULA 'A.-'/'B.-' (caso real: depto + bodega 'conjuntamente', "
              "mismo remate) no gatillan una separación falsa - solo cuentan las minúsculas",
              dividir_aviso_multi_inmueble(
                  "Remátese el 3 de diciembre 2026, mediante video conferencia, conjuntamente: "
                  "A.- Departamento 210 del piso 2, inscrito a fojas 84129. B.- Bodega 113 del "
                  "primer subterráneo, inscrito a fojas 84129, Nº 122842, Mínimo posturas: 2.655 UF.") ==
              ["Remátese el 3 de diciembre 2026, mediante video conferencia, conjuntamente: "
               "A.- Departamento 210 del piso 2, inscrito a fojas 84129. B.- Bodega 113 del "
               "primer subterráneo, inscrito a fojas 84129, Nº 122842, Mínimo posturas: 2.655 UF."])
    comprobar("Un inmueble 'resultante de la fusión' de 2 títulos antiguos listados con "
              "'a)'/'b)' no se separa - es un solo lote hoy, no dos remates",
              dividir_aviso_multi_inmueble(
                  "Remate del inmueble ubicado en Avenida El Sauce Nº 2063, que es resultante "
                  "de la fusión de los siguientes inmuebles: a) inmueble rural, ubicado en "
                  "Avenida El Sauce Nº 2063; y b) inmueble denominado Pasaje Los Pinos Nº 1540, "
                  "Rol de Avalúo Nº 918-687 de Coquimbo.") ==
              ["Remate del inmueble ubicado en Avenida El Sauce Nº 2063, que es resultante "
               "de la fusión de los siguientes inmuebles: a) inmueble rural, ubicado en "
               "Avenida El Sauce Nº 2063; y b) inmueble denominado Pasaje Los Pinos Nº 1540, "
               "Rol de Avalúo Nº 918-687 de Coquimbo."])
    comprobar("'Se rematarán como un todo' con lista numerada '1.-'/'2.-' no se separa - son "
              "varios lotes vendidos como una sola unidad, no remates distintos",
              dividir_aviso_multi_inmueble(
                  "Se rematarán los siguientes inmuebles como un todo: 1.- Lote M-1, rol de "
                  "avalúo 100-1. 2.- Lote F-1, rol de avalúo 100-2.") ==
              ["Se rematarán los siguientes inmuebles como un todo: 1.- Lote M-1, rol de "
               "avalúo 100-1. 2.- Lote F-1, rol de avalúo 100-2."])

    comprobar("Cabecera de fecha", cabecera_fecha("14 DE SEPTIEMBRE") == (14, 9))

    # --- Macal ---
    f = parsear_ficha_macal(FICHA_MACAL_PRUEBA, "/venta/departamento/la-cisterna/trinidad-ramirez-01010/P3170-1")
    comprobar("Macal: precio UF 450", (f["minimo_valor"], f["minimo_unidad"]) == (450, "UF"))
    comprobar("Macal: ROL 3046-690", f["roles"] == [(3046, 690)])
    comprobar("Macal: comuna y fecha", f["comuna_texto"] == "La Cisterna" and f["fecha_remate"] == dt.datetime(2026, 10, 14))
    comprobar("Macal: ocupación, superficie, garantía",
              f["ocupacion"] == "DESOCUPADA" and f["superficie_util_m2"] == 43 and f["garantia_pesos"] == 4000000)
    comprobar("Macal: links del listado",
              macal_links_desde_html('<a href="/venta/casa/x/y/P1-1">a</a><a href="/venta/casa/x/y/P1-1">b</a>'
                                     '<a href="/venta/depto/z/w/P22-3">c</a>') ==
              ["/venta/casa/x/y/P1-1", "/venta/depto/z/w/P22-3"])
    tm = tabla_macal([f])
    comprobar("Macal: comuna SII 16110 (La Cisterna)", tm.loc[0, "comuna_sii"] == "16110")
    comprobar("Macal: el vendedor va en 'mandante_acreedor', NO en 'tribunal' "
              "(Álvaro: \"Estos son mandantes o acreedores, no Tribunal\")",
              tm.loc[0, "mandante_acreedor"] == f.get("vendedor") and "tribunal" not in tm.columns)

    # Auditoría 2026-10-09 (pedido de Álvaro: nunca debe usarse un rol distinto al que
    # corresponde a la propiedad): ficha de Macal con DOS roles - uno es el de la calle
    # publicada, el otro es de otra propiedad cualquiera. Antes se usaba a ciegas el
    # PRIMERO de la lista (en este caso, el rol EQUIVOCADO); ahora debe verificar cuál
    # calza con la dirección y usar ESE, no el primero.
    ficha_doble_rol = dict(f)
    ficha_doble_rol["roles"] = [(9999, 1), (3046, 690)]  # el correcto (3046,690) va SEGUNDO
    tm_doble = tabla_macal([ficha_doble_rol])
    comprobar("Macal con 2 roles: ANTES de verificar, toma el primero (puede ser el malo)",
              tm_doble.loc[0, "manzana"] == 9999 and tm_doble.loc[0, "predio"] == 1)
    _tmp_db = Path(tempfile.mkdtemp()) / "catastro_prueba.db"
    _con = sqlite3.connect(_tmp_db)
    _con.execute("CREATE TABLE predios(comuna TEXT, manzana INTEGER, predio INTEGER, direccion TEXT, "
                 "avaluo INTEGER, exento INTEGER, destino TEXT, tipo TEXT, fuente TEXT)")
    _con.execute("INSERT INTO predios VALUES ('16110', 9999, 1, 'OTRA CALLE CUALQUIERA 500', 50000000, 0, 'H', 'U', 'N')")
    _con.execute("INSERT INTO predios VALUES ('16110', 3046, 690, 'TRINIDAD RAMIREZ 1010', 30000000, 0, 'H', 'U', 'N')")
    _con.commit()
    _con.close()
    tm_verificado = resolver_roles_macal(tabla_macal([ficha_doble_rol]), _tmp_db)
    comprobar("Macal con 2 roles: DESPUÉS de verificar, usa el que calza con la dirección "
              "(3046-690, no el primero de la lista)",
              tm_verificado.loc[0, "manzana"] == 3046 and tm_verificado.loc[0, "predio"] == 690)
    comprobar("Macal con 2 roles verificado: rol_origen lo deja registrado",
              tm_verificado.loc[0, "rol_origen"] == "INFORMADO POR LA FUENTE (macal, verificado por dirección)")

    # Caso sin forma de verificar (ninguno de los 2 roles calza con la dirección publicada):
    # NO debe adivinar - debe quedar marcado para revisar a mano, nunca usar el primero sin más.
    ficha_sin_calce = dict(f)
    ficha_sin_calce["roles"] = [(9999, 1), (8888, 2)]
    _con = sqlite3.connect(_tmp_db)
    _con.execute("INSERT INTO predios VALUES ('16110', 8888, 2, 'OTRA CALLE MAS 700', 40000000, 0, 'H', 'U', 'N')")
    _con.commit()
    _con.close()
    tm_sin_calce = resolver_roles_macal(tabla_macal([ficha_sin_calce]), _tmp_db)
    comprobar("Macal con 2 roles, NINGUNO calza con la dirección: no adivina, queda para revisar a mano",
              tm_sin_calce.loc[0, "rol_origen"] == "MACAL CON VARIOS ROLES SIN UNO CLARO (revisar a mano)")

    # --- Oportunidad y selección (datos sintéticos, UF simulada) ---
    global valor_uf
    original_uf = valor_uf
    valor_uf = lambda fecha: (40000.0, "EXACTA")
    try:
        base = []
        hoy = dt.datetime.now() + dt.timedelta(days=10)
        zonas_cod = {"con": "08201", "rm": "13101", "val": "05101", "otra": "04101"}
        k = 0
        for z, cod in zonas_cod.items():
            for j in range(5):
                k += 1
                base.append({"fuente": "MACAL", "id_fuente": f"T{k}", "fecha_remate": hoy, "comuna_sii": cod,
                             "manzana": 100 + k, "predio": 1, "comuna_estado": "OK",
                             "minimo_valor": 1000.0 + 100 * j, "minimo_unidad": "UF",
                             "avaluo_sii": 80_000_000 * (1 + 0.1 * k) + 0, "cruce_estado": "OK",
                             "destino_sii": "H", "fuente_sii": "N", "tipo_sii": "U", "n_roles": 1,
                             "n_roles_encontrados": 1, "direccion_sii": "CALLE X 1", "direccion_tgr": None,
                             "alertas_fuente": ""})
        # una con derechos parciales (no debe entrar), una muy cara (oportunidad negativa)
        base[0]["alertas_fuente"] = "DERECHOS_PARCIALES_O_CUOTA"
        base[0]["avaluo_sii"] = 9e9
        base[1]["minimo_valor"] = 9000.0
        t = pd.DataFrame(base)
        t["avaluo_roles_total"] = None
        r = calcular(t, True)
        comprobar("Conversión UF -> pesos (1200 UF x 40000)", abs(r.loc[r["id_fuente"] == "T3", "minimo_pesos"].iloc[0] - 48_000_000) < 1)
        comprobar("Derechos parciales no es elegible", not r.loc[r["id_fuente"] == "T1", "ELEGIBLE"].iloc[0])
        # Pedido de Álvaro (llamada 09-11-2026): ya NO se exige un % de oportunidad
        # mínimo - antes esta quedaba fuera por ser "muy cara" (oportunidad negativa);
        # ahora debe seguir siendo elegible igual (el dato queda visible para decidir
        # a mano, no se descarta solo).
        comprobar("Mínimo caro (oportunidad negativa) SÍ es elegible (ya no se exige % mínimo)",
                  r.loc[r["id_fuente"] == "T2", "ELEGIBLE"].iloc[0])
        r2, falt = seleccionar_top(r, n_top=8, cupos={"PROV:082": 2, "REG:RM": 2, "REG:05": 2})
        top = r2[r2["EN_TOP"]]
        comprobar("El top tiene 8 propiedades", len(top) == 8)
        cuenta = lambda z: int(top["zonas"].map(lambda s: z in s).sum())
        comprobar("Cupo Concepción >= 2", cuenta("PROV:082") >= 2)
        comprobar("Cupo RM >= 2", cuenta("REG:RM") >= 2)
        comprobar("Cupo Valparaíso >= 2", cuenta("REG:05") >= 2)
        comprobar("Cada elegida tiene razón de selección", top["razon_seleccion"].notna().all())

        # --- Doble ranking (avalúo fiscal vs. precio de mercado), con cupos chicos para la prueba ---
        r_dual = r.copy()
        # a la mitad de las propiedades les damos un valor de mercado (más alto que el avalúo,
        # para que destaquen en el Ranking B); a la otra mitad las dejamos solo con avalúo fiscal.
        r_dual["valor_mercado_pesos"] = pd.NA
        con_mercado = r_dual.index[::2]
        r_dual.loc[con_mercado, "valor_mercado_pesos"] = r_dual.loc[con_mercado, "avaluo_sii"] * 3
        r_dual["valor_mercado_estimado_m2_pesos"] = pd.NA
        r_dual["margen_mercado_pesos"] = r_dual["valor_mercado_pesos"] - r_dual["minimo_pesos"]
        r_dual["oportunidad_mercado_pct"] = (r_dual["valor_mercado_pesos"] / r_dual["minimo_pesos"] - 1) * 100
        r_dual.loc[r_dual["valor_mercado_pesos"].isna(), ["oportunidad_mercado_pct", "margen_mercado_pesos"]] = None
        r_dual["ELEGIBLE_MERCADO"] = r_dual["ELEGIBLE"] & r_dual["valor_mercado_pesos"].notna()
        r_dual["ELEGIBLE_FISCAL"] = r_dual["ELEGIBLE"]

        r3, falt3 = seleccionar_top_dual(r_dual, n_fiscal=4, n_mercado=4, n_comodin=2,
                                          cupos={"PROV:082": 1, "REG:RM": 1, "REG:05": 1})
        top3 = r3[r3["EN_TOP"]]
        comprobar("Doble ranking: no pasa del máximo (4+4+2=10)", len(top3) <= 10)
        comprobar("Doble ranking: hay seleccionadas por mercado",
                  top3["razon_seleccion"].str.startswith("OPORTUNIDAD VS. MERCADO", na=False).any())
        comprobar("Doble ranking: hay seleccionadas por avalúo fiscal",
                  top3["razon_seleccion"].str.startswith("OPORTUNIDAD VS. AVALUO FISCAL", na=False).any())
        comprobar("Doble ranking: ninguna propiedad se repite", not top3.index.duplicated().any())

        # ahora simulamos que CASI no hay datos de mercado (solo 1 propiedad) -> el Ranking A debe
        # recibir los cupos que le sobraron al Ranking B ("préstamo" de cupos)
        r_pocos = r_dual.copy()
        r_pocos.loc[r_pocos.index[1:], "ELEGIBLE_MERCADO"] = False
        r4, falt4 = seleccionar_top_dual(r_pocos, n_fiscal=4, n_mercado=4, n_comodin=2,
                                          cupos={"PROV:082": 1, "REG:RM": 1, "REG:05": 1})
        top4 = r4[r4["EN_TOP"]]
        n_fiscal_real = int(top4["razon_seleccion"].str.startswith("OPORTUNIDAD VS. AVALUO FISCAL", na=False).sum())
        comprobar("Doble ranking: si el de mercado está corto, el fiscal recibe los cupos prestados",
                  n_fiscal_real > 4)
        comprobar("Doble ranking: queda registrado el préstamo de cupos en los avisos",
                  any("prestaron" in t for t in falt4))

        global SALIDAS
        salidas_original = SALIDAS
        SALIDAS = Path(tempfile.mkdtemp())
        try:
            ruta = exportar(r2, None, True, {"PRUEBA": "OK"}, falt)
            import openpyxl
            hojas = openpyxl.load_workbook(ruta).sheetnames
            # Pedido de Álvaro (llamada 09-11-2026): "TODAS" se reemplaza por 3 hojas
            # independientes por fuente (TGR/MACAL/AVISO) y el set de columnas pasa al
            # formato reducido de su planilla ("ordenar_columnas_alvaro").
            # OJO (20-11-2026, pedido de Rodrigo): REVISAR_SIN_DATO_SUFICIENTE se
            # reemplaza por INCOMPLETO (mismo lugar en la lista) - ver OJO en exportar()
            # junto a "incompleto_aviso" para el porqué completo del cambio.
            comprobar("Excel con las 11 hojas esperadas (TODAS segmentada en TGR/MACAL/AVISO, + "
                      "INCOMPLETO para Álvaro)",
                      hojas == ["TOP_CONSOLIDADO", "TOP_NUEVO", "CANDIDATAS", "SEGUNDOS_AVISOS",
                                "TERCEROS_AVISOS", "REVISAR", "TGR", "MACAL", "AVISO",
                                "INCOMPLETO", "RESUMEN"])
            wb_chequeo = openpyxl.load_workbook(ruta)
            encabezados_top = [c.value for c in wb_chequeo["TOP_CONSOLIDADO"][1]]
            # El fixture sintético de esta prueba (solo MACAL, sin catastro real cargado) no
            # llena TODAS las 20 columnas de Álvaro (p. ej. no hay "comuna_propiedad" ni
            # "tribunal" en este caso particular) - así que la prueba no exige las 20 exactas,
            # solo que: (a) las que SÍ vinieron respeten el orden de Álvaro, (b) termine en
            # "oportunidad_pct" (la excepción de esta hoja) y (c) no haya colado ninguna
            # columna interna de diagnóstico que Álvaro pidió sacar.
            columnas_internas_que_no_deben_aparecer = {
                "confianza", "confianza_mercado_m2", "alertas", "alertas_fuente", "razon_seleccion",
                "nivel_mercado_m2", "n_publicaciones_mercado_m2", "motivo_no_elegible", "url",
                "region", "destino_desc", "dormitorios", "banos", "fojas", "cbr", "n_remate",
                "tipo_minimo", "oportunidad_fiscal_pct", "oportunidad_mercado_pct",
                "fecha_primera_publicacion", "nuevo_hoy",
            }
            comprobar("TOP_CONSOLIDADO: respeta el orden de columnas de Álvaro",
                      encabezados_top == [c for c in (["fuente", "rol_completo", "direccion_final",
                                                        "comuna_propiedad", "tipo_propiedad", "CONST.m2",
                                                        "Terreno m2", "AÑO CONST.", "fecha_remate", "hora",
                                                        "modalidad", "tribunal", "rol_causa", "tipo_juicio",
                                                        "demandado_propietario",
                                                        "Fiscal / Territorial", "minimo_pesos", "Avalúo fiscal",
                                                        "valor_ref_pesos", "margen_pesos", "garantia_pesos"])
                                          if c in encabezados_top] + ["oportunidad_pct"])
            comprobar("TOP_CONSOLIDADO: ninguna columna interna de diagnóstico se coló",
                      not (set(encabezados_top) & columnas_internas_que_no_deben_aparecer))
            encabezados_revisar = [c.value for c in wb_chequeo["REVISAR"][1]]
            comprobar("REVISAR: formato de Álvaro + excepción alertas/motivo_no_elegible",
                      "alertas" in encabezados_revisar and "motivo_no_elegible" in encabezados_revisar
                      and "oportunidad_pct" not in encabezados_revisar)
            comprobar("CSV del top guardado", (SALIDAS / "TOP_OPORTUNIDADES.csv").exists())
        finally:
            SALIDAS = salidas_original
        tg = pd.DataFrame([{"fuente": "TGR", "id_fuente": "1", "fecha_remate": hoy, "comuna_sii": "08201",
                            "manzana": 1, "predio": 1, "comuna_estado": "OK", "tasacion": 130_000_000,
                            "avaluo_tgr": 100_000_000, "avaluo_sii": 100_000_000, "cruce_estado": "OK",
                            "destino_sii": "H", "fuente_sii": "N", "tipo_sii": "U", "direccion_sii": "X 1",
                            "direccion_tgr": None}])
        rt = calcular(tg, True)
        # Corrección 05-11-2026 (confirmada por Álvaro, caso Lastarria/rol 070-1713-60): el
        # mínimo de la TGR ya NO se estima con el factor 2/3 - es el valor REAL publicado
        # en el aviso (el campo que la TGR llama "tasacion" por error de nomenclatura).
        comprobar("TGR: mínimo = tasación publicada (sin factor)", abs(rt.loc[0, "minimo_pesos"] - 130e6) < 1)
        # OJO (llamada Álvaro 12-11-2026): este caso de prueba no tiene ningún valor de
        # mercado (solo avalúo fiscal), así que ahora DEBE quedar en confianza "BAJA" -
        # antes quedaba en "MEDIA", que era justo el "espejo" del avalúo que Álvaro pidió
        # evitar (ver confianza()). El mínimo sigue siendo REAL, eso no cambia.
        comprobar("TGR: tipo de mínimo dice REAL y confianza BAJA (solo avalúo, sin mercado)",
                  rt.loc[0, "tipo_minimo"].startswith("REAL") and rt.loc[0, "confianza"] == "BAJA")
    finally:
        valor_uf = original_uf

    # --- Desambiguación de AMBIGUO por TIPO de unidad (pedido de Rodrigo 12-11-2026
    # tras comentario de Álvaro: "la ambigüedad se puede discernir al menos por un
    # humano... hay que buscar la forma de automatizarlo") - catastro sintético en
    # memoria, no depende de tener el archivo real del SII. ---
    con_tipo = sqlite3.connect(":memory:")
    con_tipo.execute("CREATE TABLE predios (manzana INTEGER, predio INTEGER, direccion TEXT, "
                      "avaluo INTEGER, destino TEXT, comuna TEXT)")
    con_tipo.executemany("INSERT INTO predios VALUES (?,?,?,?,?,?)", [
        # Caso real "COLOMBIA 7000 Nº41": depto, estacionamiento y bodega comparten el
        # mismo número pero son predios distintos (avalúos distintos) - el aviso dice
        # "departamento 41", así que debe elegir la fila DP, nunca EST ni BD.
        (1, 101, "COLOMBIA 7000 DP 41", 68571827, "H", "15128"),
        (1, 102, "COLOMBIA 7000 EST 41", 5332453, "H", "15128"),
        (1, 103, "COLOMBIA 7000 BD 41", 889497, "H", "15128"),
        # Caso real "GENERAL JOSE ARTIGAS 3121 depto 8": el catastro solo tiene bodega y
        # box para ese número, NINGUNO de tipo depto - no hay con qué confirmar cuál es
        # el departamento real, así que debe seguir AMBIGUO (no se adivina ni se fuerza).
        (2, 201, "AV G J ARTIGAS 3121 BD 8", 1195062, "H", "15105"),
        (2, 202, "AV G J ARTIGAS 3121 BX 8", 7350661, "H", "15105"),
    ])
    con_tipo.commit()
    e, c = buscar_rol_por_direccion(con_tipo, "15128",
                                     extraer_direccion_texto("en calle Colombia número 7000, departamento 41, La Florida."))
    comprobar("Tipo de unidad: 'departamento 41' elige la fila DP (no EST ni BD)",
              e == "UNICO" and c[0][3] == 68571827)
    e, c = buscar_rol_por_direccion(con_tipo, "15105",
                                     extraer_direccion_texto("calle General José Artigas número 3121, departamento 8, Ñuñoa."))
    comprobar("Tipo de unidad: sin ninguna fila de tipo depto, sigue AMBIGUO (no se adivina)",
              e == "AMBIGUO (2 candidatos)" and len(c) == 2)
    con_tipo.close()

    # --- Métrica "estricta" del 90% (pedido de Rodrigo 12-11-2026: "contarlos, pero
    # hacer dos métricas distintas, con y sin") - un aviso rural (sin calle+número)
    # debe marcarse para la segunda métrica y restarse del denominador estricto,
    # sin dejar de contarse en la métrica normal. ---
    df_dual = pd.DataFrame([
        {"fuente": "AVISO", "id_fuente": "dual#1", "texto_aviso":
            "Se remata el Lote 21 de la subdivisión de la Parcela 15 del Proyecto de "
            "Parcelación El Boldo, comuna de Rengo.",
         "candidatos_comuna": [("06303", "TEXTO")], "roles_lista": [],
         "manzana": float("nan"), "predio": float("nan"), "comuna_sii": None, "alertas_fuente": None,
         "direccion_tgr": None},
        {"fuente": "AVISO", "id_fuente": "dual#2", "texto_aviso":
            "Inmueble ubicado en calle Colombia número 7000, departamento 41, comuna de La Florida.",
         "candidatos_comuna": [("15128", "TEXTO")], "roles_lista": [],
         "manzana": float("nan"), "predio": float("nan"), "comuna_sii": None, "alertas_fuente": None,
         "direccion_tgr": None},
    ])
    r_dual = resolver_avisos(df_dual.copy(), None)
    comprobar("Métrica 90%: aviso rural (sin calle+número) queda marcado para la exclusión",
              r_dual.loc[0, "motivo_exclusion_denominador"] is not None
              and r_dual.loc[1, "motivo_exclusion_denominador"] is None)
    comprobar("Métrica 90%: la cobertura 'estricta' resta el excluido del denominador, sin tocar la normal",
              _COBERTURA_REAL_AVISOS.get("total") == 2 and _COBERTURA_REAL_AVISOS.get("total_estricto") == 1
              and _COBERTURA_REAL_AVISOS.get("n_excluidos") == 1)

    # --- Pruebas con el catastro real (si está) ---
    hallados = buscar_archivos_catastro()
    db_path = preparar_catastro() if hallados else None
    if db_path:
        decir("\n  Pruebas con el catastro real:")
        con = sqlite3.connect(db_path)
        n = con.execute("SELECT COUNT(*) FROM predios").fetchone()[0]
        comprobar(f"El catastro tiene muchos predios ({n:,})", n > 1_000_000)
        e, c = buscar_rol_por_direccion(con, "16110", {"nombre": "TRINIDAD RAMIREZ", "numero": 1010, "unidad": ("1207", "C", None)})
        comprobar(f"Dirección -> ROL: Trinidad Ramírez 1010 depto 1207 ({e})", e == "UNICO" and (c[0][0], c[0][1]) == (3046, 690))
        e, c = buscar_rol_por_direccion(con, "07201", {"nombre": "9 SUR", "numero": 3486, "unidad": None})
        decir(f"    (Talca calle 9 Sur 3486 -> {e} {[(x[0], x[1]) for x in c]})")
        comprobar("Talca 9 Sur 3486 -> ROL 4530-19", e == "UNICO" and (c[0][0], c[0][1]) == (4530, 19))
        e, c = buscar_rol_por_direccion(con, "13167", {"nombre": "DAVID ARELLANO", "numero": 1810, "unidad": None})
        comprobar("Edificio sin unidad: no se confunde con el rol matriz (90032)", not (e == "UNICO" and c[0][1] >= 90000))
        e, _ = buscar_rol_por_direccion(con, "16110", {"nombre": "CALLE QUE NO EXISTE", "numero": 1, "unidad": None})
        comprobar("Calle inexistente -> SIN COINCIDENCIA", e == "SIN COINCIDENCIA")
        con.close()
        # Aviso completo de punta a punta con el catastro
        t = tabla_avisos([]) if False else pd.DataFrame([{
            "fuente": "AVISO", "id_fuente": "p#1", "fecha_remate": dt.datetime.now() + dt.timedelta(days=5),
            "texto_aviso": AVISO_PRUEBA_1, "direccion_texto_busqueda": AVISO_PRUEBA_1,
            "roles_lista": [(3106, 87)], "candidatos_comuna": candidatos_comuna(AVISO_PRUEBA_1),
            "minimo_valor": 83952908, "minimo_unidad": "CLP", "alertas_fuente": "",
            "manzana": None, "predio": None, "comuna_sii": None, "comuna_estado": "NO RECONOCIDA",
            "n_roles": 1}])
        r = resolver_avisos(t, db_path)
        decir(f"    Aviso La Serena rol 3106-87 -> comuna {r.loc[0, 'comuna_sii']}, verificación calle: {r.loc[0, 'verif_direccion_catastro']}")
        comprobar("Aviso: ROL explícito encontrado en el catastro de La Serena", r.loc[0, "comuna_sii"] == "04101" and r.loc[0, "manzana"] == 3106)
        # Prueba de punta a punta: remates TGR simulados con ROL reales
        payload = {"message": "success", "data": [
            {"rol": "15004530019", "rolFormato": "TALCA-04530-019", "direccionRol": "PJE 9 SUR 3486",
             "tasacion": 25_000_000, "avaluo": 19_000_000, "fechaRemate": "2026-12-20T14:00:00.000Z",
             "nombreJuzgado": "PRUEBA", "comunaJuzgado": "TALCA", "nroExpJud": 1, "agnoExpjud": 2026, "codDemanda": 1},
            {"rol": "15099999999", "rolFormato": "TALCA-99999-999", "direccionRol": "CALLE FICTICIA 1",
             "tasacion": 30_000_000, "avaluo": 20_000_000, "fechaRemate": "2026-12-22T14:00:00.000Z",
             "nombreJuzgado": "PRUEBA", "comunaJuzgado": "TALCA", "nroExpJud": 3, "agnoExpjud": 2026, "codDemanda": 3},
        ]}
        tg = construir_tabla_tgr(payload)
        tg["fuente"] = "TGR"
        tg["id_fuente"] = tg["cod_demanda"].astype(str)
        df, hay = procesar([tg, tabla_macal([f])], db_path)
        estados = dict(zip(df["id_fuente"], df["cruce_estado"]))
        comprobar("Talca 4530-19 se cruza con el catastro", estados.get("1", "").startswith("OK"))
        comprobar("ROL inexistente queda 'no encontrado'", estados.get("3") == "ROL NO ENCONTRADO EN CATASTRO")
        comprobar("Macal La Cisterna se cruza (avalúo del catastro)", estados.get("P3170-1", "").startswith("OK"))
    else:
        decir("\n  (No hay archivo de catastro en las carpetas; se omiten las pruebas con datos reales.)")

    # --- Avisos reales (si hay .docx), solo informativo ---
    rutas = buscar_docx_avisos()
    if rutas:
        decir("\n  Lectura de avisos reales (informativo):")
        ta = tabla_avisos(rutas)
        if len(ta):
            decir(f"    {len(ta)} avisos | con fecha {int(ta['fecha_remate'].notna().sum())} | con mínimo "
                  f"{int(ta['minimo_valor'].notna().sum())} | con rol de causa {int(ta['rol_causa'].notna().sum())} | "
                  f"con tribunal {int(ta['tribunal'].notna().sum())} | con ROL de avalúo {int((ta['n_roles'] > 0).sum())}")
            if db_path:
                ra = resolver_avisos(ta.copy(), db_path)
                exp = ra[ra["rol_origen"] == "INFORMADO POR LA FUENTE (aviso)"]
                if len(exp):
                    decir(f"    ROL explícito verificado contra la calle del catastro: "
                          f"{int((exp['verif_direccion_catastro'] == 'COINCIDE').sum())} coinciden, "
                          f"{int((exp['verif_direccion_catastro'] == 'NO COINCIDE').sum())} no coinciden, "
                          f"{int((exp['verif_direccion_catastro'] == 'SIN DATO').sum())} sin dato")
    decir("")
    if fallas:
        decir(f"RESULTADO: {len(fallas)} prueba(s) fallaron: {fallas}")
        guardar_log()
        sys.exit(1)
    decir("RESULTADO: todas las pruebas pasaron.")
    guardar_log()


if __name__ == "__main__":
    try:
        if "--sin-macal" in sys.argv:
            FUENTES["MACAL"] = False
        if "--sin-avisos" in sys.argv:
            FUENTES["AVISOS"] = False
        if "--sin-tgr" in sys.argv:
            FUENTES["TGR"] = False
            FUENTES_OBLIGATORIAS.discard("TGR")
        if "--prueba" in sys.argv:
            prueba()
        elif "--indexar" in sys.argv:
            ruta = preparar_catastro(forzar=("--forzar" in sys.argv))
            decir("Catastro listo." if ruta else f"No encontré el catastro. Déjalo en: {DATOS}")
            guardar_log()
        else:
            principal()
    except SystemExit:
        raise
    except Exception as e:
        decir("\n" + "!" * 70)
        decir(" EL PROGRAMA SE DETUVO")
        decir("!" * 70)
        decir(f"Motivo: {e}")
        decir("\nDetalle técnico (envíame una captura de esto):")
        decir("".join(traceback.format_exc().splitlines(True)[-8:]))
        guardar_log()
        sys.exit(1)
