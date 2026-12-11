# =========================================================
# SCRAPER CRUZ VERDE - CORRIDA DIARIA AUTOMATICA
#
# Uso:
#   python cruzverde_scraper.py --configurar-comuna   (solo la primera vez: eliges Ñuñoa a mano)
#   python cruzverde_scraper.py --prueba              (prueba corta: 3 subcategorías de Medicamentos)
#   python cruzverde_scraper.py                       (corrida completa, la que se programa a las 20:30)
#
# Qué hace:
# 1) Abre Chrome con un perfil propio que recuerda la comuna elegida (Ñuñoa)
#    e intenta elegir Ñuñoa solo si Cruz Verde vuelve a preguntar
# 2) Lee el mapa de categorías publicado por Cruz Verde (sitemap)
# 3) En cada subcategoría captura la consulta de PRODUCTOS (con precio) y pagina hasta el final
# 4) Guarda la foto de precios del día:
#    - en PostgreSQL, tabla cruzverde_productos (se acumula la historia día a día)
#    - en un Excel por día: Descargas/cruzverde_diario/CRUZVERDE_AAAA-MM-DD.xlsx
# =========================================================

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

from sqlalchemy import create_engine, text
from sqlalchemy.engine import URL

from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from urllib.parse import urljoin, urlparse, urlunparse, parse_qsl, urlencode
from pathlib import Path

import argparse
import pandas as pd
import json
import os
import re
import sys
import time
import unicodedata


# =========================================================
# ARGUMENTOS
# =========================================================

parser = argparse.ArgumentParser(description="Scraper diario de Cruz Verde")
parser.add_argument("--configurar-comuna", action="store_true",
                    help="Abre Chrome para elegir la comuna a mano (solo la primera vez)")
parser.add_argument("--prueba", action="store_true",
                    help="Prueba corta: solo 3 subcategorías de Medicamentos")
ARGS = parser.parse_args()


# =========================================================
# CARPETAS, LOG Y VARIABLES DE ENTORNO
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
CARPETA_LOGS = BASE_DIR / "logs"
CARPETA_LOGS.mkdir(exist_ok=True)
CARPETA_PERFIL_CHROME = BASE_DIR / "chrome_perfil_cruzverde"

# Si existe un archivo .env en la carpeta del proyecto, se cargan sus variables
try:
    from dotenv import load_dotenv
    load_dotenv(BASE_DIR / ".env")
except ImportError:
    pass


class Tee:
    """Escribe lo que se imprime en pantalla y también en el archivo de log del día."""
    def __init__(self, *salidas):
        self.salidas = salidas

    def write(self, texto):
        for s in self.salidas:
            try:
                s.write(texto)
                s.flush()
            except Exception:
                pass

    def flush(self):
        for s in self.salidas:
            try:
                s.flush()
            except Exception:
                pass


# Tildes y ñ bien escritas aunque se corra desde Jupyter o el Programador de tareas
for _flujo in (sys.__stdout__, sys.__stderr__):
    try:
        _flujo.reconfigure(encoding="utf-8")
    except Exception:
        pass

ARCHIVO_LOG = open(CARPETA_LOGS / f"cruzverde_{datetime.now():%Y-%m-%d_%H%M}.log", "a", encoding="utf-8")
sys.stdout = Tee(sys.__stdout__, ARCHIVO_LOG)
sys.stderr = Tee(sys.__stderr__, ARCHIVO_LOG)


# =========================================================
# CONFIGURACIÓN
# =========================================================

TIENDA = "Cruz Verde"
URL_TIENDA = "https://www.cruzverde.cl"
COMUNA = "Ñuñoa"

SITEMAPS_CATEGORIAS = [
    "https://www.cruzverde.cl/sitemap_6-category.xml",
    "https://www.cruzverde.cl/sitemap_7-category.xml",
]

# Secciones del menú: (nombre para el análisis, palabras que puede tener el primer tramo de la URL)
SECCIONES = [
    ("Dermocosmética",              ["dermocosmetica"]),
    ("Medicamentos",                ["medicamentos"]),
    ("Vitaminas y Suplementos",     ["vitaminas"]),
    ("Anticonceptivos",             ["anticoncep"]),
    ("Infantil y Mamá",             ["infantil", "mama", "bebe"]),
    ("Cuidado de la Piel",          ["cuidado-de-la-piel", "cuidado-piel"]),
    ("Higiene y Cuidado Personal",  ["higiene", "cuidado-personal"]),
    ("Cuidado Capilar",             ["capilar"]),
    ("Belleza",                     ["belleza"]),
    ("Bienestar Sexual",            ["bienestar-sexual", "sexual"]),
    ("Veterinaria",                 ["veterinaria", "mascota"]),
]

# Primeros tramos de URL que son campañas (repiten productos): se saltan
SECCIONES_CAMPANA = ["hito", "especial", "campana", "cyber", "black", "navidad", "evento",
                     "promo", "aniversario", "liquidacion", "mes-del", "dia-de"]

# Subcategorías de relleno que solo repiten productos de otras
SUBCATEGORIAS_SALTAR = ["ofertas", "destacados", "novedades", "cyber", "black", "solo-por-hoy",
                        "lo-mas-vendido", "mas-vendidos", "promociones", "liquidacion"]

# Consultas que NUNCA son la lista de productos
URLS_IGNORAR = ["zones", "zone", "categor", "menu", "banner", "content", "slot", "store",
                "region", "comuna", "config", "customer", "cart", "basket", "login", "session"]

MODO_PRUEBA = ARGS.prueba
TAMANO_PAGINA = 48
MAX_PAGINAS = 3 if MODO_PRUEBA else 300
MAX_HIJAS_POR_SUBCATEGORIA = 20

def ahora_chile():
    """Hora de Chile, aunque el código corra en un servidor de GitHub (que está en hora UTC)."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None)
    except Exception:
        return datetime.now()


DATE_SCRAPED = ahora_chile().replace(second=0, microsecond=0)

# True cuando corre en los servidores de GitHub Actions
EN_GITHUB = os.getenv("GITHUB_ACTIONS") == "true"

# En modo prueba se guarda en una tabla aparte para no ensuciar la historia
NOMBRE_TABLA = "cruzverde_productos_prueba" if MODO_PRUEBA else "cruzverde_productos"


def obtener_carpeta_descargas():
    for nombre in ["Downloads", "Descargas"]:
        carpeta = Path.home() / nombre
        if carpeta.exists():
            return carpeta
    carpeta = Path.home() / "Downloads"
    carpeta.mkdir(parents=True, exist_ok=True)
    return carpeta


# En GitHub el Excel queda en la carpeta "salida" y se publica como archivo descargable de la corrida
CARPETA_EXCEL = (BASE_DIR / "salida") if EN_GITHUB else (obtener_carpeta_descargas() / "cruzverde_diario")
CARPETA_EXCEL.mkdir(parents=True, exist_ok=True)
sufijo = "_PRUEBA" if MODO_PRUEBA else ""
RUTA_EXCEL = CARPETA_EXCEL / f"CRUZVERDE_{DATE_SCRAPED:%Y-%m-%d}{sufijo}.xlsx"


# =========================================================
# POSTGRESQL (conexión leída de variables de entorno)
# =========================================================

def crear_engine_postgres():
    if not os.getenv("POSTGRES_PASSWORD") and not os.getenv("POSTGRES_USER"):
        print("Aviso: no hay variables de PostgreSQL configuradas. Se guardará solo el Excel.")
        return None
    try:
        url = URL.create(
            drivername="postgresql+psycopg2",
            username=os.getenv("POSTGRES_USER", "postgres"),
            password=os.getenv("POSTGRES_PASSWORD", ""),
            host=os.getenv("POSTGRES_HOST", "127.0.0.1"),
            port=int(os.getenv("POSTGRES_PORT", "5432")),
            database=os.getenv("POSTGRES_DATABASE", "postgres"),
            # Neon y otros PostgreSQL en la nube piden conexión cifrada (SSL)
            query={"sslmode": os.getenv("POSTGRES_SSLMODE", "prefer")},
        )
        engine = create_engine(url, pool_pre_ping=True)
        with engine.connect() as conexion:
            conexion.execute(text("SELECT 1"))
        print("Conexión a PostgreSQL correcta.")
        return engine
    except Exception as error:
        print(f"Aviso: no se pudo conectar a PostgreSQL ({error}). Se guardará solo el Excel.")
        return None


# =========================================================
# LIMPIEZA DE TEXTO, PRECIO, DESCUENTO Y URL
# =========================================================

def quitar_tildes(texto):
    texto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in texto if unicodedata.category(c) != "Mn")


def normalizar_texto(texto):
    if texto is None:
        return ""
    texto = quitar_tildes(str(texto).strip().lower())
    texto = re.sub(r"[^a-z0-9\s\-/]", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def limpiar_precio(precio):
    if precio is None or isinstance(precio, bool):
        return 0
    if isinstance(precio, (int, float)):
        return int(round(precio))
    texto = str(precio).strip()
    if re.fullmatch(r"\d+\.\d{1,2}", texto):
        return int(float(texto))
    numeros = re.sub(r"[^0-9]", "", texto)
    return int(numeros) if numeros else 0


def calcular_discount(original_price, final_price):
    original = limpiar_precio(original_price)
    final = limpiar_precio(final_price)
    if original <= 0 or final <= 0 or final >= original:
        return 0.0
    descuento = (Decimal(original - final) / Decimal(original)).quantize(
        Decimal("0.0001"), rounding=ROUND_HALF_UP
    )
    return float(descuento)


def normalizar_url_producto(url):
    if not url:
        return ""
    parsed = urlparse(urljoin(URL_TIENDA, str(url)))
    path = parsed.path.rstrip("/")
    query = parsed.query if parsed.query.startswith("pid=") else ""
    return urlunparse((parsed.scheme.lower(), parsed.netloc.lower(), path.lower(), "", query, ""))


def tramos(url):
    return [p for p in urlparse(url).path.split("/") if p]


def bonito(slug):
    return slug.replace("-", " ").strip().capitalize()


# =========================================================
# CLASIFICACIÓN: TIPO / FORMA, CANTIDAD, CONCENTRACIÓN
# =========================================================

FORMAS_FARMACEUTICAS = [
    ("Tensiómetro", ["tensiometro", "monitor de presion"]),
    ("Glucómetro", ["glucometro", "medidor de glucosa"]),
    ("Tiras Reactivas", ["tiras reactivas", "tiras de glucosa"]),
    ("Lancetas", ["lancetas", "lanceta"]),
    ("Termómetro", ["termometro"]),
    ("Oxímetro", ["oximetro", "saturometro"]),
    ("Nebulizador", ["nebulizador"]),
    ("Pañal Adulto", ["panal adulto", "panales adulto", "apositos urologicos"]),
    ("Alimento Mascota", ["alimento perro", "alimento gato", "snack perro", "snack gato"]),
    ("Antiparasitario Mascota", ["antiparasitario", "antipulgas", "pipeta"]),
    ("Pañal", ["panales", "panal"]),
    ("Toallitas Húmedas", ["toallitas humedas", "toallitas"]),
    ("Mamadera", ["mamaderas", "mamadera", "biberon"]),
    ("Chupete", ["chupetes", "chupete"]),
    ("Fórmula Infantil", ["formula infantil", "leche infantil", "formula lactea"]),
    ("Protector Solar", ["protector solar", "bloqueador solar", "bloqueador", "fps", "spf"]),
    ("Autobronceante", ["autobronceante", "bronceador"]),
    ("Shampoo", ["shampoo", "champu"]),
    ("Acondicionador", ["acondicionador"]),
    ("Tintura", ["tintura", "coloracion"]),
    ("Desodorante", ["desodorante", "antitranspirante"]),
    ("Jabón", ["jabon"]),
    ("Pasta Dental", ["pasta dental", "crema dental"]),
    ("Cepillo Dental", ["cepillo dental", "cepillo de dientes", "cepillo"]),
    ("Enjuague Bucal", ["enjuague bucal", "colutorio"]),
    ("Seda Dental", ["seda dental", "hilo dental"]),
    ("Sérum", ["serum"]),
    ("Agua Termal", ["agua termal"]),
    ("Agua Micelar", ["agua micelar", "micelar"]),
    ("Limpiador Facial", ["limpiador", "espuma limpieza", "gel limpiador"]),
    ("Maquillaje", ["labial", "base de maquillaje", "mascara de pestanas", "delineador",
                    "rubor", "corrector", "polvo compacto", "compacto"]),
    ("Perfume", ["perfume", "colonia", "eau de toilette", "eau de parfum", "body splash"]),
    ("Afeitado", ["afeitadora", "maquina de afeitar", "espuma de afeitar", "gel de afeitar"]),
    ("Preservativo", ["preservativos", "preservativo", "condon"]),
    ("Toalla Higiénica", ["toallas higienicas", "toalla higienica", "protectores diarios", "tampones"]),
    ("Proteína", ["proteina", "whey"]),
    ("Colágeno", ["colageno"]),
    ("Multivitamínico", ["multivitaminico", "multivitaminas"]),
    ("Omega", ["omega 3", "omega"]),
    ("Probiótico", ["probiotico", "biotic"]),
    ("Gomitas", ["gomitas", "gummies"]),
    ("Jeringa Prellenada", ["jeringa prellenada", "jeringas prellenadas"]),
    ("Lápiz Inyectable", ["kwikpen", "flexpen", "flextouch"]),
    ("Comprimido Recubierto", ["comprimidos recubiertos", "comprimido recubierto"]),
    ("Comprimido Liberación Prolongada", ["liberacion prolongada", "liberacion extendida"]),
    ("Comprimido Efervescente", ["comprimidos efervescentes", "comprimido efervescente", "efervescente"]),
    ("Comprimido Masticable", ["comprimidos masticables", "comprimido masticable", "masticable"]),
    ("Comprimido", ["comprimidos", "comprimido", "comp"]),
    ("Cápsula Blanda", ["capsulas blandas", "capsula blanda"]),
    ("Cápsula", ["capsulas", "capsula", "caps"]),
    ("Tableta", ["tabletas", "tableta"]),
    ("Gragea", ["grageas", "gragea"]),
    ("Jarabe", ["jarabe"]),
    ("Suspensión", ["suspension"]),
    ("Gotas", ["gotas"]),
    ("Solución", ["solucion"]),
    ("Colirio", ["colirio"]),
    ("Spray Nasal", ["spray nasal"]),
    ("Spray", ["spray"]),
    ("Inhalador", ["inhalador", "aerosol"]),
    ("Crema", ["crema"]),
    ("Gel", ["gel"]),
    ("Ungüento", ["unguento", "pomada"]),
    ("Loción", ["locion"]),
    ("Ampolla", ["ampollas", "ampolla", "inyectable"]),
    ("Sobre", ["sobres", "sobre", "polvo"]),
    ("Supositorio", ["supositorios", "supositorio"]),
    ("Óvulo", ["ovulos", "ovulo"]),
    ("Parche", ["parches", "parche"]),
]

UNIDADES_CANTIDAD = (
    r"comprimidos?|comp|capsulas?|caps|tabletas?|grageas?|sobres?|ampollas?|"
    r"supositorios?|ovulos?|parches?|jeringas?|gomitas|panales|toallitas|tiras|lancetas|"
    r"dosis|unidades|un|ml|gr|g|kg|lt|l"
)


def extraer_forma_farmaceutica(product_name):
    nombre = normalizar_texto(product_name)
    for forma, palabras in FORMAS_FARMACEUTICAS:
        for palabra in palabras:
            if re.search(rf"(?<![a-z0-9]){re.escape(palabra)}(?![a-z0-9])", nombre):
                return forma
    return "Other"


def extraer_cantidad(product_name):
    nombre = quitar_tildes(str(product_name).lower())
    coincidencias = re.findall(
        rf"(?<!/)(?<![\d,.])(\d+)\s*({UNIDADES_CANTIDAD})\b", nombre
    )
    if not coincidencias:
        return None, None
    cantidad, unidad = coincidencias[-1]
    return int(cantidad), unidad


def extraer_concentracion(product_name):
    nombre = quitar_tildes(str(product_name).lower())
    coincidencias = re.findall(
        r"(\d+(?:[.,]\d+)?)\s*(mg/\s*\d*[.,]?\d*\s*ml|mcg|ug|mg|ui|%)", nombre
    )
    if not coincidencias:
        return "Not Specified"
    valores = []
    for num, unidad in coincidencias:
        numero = num.replace(",", ".")
        unidad_limpia = re.sub(r"\s+", "", unidad)
        valores.append(numero + " " + unidad_limpia)
    return " + ".join(dict.fromkeys(valores))


# =========================================================
# CHROME (perfil propio que recuerda la comuna + registro de red)
# =========================================================

def iniciar_chrome():
    opciones = Options()
    opciones.add_argument(f"--user-data-dir={CARPETA_PERFIL_CHROME}")
    opciones.add_argument("--disable-gpu")
    opciones.add_argument("--no-sandbox")
    opciones.add_argument("--disable-dev-shm-usage")
    opciones.add_argument("--start-maximized")
    if EN_GITHUB:
        opciones.add_argument("--window-size=1920,1080")
    opciones.set_capability("goog:loggingPrefs", {"performance": "ALL"})
    navegador = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opciones)
    navegador.set_page_load_timeout(60)
    navegador.set_script_timeout(90)
    navegador.execute_cdp_cmd("Network.enable", {})
    return navegador


def descargar_texto(url):
    script = """
        const [url, done] = arguments;
        fetch(url, {credentials: 'include'})
            .then(r => r.text())
            .then(t => done(t))
            .catch(e => done(''));
    """
    return driver.execute_async_script(script, url) or ""


# =========================================================
# COMUNA: ELEGIR ÑUÑOA SOLO
# =========================================================

def comuna_visible():
    try:
        texto = quitar_tildes(driver.find_element(By.TAG_NAME, "body").text).lower()
        return quitar_tildes(COMUNA).lower() in texto
    except Exception:
        return False


SELECTORES_AVISO = ("[role='dialog'], mat-dialog-container, .cdk-overlay-pane, .modal, "
                    "[class*='modal'], [class*='popup'], [class*='Modal'], [class*='Popup']")


def aviso_comuna_abierto():
    """True si hay un aviso/ventana emergente visible que pregunta por comuna, región o dirección."""
    try:
        for el in driver.find_elements(By.CSS_SELECTOR, SELECTORES_AVISO):
            if not el.is_displayed():
                continue
            texto = quitar_tildes(el.text or "").lower()
            if any(p in texto for p in ("comuna", "region", "direccion", "despacho", "ubicacion")):
                return True
    except Exception:
        pass
    return False


def clic_texto(patron_texto, etiquetas=("button", "li", "a", "span", "div", "p", "label", "option")):
    """Hace clic en el primer elemento visible cuyo texto contenga el patrón."""
    for etiqueta in etiquetas:
        for el in driver.find_elements(By.TAG_NAME, etiqueta):
            try:
                if not el.is_displayed():
                    continue
                texto = quitar_tildes(el.text or "").strip().lower()
                if texto and re.search(patron_texto, texto) and len(texto) < 60:
                    driver.execute_script("arguments[0].click();", el)
                    return True
            except Exception:
                continue
    return False


def intentar_elegir_comuna():
    """
    Si Cruz Verde muestra el aviso de comuna, intenta elegir Ñuñoa:
    escribe la comuna en el buscador del aviso, la elige y confirma.
    """
    time.sleep(8)
    if comuna_visible() and not aviso_comuna_abierto():
        print(f"Comuna {COMUNA} ya elegida (la recuerda el perfil de Chrome).")
        return True

    # Si no aparece ningún aviso, se intenta abrir el selector de comuna desde la página
    if not aviso_comuna_abierto():
        clic_texto(r"(elige|selecciona|ingresa|cambia).{0,15}(comuna|direccion|ubicacion)|^(comuna|despacho a)")
        time.sleep(2)

    print(f"Intentando elegir la comuna {COMUNA} automáticamente...")
    nombre_sin_tilde = quitar_tildes(COMUNA).lower()

    # 1) Región Metropolitana si hay que elegirla primero
    clic_texto(r"metropolitana")
    time.sleep(1.5)

    # 2) Escribir la comuna en un buscador del aviso
    for campo in driver.find_elements(By.TAG_NAME, "input"):
        try:
            if not campo.is_displayed():
                continue
            pista = " ".join(filter(None, [campo.get_attribute("placeholder"),
                                           campo.get_attribute("aria-label"),
                                           campo.get_attribute("name")])).lower()
            pista = quitar_tildes(pista)
            if any(p in pista for p in ("comuna", "region", "direccion", "buscar", "ubicacion")) or not pista:
                campo.click()
                campo.clear()
                campo.send_keys(COMUNA)
                time.sleep(2)
                break
        except Exception:
            continue

    # 3) Elegir la opción Ñuñoa
    for select in driver.find_elements(By.TAG_NAME, "select"):
        try:
            for opcion in select.find_elements(By.TAG_NAME, "option"):
                if nombre_sin_tilde in quitar_tildes(opcion.text).lower():
                    opcion.click()
                    break
        except Exception:
            continue
    clic_texto(rf"^{nombre_sin_tilde}$|{nombre_sin_tilde}")
    time.sleep(1.5)

    # 4) Confirmar
    clic_texto(r"^(confirmar|guardar|aceptar|continuar|listo|seleccionar)")
    time.sleep(3)

    if comuna_visible() and not aviso_comuna_abierto():
        print(f"Comuna {COMUNA} elegida automáticamente.")
        return True

    try:
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
    except Exception:
        pass
    print(f"Aviso: no se pudo confirmar la comuna {COMUNA}. Se sigue igual "
          "(si los precios salen raros, corre una vez con --configurar-comuna).")
    return False


def configurar_comuna_manual():
    print("\n" + "=" * 70)
    print(f"CONFIGURACIÓN: en la ventana de Chrome, ELIGE LA COMUNA {COMUNA}.")
    print("Chrome la va a recordar para las corridas automáticas.")
    print("Cuando ya esté elegida, vuelve aquí y aprieta Enter.")
    print("=" * 70)
    input("Aprieta Enter cuando hayas elegido la comuna... ")
    time.sleep(2)
    if comuna_visible():
        print(f"Listo: se ve la comuna {COMUNA} en la página. Quedó guardada en el perfil.")
    else:
        print(f"Ojo: no se ve '{COMUNA}' escrito en la página. Revisa que haya quedado elegida.")


# =========================================================
# LEER EL MAPA DE CATEGORÍAS (SITEMAP)
# =========================================================

def leer_urls_categorias():
    urls = set()
    for sitemap in SITEMAPS_CATEGORIAS:
        texto = descargar_texto(sitemap)
        encontradas = re.findall(r"<loc>\s*(.*?)\s*</loc>", texto)
        print(f"   {sitemap.split('/')[-1]}: {len(encontradas)} categorías")
        for u in encontradas:
            u = u.strip()
            if "cruzverde.cl" in u:
                urls.add(u if u.endswith("/") else u + "/")
    return urls


def seccion_de(primer_tramo):
    if any(c in primer_tramo for c in SECCIONES_CAMPANA):
        return None
    for nombre, palabras in SECCIONES:
        if any(p in primer_tramo for p in palabras):
            return nombre
    return None


def armar_plan(urls):
    plan = {}
    for u in urls:
        t = tramos(u)
        if len(t) < 2:
            continue
        seccion = seccion_de(t[0])
        if not seccion:
            continue
        if any(s in t[1] for s in SUBCATEGORIAS_SALTAR):
            continue
        sub = f"{URL_TIENDA}/{t[0]}/{t[1]}/"
        plan.setdefault(seccion, {}).setdefault(sub, set())
        if len(t) >= 3:
            plan[seccion][sub].add(u)

    for seccion in plan:
        for sub in plan[seccion]:
            plan[seccion][sub] = sorted(plan[seccion][sub], key=lambda x: len(tramos(x)))
    return plan


# =========================================================
# BUSCAR LISTAS DE PRODUCTOS DENTRO DE UN JSON CUALQUIERA
# =========================================================

CLAVES_NOMBRE = ("name", "productname", "product_name", "nombre", "title")
CLAVES_TOTAL = ("total", "totalcount", "total_count", "count", "nbhits", "hitscount",
                "totalresults", "total_results", "totalhits", "recordsfiltered")


def tiene_precio(d, profundidad=0):
    if not isinstance(d, dict) or profundidad > 2:
        return False
    for k, v in d.items():
        if "price" in k.lower() or "precio" in k.lower():
            return True
        if isinstance(v, dict) and tiene_precio(v, profundidad + 1):
            return True
    return False


def parece_producto(d):
    """Un producto DEBE tener nombre y precio (así se descartan comunas, zonas, categorías...)."""
    if not isinstance(d, dict):
        return False
    claves = " ".join(k.lower() for k in d.keys())
    tiene_nombre = any(k in claves for k in CLAVES_NOMBRE)
    return tiene_nombre and tiene_precio(d)


def buscar_lista_productos(objeto, ruta=""):
    mejor = ("", [])
    if isinstance(objeto, list):
        muestra = objeto[:10]
        if muestra and sum(parece_producto(x) for x in muestra) >= max(1, min(3, len(muestra) // 2)):
            mejor = (ruta, objeto)
        for i, x in enumerate(objeto[:3]):
            r = buscar_lista_productos(x, f"{ruta}[{i}]")
            if len(r[1]) > len(mejor[1]):
                mejor = r
    elif isinstance(objeto, dict):
        for k, v in objeto.items():
            r = buscar_lista_productos(v, f"{ruta}.{k}")
            if len(r[1]) > len(mejor[1]):
                mejor = r
    return mejor


def buscar_total(objeto, profundidad=0):
    if profundidad > 3 or not isinstance(objeto, dict):
        return None
    for k, v in objeto.items():
        if k.lower() in CLAVES_TOTAL and isinstance(v, (int, float)) and not isinstance(v, bool):
            return int(v)
    for v in objeto.values():
        if isinstance(v, dict):
            t = buscar_total(v, profundidad + 1)
            if t:
                return t
    return None


# =========================================================
# CAPTURAR LA CONSULTA DE PRODUCTOS DE UNA PÁGINA
# =========================================================

CABECERAS_PROHIBIDAS = ("cookie", "user-agent", "referer", "accept-encoding", "content-length",
                        "host", "origin", "connection")


def capturar_consulta_productos(url_categoria, espera=10):
    try:
        driver.get_log("performance")
    except Exception:
        pass

    driver.get(url_categoria)
    time.sleep(espera)
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(3)

    peticiones = {}
    respuestas = []
    for entrada in driver.get_log("performance"):
        try:
            mensaje = json.loads(entrada["message"])["message"]
        except Exception:
            continue
        metodo = mensaje.get("method")
        params = mensaje.get("params", {})
        if metodo == "Network.requestWillBeSent":
            peticiones[params["requestId"]] = params["request"]
        elif metodo == "Network.responseReceived":
            tipo = params.get("type", "")
            mime = params.get("response", {}).get("mimeType", "")
            if tipo in ("XHR", "Fetch") or "json" in mime:
                respuestas.append(params["requestId"])

    candidatos = []
    for request_id in respuestas:
        peticion = peticiones.get(request_id)
        if not peticion:
            continue

        url = peticion["url"]
        ruta_url = urlparse(url).path.lower()
        if any(x in ruta_url for x in URLS_IGNORAR):
            continue

        try:
            cuerpo = driver.execute_cdp_cmd("Network.getResponseBody", {"requestId": request_id})
            datos = json.loads(cuerpo.get("body", ""))
        except Exception:
            continue

        _, lista = buscar_lista_productos(datos)
        if len(lista) < 1:
            continue

        puntaje = 0
        if "search" in ruta_url:
            puntaje += 100
        if "product" in ruta_url:
            puntaje += 50

        candidatos.append({
            "url": url,
            "method": peticion.get("method", "GET"),
            "body": peticion.get("postData"),
            "headers": {k: v for k, v in peticion.get("headers", {}).items()
                        if not k.startswith(":") and k.lower() not in CABECERAS_PROHIBIDAS
                        and not k.lower().startswith("sec-")},
            "total": buscar_total(datos),
            "cantidad": len(lista),
            "ejemplo": lista[0],
            "puntaje": puntaje,
        })

    if not candidatos:
        return None
    return sorted(candidatos, key=lambda c: (c["puntaje"], c["cantidad"]), reverse=True)[0]


# =========================================================
# PAGINAR LA CONSULTA CAPTURADA
# =========================================================

PARES_PAGINACION = [
    ("offset", "limit"), ("start", "sz"), ("start", "count"), ("from", "size"),
    ("offset", "count"), ("start", "rows"), ("page", "size"), ("page", "pageSize"),
    ("page", "limit"), ("page", "per_page"), ("pageNumber", "pageSize"), ("p", "ps"),
]


def detectar_paginacion(consulta):
    query = dict(parse_qsl(urlparse(consulta["url"]).query, keep_blank_values=True))
    cuerpo = {}
    if consulta.get("body"):
        try:
            cuerpo = json.loads(consulta["body"])
        except Exception:
            cuerpo = {}

    for donde, datos in (("url", query), ("body", cuerpo if isinstance(cuerpo, dict) else {})):
        claves = {k.lower(): k for k in datos.keys()}
        for desde, tam in PARES_PAGINACION:
            if desde.lower() in claves or tam.lower() in claves:
                clave_desde = claves.get(desde.lower(), desde)
                clave_tam = claves.get(tam.lower(), tam)
                try:
                    valor_desde = int(str(datos.get(clave_desde, 0) or 0))
                except ValueError:
                    valor_desde = 0
                basado_en_paginas = desde.lower() in ("page", "pagenumber", "p")
                return {
                    "donde": donde,
                    "desde": clave_desde,
                    "tam": clave_tam,
                    "por_pagina": basado_en_paginas,
                    "base_uno": basado_en_paginas and valor_desde >= 1,
                }
    return None


def armar_peticion(consulta, pag, inicio, tamano):
    url = consulta["url"]
    body = consulta.get("body")

    if pag:
        valor = (inicio // tamano + (1 if pag["base_uno"] else 0)) if pag["por_pagina"] else inicio
        if pag["donde"] == "url":
            parsed = urlparse(url)
            q = [(k, v) for k, v in parse_qsl(parsed.query, keep_blank_values=True)
                 if k not in (pag["desde"], pag["tam"])]
            q += [(pag["desde"], str(valor)), (pag["tam"], str(tamano))]
            url = urlunparse((parsed.scheme, parsed.netloc, parsed.path, "", urlencode(q), ""))
        else:
            datos = json.loads(body)
            datos[pag["desde"]] = valor
            datos[pag["tam"]] = tamano
            body = json.dumps(datos)

    return url, body


def ejecutar_peticion(consulta, url, body):
    script = """
        const [url, method, headers, body, done] = arguments;
        const opciones = {method: method, headers: headers, credentials: 'include'};
        if (method !== 'GET' && method !== 'HEAD' && body) { opciones.body = body; }
        fetch(url, opciones)
            .then(r => r.text())
            .then(t => done(t))
            .catch(e => done(JSON.stringify({__error: String(e)})));
    """
    texto = driver.execute_async_script(script, url, consulta["method"], consulta["headers"], body)
    datos = json.loads(texto)
    if isinstance(datos, dict) and "__error" in datos:
        raise RuntimeError(datos["__error"])
    return datos


def descargar_consulta(consulta):
    pag = detectar_paginacion(consulta)
    productos = {}
    total = consulta.get("total")
    tamano = TAMANO_PAGINA

    for numero in range(MAX_PAGINAS):
        inicio = numero * tamano
        url, body = armar_peticion(consulta, pag, inicio, tamano)

        try:
            datos = ejecutar_peticion(consulta, url, body)
        except Exception as error:
            print(f"      Error en la consulta {numero + 1}: {error}")
            break

        _, lista = buscar_lista_productos(datos)
        if total is None:
            total = buscar_total(datos)

        # Si el "total" que trae la respuesta es menor que lo que ya llegó, no es el total real
        # (por ejemplo, es el número de páginas o el límite original): se ignora.
        if total is not None and total < len(productos) + len(lista):
            total = None

        nuevos = 0
        for item in lista:
            clave = json.dumps(item, sort_keys=True, ensure_ascii=False)[:500]
            identificador = str(item.get("id") or item.get("productId") or item.get("sku") or clave)
            if identificador not in productos:
                productos[identificador] = item
                nuevos += 1

        print(f"      consulta {numero + 1} | recibidos: {len(lista)} | nuevos: {nuevos} | "
              f"acumulado: {len(productos)}" + (f" de {total}" if total else ""))

        if not pag or not lista or nuevos == 0:
            break
        if total and len(productos) >= total:
            break
        # Página incompleta = era la última
        if numero > 0 and len(lista) < tamano:
            break
        # Si en la primera consulta el servidor entregó menos de lo pedido, ese es su tamaño de página
        if numero == 0 and 0 < len(lista) < tamano:
            tamano = len(lista)

        time.sleep(0.8)

    return list(productos.values()), total, pag


# =========================================================
# CONVERTIR UN PRODUCTO DEL JSON A NUESTRAS COLUMNAS
# =========================================================

def aplanar(objeto, prefijo=""):
    plano = {}
    if isinstance(objeto, dict):
        for k, v in objeto.items():
            plano.update(aplanar(v, f"{prefijo}{k}."))
    elif isinstance(objeto, list):
        if objeto and all(not isinstance(x, (dict, list)) for x in objeto):
            plano[prefijo[:-1]] = " | ".join(str(x) for x in objeto)
        else:
            for i, v in enumerate(objeto[:5]):
                plano.update(aplanar(v, f"{prefijo}{i}."))
    else:
        plano[prefijo[:-1]] = objeto
    return plano


def primer_valor(plano, patrones):
    for patron in patrones:
        for clave, valor in plano.items():
            if re.search(patron, clave.lower()) and valor not in (None, "", []):
                return valor
    return None


def convertir_producto(item, seccion, subcategoria):
    plano = aplanar(item)

    nombre = primer_valor(plano, [r"(^|\.)productname$", r"(^|\.)name$", r"(^|\.)nombre$",
                                  r"(^|\.)title$", r"name"])
    marca = primer_valor(plano, [r"(^|\.)brand$", r"(^|\.)brand\.name$", r"(^|\.)marca$",
                                 r"brand", r"marca", r"laboratorio", r"manufacturer"])
    identificador = primer_valor(plano, [r"(^|\.)productid$", r"(^|\.)id$", r"(^|\.)sku$"])
    sku = primer_valor(plano, [r"(^|\.)sku$", r"sku", r"(^|\.)productid$", r"(^|\.)id$"])

    url = primer_valor(plano, [r"(^|\.)url$", r"(^|\.)producturl$", r"(^|\.)link$", r"permalink"])
    slug = primer_valor(plano, [r"(^|\.)slug$", r"seo.*url", r"(^|\.)path$"])
    if url:
        product_url = normalizar_url_producto(url)
    elif slug:
        product_url = normalizar_url_producto(str(slug))
    else:
        product_url = normalizar_url_producto(f"/?pid={identificador}")

    imagen = primer_valor(plano, [r"image.*(link|url|src)", r"image", r"imagen", r"photo", r"thumbnail"])

    precios = {}
    for clave, valor in plano.items():
        c = clave.lower()
        if ("price" in c or "precio" in c) and not any(x in c for x in ("unit", "currency", "per_", "pum")):
            p = limpiar_precio(valor)
            if 0 < p < 10_000_000:
                precios[c] = p

    def precio_por(palabras):
        for c, p in precios.items():
            if any(w in c for w in palabras):
                return p
        return 0

    precio_tarjeta = precio_por(["card", "tarjeta", "club", "convenio"])
    precio_oferta = precio_por(["sale", "offer", "oferta", "promo", "internet", "online", "special"])
    precio_normal = precio_por(["list", "normal", "regular", "original", "base", "farmacia"])

    otros = [p for c, p in precios.items() if p != precio_tarjeta] or list(precios.values())
    original_price = precio_normal or (max(otros) if otros else 0)
    final_price = precio_oferta or (min(otros) if otros else 0)
    if not original_price or original_price < final_price:
        original_price = final_price

    disponible = primer_valor(plano, [r"orderable", r"instock", r"in_stock", r"available", r"stock"])
    texto_plano = normalizar_texto(" ".join(str(v) for v in plano.values() if isinstance(v, str)))
    requiere_receta = "Sí" if re.search(r"\b(receta|prescription)\b", texto_plano) else "No"

    product_name = str(nombre or "").strip()
    if marca and product_name and normalizar_texto(str(marca)) not in normalizar_texto(product_name):
        nombre_completo = f"{marca} {product_name}"
    else:
        nombre_completo = product_name

    cantidad, unidad = extraer_cantidad(nombre_completo)

    return {
        "store": TIENDA,
        "comuna": COMUNA,
        "category": seccion,
        "categories": seccion,
        "subcategory": subcategoria,
        "product_name": nombre_completo,
        "laboratorio": str(marca or "").strip(),
        "forma_farmaceutica": extraer_forma_farmaceutica(nombre_completo),
        "cantidad": cantidad,
        "unidad": unidad,
        "concentracion": extraer_concentracion(nombre_completo),
        "sku": str(sku or "").strip(),
        "product_id": str(identificador or "").strip(),
        "product_url": product_url,
        "image_url": str(imagen or ""),
        "precio_normal": precio_normal,
        "precio_oferta": precio_oferta,
        "precio_tarjeta": precio_tarjeta,
        "original_price": original_price,
        "final_price": final_price,
        "discount": calcular_discount(original_price, final_price),
        "campos_precio_origen": ", ".join(f"{c}={p}" for c, p in precios.items())[:1000],
        "requiere_receta": requiere_receta,
        "availability": str(disponible) if disponible is not None else "",
        "date_scraped": DATE_SCRAPED,
    }


# =========================================================
# GUARDAR: POSTGRESQL (HISTORIA) + EXCEL DEL DÍA
# =========================================================

def guardar_postgres(df, engine):
    if engine is None or df.empty:
        return
    try:
        df.to_sql(NOMBRE_TABLA, engine, if_exists="append", index=False,
                  method="multi", chunksize=500)
        print(f"PostgreSQL: {len(df)} filas agregadas a la tabla {NOMBRE_TABLA} "
              f"(foto del {DATE_SCRAPED:%Y-%m-%d %H:%M}).")
    except Exception as error:
        print(f"Error guardando en PostgreSQL: {error}")


def guardar_excel(df):
    if df.empty:
        print("No hay productos para guardar en Excel.")
        return
    ruta = RUTA_EXCEL
    try:
        escribir_excel(df, ruta)
    except PermissionError:
        ruta = CARPETA_EXCEL / f"{RUTA_EXCEL.stem}_{datetime.now():%H%M%S}.xlsx"
        print("El Excel está abierto, se guarda con otro nombre.")
        escribir_excel(df, ruta)
    print(f"Excel guardado: {ruta} ({len(df)} productos)")


def escribir_excel(df, ruta):
    with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=NOMBRE_TABLA, index=False)
        hoja = writer.sheets[NOMBRE_TABLA]
        hoja.freeze_panes = "A2"
        for columna in hoja.columns:
            largo = max(len(str(c.value)) if c.value is not None else 0 for c in columna[:200])
            hoja.column_dimensions[columna[0].column_letter].width = min(largo + 2, 60)


# =========================================================
# PROGRAMA PRINCIPAL
# =========================================================

driver = None
todos = {}
resumen = {}
consultas_mostradas = 0


def sumar(items, seccion, subcategoria):
    for item in items:
        p = convertir_producto(item, seccion, subcategoria)
        clave = p["product_url"] or p["product_id"]
        if clave in todos:
            actuales = todos[clave]["categories"].split(" | ")
            if seccion not in actuales:
                todos[clave]["categories"] = " | ".join(actuales + [seccion])
        else:
            todos[clave] = p


def procesar_pagina(url, seccion, subcategoria):
    global consultas_mostradas
    consulta = None
    for intento in range(1, 3):
        consulta = capturar_consulta_productos(url, espera=7 + intento * 4)
        if consulta:
            break
    if not consulta:
        return 0

    if consultas_mostradas < 3:
        print(f"      Consulta capturada: {consulta['method']} {consulta['url'][:200]}")
        consultas_mostradas += 1

    items, total, pag = descargar_consulta(consulta)
    sumar(items, seccion, subcategoria)
    return len(items)


def main():
    global driver

    inicio = datetime.now()
    print(f"Inicio: {inicio:%Y-%m-%d %H:%M}" + (" (MODO PRUEBA)" if MODO_PRUEBA else ""))
    engine = None

    try:
        driver = iniciar_chrome()
        driver.get(URL_TIENDA)

        # Solo configuración de comuna
        if ARGS.configurar_comuna:
            configurar_comuna_manual()
            return

        engine = crear_engine_postgres()
        intentar_elegir_comuna()

        print("\nLeyendo el mapa de categorías de Cruz Verde...")
        plan = armar_plan(leer_urls_categorias())

        if MODO_PRUEBA:
            plan = {s: dict(list(subs.items())[:3]) for s, subs in plan.items() if s == "Medicamentos"}

        print("\nSecciones y subcategorías a recorrer:")
        for seccion, subs in plan.items():
            print(f"   {seccion:<30} {len(subs)} subcategorías")

        for seccion, subs in plan.items():
            print("\n" + "#" * 70)
            print(f"SECCIÓN: {seccion}")
            print("#" * 70)

            traidos = 0
            for url_sub, hijas in subs.items():
                nombre_sub = bonito(tramos(url_sub)[1])
                print(f"\n   -- {nombre_sub}  ({url_sub})")
                try:
                    n = procesar_pagina(url_sub, seccion, nombre_sub)
                    if n == 0 and hijas:
                        print(f"      Sin productos directos. Probando {min(len(hijas), MAX_HIJAS_POR_SUBCATEGORIA)} hijas...")
                        for url_hija in hijas[:MAX_HIJAS_POR_SUBCATEGORIA]:
                            n += procesar_pagina(url_hija, seccion, nombre_sub)
                    elif n == 0:
                        print("      Sin productos.")
                    traidos += n
                except Exception as error:
                    print(f"      Error: {error}")

            resumen[seccion] = traidos

    except Exception as error:
        print(f"\nError general: {error}")

    finally:
        try:
            if driver is not None:
                driver.quit()
        except Exception:
            pass

        if ARGS.configurar_comuna:
            return

        df = pd.DataFrame(list(todos.values()))
        guardar_excel(df)
        guardar_postgres(df, engine)

        fin = datetime.now()
        print("\n" + "=" * 60)
        print("SCRAPING TERMINADO" + (" (MODO PRUEBA)" if MODO_PRUEBA else ""))
        for seccion, cantidad in resumen.items():
            print(f"  {seccion:<30} traídos (con repetidos entre subcategorías): {cantidad}")
        print(f"Productos únicos: {len(todos)}")
        print(f"Duración: {fin - inicio}")
        print("=" * 60)


if __name__ == "__main__":
    main()
