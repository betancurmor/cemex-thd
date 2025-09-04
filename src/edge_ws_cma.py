import pandas as pd # Importa la biblioteca pandas para manejo de datos
import os
from bs4 import BeautifulSoup # Importa Beautiful Soup para parsear HTML/XML
from selenium import webdriver # La clase principal del driver, es la que controla el navegador
from selenium.webdriver.chrome.service import Service # Para iniciar el servicio del driver del navegador (necesario en versiones recientes).
from selenium.webdriver.edge.options import Options # Para configurar opciones avanzadas del navegador (modo incógnito, sin ventana, etc.).
from selenium.webdriver.common.by import By # Métodos para encontrar elementos en la página web (por ID, XPath, CSS, etc.).
from selenium.webdriver.support.ui import WebDriverWait # Clase para esperar a que ocurran ciertas condiciones antes de seguir. ¡Útil para páginas dinámicas!
from selenium.webdriver.support import expected_conditions as EC # Condiciones predefinidas para usar con WebDriverWait (ej: esperar que un elemento sea visible).
from urllib.parse import urlparse
import datetime

#rutas del 'csv' y el 'driver' en una sola celda
ruta_referencias = r".\data\raw\referencias_monitoreo.xlsx"
driver_ruta = r".\data\raw\msedgedriver.exe"

folder_output = r".\data\processed"
folder_output_fallas = r".\data\processed"

fecha_actual = datetime.date.today()
fecha_formateada = fecha_actual.strftime("%d-%m-%Y")

nombre_csv_salida = f".COM_{fecha_formateada}.csv"
nombre_csv_fallas = f"urls_error_{fecha_formateada}.csv"

file_output = os.path.join(folder_output, nombre_csv_salida)
file_output_fallas = os.path.join(folder_output_fallas, nombre_csv_fallas)

edge_options = Options() #options.add_argument("--headless") # No abrir la ventana del navegador # Tambien se puede navegar en incognito
#options.add_argument("--inprivate")
edge_options.add_argument("--ignore-certificate-errors")
# Opcional: Para evitar alertas de contenido inseguro si aparecen
edge_options.add_argument("--allow-running-insecure-content")
# Opcional: Para ejecutar en modo headless (sin interfaz gráfica del navegador)
# edge_options.add_argument("--headless")

service = Service(executable_path=driver_ruta)

driver = webdriver.Edge(service=service, options=edge_options)

csv_df_original = pd.read_excel(ruta_referencias, sheet_name= 'Sheet1')

# TRABAJAMOS SOBRE UNA COPIA, POR BUENAS PRACTICAS
csv_df_copia = csv_df_original.copy()

lista_completa_productos = []
lista_urls_fallidas = []

"""#### CMA"""

def scrape_cma(driver, id_url, url):
        print(f"Scrapeando CMA: {url} ...ID: {id_url}") # QUITAMOS 'ID' , NO ES NECESARIO CONOCERLO.
        driver.delete_all_cookies() #IMPORTANTE ELIMINAR COOKIES PARA EVITAR CAPTCHAS
        driver.get(url)

        # ESPERAR HOMEPAGE
        homepage = 'ul.cbp-pggrid'
        try:
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, homepage)))
        except:
            print(f'Error: No se pudo cargar la pagina en 20 segundos.') #Arroja indicador de error en la url.
            return None #Devuelve listas vacias // MOD. Devuelve None


        # CERRAR VENTANA POPUP
        try:
            popup = WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((
                    By.CSS_SELECTOR, 'dialog.geoModal.geoModal--noCoverageStore.geoModal--mobileBottom.geoModal--mobileBottomLg'))
            )
            close_popup = popup.find_element(By.CSS_SELECTOR, 'cma-icon.geoModal__closeIcon.hydrated')
            close_popup.click()
            #print(f'PopUp cerrado en {url}')
        except Exception as e:  #Usar 'Exception' para cubrir cualquier error.
            #print(f'No se encontro PopUp en {url} o hubo un error al cerrarlo: {e}')
            pass

        # CERRAR VENTANA POPUP2
        try:
            popup2 = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((
                    By.CSS_SELECTOR, 'div.S-0T.S-1T.S-2T.S-3T.S-4T'))
            )
            close_popup2 = popup2.find_element(By.CSS_SELECTOR, 'div img')
            close_popup2.click()
            #print(f'PopUp2 cerrado en {url}')
        except:
            pass
            #print(f'No se encontro PopUp2 en {url}') # SE DESACTIVA POR ERROR CONTINUO, 'POPUP2' NO SUELE APARECER.
            #print(f'No se encontro PopUp2 en {url} o hubo un error al cerrarlo: {e}')

        select_products = 'div.cbp-pgcontainer ul.cbp-pggrid cma-card.hydrated'
        products = driver.find_elements(By.CSS_SELECTOR, select_products)


        if not products:
            print(f"Advertencia: No se encontraron productos")
            print(f"Posiblemente la pagina es BAJA o esta en mantenimiento.")
            print(f"Por favor, revisa esta URL manualmente.")
            return None

        url_products = []

        for product in products:
            href = product.get_attribute('productlink')
            price = product.get_attribute('currentprice')
            original_price = product.get_attribute('originalprice') or '0.00' # Usa 'or' para manejar None y completar lista

            # QUITAMOS DATOS REPETITIVOS Y SOLO DEJAMOS LA INFORMACION SCRAPEADA.
            producto_info = {
                'id' : id_url,
                'URL' : href,
                'Precio' : original_price,
                'PrecioActual' : price
            }

            url_products.append(producto_info)

        if not url_products:
            return None

        return url_products

"""#### MATERIALES JALISCO"""

def scrape_mj(driver, id_url, url):
    print(f"Scrapeando CMA: {url}...ID: {id_url}")
    driver.delete_all_cookies()
    driver.get(url)

    # ESPERAR HOMEPAGE
    homepage = 'div.content-area'
    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, homepage)))
    except:
        print(f'Error: No se pudo cargar la pagina en 15 segundos.') #Arroja indicador de error en la url.
        return None #Devuelve listas vacias // MOD. Devuelve None

    select_products = 'ul.products.columns-4 li'
    products = driver.find_elements(By.CSS_SELECTOR, select_products)

    url_products = []

    for product in products:
        href_element = product.find_element(By.CSS_SELECTOR, 'a.woocommerce-LoopProduct-link.woocommerce-loop-product__link')
        href = href_element.get_attribute('href')

        original_price_element = product.find_element(
            By.CSS_SELECTOR, 'a.woocommerce-LoopProduct-link.woocommerce-loop-product__link span.price span.woocommerce-Price-amount.amount bdi')
        original_price = original_price_element.text.strip()

        price = original_price # ASIGNAMOS 'PRECIO ORIGINAL' COMO PRECIO ACTUAL, SI HAY UN PRECIO DE PROMOCION SE ASIGNARA EN LUGAR DEL 'PRECIO ORIGINAL'
        try:
            price_element = product.find_element(
                By.CSS_SELECTOR, 'a.woocommerce-LoopProduct-link.woocommerce-loop-product__link span.price ins span.woocommerce-Price-amount.amount bdi')
            price = price_element.text.strip()
        except:
            pass

        product_info = {
            'id' : id_url,
            'URL' : href,
            'Precio' : original_price,
            'PrecioActual' : price
        }

        url_products.append(product_info)

    return url_products

"""#### FERRETERIAS MEDINA"""

def scrape_fm(drive, id_url, url):
    print(f"Scrapeando CMA: {url}...ID: {id_url}")
    drive.delete_all_cookies()
    drive.get(url)

    # ESPERAR HOMEPAGE
    homepage = 'div.elementor.elementor-791.elementor-location-archive.product'
    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, homepage)))
    except:
        print(f'Error: No se pudo cargar la pagina en 15 segundos.') #Arroja indicador de error en la url.
        return None #Devuelve listas vacias // MOD. Devuelve None

    select_productos = 'ul.products.elementor-grid.columns-3 li'
    products = driver.find_elements(By.CSS_SELECTOR, select_productos)

    url_products = []

    for product in products:
        href_element = product.find_element(By.CSS_SELECTOR, 'a.woocommerce-LoopProduct-link.woocommerce-loop-product__link')
        href = href_element.get_attribute('href')

        original_price_element = product.find_element(By.CSS_SELECTOR, 'span.price span.woocommerce-Price-amount.amount bdi')
        original_price = original_price_element.text.strip()

        price = original_price # ASIGNAMOS 'PRECIO ORIGINAL' COMO PRECIO ACTUAL, SI HAY UN PRECIO DE PROMOCION SE ASIGNARA EN LUGAR DEL 'PRECIO ORIGINAL'
        try:
            price_element = product.find_element(By.CSS_SELECTOR, 'span.price ins span.woocommerce-Price-amount.amount bdi')
            price = price_element.text.strip()
        except:
            pass

        product_info = {
            'id' : id_url,
            'URL' : href,
            'Precio' : original_price,
            'PrecioActual' : price
        }

        url_products.append(product_info)

    return url_products

"""#### SODIMAC"""

def scrape_sodimac(driver, id_url, url):
    print(f"Scrapeando CMA: {url}...ID: {id_url}")
    driver.delete_all_cookies()
    driver.get(url)

    # AGREGAR 'WAIT' PARA ESPERAR A QUE LA PAGINA CARGUE

    select_products = 'div.jsx-663919564.search-results-products-container div'
    products = driver.find_elements(By.CSS_SELECTOR, select_products)

    url_products = []

    for product in products:
        href_element = product.find_element(By.CSS_SELECTOR, 'div.jsx-672472228.product.ie11-product-container div.jsx-672472228 a')
        href = href_element.get_attribute('href')
        original_price_element = product.find_element(
            By.CSS_SELECTOR, 'div.jsx-672472228.product.ie11-product-container div.jsx-672472228.desktop-price-cart-btn div.jsx-861649955.phablet-desktop.media-component div.jsx-2333781201.product-price-and-logo div.jsx-2333781201.main.gridView div.jsx-3773524781.price.jsx-1641292515 span.jsx-3773524781.parsedPrice')
        original_price = original_price_element.text.strip()
        price = None

        product_info = {
            'id' : id_url,
            'URL' : href,
            'Price' : original_price,
            'PrecioActual' : price
        }

        url_products.append(product_info)

    return url_products

"""#### SITIO DESCONOCIDO"""

def scrape_sitio_desconocido(driver, id_url, url):
    print(f"Sitio desconocido o no soportado: {url}")
    return None

"""#### DICCIONARIO DE SCRAPEO (SEGÚN LA PAGINA)"""

# PRIMERO SE DEBE DEFINIR LA FUNCION ANTES AÑADIR NUEVOS SITIOS AQUI.
sitio_scrape = {
    "construrama.com" : scrape_cma,
    "materialesjalisco.mx" : scrape_mj, # Materiales Jalisco
    "sodimac.com.mx" : scrape_sodimac,
    "medinaferreterias.com" : scrape_fm
}

"""#### SCRAPEO WEB"""

for index, row in csv_df_copia.iterrows():
    id_ref_actual = row['ID']
    url_actual = row['URL']
    #region_actual = row['Region']
    #gerencia_actual = row['Gerencia']
    #plaza_actual = row['Plaza']
    #referencia_actual = row['Referencia']

    try:
        parsed_url = urlparse(url_actual)
        sitio = parsed_url.netloc # EJEM. EN CMA: "www.construrama.com"

        if sitio.startswith('www.'):
            sitio = sitio[4:]

        # .get NOS PERMITE ESPECIFICAR UN MANEJADOR POR DEFECTO 'scrape_sitio_desconocido' SI EL SITIO NO ESTA EN EL MAPA DEFINIDIO
        funcion_scraper = sitio_scrape.get(sitio, scrape_sitio_desconocido)


        datos_extraidos_url = funcion_scraper(driver, id_ref_actual, url_actual) # QUITE 'id_ref_actual'


    except Exception as e:
        print(f"Error al procesar URL {url_actual} antes de scrapeo: {e}")
        datos_extraidos_url = None


    if datos_extraidos_url is None:
        print(f"Saltando procesamiento adicional para URL fallida o sin productos")

        # SE NECESITA REGISTRAR ESTA INFORMACION PARA IDENTIFICAR LA REFERENCIA.
        # DEBEMOS IDENTIFICAR SI EXTRAER ESTO SIGUE SIENDO RELEVANTE.
        falla_url_info = {
            'ID' : id_ref_actual,
            'URL' : url_actual
            #'Region' : region_actual,
            #'Gerencia' : gerencia_actual,
            #'Plaza' : plaza_actual,
            #'Referencia' : referencia_actual
        }

        lista_urls_fallidas.append(falla_url_info)
        continue

    lista_completa_productos.extend(datos_extraidos_url)
    print(f"Se agregaron {len(datos_extraidos_url)} productos")

"""#### EXPORTAR CSV CON ';'"""

df_final = pd.DataFrame(lista_completa_productos)
df_final.to_csv(file_output, index = False, sep=';')

df_url_fallidas = pd.DataFrame(lista_urls_fallidas) # SOLO GENERA EL .CSV CUANDO HAY URLs CON FALLA.

if not df_url_fallidas.empty:
    df_url_fallidas.to_csv(nombre_csv_fallas, index=False, sep=';')
    print(f"Revisa las URLs fallidas guardadas en '{nombre_csv_fallas}'")
else:
    print(f"No se encontraron URLs fallidas en esta ejecucion.")

print(f"Scraping completado, los datos se han guardado en '{nombre_csv_salida}'")

driver.quit()

"""###"""