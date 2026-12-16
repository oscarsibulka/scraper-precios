from datetime import datetime
from pathlib import Path
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

def crear_excel_base(ruta_archivo: str = "seguimiento_precios.xlsx") -> None:
    columnas = [
        "fecha_extraccion",
        "hora_extraccion",
        "tienda",
        "categoria",
        "sku",
        "marca",
        "nombre_producto",
        "precio_normal",
        "precio_oferta",
        "precio_tarjeta",
        "variacion_precio_pct",
        "url",
    ]

    # Fila de ejemplo para visualizar la estructura antes de conectar el scraper
    ahora = datetime.now()
    ejemplo = [
        {
            "fecha_extraccion": ahora.strftime("%Y-%m-%d"),
            "hora_extraccion": ahora.strftime("%H:%M"),
            "tienda": "Ejemplo",
            "categoria": "General",
            "sku": "SKU-001",
            "marca": "Marca Ejemplo",
            "nombre_producto": "Producto de prueba",
            "precio_normal": 49990,
            "precio_oferta": 39990,
            "precio_tarjeta": 34990,
            "variacion_precio_pct": 0.0,
            "url": "https://www.paris.cl/hombre/moda/ropa-formal/",
        }
    ]

    df = pd.DataFrame(ejemplo, columns=columnas)
    ruta = Path(ruta_archivo)

    with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Precios", index=False)

        # Ajuste simple de ancho de columnas para que se lea ordenado
        hoja = writer.sheets["Precios"]
        for col in hoja.columns:
            max_largo = max(len(str(celda.value or "")) for celda in col)
            hoja.column_dimensions[col[0].column_letter].width = max(max_largo + 4, 16)

    print(f"Archivo creado correctamente en: {ruta.resolve()}")




def probar_selenium_paris(
    url: str = "https://www.paris.cl/hombre/moda/ropa-formal/",
) -> None:
  opciones = Options()
  # Dejamos la ventana visible para que veas cómo abre Chrome y carga la página
  opciones.add_argument("--disable-blink-features=AutomationControlled")

  driver = webdriver.Chrome(options=opciones)
  try:
    print("Abriendo página en Chrome...")
    driver.get(url)

    # Espera hasta 15 segundos a que cargue algo de texto en el cuerpo de la página
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )
    print("Título de la página:", driver.title)

    # Busca posibles enlaces de productos para ver qué estructura usa París
    enlaces = driver.find_elements(By.TAG_NAME, "a")
    urls_productos = []
    for enlace in enlaces:
      href = enlace.get_attribute("href") or ""
      if "/p-" in href or "/producto/" in href or "paris.cl/" in href:
        if href not in urls_productos and len(href) > 35:
          urls_productos.append(href)

    print(f"Se encontraron {len(urls_productos)} enlaces candidatos.")
    for link in urls_productos[:5]:
      print(" -", link)

  finally:
    input("\nPresiona ENTER en la terminal para cerrar Chrome...")
    driver.quit()
import json


def extraer_detalle_producto(
    url: str = (
        "https://www.paris.cl/blazer-manhattan-lt-grey-MKEU8CDZU0.html"
    ),
) -> dict:
  opciones = Options()
  opciones.add_argument("--disable-blink-features=AutomationControlled")

  driver = webdriver.Chrome(options=opciones)
  datos = {"url": url}

  try:
    driver.get(url)
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )

    # 1. Intentar leer atributos del contenedor principal
    try:
      contenedor = driver.find_element(
          By.CSS_SELECTOR, '[data-testid="product-details-container"]'
      )
      datos["sku_attr"] = contenedor.get_attribute("data-cnstrc-item-id")
      datos["nombre_attr"] = contenedor.get_attribute("data-cnstrc-item-name")
    except Exception:
      datos["sku_attr"] = None
      datos["nombre_attr"] = None

    # 2. Intentar leer el JSON-LD del producto
    datos["jsonld"] = None
    scripts_json = driver.find_elements(
        By.CSS_SELECTOR, 'script[type="application/ld+json"]'
    )
    for script in scripts_json:
      contenido = script.get_attribute("textContent") or ""
      if '"@type"' in contenido and (
          '"Product"' in contenido or "sku" in contenido.lower()
      ):
        try:
          datos["jsonld"] = json.loads(contenido)
          break
        except json.JSONDecodeError:
          continue

    print("Datos extraídos:")
    print(" - SKU (atributo):", datos["sku_attr"])
    print(" - Nombre (atributo):", datos["nombre_attr"])
    print(" - JSON-LD encontrado:", datos["jsonld"] is not None)
    if isinstance(datos["jsonld"], dict):
          print(" - Claves JSON-LD:", list(datos["jsonld"].keys()))
          print(" - Brand:", datos["jsonld"].get("brand"))
          print(" - Category:", datos["jsonld"].get("category"))
          print(" - Offers:", datos["jsonld"].get("offers"))

  finally:
    input("\nPresiona ENTER en la terminal para cerrar Chrome...")
    driver.quit()

  return datos
def guardar_en_excel(
    datos_producto: dict, ruta_archivo: str = "seguimiento_precios.xlsx"
) -> None:
  columnas = [
      "fecha_extraccion",
      "hora_extraccion",
      "tienda",
      "categoria",
      "sku",
      "marca",
      "nombre_producto",
      "precio_normal",
      "precio_oferta",
      "precio_tarjeta",
      "variacion_precio_pct",
      "url",
  ]

  jsonld = datos_producto.get("jsonld") if isinstance(datos_producto.get("jsonld"), dict) else {}
  brand_info = jsonld.get("brand") if isinstance(jsonld.get("brand"), dict) else {}
  offers = jsonld.get("offers") if isinstance(jsonld.get("offers"), list) else []

  # Extraer precios ordenados de mayor a menor si existen offers
  precios = []
  vendedor = "Paris"
  for of in offers:
    if isinstance(of, dict):
      if "price" in of and of["price"] is not None:
        try:
          precios.append(float(of["price"]))
        except (ValueError, TypeError):
          pass
      seller = of.get("seller")
      if isinstance(seller, dict) and seller.get("name"):
        vendedor = seller["name"]

  precios_ordenados = sorted(set(precios), reverse=True)
  precio_normal = precios_ordenados[0] if len(precios_ordenados) >= 1 else None
  precio_oferta = precios_ordenados[1] if len(precios_ordenados) >= 2 else precio_normal

  ahora = datetime.now()
  fila = {
      "fecha_extraccion": ahora.strftime("%Y-%m-%d"),
      "hora_extraccion": ahora.strftime("%H:%M"),
      "tienda": vendedor,
      "categoria": jsonld.get("category") or "Sin categoría",
      "sku": jsonld.get("sku") or datos_producto.get("sku_attr"),
      "marca": brand_info.get("name") or "Sin marca",
      "nombre_producto": jsonld.get("name") or datos_producto.get("nombre_attr"),
      "precio_normal": precio_normal,
      "precio_oferta": precio_oferta,
      "precio_tarjeta": None,
      "variacion_precio_pct": None,
      "url": jsonld.get("url") or datos_producto.get("url"),
  }

  ruta = Path(ruta_archivo)
  if ruta.exists():
    df_existente = pd.read_excel(ruta, sheet_name="Precios")
    df_nuevo = pd.concat([df_existente, pd.DataFrame([fila], columns=columnas)], ignore_index=True)
  else:
    df_nuevo = pd.DataFrame([fila], columns=columnas)

  with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
    df_nuevo.to_excel(writer, sheet_name="Precios", index=False)
    hoja = writer.sheets["Precios"]
    for col in hoja.columns:
      max_largo = max(len(str(celda.value or "")) for celda in col)
      hoja.column_dimensions[col[0].column_letter].width = max(max_largo + 4, 16)

  print(f"Fila guardada en {ruta.resolve()} (total filas: {len(df_nuevo)})")
def obtener_urls_categoria(
    url_categoria: str = "https://www.paris.cl/hombre/moda/ropa-formal/",
    limite: int = 100,
) -> list:
  opciones = Options()
  opciones.add_argument("--disable-blink-features=AutomationControlled")

  driver = webdriver.Chrome(options=opciones)
  urls_encontradas = []

  try:
    driver.get(url_categoria)
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )

    # Hacer scroll hacia abajo para forzar la carga de más productos
    for _ in range(5):
      driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
      WebDriverWait(driver, 5).until(
          lambda d: d.execute_script("return document.readyState")
          == "complete"
      )

    enlaces = driver.find_elements(By.TAG_NAME, "a")
    for enlace in enlaces:
      href = enlace.get_attribute("href") or ""
      # En Paris las fichas de producto suelen terminar en .html y tener código SKU
      if "paris.cl/" in href and href.endswith(".html"):
        if href not in urls_encontradas:
          urls_encontradas.append(href)
      if len(urls_encontradas) >= limite:
        break

  finally:
    driver.quit()

  print(f"URLs de producto recolectadas: {len(urls_encontradas)}")
  return urls_encontradas
def correr_lote_productos(
    url_categoria: str = "https://www.paris.cl/hombre/moda/ropa-formal/",
    cantidad: int = 10,
) -> None:
  urls = obtener_urls_categoria(url_categoria=url_categoria, limite=cantidad)
  if not urls:
    print("No se encontraron URLs en la categoría.")
    return

  opciones = Options()
  opciones.add_argument("--disable-blink-features=AutomationControlled")
  driver = webdriver.Chrome(options=opciones)

  try:
    for idx, url in enumerate(urls, start=1):
      print(f"\n[{idx}/{len(urls)}] Procesando: {url}")
      try:
        driver.get(url)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )

        datos = {"url": url, "sku_attr": None, "nombre_attr": None, "jsonld": None}
        try:
          contenedor = driver.find_element(
              By.CSS_SELECTOR, '[data-testid="product-details-container"]'
          )
          datos["sku_attr"] = contenedor.get_attribute("data-cnstrc-item-id")
          datos["nombre_attr"] = contenedor.get_attribute(
              "data-cnstrc-item-name"
          )
        except Exception:
          pass

        scripts_json = driver.find_elements(
            By.CSS_SELECTOR, 'script[type="application/ld+json"]'
        )
        for script in scripts_json:
          contenido = script.get_attribute("textContent") or ""
          if '"@type"' in contenido and (
              '"Product"' in contenido or "sku" in contenido.lower()
          ):
            try:
              datos["jsonld"] = json.loads(contenido)
              break
            except json.JSONDecodeError:
              continue

        guardar_en_excel(datos)

      except Exception as e:
        print(f"Error en producto {idx} ({url}): {e}")
        continue
  finally:
    driver.quit()

if __name__ == "__main__":
  correr_lote_productos(cantidad=15)




