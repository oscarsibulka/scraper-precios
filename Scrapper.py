import argparse
from datetime import datetime
import json
from pathlib import Path
from typing import Optional
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

COLUMNAS_EXCEL = [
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


def crear_driver(headless: bool = False) -> webdriver.Chrome:
  """Crea una instancia de Chrome compatible con macOS, Windows y Linux/Docker."""
  opciones = Options()
  opciones.add_argument("--disable-blink-features=AutomationControlled")
  opciones.add_argument("--no-sandbox")
  opciones.add_argument("--disable-dev-shm-usage")
  opciones.add_argument("--window-size=1920,1080")
  if headless:
    opciones.add_argument("--headless=new")
  return webdriver.Chrome(options=opciones)


def calcular_variacion_pct(
    df_existente: pd.DataFrame, sku: Optional[str], precio_actual: Optional[float]
) -> float:
  """Calcula la variación porcentual respecto al último precio_oferta registrado para el SKU."""
  if df_existente.empty or not sku or precio_actual is None:
    return 0.0

  historial_sku = df_existente[df_existente["sku"].astype(str) == str(sku)]
  if historial_sku.empty:
    return 0.0

  precios_previos = pd.to_numeric(
      historial_sku["precio_oferta"], errors="coerce"
  ).dropna()
  if precios_previos.empty:
    return 0.0

  ultimo_precio = float(precios_previos.iloc[-1])
  if ultimo_precio == 0:
    return 0.0

  return round(((precio_actual - ultimo_precio) / ultimo_precio) * 100, 2)


def guardar_en_excel(
    datos_producto: dict, ruta_archivo: str = "seguimiento_precios.xlsx"
) -> None:
  jsonld = (
      datos_producto.get("jsonld")
      if isinstance(datos_producto.get("jsonld"), dict)
      else {}
  )
  brand_info = (
      jsonld.get("brand") if isinstance(jsonld.get("brand"), dict) else {}
  )
  offers = (
      jsonld.get("offers") if isinstance(jsonld.get("offers"), list) else []
  )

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
  precio_oferta = (
      precios_ordenados[1] if len(precios_ordenados) >= 2 else precio_normal
  )

  sku = jsonld.get("sku") or datos_producto.get("sku_attr")
  ruta = Path(ruta_archivo)

  if ruta.exists():
    df_existente = pd.read_excel(ruta, sheet_name="Precios")
    variacion_pct = calcular_variacion_pct(df_existente, sku, precio_oferta)
  else:
    df_existente = pd.DataFrame(columns=COLUMNAS_EXCEL)
    variacion_pct = 0.0

  ahora = datetime.now()
  fila = {
      "fecha_extraccion": ahora.strftime("%Y-%m-%d"),
      "hora_extraccion": ahora.strftime("%H:%M"),
      "tienda": vendedor,
      "categoria": jsonld.get("category") or "Sin categoría",
      "sku": sku,
      "marca": brand_info.get("name") or "Sin marca",
      "nombre_producto": (
          jsonld.get("name") or datos_producto.get("nombre_attr")
      ),
      "precio_normal": precio_normal,
      "precio_oferta": precio_oferta,
      "precio_tarjeta": None,
      "variacion_precio_pct": variacion_pct,
      "url": jsonld.get("url") or datos_producto.get("url"),
  }

  df_fila = pd.DataFrame([fila], columns=COLUMNAS_EXCEL)
  if df_existente.empty:
    df_nuevo = df_fila
  else:
    df_nuevo = pd.concat([df_existente, df_fila], ignore_index=True)

  with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
    df_nuevo.to_excel(writer, sheet_name="Precios", index=False)
    hoja = writer.sheets["Precios"]
    for col in hoja.columns:
      max_largo = max(len(str(celda.value or "")) for celda in col)
      hoja.column_dimensions[col[0].column_letter].width = max(
          max_largo + 4, 16
      )

  print(
      f"Guardado: {fila['nombre_producto']} | Oferta: {precio_oferta} | "
      f"Var: {variacion_pct}% (Total filas: {len(df_nuevo)})"
  )


def obtener_urls_categoria(
    url_categoria: str = "https://www.paris.cl/hombre/moda/ropa-formal/",
    limite: int = 100,
    headless: bool = False,
) -> list:
  driver = crear_driver(headless=headless)
  urls_encontradas = []

  try:
    driver.get(url_categoria)
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )

    intentos_scroll = 0
    while len(urls_encontradas) < limite and intentos_scroll < 15:
      driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
      WebDriverWait(driver, 5).until(
          lambda d: d.execute_script("return document.readyState")
          == "complete"
      )

      enlaces = driver.find_elements(By.TAG_NAME, "a")
      for enlace in enlaces:
        href = enlace.get_attribute("href") or ""
        if "paris.cl/" in href and href.endswith(".html"):
          if href not in urls_encontradas:
            urls_encontradas.append(href)
        if len(urls_encontradas) >= limite:
          break

      intentos_scroll += 1

  finally:
    driver.quit()

  print(f"URLs de producto recolectadas: {len(urls_encontradas)}")
  return urls_encontradas


def extraer_datos_desde_driver(driver: webdriver.Chrome, url: str) -> dict:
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
    datos["nombre_attr"] = contenedor.get_attribute("data-cnstrc-item-name")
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

  return datos


def correr_lote_productos(
    url_categoria: str = "https://www.paris.cl/hombre/moda/ropa-formal/",
    cantidad: int = 100,
    ruta_salida: str = "seguimiento_precios.xlsx",
    headless: bool = False,
    reiniciar_cada: int = 25,
) -> None:
  urls = obtener_urls_categoria(
      url_categoria=url_categoria, limite=cantidad, headless=headless
  )
  if not urls:
    print("No se encontraron URLs en la categoría.")
    return

  driver = crear_driver(headless=headless)
  try:
    for idx, url in enumerate(urls, start=1):
      if idx > 1 and (idx - 1) % reiniciar_cada == 0:
        print(
            f"\nReiniciando navegador preventivo tras {reiniciar_cada} productos..."
        )
        driver.quit()
        driver = crear_driver(headless=headless)

      print(f"\n[{idx}/{len(urls)}] Procesando: {url}")
      try:
        datos = extraer_datos_desde_driver(driver, url)
        guardar_en_excel(datos, ruta_archivo=ruta_salida)
      except Exception as e:
        print(f"Error en producto {idx} ({url}): {e}")
        continue
  finally:
    driver.quit()


if __name__ == "__main__":
  parser = argparse.ArgumentParser(
      description="Scraper y seguimiento de precios para Paris.cl"
  )
  parser.add_argument(
      "--url",
      type=str,
      default="https://www.paris.cl/hombre/moda/ropa-formal/",
      help="URL de categoría a monitorear",
  )
  parser.add_argument(
      "--cantidad",
      type=int,
      default=100,
      help="Cantidad máxima de productos a extraer (por defecto: 100)",
  )
  parser.add_argument(
      "--salida",
      type=str,
      default="seguimiento_precios.xlsx",
      help="Ruta del archivo Excel de salida",
  )
  parser.add_argument(
      "--headless",
      action="store_true",
      help="Ejecuta Chrome sin ventana gráfica (ideal para servidores/Linux)",
  )
  args = parser.parse_args()

  correr_lote_productos(
      url_categoria=args.url,
      cantidad=args.cantidad,
      ruta_salida=args.salida,
      headless=args.headless,
  )
