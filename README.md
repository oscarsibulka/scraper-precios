# Tracker de Precios Retail (`scraper-precios`)

Herramienta en Python para extraer, monitorear y registrar el historial de precios de productos de **Paris.cl** (por defecto, categoría ropa formal masculina), exportando los resultados de forma estructurada a **Microsoft Excel (`.xlsx`)** con cálculo automático de variación porcentual de precios.

---

## Características principales

- **Extracción estructurada vía JSON-LD**: Lee los metadatos `application/ld+json` y atributos `data-cnstrc-*` directamente del DOM para evitar roturas por cambios de clases CSS.
- **Seguimiento histórico y variación automática**: Cada ejecución agrega registros con fecha y hora, calculando `variacion_precio_pct` respecto al último precio registrado para cada `SKU`.
- **Estabilidad en lotes grandes**: Reinicio preventivo del navegador cada 25 productos para evitar fugas de memoria al procesar 100 o más ítems.
- **Multiplataforma y portable**: Compatible con **macOS, Windows y Linux**, con soporte para modo `--headless` (sin interfaz gráfica) y ejecución mediante **Docker**.

---

## Requisitos previos

- **Python 3.9 o superior**
- **Google Chrome** instalado en el sistema (Selenium 4 gestiona automáticamente `chromedriver` mediante Selenium Manager).
- *(Opcional)* **Docker** si se desea ejecutar en un contenedor aislado sin instalar dependencias locales.

---

## Instalación y ejecución local

### 1. Clonar el repositorio
```bash
git clone [https://github.com/oscarsibulka/scraper-precios.git](https://github.com/oscarsibulka/scraper-precios.git)
cd scraper-precios
```

### 2. Crear y activar un entorno virtual

**En macOS / Linux:**
```bash
python3 -m venv venv
source venv/bin/activate
```

**En Windows (PowerShell):**
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### 3. Instalar dependencias
```bash
pip install -r requirements.txt
```

### 4. Ejecutar el scraper

- **Ejecución estándar (100 productos, modo visible):**
  ```bash
  python Scrapper.py
  ```

- **Ejecución rápida de prueba (10 productos):**
  ```bash
  python Scrapper.py --cantidad 10
  ```

- **Ejecución en servidor / sin ventana gráfica (`--headless`):**
  ```bash
  python Scrapper.py --headless --cantidad 100
  ```

- **Personalizar categoría o archivo de salida:**
  ```bash
  python Scrapper.py --url "[https://www.paris.cl/hombre/moda/ropa-formal/](https://www.paris.cl/hombre/moda/ropa-formal/)" --cantidad 50 --salida "reporte_paris.xlsx"
  ```

---

## Ejecución con Docker (100% reproducible)

Para ejecutar el proyecto sin depender de las versiones instaladas en el sistema anfitrión:

```bash
docker build -t scraper-precios .
docker run --rm -v "$(pwd):/app" scraper-precios
```

Esto generará el archivo `seguimiento_precios.xlsx` directamente en tu carpeta local.

---

## Estructura del Excel generado (`seguimiento_precios.xlsx`)

| Columna | Descripción |
| :--- | :--- |
| `fecha_extraccion` | Fecha de captura (`YYYY-MM-DD`) |
| `hora_extraccion` | Hora de captura (`HH:MM`) |
| `tienda` | Vendedor / tienda (`Paris` o seller asociado) |
| `categoria` | Ruta de categoría del producto |
| `sku` | Identificador único del producto |
| `marca` | Marca del producto |
| `nombre_producto` | Nombre comercial |
| `precio_normal` | Precio de lista sin descuento (CLP) |
| `precio_oferta` | Precio vigente / oferta (CLP) |
| `precio_tarjeta` | Espacio reservado para precio con medio de pago |
| `variacion_precio_pct` | Variación % de `precio_oferta` frente al último registro del mismo SKU |
| `url` | Enlace directo a la ficha del producto |

