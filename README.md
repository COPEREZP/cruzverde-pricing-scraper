# Cruz Verde Pricing Scraper

Scraper diario de precios de Cruz Verde (cruzverde.cl) para análisis de precios de la competencia en farmacias de Chile. Corre solo todos los días en GitHub Actions y guarda la historia de precios en PostgreSQL (Neon).

Cada corrida guarda una foto completa del catálogo: precio normal, precio oferta, descuento, laboratorio, forma farmacéutica, cantidad y concentración.

- **PostgreSQL**, tabla `cruzverde_productos`: se acumula la historia de precios día a día.
- **Excel de la corrida**: queda como archivo descargable en la pestaña Actions de GitHub (90 días).

## Cómo funciona

1. Abre Chrome y elige la comuna Ñuñoa, porque los precios de Cruz Verde dependen de la comuna.
2. Lee el mapa de categorías que Cruz Verde publica (`sitemap_6-category.xml` y `sitemap_7-category.xml`) y se queda con las secciones del menú: Medicamentos, Dermocosmética, Belleza, Vitaminas y Suplementos, etc.
3. En cada subcategoría captura la consulta que la página hace para listar productos y la repite paginando hasta traer todo.
4. Clasifica cada producto (forma farmacéutica, cantidad, concentración) y guarda los resultados.

## Corrida automática (GitHub Actions)

El archivo `.github/workflows/cruzverde_diario.yml` lo programa todos los días a las 20:30 hora de Chile.

Datos de conexión: en el repositorio, **Settings > Secrets and variables > Actions**, se crean estos secrets:
`POSTGRES_USER`, `POSTGRES_PASSWORD`, `POSTGRES_HOST`, `POSTGRES_PORT`, `POSTGRES_DATABASE`.

Para correrlo a mano: pestaña **Actions > Scraper Cruz Verde diario > Run workflow** (con la opción de prueba corta).

## Uso local

```bash
pip install -r requirements.txt
python cruzverde_scraper.py --configurar-comuna   # solo la primera vez
python cruzverde_scraper.py --prueba              # prueba corta
python cruzverde_scraper.py                       # corrida completa
```

## Columnas principales

| Columna | Descripción |
|---|---|
| store, comuna | Farmacia y comuna de los precios |
| category, categories, subcategory | Sección principal, todas sus secciones y subcategoría |
| product_name, laboratorio | Nombre completo y laboratorio/marca |
| forma_farmaceutica, cantidad, unidad, concentracion | Clasificación del producto |
| precio_normal, precio_oferta, final_price, discount | Precios y descuento |
| date_scraped | Fecha y hora (Chile) de la foto |
