# CCB

## Extraccion de datos mensuales desde Excel

Este repositorio incluye `extraer_datos_mensuales.py`, un script para extraer 6 datos por periodo desde archivos Excel mensuales que conservan la misma estructura.

El archivo de configuracion debe tener 8 columnas:

```text
Anio | Mes | Colombia: Ventas reales | Colombia: Personal ocupado | Bogota: Ventas reales | Bogota: Personal ocupado | Cundinamarca: Ventas reales | Cundinamarca: Personal ocupado
```

Tambien acepta `Año` en lugar de `Anio`.

Las columnas 3 a 8 pueden contener formulas externas de Excel como:

```text
=('https://.../[anex-EMC-ComercioMinorista-ene2020.xlsx]1.1'!$C$14)
```

De cada formula el script obtiene:

- archivo: `anex-EMC-ComercioMinorista-ene2020.xlsx`
- hoja: `1.1`
- celda: `C14`

Luego busca ese archivo dentro de una carpeta local y extrae el valor.

### 1. Instalar dependencias

```bash
pip install openpyxl pandas
```

`openpyxl` es necesario para abrir y crear archivos Excel. `pandas` solo es necesario si la configuracion se guarda como `.xlsx`; si usas `.txt`, `.tsv` o `.csv`, no es obligatorio.

### 2. Validar referencias sin abrir los Excel

Esto sirve para revisar si el script entiende bien las formulas del archivo de configuracion:

```bash
python3 extraer_datos_mensuales.py --config "extraccion PY EMC.txt" --solo-parsear --salida referencias_parseadas.xlsx
```

### 3. Ejecutar extraccion real

Indica la carpeta local donde estan los Excel mensuales. El script busca los archivos recursivamente dentro de esa carpeta:

```bash
python3 extraer_datos_mensuales.py \
  --config "extraccion PY EMC.txt" \
  --carpeta-excel "C:/Users/tu_usuario/Documents/Backup 2026/Extraccion datos presentacion temas criticos CCB 2026/emc" \
  --salida resultado_extraccion.xlsx
```

El archivo de salida incluye:

- `resultado_largo`: una fila por anio, mes, region e indicador.
- `resultado_ancho`: una fila por anio y mes con las 6 columnas consolidadas.
- `referencias`: archivo, hoja y celda interpretados desde cada formula.
- `errores`: archivos, hojas o celdas que no se pudieron leer.
