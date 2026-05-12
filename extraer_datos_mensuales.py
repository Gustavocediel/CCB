#!/usr/bin/env python3
"""
Extrae datos mensuales desde varios archivos Excel con la misma estructura.

El archivo de configuracion debe tener 8 columnas:

    Anio | Mes | Colombia: Ventas reales | Colombia: Personal ocupado |
    Bogota: Ventas reales | Bogota: Personal ocupado |
    Cundinamarca: Ventas reales | Cundinamarca: Personal ocupado

Las columnas 3 a 8 pueden contener formulas/referencias externas de Excel como:

    =('https://.../[anex-EMC-ComercioMinorista-ene2020.xlsx]1.1'!$C$14)

El script toma de cada referencia:

    - archivo: anex-EMC-ComercioMinorista-ene2020.xlsx
    - hoja: 1.1
    - celda: C14

Luego busca el archivo en una carpeta local y extrae el valor de esa hoja/celda.

Ejemplos:

    python3 extraer_datos_mensuales.py \
        --config "extraccion PY EMC.txt" \
        --carpeta-excel "C:/Users/tu_usuario/Documents/Backup 2026/Extraccion datos/emc" \
        --salida "resultado_extraccion.xlsx"

    python3 extraer_datos_mensuales.py \
        --config "extraccion PY EMC.txt" \
        --solo-parsear \
        --salida "referencias_parseadas.xlsx"

Dependencias:

    pip install openpyxl pandas

openpyxl es necesario para abrir y generar Excel. pandas solo se necesita si la
configuracion esta en formato .xlsx; para .txt/.csv no es obligatorio.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlparse


EXTENSIONES_EXCEL = {".xlsx", ".xlsm", ".xls"}
PATRON_REFERENCIA_EXCEL = re.compile(
    r"\[(?P<archivo>[^\]]+\.(?:xlsx|xlsm|xls))\]"
    r"(?P<hoja>[^'!]+)"
    r"'?!"
    r"\$?(?P<columna>[A-Za-z]{1,3})\$?(?P<fila>\d+)",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class ColumnaDato:
    campo: str
    region: str
    indicador: str
    encabezado_original: str


@dataclass(frozen=True)
class ReferenciaExcel:
    texto_original: str
    archivo: str
    hoja: str
    celda: str
    ruta_sugerida: Path | None = None


@dataclass
class FilaResultado:
    anio: str
    mes: str
    columna: ColumnaDato
    referencia: ReferenciaExcel
    valor: Any = None
    archivo_resuelto: Path | None = None
    error: str = ""


def normalizar_texto(valor: Any) -> str:
    if valor is None:
        return ""
    return str(valor).strip()


def quitar_acentos(texto: str) -> str:
    texto_normalizado = unicodedata.normalize("NFKD", texto)
    return "".join(caracter for caracter in texto_normalizado if not unicodedata.combining(caracter))


def crear_slug(texto: str) -> str:
    texto = quitar_acentos(texto).lower()
    texto = re.sub(r"[^a-z0-9]+", "_", texto)
    return texto.strip("_")


def detectar_delimitador(ruta_config: Path) -> str:
    muestra = ruta_config.read_text(encoding="utf-8-sig")[:4096]
    if "\t" in muestra:
        return "\t"

    try:
        return csv.Sniffer().sniff(muestra, delimiters=",;|").delimiter
    except csv.Error:
        return ","


def leer_configuracion(ruta_config: Path) -> list[dict[str, Any]]:
    if not ruta_config.exists():
        raise FileNotFoundError(f"No existe el archivo de configuracion: {ruta_config}")

    extension = ruta_config.suffix.lower()
    if extension in {".txt", ".csv", ".tsv"}:
        delimitador = "\t" if extension == ".tsv" else detectar_delimitador(ruta_config)
        with ruta_config.open("r", encoding="utf-8-sig", newline="") as archivo:
            return list(csv.DictReader(archivo, delimiter=delimitador))

    if extension in {".xlsx", ".xlsm", ".xls"}:
        try:
            import pandas as pd
        except ImportError as exc:
            raise SystemExit(
                "Para leer configuraciones en Excel instala pandas: pip install pandas openpyxl"
            ) from exc

        dataframe = pd.read_excel(ruta_config, dtype=str).fillna("")
        return dataframe.to_dict(orient="records")

    raise ValueError("La configuracion debe ser .txt, .csv, .tsv, .xlsx, .xlsm o .xls")


def obtener_columna_periodo(encabezados: list[str], nombre_buscado: str) -> str:
    aliases = {
        "anio": {"anio", "ano"},
        "mes": {"mes"},
    }
    buscados = aliases.get(crear_slug(nombre_buscado), {crear_slug(nombre_buscado)})
    for encabezado in encabezados:
        if crear_slug(encabezado) in buscados:
            return encabezado
    raise ValueError(f"No se encontro la columna obligatoria: {nombre_buscado}")


def identificar_columnas(filas: list[dict[str, Any]]) -> tuple[str, str, list[ColumnaDato]]:
    if not filas:
        raise ValueError("El archivo de configuracion esta vacio.")

    encabezados = list(filas[0].keys())
    columna_anio = obtener_columna_periodo(encabezados, "anio")
    columna_mes = obtener_columna_periodo(encabezados, "mes")
    columnas_datos = [
        encabezado
        for encabezado in encabezados
        if encabezado not in {columna_anio, columna_mes} and normalizar_texto(encabezado)
    ]

    if len(columnas_datos) != 6:
        raise ValueError(
            "Se esperaban 6 columnas de datos despues de Anio/Mes, "
            f"pero se encontraron {len(columnas_datos)}."
        )

    return columna_anio, columna_mes, [crear_columna_dato(encabezado) for encabezado in columnas_datos]


def crear_columna_dato(encabezado: str) -> ColumnaDato:
    if ":" in encabezado:
        region, indicador = [parte.strip() for parte in encabezado.split(":", 1)]
    else:
        region = ""
        indicador = encabezado.strip()

    campo = crear_slug(f"{region}_{indicador}" if region else indicador)
    return ColumnaDato(
        campo=campo,
        region=region,
        indicador=indicador,
        encabezado_original=encabezado,
    )


def limpiar_referencia(texto: str) -> str:
    texto = normalizar_texto(texto)
    if texto.startswith("="):
        texto = texto[1:].strip()

    while texto.startswith("(") and texto.endswith(")"):
        texto = texto[1:-1].strip()

    return texto.strip()


def extraer_ruta_sugerida(texto: str, archivo: str) -> Path | None:
    """
    Intenta recuperar una ruta completa desde la referencia externa.

    Si la referencia viene de SharePoint/URL, no devuelve ruta local; en ese
    caso se usara --carpeta-excel para buscar por nombre de archivo.
    """
    texto = limpiar_referencia(texto).strip("'\"")
    indice_archivo = texto.lower().find(f"[{archivo.lower()}]")
    if indice_archivo == -1:
        return None

    prefijo = texto[:indice_archivo].strip("'\"")
    if not prefijo:
        return None

    if urlparse(prefijo).scheme in {"http", "https"}:
        return None

    prefijo = unquote(prefijo)
    return Path(prefijo) / archivo


def parsear_referencia_excel(texto: str) -> ReferenciaExcel:
    texto_limpio = limpiar_referencia(texto)

    # Formato alternativo manual: archivo.xlsx|Hoja|C14
    if "|" in texto_limpio:
        partes = [parte.strip().strip("'\"") for parte in texto_limpio.split("|")]
        if len(partes) == 3:
            archivo, hoja, celda = partes
            return ReferenciaExcel(
                texto_original=texto,
                archivo=Path(archivo).name,
                hoja=hoja,
                celda=normalizar_celda(celda),
                ruta_sugerida=Path(archivo) if Path(archivo).suffix.lower() in EXTENSIONES_EXCEL else None,
            )

    coincidencia = PATRON_REFERENCIA_EXCEL.search(texto_limpio)
    if not coincidencia:
        raise ValueError("No se pudo interpretar la referencia de Excel")

    archivo = coincidencia.group("archivo")
    hoja = coincidencia.group("hoja").strip()
    celda = normalizar_celda(f"{coincidencia.group('columna')}{coincidencia.group('fila')}")
    return ReferenciaExcel(
        texto_original=texto,
        archivo=archivo,
        hoja=hoja,
        celda=celda,
        ruta_sugerida=extraer_ruta_sugerida(texto_limpio, archivo),
    )


def normalizar_celda(celda: str) -> str:
    return celda.replace("$", "").strip().upper()


class BuscadorArchivosExcel:
    def __init__(self, carpeta_excel: Path | None) -> None:
        self.carpeta_excel = carpeta_excel
        self.indice: dict[str, list[Path]] = {}
        if carpeta_excel:
            self._crear_indice(carpeta_excel)

    def _crear_indice(self, carpeta_excel: Path) -> None:
        if not carpeta_excel.exists():
            raise FileNotFoundError(f"No existe la carpeta de Excel: {carpeta_excel}")

        for ruta in carpeta_excel.rglob("*"):
            if ruta.is_file() and ruta.suffix.lower() in EXTENSIONES_EXCEL:
                self.indice.setdefault(ruta.name.lower(), []).append(ruta)

    def resolver(self, referencia: ReferenciaExcel) -> tuple[Path | None, str]:
        if referencia.ruta_sugerida and referencia.ruta_sugerida.exists():
            return referencia.ruta_sugerida, ""

        archivo_directo = Path(referencia.archivo)
        if archivo_directo.exists():
            return archivo_directo, ""

        coincidencias = self.indice.get(referencia.archivo.lower(), [])
        if len(coincidencias) == 1:
            return coincidencias[0], ""
        if len(coincidencias) > 1:
            rutas = "; ".join(str(ruta) for ruta in coincidencias[:5])
            return None, f"Hay varias coincidencias para {referencia.archivo}: {rutas}"

        if self.carpeta_excel:
            return None, f"No se encontro {referencia.archivo} dentro de {self.carpeta_excel}"
        return None, (
            f"No se encontro {referencia.archivo}. "
            "Usa --carpeta-excel para indicar la carpeta local donde estan los archivos."
        )


class LectorExcel:
    def __init__(self) -> None:
        self.libros: dict[Path, Any] = {}
        self.load_workbook = cargar_openpyxl()[1]

    def leer_valor(self, ruta_archivo: Path, hoja: str, celda: str) -> Any:
        ruta_archivo = ruta_archivo.resolve()
        if ruta_archivo not in self.libros:
            self.libros[ruta_archivo] = self.load_workbook(
                ruta_archivo,
                data_only=True,
                read_only=True,
            )

        libro = self.libros[ruta_archivo]
        hoja_real = obtener_hoja(libro, hoja)
        return libro[hoja_real][celda].value

    def cerrar(self) -> None:
        for libro in self.libros.values():
            libro.close()
        self.libros.clear()


def cargar_openpyxl() -> tuple[Any, Any]:
    try:
        from openpyxl import Workbook, load_workbook
    except ImportError as exc:
        raise SystemExit("Falta instalar openpyxl. Ejecuta: pip install openpyxl") from exc

    return Workbook, load_workbook


def obtener_hoja(libro: Any, hoja: str) -> str:
    if hoja in libro.sheetnames:
        return hoja

    hoja_normalizada = hoja.strip().lower()
    for nombre_hoja in libro.sheetnames:
        if nombre_hoja.strip().lower() == hoja_normalizada:
            return nombre_hoja

    raise KeyError(f"No existe la hoja '{hoja}'. Hojas disponibles: {', '.join(libro.sheetnames)}")


def procesar_configuracion(
    filas: list[dict[str, Any]],
    carpeta_excel: Path | None,
    solo_parsear: bool,
) -> tuple[list[FilaResultado], list[dict[str, Any]]]:
    columna_anio, columna_mes, columnas_datos = identificar_columnas(filas)
    buscador = BuscadorArchivosExcel(carpeta_excel) if not solo_parsear else None
    lector = LectorExcel() if not solo_parsear else None
    resultados: list[FilaResultado] = []
    errores: list[dict[str, Any]] = []

    try:
        for numero_fila, fila in enumerate(filas, start=2):
            anio = normalizar_texto(fila.get(columna_anio))
            mes = normalizar_texto(fila.get(columna_mes))

            for columna in columnas_datos:
                texto_referencia = normalizar_texto(fila.get(columna.encabezado_original))
                resultado = procesar_celda_configuracion(
                    numero_fila=numero_fila,
                    anio=anio,
                    mes=mes,
                    columna=columna,
                    texto_referencia=texto_referencia,
                    buscador=buscador,
                    lector=lector,
                    solo_parsear=solo_parsear,
                )
                resultados.append(resultado)
                if resultado.error:
                    errores.append(resultado_a_error(numero_fila, resultado))
    finally:
        if lector:
            lector.cerrar()

    return resultados, errores


def procesar_celda_configuracion(
    numero_fila: int,
    anio: str,
    mes: str,
    columna: ColumnaDato,
    texto_referencia: str,
    buscador: BuscadorArchivosExcel | None,
    lector: LectorExcel | None,
    solo_parsear: bool,
) -> FilaResultado:
    if not texto_referencia:
        referencia_vacia = ReferenciaExcel("", "", "", "")
        return FilaResultado(anio, mes, columna, referencia_vacia, error="Referencia vacia")

    try:
        referencia = parsear_referencia_excel(texto_referencia)
    except Exception as exc:  # noqa: BLE001 - se conserva la fila que fallo.
        referencia_error = ReferenciaExcel(texto_referencia, "", "", "")
        return FilaResultado(anio, mes, columna, referencia_error, error=str(exc))

    resultado = FilaResultado(anio, mes, columna, referencia)
    if solo_parsear:
        return resultado

    if buscador is None or lector is None:
        resultado.error = "Falta inicializar el buscador o lector de Excel"
        return resultado

    ruta_archivo, error_resolucion = buscador.resolver(referencia)
    if error_resolucion:
        resultado.error = error_resolucion
        return resultado

    resultado.archivo_resuelto = ruta_archivo
    try:
        resultado.valor = lector.leer_valor(ruta_archivo, referencia.hoja, referencia.celda)
    except Exception as exc:  # noqa: BLE001 - se reporta y se sigue con los demas datos.
        resultado.error = f"No se pudo leer fila {numero_fila}: {exc}"

    return resultado


def resultado_a_error(numero_fila: int, resultado: FilaResultado) -> dict[str, Any]:
    return {
        "fila_configuracion": numero_fila,
        "anio": resultado.anio,
        "mes": resultado.mes,
        "campo": resultado.columna.campo,
        "archivo": resultado.referencia.archivo,
        "hoja": resultado.referencia.hoja,
        "celda": resultado.referencia.celda,
        "error": resultado.error,
        "referencia_original": resultado.referencia.texto_original,
    }


def crear_tabla_larga(resultados: list[FilaResultado]) -> list[dict[str, Any]]:
    filas: list[dict[str, Any]] = []
    for resultado in resultados:
        if resultado.error:
            continue
        filas.append(
            {
                "anio": resultado.anio,
                "mes": resultado.mes,
                "region": resultado.columna.region,
                "indicador": resultado.columna.indicador,
                "campo": resultado.columna.campo,
                "valor": resultado.valor,
                "archivo": resultado.referencia.archivo,
                "hoja": resultado.referencia.hoja,
                "celda": resultado.referencia.celda,
                "archivo_resuelto": str(resultado.archivo_resuelto or ""),
            }
        )
    return filas


def crear_tabla_ancha(resultados: list[FilaResultado]) -> list[dict[str, Any]]:
    por_periodo: dict[tuple[str, str], dict[str, Any]] = {}
    orden_campos: list[str] = []

    for resultado in resultados:
        if resultado.columna.campo not in orden_campos:
            orden_campos.append(resultado.columna.campo)
        llave = (resultado.anio, resultado.mes)
        por_periodo.setdefault(llave, {"anio": resultado.anio, "mes": resultado.mes})
        if not resultado.error:
            por_periodo[llave][resultado.columna.campo] = resultado.valor

    filas = list(por_periodo.values())
    for fila in filas:
        for campo in orden_campos:
            fila.setdefault(campo, "")
    return filas


def crear_tabla_referencias(resultados: list[FilaResultado]) -> list[dict[str, Any]]:
    filas: list[dict[str, Any]] = []
    for resultado in resultados:
        filas.append(
            {
                "anio": resultado.anio,
                "mes": resultado.mes,
                "campo": resultado.columna.campo,
                "region": resultado.columna.region,
                "indicador": resultado.columna.indicador,
                "archivo": resultado.referencia.archivo,
                "hoja": resultado.referencia.hoja,
                "celda": resultado.referencia.celda,
                "archivo_resuelto": str(resultado.archivo_resuelto or ""),
                "error": resultado.error,
                "referencia_original": resultado.referencia.texto_original,
            }
        )
    return filas


def guardar_resultados(
    ruta_salida: Path,
    tabla_larga: list[dict[str, Any]],
    tabla_ancha: list[dict[str, Any]],
    tabla_referencias: list[dict[str, Any]],
    errores: list[dict[str, Any]],
) -> None:
    if ruta_salida.suffix.lower() == ".csv":
        guardar_csv(ruta_salida, tabla_larga)
        guardar_csv(ruta_salida.with_name(f"{ruta_salida.stem}_referencias.csv"), tabla_referencias)
        if errores:
            guardar_csv(ruta_salida.with_name(f"{ruta_salida.stem}_errores.csv"), errores)
        return

    guardar_excel(ruta_salida, tabla_larga, tabla_ancha, tabla_referencias, errores)


def guardar_csv(ruta: Path, filas: list[dict[str, Any]]) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if not filas:
        ruta.write_text("", encoding="utf-8")
        return

    with ruta.open("w", encoding="utf-8-sig", newline="") as archivo:
        escritor = csv.DictWriter(archivo, fieldnames=list(filas[0].keys()))
        escritor.writeheader()
        escritor.writerows(filas)


def guardar_excel(
    ruta: Path,
    tabla_larga: list[dict[str, Any]],
    tabla_ancha: list[dict[str, Any]],
    tabla_referencias: list[dict[str, Any]],
    errores: list[dict[str, Any]],
) -> None:
    Workbook, _ = cargar_openpyxl()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    libro = Workbook()

    hoja_larga = libro.active
    hoja_larga.title = "resultado_largo"
    escribir_hoja(hoja_larga, tabla_larga)

    hoja_ancha = libro.create_sheet("resultado_ancho")
    escribir_hoja(hoja_ancha, tabla_ancha)

    hoja_referencias = libro.create_sheet("referencias")
    escribir_hoja(hoja_referencias, tabla_referencias)

    hoja_errores = libro.create_sheet("errores")
    escribir_hoja(hoja_errores, errores)

    libro.save(ruta)


def escribir_hoja(hoja: Any, filas: list[dict[str, Any]]) -> None:
    if not filas:
        hoja.append(["sin_datos"])
        return

    columnas = list(filas[0].keys())
    hoja.append(columnas)
    for fila in filas:
        hoja.append([fila.get(columna, "") for columna in columnas])


def parsear_argumentos() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extrae datos desde referencias externas de Excel por anio/mes."
    )
    parser.add_argument(
        "--config",
        type=Path,
        required=True,
        help="Archivo .txt/.csv/.tsv/.xlsx con 8 columnas: Anio, Mes y 6 referencias.",
    )
    parser.add_argument(
        "--carpeta-excel",
        type=Path,
        default=None,
        help="Carpeta local donde estan los Excel mensuales. Se busca recursivamente.",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=Path("resultado_extraccion.xlsx"),
        help="Archivo de salida .xlsx o .csv.",
    )
    parser.add_argument(
        "--solo-parsear",
        action="store_true",
        help="Solo interpreta archivo/hoja/celda desde las formulas, sin abrir los Excel.",
    )
    return parser.parse_args()


def main() -> int:
    args = parsear_argumentos()

    if not args.solo_parsear and not args.carpeta_excel:
        raise SystemExit(
            "Debes indicar --carpeta-excel con la carpeta local de los archivos, "
            "o usar --solo-parsear para validar solo las referencias."
        )

    filas_configuracion = leer_configuracion(args.config)
    resultados, errores = procesar_configuracion(
        filas=filas_configuracion,
        carpeta_excel=args.carpeta_excel,
        solo_parsear=args.solo_parsear,
    )

    if args.solo_parsear:
        tabla_larga: list[dict[str, Any]] = []
        tabla_ancha: list[dict[str, Any]] = []
    else:
        tabla_larga = crear_tabla_larga(resultados)
        tabla_ancha = crear_tabla_ancha(resultados)
    tabla_referencias = crear_tabla_referencias(resultados)
    guardar_resultados(args.salida, tabla_larga, tabla_ancha, tabla_referencias, errores)

    print(f"Referencias procesadas: {len(resultados)}")
    print(f"Valores extraidos: {len(tabla_larga)}")
    print(f"Errores registrados: {len(errores)}")
    print(f"Archivo generado: {args.salida}")

    if args.solo_parsear:
        return 0
    return 0 if tabla_larga else 1


if __name__ == "__main__":
    sys.exit(main())
