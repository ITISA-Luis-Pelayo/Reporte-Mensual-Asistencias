from __future__ import annotations

import io
import re
from datetime import date

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Reporte Mensual de Asistencias",
    page_icon="📊",
    layout="centered",
)

# pandas dayofweek: Lunes=0 ... Domingo=6
DIAS_SEMANA = {
    0: "Lunes",
    1: "Martes",
    2: "Miércoles",
    3: "Jueves",
    4: "Viernes",
    5: "Sábado",
    6: "Domingo",
}

MESES_ES = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre",
}


def limpiar_texto(valor) -> str:
    if pd.isna(valor):
        return ""
    return re.sub(r"\s+", " ", str(valor)).strip()


def decodificar_csv(contenido_bytes: bytes) -> str:
    """Decodifica UTF-8 con BOM y usa latin-1 como respaldo."""
    try:
        return contenido_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        return contenido_bytes.decode("latin-1")


def encontrar_fila_encabezado(texto_csv: str) -> int:
    """Detecta automáticamente la línea donde comienzan los encabezados del CSV."""
    for idx, linea in enumerate(texto_csv.splitlines()):
        if (
            "Nombre" in linea
            and "Apellido" in linea
            and "Fecha" in linea
            and "Registros" in linea
        ):
            return idx
    raise ValueError("No se encontró la fila de encabezados en el archivo CSV.")


def parsear_registros(valor: str) -> list[str]:
    """Extrae y ordena cronológicamente las horas HH:MM separadas por ';'."""
    texto = limpiar_texto(valor)
    if not texto or texto in {"--", "-"}:
        return []
    horas = []
    for token in texto.split(";"):
        match = re.search(r"(\d{2}:\d{2})", token.strip())
        if match:
            horas.append(match.group(1))
    horas.sort()
    return horas


def hora_a_minutos(hora_str: str) -> int:
    hh, mm = hora_str.split(":")
    return int(hh) * 60 + int(mm)


def minutos_a_hhmm(minutos: int) -> str:
    hh, mm = divmod(minutos, 60)
    return f"{hh:02d}:{mm:02d}"


def formatear_fecha_larga(d: date) -> str:
    nombre_dia = DIAS_SEMANA[d.weekday()].lower()
    return f"{nombre_dia} {d.day} de {MESES_ES[d.month].lower()} de {d.year}"


def calcular_titulo_anio_mes(fechas: pd.Series) -> str:
    """Devuelve 'Año - Mes' (si hay más de un mes en el CSV, toma el mes predominante)."""
    pares = sorted({(d.year, d.month) for d in fechas.dt.date})
    if len(pares) == 1:
        anio, mes = pares[0]
        return f"{anio} - {MESES_ES[mes]}"
    periodo_principal = fechas.dt.to_period("M").value_counts().index[0]
    return f"{periodo_principal.year} - {MESES_ES[periodo_principal.month]}"


def exportar_excel_bytes(
    df: pd.DataFrame,
    titulo_periodo: str,
    subtitulo_rango: str,
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Asistencias"

    total_cols = len(df.columns)
    ultima_col_letra = get_column_letter(total_cols)

    # Fila 1: Año - Mes (fijo de A hasta H)
    ws.merge_cells("A1:H1")
    ws["A1"] = titulo_periodo
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Fila 2: Rango de fechas del archivo (fijo de A hasta H)
    ws.merge_cells("A2:H2")
    ws["A2"] = subtitulo_rango
    ws["A2"].font = Font(italic=True, size=11, color="404040")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # Fila 3: Encabezados de la tabla
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    borde_suave = Side(border_style="thin", color="D9D9D9")
    border = Border(
        left=borde_suave, right=borde_suave, top=borde_suave, bottom=borde_suave
    )

    headers = list(df.columns)
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[3].height = 30

    # Fila 4 en adelante: Datos
    for row_pos, row in enumerate(df.itertuples(index=False)):
        excel_row = row_pos + 4
        for col_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.border = border
            if col_idx in (1, 2):  # Departamento y Nombre
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # Ajuste de ancho a la celda más larga (+3 para el icono del filtro)
    for col_idx, col_name in enumerate(headers, start=1):
        longitudes = [len(str(col_name))] + [
            len(str(v)) for v in df[col_name].tolist() if pd.notna(v)
        ]
        ws.column_dimensions[get_column_letter(col_idx)].width = max(longitudes) + 3

    ws.auto_filter.ref = f"A3:{ultima_col_letra}{len(df) + 3}"

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def procesar_csv(contenido_bytes: bytes) -> tuple[pd.DataFrame, bytes, str, str]:
    texto_csv = decodificar_csv(contenido_bytes)
    skiprows = encontrar_fila_encabezado(texto_csv)

    df = pd.read_csv(io.StringIO(texto_csv), skiprows=skiprows, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    columnas_requeridas = {"ID", "Nombre", "Apellido", "Departamento", "Fecha", "Registros"}
    faltantes = columnas_requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"Faltan columnas obligatorias en el CSV: {', '.join(sorted(faltantes))}"
        )

    if df.empty:
        raise ValueError("El archivo CSV no contiene registros debajo de los encabezados.")

    df["FechaDT"] = pd.to_datetime(
        df["Fecha"].str.strip(), format="%Y-%m-%d", errors="coerce"
    )
    if df["FechaDT"].isna().any():
        raise ValueError("Existen valores inválidos en la columna 'Fecha'.")

    df["ID"] = df["ID"].map(limpiar_texto)
    df["NombreCompleto"] = (
        df["Nombre"].map(limpiar_texto) + " " + df["Apellido"].map(limpiar_texto)
    ).str.strip()
    df["Departamento"] = df["Departamento"].map(limpiar_texto)
    df["ListaRegistros"] = df["Registros"].map(parsear_registros)

    agrupado = (
        df.groupby(["ID", "FechaDT"], sort=False)
        .agg(
            Nombre=("NombreCompleto", "first"),
            Departamento=("Departamento", "first"),
            ListaRegistros=(
                "ListaRegistros",
                lambda listas: sorted(h for sub in listas for h in sub),
            ),
        )
        .reset_index()
    )
    agrupado = agrupado.sort_values(
        by=["Departamento", "Nombre", "FechaDT"]
    ).reset_index(drop=True)

    max_registros = (
        int(agrupado["ListaRegistros"].map(len).max()) if not agrupado.empty else 0
    )
    num_adicionales = max(1, max_registros - 4)

    filas = []
    for _, row in agrupado.iterrows():
        regs = row["ListaRegistros"]
        n = len(regs)
        dt = row["FechaDT"]
        dia_str = f"{DIAS_SEMANA[dt.dayofweek]} {dt.day:02d}"

        entrada = ""
        inicio_comida = ""
        fin_comida = ""
        salida = ""
        adicionales: list[str] = []
        horas_laboradas = "Inválido"

        if n == 1:
            entrada = regs[0]
        elif n == 2:
            entrada, salida = regs[0], regs[1]
        elif n == 3:
            diferencia_2_3 = hora_a_minutos(regs[2]) - hora_a_minutos(regs[1])
            if diferencia_2_3 >= 120:
                entrada, inicio_comida, salida = regs[0], regs[1], regs[2]
            else:
                entrada, inicio_comida, fin_comida = regs[0], regs[1], regs[2]
        elif n == 4:
            entrada, inicio_comida, fin_comida, salida = (
                regs[0],
                regs[1],
                regs[2],
                regs[3],
            )
            total_jornada = hora_a_minutos(salida) - hora_a_minutos(entrada)
            tiempo_comida = hora_a_minutos(fin_comida) - hora_a_minutos(inicio_comida)
            neto = total_jornada - tiempo_comida
            horas_laboradas = minutos_a_hhmm(neto) if neto >= 0 else "Inválido"
        elif n > 4:
            entrada, inicio_comida, fin_comida, salida = (
                regs[0],
                regs[1],
                regs[2],
                regs[3],
            )
            adicionales = regs[4:]

        fila = {
            "Departamento": row["Departamento"],
            "Nombre": row["Nombre"],
            "Día": dia_str,
            "Horas Laboradas (estimado)": horas_laboradas,
            "Entrada": entrada,
            "Inicio Comida": inicio_comida,
            "Fin Comida": fin_comida,
            "Salida": salida,
        }

        for idx_add in range(num_adicionales):
            col_add = "Adicionales" if num_adicionales == 1 else f"Adicional {idx_add + 1}"
            fila[col_add] = adicionales[idx_add] if idx_add < len(adicionales) else ""

        filas.append(fila)

    reporte = pd.DataFrame(filas)
    titulo_periodo = calcular_titulo_anio_mes(df["FechaDT"])
    fecha_min = df["FechaDT"].min().date()
    fecha_max = df["FechaDT"].max().date()
    subtitulo_rango = (
        f"Desde el {formatear_fecha_larga(fecha_min)} "
        f"hasta el {formatear_fecha_larga(fecha_max)}"
    )

    excel_bytes = exportar_excel_bytes(reporte, titulo_periodo, subtitulo_rango)
    return reporte, excel_bytes, titulo_periodo, subtitulo_rango


# --- Interfaz de usuario ---
st.title("Reporte Mensual de Asistencias")
st.caption(
    "Arrastra el archivo CSV exportado de Hik-Connect. "
    "Todo se procesa localmente en tu navegador; los datos no se envían a ningún servidor."
)

archivo = st.file_uploader(
    "Arrastra tu archivo CSV aquí o haz clic para seleccionarlo",
    type=["csv"],
)

if archivo is not None:
    try:
        with st.spinner("Generando reporte..."):
            reporte, excel_bytes, titulo_periodo, subtitulo_rango = procesar_csv(
                archivo.getvalue()
            )

        nombre_base = f"Reporte Asistencias - {titulo_periodo}"

        st.success(f"**{titulo_periodo}** — {subtitulo_rango} ({len(reporte)} registros)")

        col1, col2 = st.columns([2, 1])
        with col1:
            st.download_button(
                label="Descargar reporte en Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"{nombre_base}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with col2:
            csv_bytes = reporte.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="Descargar copia en CSV",
                data=csv_bytes,
                file_name=f"{nombre_base}.csv",
                mime="text/csv",
                use_container_width=True,
            )

    except Exception as e:
        st.error(f"Error al procesar el archivo: {e}")