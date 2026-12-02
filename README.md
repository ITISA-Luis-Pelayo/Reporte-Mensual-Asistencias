# Reporte Mensual de Asistencias (Hik-Connect)

Herramienta web para convertir archivos CSV de asistencias exportados desde **Hik-Connect** en un reporte mensual organizado y listo para compartir en formato Excel (`.xlsx`) o CSV.

Todo el procesamiento ocurre directamente en el navegador del usuario mediante **Stlite** (Python sobre WebAssembly): los archivos no se suben a ningún servidor externo y la información nunca sale de la computadora.

## Formato compatible

Esta herramienta está diseñada **específicamente** para el siguiente reporte exportado desde Hik-Connect:

* **Plataforma:** Hik-Connect
* **Tipo de informe:** `Grabación de asistencia / Tarjeta de registro de tiempo`
* **Periodo:** Formato mensual
* **Archivo:** `.csv`

El script detecta automáticamente la fila de encabezados y requiere que el archivo contenga las columnas `ID`, `Nombre`, `Apellido`, `Departamento`, `Fecha` y `Registros`.

## Cómo usarlo

1. Abre la herramienta en tu navegador: `https://<tu-usuario>.github.io/<tu-repositorio>/` *(la primera carga puede tardar entre 5 y 15 segundos mientras inicia el entorno)*.
2. Arrastra el archivo `.csv` exportado de Hik-Connect al recuadro de carga (o haz clic para seleccionarlo).
3. Haz clic en **Descargar reporte en Excel (.xlsx)** o **Descargar copia en CSV**.

## Qué genera el reporte

El archivo Excel resultante incluye título automático (`Año - Mes`), subtítulo con el rango real de fechas del archivo, filtros activos, ajuste automático de columnas y agrupación de registros por empleado y fecha, ordenados por `Departamento`, `Nombre` y `Fecha`.

### Interpretación de checadas por día

Las marcas de tiempo de cada día se ordenan cronológicamente y se asignan según la cantidad de registros encontrados:

| Cantidad de registros | Asignación de columnas | Horas laboradas (estimado) |
|---|---|---|
| **1 registro** | Entrada | `Inválido` |
| **2 registros** | Entrada, Salida | `Inválido` |
| **3 registros** | Si entre el 2.º y 3.º pasan **≥ 120 min**: Entrada, Inicio Comida, Salida.<br>Si pasan **< 120 min**: Entrada, Inicio Comida, Fin Comida. | `Inválido` |
| **4 registros** | Entrada, Inicio Comida, Fin Comida, Salida | `(Salida - Entrada) - (Fin Comida - Inicio Comida)` |
| **Más de 4 registros** | Los primeros 4 se asignan normalmente y el resto pasa a columnas dinámicas (`Adicionales` / `Adicional N`) | `Inválido` |

## Estructura del proyecto

* `index.html`: Carga el entorno de Stlite en el navegador e instala `pandas` y `openpyxl`.
* `app.py`: Interfaz de usuario, reglas de procesamiento de asistencias y exportación del archivo Excel.

## Ejecución local

No abras `index.html` con doble clic directamente desde el explorador de archivos (el protocolo `file://` bloquea la carga de módulos de Stlite). Para probar cambios localmente, levanta un servidor HTTP temporal dentro de la carpeta del proyecto:

```bash
python3 -m http.server 8000
```

Después abre `http://localhost:8000` en tu navegador.