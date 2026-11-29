# Reporte automatizado de la bitácora digital de tanques móviles

![Python](https://img.shields.io/badge/python-3.9%2B-blue)
![Salida](https://img.shields.io/badge/salida-PDF-1F4E79)
![Estado](https://img.shields.io/badge/estado-en%20desarrollo-orange)
![Licencia](https://img.shields.io/badge/licencia-por%20definir-lightgrey)

Script en Python que lee la exportación de una bitácora digital (aplicación en **Power Apps** con lista de **SharePoint**) y genera un **reporte PDF** con indicadores de uso, calidad de los datos, retorno de tanques, análisis estadístico exploratorio y el cumplimiento del objetivo de eficiencia del proceso de limpieza en sitio (CIP).

> **Importante:** este repositorio contiene solo el código. Los datos reales de la planta y los reportes generados **no deben subirse** (ver [Privacidad y confidencialidad](#privacidad-y-confidencialidad)).

---

## Tabla de contenidos

1. [Contexto](#contexto)
2. [Características](#características)
3. [Contenido del reporte](#contenido-del-reporte)
4. [Estructura del repositorio](#estructura-del-repositorio)
5. [Requisitos e instalación](#requisitos-e-instalación)
6. [Uso](#uso)
7. [Formato de los datos de entrada](#formato-de-los-datos-de-entrada)
8. [Configuración](#configuración)
9. [Metodología e indicadores](#metodología-e-indicadores)
10. [Arquitectura del código](#arquitectura-del-código)
11. [Solución de problemas](#solución-de-problemas)
12. [Limitaciones](#limitaciones)
13. [Privacidad y confidencialidad](#privacidad-y-confidencialidad)
14. [Autoría, licencia y contribuciones](#autoría-licencia-y-contribuciones)

---

## Contexto

En la manufactura de productos cosméticos, los tanques móviles se limpian y sanitizan mediante ciclos CIP (*Cleaning-In-Place*). Cuando el control se hace con bitácoras físicas, es difícil consultar el estado sanitario de cada equipo, calcular su vigencia y evitar lavados repetidos por falta de información, con el consumo de agua, detergente y tiempo que eso implica.

El sistema digital (Power Apps + SharePoint) registra cada ciclo con tanque, fecha, hora, usuario, tipo de limpieza y datos de sesión. Este script toma esa exportación y responde preguntas como:

- ¿Cómo se está usando la aplicación (días, horas, usuarios)?
- ¿Qué tan confiables son los datos capturados?
- ¿Con qué frecuencia regresa cada tanque al área de lavado y qué proporción lo hace en 7 días o menos?
- ¿Qué proporción de ciclos se hizo con receta sin desinfección y qué reducción de agua y detergente implica?

## Características

- Lectura de la exportación `.xlsx` de SharePoint y limpieza automática de fechas, horas y nombres de usuario.
- Indicadores de uso: registros por día, mes, día de la semana, hora, usuario y tanque.
- Gráficos: calendarios de actividad (con `calplot` o alternativa en `matplotlib`), barras apiladas, pasteles, histograma, diagrama de caja y gráfica de individuos.
- Revisión de **calidad de datos**: sesiones sin inicio o cierre, cierres repetidos, sesiones largas, duraciones negativas y guardados simultáneos con tanques repetidos.
- Análisis de **retorno de tanques** en 7 días o menos frente a más de 7 días (días naturales o hábiles).
- **Análisis estadístico exploratorio**: intervalos de confianza, pruebas de hipótesis no paramétricas y gráfica de control.
- Apartado de **cumplimiento del objetivo 4** (eficiencia del proceso CIP) con metas, resultados del piloto y estimación a partir de la base.
- Todo configurable desde la parte superior del script, sin tocar la lógica.

## Contenido del reporte

El PDF se genera en formato carta, con paginación y pie de página.

| Sección | Contenido |
|---|---|
| Primera página | Indicadores clave (registros, periodo, tanques, usuarios, retornos en 7 días o menos / más de 7) y hallazgos principales |
| 1. Uso en el tiempo | Calendarios de actividad (total y por tipo de limpieza), registros por día de la semana y por hora |
| 2. Usuarios | Registros por usuario y tipo de limpieza (gráfico y tabla) |
| 3. Limpiezas y desinfecciones | Total por tipo y evolución por día, semana o mes |
| 4. Tanques e intervalos | Tanques con más registros, histograma de intervalos y tabla de intervalos cortos |
| 4.1 Retorno en 7 días | Pasteles de retornos y de tanques en 7 días o menos frente a más de 7 |
| 4.2 Dispersión | Diagrama de caja del tiempo entre registros del mismo tanque (global y por tipo) |
| 5. Calidad de los datos | Tabla de incidencias y sesiones confiables |
| 5.1 Guardado simultáneo | Revisión de guardados de 3 registros con 3 tanques distintos y listado de casos a revisar |
| 6. Análisis estadístico | Intervalos, proporciones con IC 95 %, pruebas de hipótesis y gráfica de individuos |
| 7. Objetivo 4 | Cumplimiento de metas (sanitizante, agua DI, ciclos de desinfección, tiempo de consulta) y estimación con la base |
| 8. Notas metodológicas | Criterios y supuestos usados |

## Estructura del repositorio

```text
.
├── reporte_tanques_moviles.py   # Script principal
├── requirements.txt             # Dependencias
├── .gitignore                   # Evita subir datos y reportes
├── README.md
└── data/                        # (local, NO versionada) colocar aquí la exportación .xlsx
```

## Requisitos e instalación

Probado con Python 3.12, pandas 3.0, NumPy 2.5, SciPy 1.18, matplotlib 3.11, ReportLab 5.0 y openpyxl 3.1.

```bash
# 1. Clonar el repositorio
git clone https://github.com/<usuario>/<repositorio>.git
cd <repositorio>

# 2. (Recomendado) crear un entorno virtual
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

# 3. Instalar dependencias
pip install -r requirements.txt
```

`calplot` es **opcional**: si no está instalado (o falla con tu versión de pandas o matplotlib), el script usa automáticamente un calendario alternativo en `matplotlib`.

## Uso

1. Exporta la lista de SharePoint a Excel y guárdala, por ejemplo, como `data/Tanques CL.xlsx`.
2. Abre `reporte_tanques_moviles.py` y ajusta al inicio:

   ```python
   RUTA_EXCEL = Path("data/Tanques CL.xlsx")
   CARPETA_SALIDA = Path("salida")
   ```

3. Ejecuta:

   ```bash
   python reporte_tanques_moviles.py
   ```

4. Se crea `Reporte_tanques_moviles_AAAAMMDD_HHMM.pdf` en `CARPETA_SALIDA`. En consola verás el avance (lectura, gráficos, construcción del PDF).

También funciona desde Spyder, Jupyter o VS Code; basta con ejecutar el archivo completo.

## Formato de los datos de entrada

Se lee la **primera hoja** del libro de Excel. Los nombres de columna se normalizan (espacios repetidos y ` _` se corrigen), pero deben existir estas columnas:

| Columna | Descripción | Ejemplo |
|---|---|---|
| `Fecha_Registro` | Fecha del registro | `04-ago-2026` |
| `Hora_Registro` | Hora en que se guardó el registro | `10:56:25 AM` |
| `Número_TM` | Número del tanque móvil | `113` |
| `Tipo_limpieza` | Tipo de limpieza registrada | `Limpieza` / `Desinfección` |
| `Registro_Usuario` | Usuario que capturó | `Apellido, Nombre` |
| `Hora_Inicio de sesion` | Hora de inicio de sesión en la app | `10:41:03 AM` |
| `Hora_Cierre de sesion` | Hora de cierre de sesión en la app | `11:02:47 AM` |
| `ID` *(opcional)* | Identificador; si existe se eliminan duplicados por ID | `1024` |

Formatos aceptados:

- **Fechas:** `dd-mmm-aaaa` con mes abreviado en español (`ene`, `feb`, …, `sept`), fechas reales de Excel o texto interpretable con día primero.
- **Horas:** 12 h con `AM/PM` (también `a. m.` y `p. m.`) o 24 h, con o sin segundos.

Los registros sin fecha, hora de registro o número de tanque válidos se descartan.

## Configuración

Todos los parámetros están al inicio del script.

### General

| Parámetro | Por defecto | Descripción |
|---|---|---|
| `RUTA_EXCEL` | `Tanques CL.xlsx` | Archivo de entrada |
| `CARPETA_SALIDA` | `.` | Carpeta donde se guarda el PDF |
| `TITULO`, `SUBTITULO` | — | Textos del encabezado del reporte |
| `ALIAS_USUARIOS` | `{}` recomendado | Diccionario para unificar nombres escritos de distinta forma |

### Calidad e intervalos

| Parámetro | Por defecto | Descripción |
|---|---|---|
| `UMBRAL_DUPLICADO_H` | `1` | Registros del mismo tanque separados por menos de X horas se consideran probable captura duplicada |
| `UMBRAL_REPROCESO_H` | `24` | Registros del mismo tanque separados por menos de X horas son un intervalo corto a revisar |
| `MAX_SESION_MIN` | `120` | Sesiones más largas se consideran no confiables (posible sesión abierta) |
| `UMBRAL_CIERRE_REPETIDO` | `10` | Una misma hora de cierre repetida X veces o más indica posible edición masiva |

### Retorno de tanques (contexto)

| Parámetro | Por defecto | Descripción |
|---|---|---|
| `UMBRAL_VIGENCIA_DIAS` | `7` | Periodo de referencia entre registros consecutivos de un mismo tanque |
| `USAR_DIAS_HABILES` | `False` | `False` cuenta días naturales; `True` cuenta días hábiles (lunes a viernes) |
| `EXCLUIR_DUPLICADOS_VIGENCIA` | `True` | No cuenta como retorno lo que está a menos de `UMBRAL_DUPLICADO_H` |

### Guardado simultáneo

| Parámetro | Por defecto | Descripción |
|---|---|---|
| `TAMANO_LOTE` | `3` | Registros que la app guarda a la vez (tanques deben ser distintos) |
| `TOL_LOTE_SEG` | `2` | Registros del mismo usuario separados por X segundos o menos se tratan como un mismo guardado |

### Gráficos

| Parámetro | Por defecto | Descripción |
|---|---|---|
| `GRANULARIDAD_TIPO` | `"W"` | Agrupación del gráfico de limpiezas y desinfecciones: `"D"` diario, `"W"` semanal, `"M"` mensual |

### Objetivo 4 (eficiencia del proceso CIP)

| Parámetro | Descripción |
|---|---|
| `OBJETIVO_4` | Texto del objetivo que se muestra en el reporte |
| `PILOTO_MESES` | Duración de la prueba piloto de la que provienen los resultados |
| `PALABRA_DESINFECCION` | Los tipos de limpieza cuyo nombre contiene esta palabra se clasifican como receta **con** desinfección; los demás, **sin** desinfección |
| `INDICADORES_OBJ4` | Lista de indicadores con `nombre`, `unidad`, `base` (línea base anual), `meta_abs` (reducción meta) y `res_abs` (reducción obtenida en el piloto) |
| `TIEMPO_CONSULTA` | Tiempo de consulta en segundos: `base_s`, `meta_s` y `res_s` |

> Las líneas base, metas y resultados provienen de la tabla de indicadores del proyecto y son datos de la organización. Edita esos valores localmente y **no los publiques** si el repositorio es público.

## Metodología e indicadores

### Limpieza de datos

- Se combinan fecha y hora para construir las marcas de tiempo de registro, inicio y cierre de sesión.
- Se unifican los nombres de usuario (espacios, comas y alias configurados).
- La duración de sesión es `cierre − inicio`, en minutos.

### Intervalos entre registros del mismo tanque

Para cada tanque se calcula el tiempo respecto a su registro anterior. A partir de ahí:

- **Probable duplicado:** menos de `UMBRAL_DUPLICADO_H` horas.
- **Intervalo corto:** entre `UMBRAL_DUPLICADO_H` y `UMBRAL_REPROCESO_H` horas. Se reporta cuántos repiten el mismo tipo de limpieza.
- **Retorno en 7 días o menos / más de 7:** se compara `dias_prev` contra `UMBRAL_VIGENCIA_DIAS`. Se reporta el porcentaje de retornos y el de tanques (todos sus retornos en 7 días o menos frente a al menos uno en más de 7).

Un intervalo corto es un **indicio** a validar con el personal de lavado, no una prueba de re-lavado evitable.

### Calidad de la sesión

Un registro tiene sesión **no confiable** si cumple alguna de estas condiciones:

- No tiene hora de inicio o de cierre.
- Su duración es negativa o mayor a `MAX_SESION_MIN`.
- Su hora de cierre se repite `UMBRAL_CIERRE_REPETIDO` veces o más.

### Guardado simultáneo

La app guarda hasta `TAMANO_LOTE` registros a la vez. Se agrupan los registros del mismo usuario cuya hora difiere `TOL_LOTE_SEG` segundos o menos y se verifica que los tanques sean distintos. Se reportan los guardados conformes, con tanque repetido, con menos y con más registros de lo esperado. Las categorías no son excluyentes y un guardado con menos registros puede ser legítimo.

### Análisis estadístico exploratorio

| Técnica | Pregunta que responde |
|---|---|
| Mediana con IC 95 % por *bootstrap* | ¿Cuál es el tiempo típico entre registros del mismo tanque? |
| Proporciones con IC de Wilson | ¿Qué tan precisos son los porcentajes reportados? |
| Índice de dispersión | ¿La captura diaria es más irregular de lo esperable por azar? |
| Kruskal-Wallis | ¿Los registros por día difieren según el día de la semana? |
| Correlación de Spearman | ¿Hay tendencia en los registros diarios? |
| Chi cuadrada (usuario × tipo y día × tipo) con V de Cramér | ¿El tipo de limpieza depende del usuario o del día? |
| Mann-Whitney U | ¿El tiempo desde el registro anterior difiere entre tipos de limpieza? |
| Gráfica de individuos (límites = media ± 2.66 × rango móvil promedio) | ¿Qué días quedan fuera de lo habitual? |

Con pocos días de captura y registros que se repiten por tanque y usuario, los valores p deben leerse como indicios. No se corrige por comparaciones múltiples.

### Objetivo 4: contribución a la eficiencia del proceso CIP

1. **Cumplimiento de metas (sección 7.1).** Para cada indicador se compara la reducción obtenida en el piloto con la meta: `cumplimiento = reducción obtenida / reducción meta`. Para el tiempo de consulta se usa:

   ```text
   reducción (%) = (tiempo de línea base − tiempo obtenido) / tiempo de línea base × 100
   ```

2. **Estimación con la base (sección 7.2).** La proporción de ciclos sin desinfección se calcula como:

   ```text
   registros con receta sin desinfección / total de registros evaluados × 100
   ```

   Esa proporción, con su IC 95 % de Wilson, se aplica a la línea base anual para estimar la reducción posible de ciclos, agua DI y sanitizante.

   **Supuesto:** el consumo de agua y de sanitizante es proporcional al número de ciclos con desinfección que se evitan, y el comportamiento observado se mantiene durante el año.

## Arquitectura del código

```mermaid
flowchart LR
    A[Exportación .xlsx] --> B[cargar_datos]
    B --> C[calcular]
    C --> D[generar_graficos]
    C --> E[construir_pdf]
    D --> E
    E --> F[Reporte PDF]
```

| Función | Responsabilidad |
|---|---|
| `cargar_datos` | Lee el Excel, normaliza columnas, parsea fechas y horas, marca banderas de calidad |
| `asignar_lotes` | Identifica guardados simultáneos y tanques repetidos dentro de un guardado |
| `calcular` | Calcula indicadores de uso, intervalos, retorno, lotes y calidad |
| `analisis_estadistico` | Intervalos de confianza, pruebas de hipótesis y gráfica de individuos |
| `calcular_objetivo4` | Cumplimiento de metas y estimación con la base |
| `generar_hallazgos` | Redacta los hallazgos principales de la primera página |
| `generar_graficos` | Crea todas las figuras con `matplotlib` y `calplot` |
| `construir_pdf` | Arma el PDF con `reportlab` |
| `main` | Orquesta el flujo completo |

## Solución de problemas

| Problema | Causa probable y solución |
|---|---|
| `KeyError: Faltan columnas en el Excel` | Los encabezados no coinciden con los esperados. Revisa la [tabla de columnas](#formato-de-los-datos-de-entrada) |
| Muchos registros descartados | Fechas u horas con un formato no reconocido. Revisa que el mes esté en español y la hora tenga `AM/PM` o 24 h |
| Aviso `calplot no disponible` | Es informativo: se usa el calendario alternativo. Instala `calplot` si prefieres su estilo |
| El apartado 7.2 muestra 0 % o 100 % sin desinfección | Los nombres de `Tipo_limpieza` no contienen la palabra de `PALABRA_DESINFECCION`. El PDF lista cómo se clasificó cada tipo; ajusta el parámetro |
| Aviso de obsolescencia de `matplotlib` | El diagrama de caja ya es compatible con versiones nuevas y anteriores; actualiza las librerías si persiste |
| Nombres de usuario duplicados | Agrega una entrada a `ALIAS_USUARIOS` |

## Limitaciones

- La base **no incluye consumo de agua, receta CIP ni producto previo**: el reporte mide uso y frecuencia de registro, no ahorro de agua medido. Las reducciones de la sección 7 provienen del piloto y de la estimación proporcional descrita arriba.
- Un intervalo corto entre registros es un indicio que debe validarse con el personal de lavado.
- La hora de registro se toma tal como viene en la base; no se verifica contra el proceso físico.
- El análisis estadístico es exploratorio y no corrige por comparaciones múltiples.

## Privacidad y confidencialidad

La exportación contiene nombres de usuarios, horarios de operación y datos de una planta industrial. Antes de publicar el repositorio:

- **No subas** el archivo `.xlsx` ni los PDF generados. El `.gitignore` incluido los excluye.
- Deja `ALIAS_USUARIOS = {}` o usa nombres ficticios: no publiques nombres reales de personas.
- Revisa que `INDICADORES_OBJ4` y `TIEMPO_CONSULTA` no contengan cifras internas de la organización, o conserva el repositorio como **privado**.
- Si ya subiste algún dato por error, no basta con borrarlo en un commit nuevo: queda en el historial. Reescribe el historial (por ejemplo con `git filter-repo`) o crea el repositorio de nuevo.

## Autoría, licencia y contribuciones

- **Autor:** Dr. José Manuel Rivera Garnica, Jefe de Carrera de Ingeniería Biotecnológica, UPIIG-IPN.
- **Colaboradores y asesores:** *[agregar]*
- **Licencia:** *[definir, por ejemplo MIT o CC BY 4.0, según las políticas de la institución y de la empresa]*

Las contribuciones son bienvenidas: abre un *issue* para proponer cambios o un *pull request* con una descripción clara. Para citar este trabajo:

```text
Rivera Garnica, J. M. (2026). Reporte automatizado de la bitácora digital de tanques móviles
[Software]. https://github.com/<usuario>/<repositorio>
```
