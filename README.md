# CUPOS PROGRAMACIÓN ACADÉMICA

Script de Google Apps Script que agiliza el cálculo de cupos para la programación académica
de la Facultad de Ingeniería y Ciencias Aplicadas (Universidad de los Andes).

A partir del estado de malla de los alumnos, los catálogos de cada plan de estudios (PE), el
histórico de aprobación y las inscripciones, genera **un archivo por carrera** con una hoja
por curso a dictar. Cada hoja trae la demanda estimada y el detalle alumno por alumno, para
que la persona a cargo defina los **CUPOS** a mano. Después, el script reparte esos cupos
entre las secciones presupuestadas.

Todo el código está en `Codigo.gs`.

---

## Contenido

1. [Qué hace](#qué-hace)
2. [Instalación](#instalación)
3. [Proceso de cada período](#proceso-de-cada-período)
4. [Datos necesarios](#datos-necesarios)
5. [Hojas de configuración](#hojas-de-configuración)
6. [Integración con BBDD MAESTRA CENTRALIZADA](#integración-con-bbdd-maestra-centralizada)
7. [Cómo se calcula cada valor](#cómo-se-calcula-cada-valor)
8. [Cambio de plan de estudios (PE 2027)](#cambio-de-plan-de-estudios-pe-2027)
9. [Equivalencias: de dónde salen y cómo revisarlas](#equivalencias-de-dónde-salen-y-cómo-revisarlas)
10. [Limitaciones conocidas](#limitaciones-conocidas)
11. [Problemas frecuentes](#problemas-frecuentes)

---

## Qué hace

El script agrega a la planilla un menú **Insumos Manuales**:

| Opción | Qué hace |
|---|---|
| Configurar período objetivo | Fija el período a programar (formato `YYYYPP`, p. ej. `202710`). Lo usan todos los pasos. |
| Configurar catálogos por carrera | Crea o abre `CONFIGURACION CATALOGOS`: qué hoja de catálogo rige a cada carrera. |
| Configurar elección de especialidad | Crea o abre `ELECCION ESPECIALIDAD`: cuántos alumnos de Plan Común se estima que elegirán cada especialidad. |
| Configurar homologaciones no equivalentes | Crea o abre `HOMOLOGACIONES NO EQUIVALENTES`: pares de asignaturas que se homologan pero no son el mismo curso. |
| Revisar equivalencias | Genera `REVISION EQUIVALENCIAS` con los grupos de códigos que conviene revisar a mano. |
| Generar insumos manuales | Pide una carrera y crea el archivo `CUPOS <período> <carrera>` con una hoja por curso. |
| 1) Armar planificación de secciones | Lee `PRESUPUESTO` y crea `PROGRAMACION <período>` con una fila por sección. |
| 2) Completar CUPOS desde archivos generados | Lee el CUPOS escrito a mano en cada archivo `CUPOS <período> <carrera>` y lo reparte entre las secciones de `PROGRAMACION <período>`. |

### Una hoja por curso

Cada curso tiene una sola hoja, aunque haya cambiado de código o de nombre entre planes. Dos
códigos van a la misma hoja si:

- las hojas de homologación los tratan como **el mismo curso** (descontando lo que se indique en
  `HOMOLOGACIONES NO EQUIVALENTES`), o
- tienen exactamente el mismo título.

La hoja lleva el **nombre del curso en el PE vigente de la carrera**: el catálogo que la
configuración asigna a esa carrera para el período objetivo. Por ejemplo, con ICI en PE 2027,
`ICI3102`, `ICI3103` (Métodos Estadísticos para la Gestión) e `ICI3104` (Métodos
Estadísticos) quedan juntos en una hoja llamada **Métodos Estadísticos**. Los requisitos y
el semestre del curso también salen del PE vigente.

### Contenido de cada hoja de curso

```
CURSO                    ICI3102 / ICI3103 / ICI3104 - Métodos Estadísticos
REQUISITOS               (texto de Requisitos del catálogo vigente)
HABILITADOS              n
REPRUEBAN                n
PASAN                    n
PASAN PRIMER INGRESO     n
DEMANDA POR PE  | TOTAL | HABILITADOS | REPRUEBAN | PASAN | PASAN PRIMER INGRESO | CODIGO
PE OLD          |   11  |     10      |     1     |   0   |          0           | ICI3102
PE 2026         |   16  |      8      |     8     |   0   |          0           | ICI3103
PE 2027         |    0  |      0      |     0     |   0   |          0           | ICI3104
CUPOS                    ← se completa a mano
INSCRITOS ESPEJO         n
RUT | CURSO OBJETIVO | ESTADO | (RUT | PRERREQ | ESTADO) x N | ESTADO <prerreq>... | CARRERA | CATALOGO [| PE VIGENTE | CAMBIO A PE NUEVO | VECES REPROBADA]
```

A la derecha, una tabla **TASAS** muestra las tasas históricas de aprobación y reprobación del
curso y de cada prerrequisito.

### Demanda por PE

El bloque **DEMANDA POR PE** separa HABILITADOS, REPRUEBAN, PASAN y PASAN PRIMER INGRESO según
el plan en que está **actualmente** cada alumno. Sirve para repartir los cupos entre los NRC de
una lista cruzada, donde cada plan tiene su propio código.

- **Qué filas aparecen.** Una por cada catálogo que la configuración (`CONFIGURACION CATALOGOS`
  o `PE VIGENTES`) asigna a la carrera del archivo. PE 2027 aparece solo en las carreras donde
  aplica. Si hay alumnos en un plan que la carrera no tiene configurado, también se muestra.
- **A qué PE pertenece cada alumno.** El que la configuración le asigna según su carrera y su
  período de catálogo. A un alumno aún en Plan Común se le asigna el PE que le correspondería en
  la carrera del archivo. Para REPRUEBAN se clasifica a los inscritos del curso del mismo modo.
- **TOTAL** es la suma de las cuatro columnas de esa fila.
- **CODIGO** es el código del curso en ese PE, el que identifica su NRC dentro de la lista
  cruzada.
- **Redondeo.** Cada columna se reparte por resto mayor, así que las filas suman exactamente los
  totales de arriba.

El bloque muestra el plan **actual**. Los alumnos que se cambiarán de plan siguen contando en su
PE de origen hasta que su período de catálogo cambie en Banner.

---

## Instalación

1. Abrir la planilla de trabajo en Google Sheets.
2. **Extensiones → Apps Script**.
3. Reemplazar el contenido de `Código.gs` por el de `Codigo.gs` de este repositorio y guardar.
4. Volver a la planilla y recargarla: aparece el menú **Insumos Manuales**.
5. La primera vez que se use una opción, Google pedirá autorizar el acceso a Sheets y Drive.

Para actualizar el script, se vuelve a pegar `Codigo.gs`. Las hojas de configuración no se
borran: el script solo las crea si no existen.

---

## Proceso de cada período

1. **Cargar o actualizar los datos** (ver [Datos necesarios](#datos-necesarios)), ya sea como
   hojas de esta planilla o apuntando a otros archivos con las filas `FUENTE` de `CONFIGURACION`.
   Revisar que los períodos calcen con el período objetivo. Por ejemplo, para programar 202710:

   | Dato | Período que debe traer |
   |---|---|
   | Estado de malla y `RAMOS INSCRITOS POR PERIODO` | El semestre en curso, anterior al objetivo (202620) |
   | `RAMOS INSCRITOS ESPEJO` y `CONSOLIDADO NRC` | El mismo semestre un año antes (202610) |
   | `PRESUPUESTO` | Una columna con el período objetivo (`202710`) |

2. **Configurar el período objetivo** (menú → Configurar período objetivo).
3. **Revisar la configuración de catálogos.** Usar `CONFIGURACION CATALOGOS` o la hoja
   `PE VIGENTES` de BBDD.
4. **Completar `ELECCION ESPECIALIDAD`** con el número estimado de alumnos por especialidad
   (opcional, para PASAN PRIMER INGRESO).
5. **Revisar equivalencias** (menú → Revisar equivalencias). Si un grupo une asignaturas
   distintas, agregar el par en `HOMOLOGACIONES NO EQUIVALENTES` y volver a revisar.
6. **Generar insumos manuales**, una vez por carrera (ING, ICI, IOC, ICE, ICC, ICA, ICQ). Cada
   corrida crea `CUPOS <período> <carrera>` en la misma carpeta de Drive que la planilla.
7. **Escribir a mano el valor `CUPOS`** en cada hoja de curso de esos archivos.
8. **1) Armar planificación de secciones**: crea `PROGRAMACION <período>` desde `PRESUPUESTO`.
9. **2) Completar CUPOS desde archivos generados**: reparte el CUPOS de cada curso en partes
   iguales entre todas sus secciones, aunque en `PRESUPUESTO` vengan con códigos de distintos
   planes. Por ejemplo, 91 cupos de Métodos Estadísticos con una sección `ICI3104` y dos
   `ICI3103` quedan en 31, 30 y 30 (el resto va a las primeras secciones listadas).

> **Volver a generar un archivo de insumos crea un archivo nuevo** con el mismo nombre. El paso
> 9 usa el más reciente, así que los CUPOS escritos a mano en el anterior no se trasladan solos.

---

## Datos necesarios

Salvo que se indique otra cosa, cada hoja debe tener los **encabezados en la fila 1**. Las
columnas se buscan por nombre (sin importar su posición), y algunas aceptan alias.

### Para generar insumos manuales

| Hoja | Columnas | Notas |
|---|---|---|
| `CUMPLIMIENTO MALLA` | `RUT`, `CARRERA`, `CATALOGO` (o `PERIODO CATALOGO`), `REGLA`, `DESCRIPCION REGLA`, `MATERIA`, `CURSO`, `NOTA`. Opcional: `PROGRAMA` | Una fila por **regla** de la malla de cada alumno (reporte RA311). Un histórico de cursos sin columna `REGLA` no sirve: en ese caso el script usa `RA311_ENRIQUECIDO` o `RA311` si están en la planilla, y si no, se detiene con un error. `CARRERA` es `ING` (Plan Común) o `ING` + letra de la especialidad (`INGI`=ICI, `INGO`=IOC, `INGE`=ICE, `INGC`=ICC, `INGA`=ICA, `INGQ`=ICQ). **Puede reemplazarse por `RA311_ENRIQUECIDO` de BBDD** (recomendado). |
| `HISTORICO REPROBADOS` | `CODIGO`, y columnas `APROBADOS <período>` / `REPROBADOS <período>` (p. ej. `APROBADOS 202620`). Opcionales: `CODIGO PE OLD`, `Código Homologado PE2022`, `Curso Homologado 2016` | Para las tasas. Se usan los dos períodos más recientes anteriores al objetivo con datos; si el curso se dicta ambos semestres, los dos últimos del semestre espejo. |
| `RAMOS INSCRITOS POR PERIODO` | `RUT`, `MATERIA`, `CURSO` (o `ASIGNATURA` con el código) | Inscripciones del período en curso. Se rotulan como `CURSANDO <período anterior al objetivo>`. |
| `RAMOS INSCRITOS ESPEJO` | `RUT`, `MATERIA`, `CURSO`, `NRC` | Inscripciones del período espejo (objetivo − 1 año, p. ej. 202610 para 202710). |
| `PRESUPUESTO` | `CODIGO`, `CURSO`, y una columna por período con el **número de secciones** (p. ej. `202710`) | Se suman las secciones de todos los códigos del curso (p. ej. `ICI3103` + `ICI3104`). Un curso cuyo total es 0 o vacío no genera hoja; un curso que no aparece en `PRESUPUESTO` no se excluye por eso. Un curso con secciones se considera ofertado aunque el catálogo no lo marque. Las filas cuyo `CODIGO` no es un código de curso (`BIC`, `CALE`) se reconocen solo si su nombre coincide con un título del catálogo; si no, se ignoran. |
| Hojas de catálogo (p. ej. `CATALOGO PE2026`, `CATALOGO PE2027`, `CATALOGO OLD`) | `CODIGO` (o `MATERIA` + `CURSO`), `TITULO`, `Requisitos`, `Secciones Sem 10`, `Secciones Sem 20`, una columna por especialidad (`ICI`, `IOC`, …) y `Plan Común` con el semestre | Sus nombres se definen en `CONFIGURACION CATALOGOS` o `PE VIGENTES`. También se acepta el formato de los catálogos de BBDD (encabezados en las primeras 15 filas y código partido en `MATERIA` + `CURSO`). Las casillas de secciones se marcan con `✔`, `X`, `SI` o `1`. Si un código aparece en más de una fila (p. ej. `ICI3104` como "Métodos Estadísticos" y "Métodos Estadísticos (HI)"), la hoja toma la fila que tiene semestre en la carrera. |
| Hojas de homologación por carrera: `ICI`, `IOC`, `ICE`, `ICC`, `ICA`, `ICQ` | Fila 1: plan de cada bloque (`PE 2027`, `PE 2026`, …). Fila 2: encabezados. Desde la fila 3: códigos en las columnas A, C, E… y el nombre de la asignatura a la derecha de cada código | Varios códigos en una celda se separan con `/`. Son las mismas hojas que usa BBDD (`HOMOLOGACIONES_PE`). Opcionales, pero sin ellas no hay equivalencias entre planes. Conviene dejar solo los planes que aún tienen alumnos activos (ver [Equivalencias](#equivalencias-de-dónde-salen-y-cómo-revisarlas)). |

### Sintaxis de la columna `Requisitos`

- `,` o `;` separan exigencias que deben cumplirse **todas**: `Optimización, Fundamentos de Economía`.
- ` o ` separa alternativas, de las que basta **una**: `Probabilidades y Estadística o Estadística Aplicada`.
- Paréntesis agrupan cursos que se exigen **juntos** dentro de una alternativa: `(Estadística Aplicada, Señales y Sistemas) o …`.
- `(p)` marca un requisito **concurrente**: se cumple aprobándolo o estando habilitado para inscribirlo, p. ej. `Introducción a la Mecánica, Cálculo I (p)`.

Los requisitos se escriben con el **título** del curso, tal como aparece en algún catálogo cargado.

### Para la planificación de secciones (pasos 8 y 9)

| Hoja | Columnas |
|---|---|
| `PRESUPUESTO` | Igual que arriba. |
| `CONSOLIDADO NRC` | `PERIODO`, `MATERIA`, `CURSO`, `SECC.`, `NRC`, `LISTA CRUZADA` |
| `RAMOS INSCRITOS ESPEJO` | `RUT`, `NRC` (conteo oficial de inscritos por sección del período espejo) |
| `HISTORICO REPROBADOS` y catálogos | Igual que arriba (para reconocer códigos de otros planes). |

El paso 9 busca en Drive los archivos `CUPOS <período> <carrera>`. La carrera se deduce del
prefijo del código (`ICI3104` → `ICI`).

---

## Hojas de configuración

Todas se crean solas, con valores por defecto, la primera vez que se necesitan.

### `CONFIGURACION`

| PARÁMETRO | VALOR | Uso |
|---|---|---|
| `PERIODO OBJETIVO` | `202710` | Período a programar. |
| `FUENTE <hoja>` | ID o URL de un archivo de Drive, o vacío | Lee esa hoja desde otro archivo (ver [Integración con BBDD](#integración-con-bbdd-maestra-centralizada)). La tercera columna puede indicar el nombre de la hoja en ese archivo. Con VALOR vacío y un nombre en la 3ª columna, se lee otra hoja de **este** archivo (p. ej. `FUENTE CUMPLIMIENTO MALLA` → `RA311_ENRIQUECIDO`). |

### `CONFIGURACION CATALOGOS`

Indica qué hoja de catálogo rige a cada carrera según el período de catálogo:

| CARRERA | CATALOGO DESDE | CATALOGO HASTA | HOJA CATALOGO |
|---|---|---|---|
| ICI | 202710 | | CATALOGO PE2027 |
| IOC | 202710 | | CATALOGO PE2027 |
| TODAS | 202610 | | CATALOGO PE2026 |
| TODAS | | 202609 | CATALOGO OLD |

- Las filas se evalúan de arriba hacia abajo y gana la **primera** que calce. Las reglas de una
  carrera puntual van antes de las filas `TODAS`.
- `CATALOGO HASTA` vacío significa "sin límite".
- El **PE vigente** de una carrera es el que esta tabla le asigna para el **período objetivo**.
  De ahí salen los nombres de las hojas, los requisitos y los semestres.
- **Si esta hoja no existe pero sí `PE VIGENTES`** (la de BBDD), se usa `PE VIGENTES`. Si existen
  las dos, manda `CONFIGURACION CATALOGOS`. Para no mantener dos definiciones que pueden
  divergir, lo recomendable es borrar `CONFIGURACION CATALOGOS` y dejar solo `PE VIGENTES`.

### `ELECCION ESPECIALIDAD`

`CARRERA` | `N ESTIMADO`: alumnos de Plan Común que se estima elegirán cada especialidad.
Se usa para **PASAN PRIMER INGRESO**. Si está vacía, ese valor queda en 0.

### `HOMOLOGACIONES NO EQUIVALENTES`

`CODIGOS A` | `CODIGOS B` | `DESCRIPCION`: asignaturas que se homologan entre sí pero **no son
el mismo curso**. Ningún código de A se trata como equivalente a uno de B (varios códigos por
celda, separados con `/`). Viene sembrada con:

| CODIGOS A | CODIGOS B | Caso |
|---|---|---|
| ING1100/ING1101 | ING1107/ING1108 | Álgebra e Introducción al Cálculo ≠ Introducción al Cálculo / Introducción al Álgebra y Geometría |
| ING2201 | ING2206 | Probabilidades y Estadística ≠ Estadística Aplicada |
| ING1204 | ING2106 | Biología de los Microorganismos ≠ Teoría de Probabilidades |

Esto solo afecta cómo CUPOS agrupa cursos, tasas e inscritos. Que un alumno del plan antiguo
cumpla la exigencia nueva gracias a la homologación sigue viniendo del estado de malla.

### `REVISION EQUIVALENCIAS` (reporte)

Lista los grupos de códigos que el script trata como un mismo curso y que conviene revisar.
**Cada fila es un grupo independiente**: los códigos de una fila no tienen relación con los de
otra. Las alertas son:

- **CONFLICTO**: dos códigos declarados no equivalentes siguen unidos a través de un tercero.
  Hay que excluir también ese código puente.
- **NOMBRES DISTINTOS**: los códigos del grupo tienen nombres de asignatura distintos. Aparece
  también por diferencias menores de redacción ("Series de Tiempo" / "Series de Tiempo (E)",
  "Proyecto Eléctrico" / "Proyectos Eléctricos"), que no son un problema. Lo que hay que buscar
  son nombres de asignaturas realmente distintas en una misma fila.
- **CODIGO CON VARIOS NOMBRES**: un mismo código aparece con más de un nombre en las hojas de
  homologación. Casi siempre es un error de datos, y es la causa típica de que se unan cursos
  distintos (ver el ejemplo de `ICE5201` más abajo).
- **GRUPO GRANDE**: 4 o más códigos.

La columna `CANONICO` es solo la etiqueta interna del grupo: el primer código, en orden
alfabético, entre los que están en el primer catálogo configurado (o entre todos, si ninguno
está). No indica qué curso "manda"; el nombre de cada hoja sale del PE vigente de la carrera.

---

## Integración con BBDD MAESTRA CENTRALIZADA

[BBDD MAESTRA CENTRALIZADA](https://github.com/S-Fuenzalida-ING-PROCESOS/BBDD-MAESTRA-CENTRALIZADA)
genera `RA311_ENRIQUECIDO`: el cumplimiento de malla (RA311) con el estado de cada regla ya
resuelto. CUPOS puede leerlo directamente, junto con los catálogos y las homologaciones de BBDD,
sin copiar hojas a mano.

### Configuración

En la hoja `CONFIGURACION` de CUPOS:

| PARÁMETRO | VALOR | (3ª columna) |
|---|---|---|
| `FUENTE CUMPLIMIENTO MALLA` | ID o URL del archivo donde está `RA311_ENRIQUECIDO` | `RA311_ENRIQUECIDO` |
| `FUENTE HOMOLOGACIONES` | ID o URL del archivo `HOMOLOGACIONES_PE` | |
| `FUENTE CATALOGOS` | ID o URL del archivo `CATALOGOS_ACTIVOS` | |

- `FUENTE HOMOLOGACIONES` aplica a las hojas `ICI`, `IOC`, `ICE`, `ICC`, `ICA` e `ICQ`.
- `FUENTE CATALOGOS` aplica a todas las hojas cuyo nombre empieza con `CATALOGO` y a `PE VIGENTES`.
- También se puede redirigir cualquier hoja puntual con `FUENTE <nombre de hoja>`, por ejemplo
  `FUENTE HISTORICO REPROBADOS`. Una fila puntual tiene prioridad sobre la de su grupo.
- CUPOS solo **lee** esos archivos. Todo lo que escribe queda en su propia planilla o en los
  archivos `CUPOS <período> <carrera>`.

Con eso, si CUPOS no tiene su propia `CONFIGURACION CATALOGOS`, usa la hoja `PE VIGENTES` de BBDD.
Así ambos proyectos comparten una sola definición de qué plan rige a cada carrera. Los códigos
Banner de `PE VIGENTES` (`INGI`, `INGO`, …) se traducen a `ICI`, `IOC`, etc.

### Qué aporta

| Columna de `RA311_ENRIQUECIDO` | Uso en CUPOS |
|---|---|
| `ESTADO ASIGNATURA` | Reemplaza el criterio "nota ≥ 4 → APROBADO, si no DEBE". BBDD asigna cada inscripción del período a una sola regla (incluidas Herramientas Interdisciplinares y Concentraciones Tecnológicas) y reconoce convalidaciones sin nota. Así HABILITADOS y PASAN parten de un estado correcto por regla. |
| `PE VIGENTE`, `CAMBIO A PE NUEVO` | Columnas adicionales por alumno en cada hoja de curso. |
| `VECES REPROBADA` | Columna adicional por alumno: cuántas veces reprobó el curso objetivo. |

Si `CUMPLIMIENTO MALLA` no trae estas columnas, el script funciona como siempre y no agrega
columnas.

---

## Cómo se calcula cada valor

Definiciones comunes:

- La **población** de un curso son los alumnos cuyo estado de malla tiene una **REGLA** con
  alguno de los códigos del curso. El código realmente cursado no basta: un alumno que tomó
  el curso como electivo no es parte de la población.
- Una **exigencia** es cada parte de `Requisitos` separada por coma. Se cumple aprobando
  alguna de sus alternativas.
- Una exigencia es **directa** si su prerrequisito está exactamente un semestre antes que el
  curso, según el catálogo vigente.

| Valor | Cálculo |
|---|---|
| **HABILITADOS** | Alumnos que DEBEN el curso y ya cumplen todas sus exigencias. Una exigencia `(p)` se cumple también estando habilitado para el prerrequisito. |
| **REPRUEBAN** | Inscritos hoy en el curso × tasa histórica de reprobación del curso. |
| **PASAN** | Alumnos que DEBEN el curso y están cursando hoy alguna exigencia directa, ponderados por la tasa histórica de aprobación de lo que les falta. Los alumnos se agrupan según qué exigencias tienen aprobadas o en curso, asumiendo independencia entre exigencias. Las exigencias `(p)` se consideran como condición adicional. |
| **PASAN PRIMER INGRESO** | Lo mismo, para alumnos aún en Plan Común (carrera `ING`) que cursan un prerrequisito común, ponderado por la fracción de `ELECCION ESPECIALIDAD` que se estima elegirá esta especialidad. |
| **DEMANDA POR PE** | Los cuatro valores anteriores, separados según el PE actual de cada alumno (ver [Demanda por PE](#demanda-por-pe)). |
| **INSCRITOS ESPEJO** | Alumnos inscritos en el curso en el período espejo. |
| **CUPOS** | Lo define la persona a cargo, a partir de los valores anteriores. |

Las tasas históricas combinan todos los códigos equivalentes del curso, así que un curso nuevo
hereda la historia de su código anterior.

---

## Cambio de plan de estudios (PE 2027)

Para incorporar un PE nuevo (p. ej. PE 2027 para ICI e IOC):

1. Cargar la hoja de catálogo nueva (`CATALOGO PE2027`), o apuntar a ella con `FUENTE CATALOGOS`.
2. Agregar las reglas en `CONFIGURACION CATALOGOS`, sobre las filas `TODAS`, o en `PE VIGENTES`
   de BBDD. Por ejemplo: `ICI | 202710 | | CATALOGO PE2027`.
3. Actualizar las hojas de homologación `ICI` e `IOC` con la columna `PE 2027`.
4. Correr **Revisar equivalencias** y agregar las exclusiones que hagan falta.
5. Generar los insumos.

Algunos puntos a considerar:

- **La población depende del estado de malla.** Un alumno que se cambió de plan aparece en el
  curso nuevo solo cuando su RA311 / CUMPLIMIENTO MALLA ya refleja las reglas del plan nuevo.
  Hasta entonces se cuenta bajo los códigos antiguos, que de todos modos caen en la misma hoja
  si son equivalentes.
- **Códigos para contar inscritos.** Además de los códigos del curso, se cuentan inscritos en
  otros códigos con los que algún alumno cumplió la regla, salvo que esos códigos sean de otro
  curso del catálogo o estén en `HOMOLOGACIONES NO EQUIVALENTES`. Así, por ejemplo, los inscritos
  en Probabilidades y Estadística no se cuentan como inscritos en Estadística Aplicada.
- **Requisitos y semestre salen del PE vigente de la carrera.** Si un curso tiene distinto
  número de exigencias en cada plan, no se fusionan las versiones de `Requisitos`.

---

## Equivalencias: de dónde salen y cómo revisarlas

Dos códigos quedan unidos como "el mismo curso" si alguna de estas fuentes los vincula, y la
unión es **transitiva**: si A se une con B y B con C, los tres quedan en el mismo grupo.

| Fuente | Qué se lee |
|---|---|
| Hojas de homologación por carrera (`ICI`, `IOC`, …) | Todos los códigos de una misma fila |
| Hojas de catálogo | Columnas cuyo encabezado contiene `HOMOLOG`, `CODIGO PE OLD`, `CODIGO HOMOLOGADO`, `CURSO HOMOLOGADO`, `CODIGOS BANNER`, `COINCIDENCIA` o `LISTA CRUZADA` |
| `HISTORICO REPROBADOS` | Las mismas columnas (p. ej. `Código Homologado PE2022`, `Curso Homologado 2016`) |

A todas se les descuentan los pares de `HOMOLOGACIONES NO EQUIVALENTES`.

Por la transitividad, **un solo código mal anotado puede unir dos cursos distintos**. Ejemplo
real: en las hojas de homologación, `ICE5201` (PE 2016) figuraba a la vez como Artificial
Intelligence y como Diseño y Simulación de Sistemas Eléctricos. Eso unía Artificial Intelligence
con Proyecto de Diseño Eléctrico, mezclaba sus poblaciones (HABILITADOS daba 40 en vez de 78) y
dejaba a Artificial Intelligence fuera de los insumos de ICE.

### Recomendaciones

- **Dejar en las hojas de homologación solo los planes con alumnos activos.** Los planes
  antiguos casi no aportan, porque nadie tiene sus reglas, y son la principal fuente de cadenas
  dudosas. En los datos de 202710, quitar las columnas PE 2016 redujo los grupos a revisar de
  27 a 17 y separó correctamente Artificial Intelligence / Proyecto de Diseño Eléctrico y
  Proyecto Civil (DPI) / (Estructuras). Las tasas no se pierden: salen de las filas de
  `HISTORICO REPROBADOS`, que están anotadas con el código actual.
- Si se quiere quitar un plan por completo, vaciar también sus columnas en `HISTORICO
  REPROBADOS` (p. ej. `Curso Homologado 2016`) y en las columnas de homologación de
  `CATALOGO OLD`. Si no, sus códigos siguen entrando a los grupos, aunque sin efecto en los
  cálculos mientras nadie tenga esas reglas.
- **Después de cualquier cambio en las homologaciones, correr "Revisar equivalencias"** y
  resolver cada grupo dudoso de una de dos formas: corregir la fila con el error en la hoja de
  homologación (lo mejor, porque también lo corrige para BBDD), o agregar el par en
  `HOMOLOGACIONES NO EQUIVALENTES`.
- **Para saber de dónde sale un vínculo**, buscar los códigos del grupo en las tres fuentes de
  la tabla de arriba. El código que aparece en dos filas con nombres distintos suele ser el
  puente.

---

## Limitaciones conocidas

- **PASAN solo considera prerrequisitos a un semestre de distancia** en el PE vigente. Un alumno
  atrasado que está cursando un prerrequisito más lejano no se cuenta, aunque pueda inscribir
  el curso el período siguiente. Ejemplo en 202710: Optimización (semestre 5) exige Cálculo II
  (semestre 3); 26 alumnos de ICI que deben Optimización están cursando Cálculo II y PASAN da 0.
  Lo mismo pasa con Métodos Estadísticos, que en PE 2027 está en el semestre 6.
- **Electivos con reglas genéricas.** Si en el estado de malla un curso solo aparece como
  "electivo de especialidad" y nunca como una regla con su propio código, no tiene población:
  HABILITADOS, PASAN y el listado salen vacíos (p. ej. Machine Learning o Inversiones). Para esos
  cursos la referencia es INSCRITOS ESPEJO.
- **Las tasas dependen de `HISTORICO REPROBADOS` tal como está.** Si una fila repite los números
  de otro curso, el curso hereda esa historia. Por ejemplo, en los datos de 202710 la fila de
  Estadística Aplicada (`ING2206`) tiene los mismos números que Probabilidades y Estadística
  (`ING2201`).
- **Volver a generar insumos crea un archivo nuevo**, y los CUPOS escritos a mano en el anterior
  no se trasladan.

---

## Problemas frecuentes

| Síntoma | Causa probable |
|---|---|
| `No se encontró la hoja "…"` | Falta la hoja, o su nombre no coincide. Si se usa `FUENTE`, revisar el ID y el nombre de hoja en la 3ª columna. |
| `No se pudo abrir el archivo configurado…` | El ID es incorrecto o la cuenta no tiene acceso a ese archivo. |
| Un curso aparece en dos hojas | Sus códigos no están vinculados en las hojas de homologación y tienen títulos distintos. Agregar la fila de homologación. |
| Dos cursos distintos quedan en una misma hoja | Una homologación entre asignaturas distintas, o un código anotado con dos nombres que hace de puente. Ver [Equivalencias](#equivalencias-de-dónde-salen-y-cómo-revisarlas): corregir la hoja de homologación o agregar el par en `HOMOLOGACIONES NO EQUIVALENTES`. |
| Tasas en 0 | El curso no tiene historia en `HISTORICO REPROBADOS`, ni por su código ni por un código equivalente. |
| Un curso no genera hoja | No está ofertado en el semestre (casillas `Secciones Sem 10/20`), todos sus códigos suman 0 secciones en `PRESUPUESTO`, su código no empieza con la carrera elegida, o quedó dentro de la hoja de otro curso por una equivalencia errónea (buscar su código en la fila `CURSO` de las demás hojas). |
| HABILITADOS o PASAN en 0 con alumnos que sí deben el curso | Revisar el listado por alumno: si nadie tiene todas las exigencias aprobadas, HABILITADOS 0 es correcto. Para PASAN, ver la regla de un semestre en [Limitaciones conocidas](#limitaciones-conocidas). |
| "Cursos sin su propia hoja dentro del archivo externo" (paso 9) | El título de `PROGRAMACION` no coincide con ninguna hoja y ningún código de la fila `CURSO` coincide. Revisar que el archivo `CUPOS <período> <carrera>` sea el más reciente. |
| Aviso "CUMPLIMIENTO MALLA no tiene la columna REGLA, así que se usó…" | La hoja `CUMPLIMIENTO MALLA` no es el cumplimiento por regla. Agregar en `CONFIGURACION` la fila `FUENTE CUMPLIMIENTO MALLA` con VALOR vacío y `RA311_ENRIQUECIDO` en la 3ª columna. |
| Columnas `PE VIGENTE` / `CAMBIO A PE NUEVO` no aparecen | La fuente de `CUMPLIMIENTO MALLA` no es `RA311_ENRIQUECIDO` (no tiene la columna `ESTADO ASIGNATURA`). |
