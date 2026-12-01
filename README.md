# Planificador de vacaciones · Calendario anual 2027

Excel con macros para coordinar las vacaciones de 4 personas sobre un mapa
anual, con festivos, fines de semana y colores por persona.

## Archivo principal

**`Planificador_vacaciones_2027.xlsm`** — ábrelo con Excel y pulsa
**«Habilitar contenido»** (las macros son necesarias para pintar el calendario
y imprimirlo). Al abrirse, el calendario se actualiza solo.

Pestañas:

| Pestaña    | Para qué sirve |
|------------|----------------|
| **Calendario** | Mapa anual con los 12 meses. Botones: *Actualizar calendario*, *Imprimir año* y *Imprimir mes…*. La celda **B2** cambia el año. |
| **Usuarios**   | Las 4 personas: nombre, letra y color (hexadecimal RGB sin `#`). Calcula los días reservados de cada una. |
| **Reservas**   | **Usuario, fecha inicio y fecha fin**. Las reservas se dan por confirmadas automáticamente (sin estados ni aprobaciones). |
| **Festivos**   | Festivos del año (fecha, nombre, tipo). Van precargados los nacionales de 2027; revísalos y añade los autonómicos y locales. |
| **Impresión**  | La genera el botón *Imprimir mes…* con su propia cabecera y leyenda; es la hoja que se imprime. |

## Cómo se lee el mapa

- Cada día de vacaciones se pinta con **el color de la persona** (tono pastel)
  y su **letra**, con el número de día arriba.
- Si **varias personas coinciden** el mismo día, la celda usa un **color mezcla**
  de todos sus colores y cada letra conserva el color de su persona.
- **Festivos**: fondo rojo claro y número de día en rojo (si alguien tiene
  vacaciones ese día, manda el color de la persona, pero el número sigue en rojo).
- **Fines de semana**: fondo gris azulado.
- La leyenda de la parte superior muestra a cada persona con sus días totales.

## Impresión

- **Imprimir año** y **Imprimir mes…** abren la **vista de impresión de Excel**
  (con previsualización): ahí eliges impresora —incluido «Microsoft Print to
  PDF» para sacar un PDF—, formato, orientación y demás ajustes antes de
  imprimir. No se envía nada directamente a la impresora por defecto.
- El año sale en una página apaisada (A4) con el mapa completo.
- El mes prepara una página grande con el mes, título y leyenda de colores.

## Actualización del mapa

El calendario se refresca automáticamente **al abrir el archivo**. Después de
cambiar datos en *Reservas*, *Usuarios* o *Festivos*, pulsa el botón
**«Actualizar calendario»** (está en las pestañas *Calendario* y *Reservas*).

## Contenido de `scripts/` (opcional, para mantenimiento)

Los scripts reconstruyen el `.xlsm` desde cero con Excel automatizado
(necesitan Microsoft Excel y `pip install pywin32`):

- `build_xlsm.py` — genera el libro completo, inyecta el código de `vba/` y
  ejecuta las comprobaciones (solapamientos, festivos, áreas de impresión).
- `previsualizar_mes.py` / `previsualizar_hojas.py` / `pdf_a_png.py` —
  generan PDF/PNG de previsualización para revisar el diseño.

El código VBA vive en `vba/ModCalendario.bas` y `vba/ThisWorkbook.txt`.

## Notas

- `Planificador_vacaciones_2027.xlsx` es el archivo original; se conserva como
  referencia. El archivo de trabajo es el `.xlsm`.
- Si al abrir el `.xlsm` Excel avisa de macros, pulsa «Habilitar contenido».
- Para cambiar el año, edita la celda **B2** de *Calendario* y pulsa
  *Actualizar calendario* (los festivos son específicos del año: ajústalos en
  la pestaña *Festivos*).
