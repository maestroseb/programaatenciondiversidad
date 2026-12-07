# Rellenar programa específico en Séneca

Panel lateral de Chrome que compara el programa específico de la app con el que hay en Séneca y escribe lo que falta. Paso a paso **no pulsa Aplicar ni Aceptar**: revisas y guardas tú. Los botones ▶ (modo automático) sí los pulsan.

## Instalar
1. `chrome://extensions` → **Modo desarrollador** → **Cargar descomprimida** → elige la carpeta `extension-rellenar-seneca`.
2. Fija el icono (puzle → chincheta). Al pulsarlo se abre el panel a la derecha y se queda abierto.

## Usar
1. En la app, abre la ficha del alumno y pulsa **Copiar para Séneca**.
2. En el panel, pulsa **Pegar datos copiados**.
3. En Séneca, duplica el PE del curso anterior con **Nuevo PE** (o créalo) y ve pantalla a pantalla. El panel detecta dónde estás:
   - **Datos del PE**: pasa a «asignadas» las áreas que faltan → pulsa *Aceptar*.
   - **Propuesta de área (Detalle)**: título, organización y recursos; añade los objetivos que faltan → pulsa *Aplicar* y después *Aceptar*.
   - **Mapa de relaciones** (de cada objetivo): indicadores, contenidos, actividades y competencias → pulsa *Aplicar* en cada pestaña.
4. Lo marcado como **Sobra en Séneca** bórralo o edítalo tú (pulsa sobre él → Borrar / Detalle).

## Modo automático
Desde **Apartados del documento** (o desde una Propuesta de área) pulsa **▶ Rellenar todo el programa**. El panel, sin que toques nada:
1. Entra en cada Propuesta de área de la app (Detalle).
2. Añade y aplica los objetivos que faltan.
3. Abre el Mapa de relaciones y recorre todos los objetivos aplicando indicadores, contenidos, actividades y competencias.
4. Vuelve, escribe título, organización y recursos y pulsa **Aceptar** (desmarca la casilla si prefieres revisar y aceptar tú cada área).
5. Pasa a la siguiente área.

Espera a ver cada resultado en Séneca antes de seguir; si algo no aparece, se para y dice dónde. Botón **Detener** en todo momento; al volver a pulsar sigue por donde iba. Si un texto ha cambiado (objetivo, indicador, contenido o actividad), lo **corrige en su sitio con «Detalle»**, emparejándolo con el texto más parecido de la app; así se mantiene la numeración y no se pierde nada. Se puede desactivar con la casilla «Corregir con Detalle…».

Por defecto no borra nada. Si marcas **«Borrar en Séneca lo que no está en la app»**, también borra indicadores, contenidos, actividades y competencias que sobran (un texto cambiado se borra y se vuelve a añadir) y los objetivos que no están en la app (primero los vacía y luego los borra).

## Copiar de Séneca
En **Apartados del documento**, «⬇ Copiar el programa de Séneca» recorre todas las áreas y objetivos y guarda el programa (sin datos personales) en el mismo formato. Pulsa «Copiar al portapapeles» y:
- pégalo en la app con **Importar**, o
- pégalo en la IA con la skill para editarlo, copia el resultado, pulsa «Pegar datos copiados» y «Rellenar todo el programa» con la casilla de borrar marcada: Séneca quedará igual que el programa editado.

## Evaluación (valoraciones por trimestre)
En Séneca, abre el PE del alumno → **Valoración continua/final** («PE: VALORACION CONTINUA / FINAL DE LOS PROGRESOS REALIZADOS»). El panel muestra las valoraciones que hay y a qué trimestre corresponde cada una: se ordenan **por fecha**; la 1.ª es el **1T**, la 2.ª el **2T** y la 3.ª el **3T**. Elige el trimestre (por defecto el del calendario: septiembre–diciembre 1T, enero–marzo 2T, abril–agosto 3T).

**▶ Volcar evaluación del 2T** (necesita los datos pegados de la app; «Copiar para Séneca» ya incluye las valoraciones):
- Si ya existe la valoración de ese trimestre, la abre con **Editar**.
- Si existen justo las anteriores, crea una nueva con **+**: tipo «Contínua» en 1T y 2T, «Final» en 3T, con la fecha de hoy (si la última tiene fecha de hoy o posterior, el día siguiente a esa, para no cambiar el orden).
- Si falta alguna anterior (p. ej. vuelcas el 2T y no hay 1T), se para y avisa. **Nunca crea una duplicada.**
- Escribe la valoración de cada objetivo y, emparejando por el texto del indicador, la de cada indicador y sus observaciones. Lo que la app no tiene valorado en ese trimestre no se toca.
- Pulsa **Aceptar**, espera a ver la valoración en la lista e informa de cuántos objetivos e indicadores se han rellenado y de lo que no se ha encontrado (de la app en Séneca y al revés).
- Nunca pulsa «Finalizar» ni «Borrar valoración».

Con una valoración ya abierta (Editar o +), el panel muestra qué se escribiría y el botón **▶ Rellenar con el 2T y pulsar Aceptar**.

**⬇ Copiar evaluación del 2T de Séneca** (no necesita datos de la app): abre esa valoración con Editar, la lee y vuelve **sin guardar**. Copia un JSON con los objetivos, indicadores y valoraciones de ese trimestre (`"soloEvaluacion": true`). En la app, abre la ficha → **Importar en esta ficha** y pégalo: solo cambian las valoraciones y observaciones de los objetivos e indicadores con el mismo texto; el programa no se toca. Ese JSON no sirve para «Rellenar todo el programa».

### Formato (campos opcionales del JSON `pae-seneca`, versión 1)
```json
"objetivos": [{
  "objetivo": "…", "indicadores": ["Mantiene la atención 10 minutos."], "contenidos": [], "actividades": [], "competencias": [],
  "valoracion": { "1T": "EP", "2T": "C" },
  "evaluacion": [{ "indicador": "Mantiene la atención 10 minutos.", "1T": "EP", "2T": "C", "3T": "", "observaciones": "…" }]
}]
```
`valoracion` lleva solo los trimestres con valor (NI, EP o C); `evaluacion`, solo los indicadores con algún dato, con el mismo texto que en `indicadores`. Al importar en una ficha, las valoraciones pegadas mandan sobre las que hubiera en los trimestres que traen valor (se puede deshacer).

Si el panel no se actualiza tras pulsar algo en Séneca, pulsa **↻ Leer**.
