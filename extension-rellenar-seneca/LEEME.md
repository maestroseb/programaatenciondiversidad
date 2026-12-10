# Rellenar programa específico en Séneca

Panel lateral de Chrome que compara el programa específico de la app con el que hay en Séneca y escribe lo que falta. Paso a paso **no pulsa Aplicar ni Aceptar**: revisas y guardas tú. Los botones ▶ (modo automático) sí los pulsan.

## Instalar
1. `chrome://extensions` → **Modo desarrollador** → **Cargar descomprimida** → elige la carpeta `extension-rellenar-seneca`.
2. Fija el icono (puzle → chincheta). Al pulsarlo se abre el panel a la derecha y se queda abierto.

## Elige el sentido (arriba del panel)
El panel tiene dos sentidos y siempre se ve cuál está elegido (se recuerda para la próxima vez):
- **App → Séneca** (azul, «Rellenar Séneca»): el panel **escribe en Séneca** lo que traes de la app. Paso 1: pega los datos de la app. Paso 2: el botón principal de la pantalla de Séneca en la que estés.
- **Séneca → App** (verde, «Copiar a la app»): el panel **solo lee Séneca** (no guarda nada) y lo copia. Paso 1: copia desde «Apartados del documento» (programa) o desde «Valoración continua/final» (evaluación). Paso 2: en la app, abre la ficha → **Más → Importar en esta ficha…** y pega (alumno sin ficha: en la lista, **Importar → Programa pegado**).

Si en la pantalla de Séneca no hay nada que hacer en el sentido elegido, el panel dice a qué pantalla ir y ofrece un botón para cambiar de sentido. En cada pantalla hay un único botón principal; el «Paso a paso» y las «Opciones» van plegados.

## Usar (App → Séneca)
1. En la app, abre la ficha del alumno → **Más → Copiar para Séneca**.
2. En el panel, con **App → Séneca** elegido, pulsa **Pegar datos copiados**.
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

## Copiar de Séneca (Séneca → App)
En **Apartados del documento**, «⬇ Copiar el programa completo» recorre todas las áreas y objetivos y guarda el programa (sin datos personales) en el mismo formato. Pulsa «Copiar al portapapeles» y:
- pégalo en la app (ficha → **Más → Importar en esta ficha…**, o en la lista **Importar → Programa pegado**), o
- pégalo en la IA con la skill para editarlo, copia el resultado, cambia a **App → Séneca**, pulsa «Pegar datos copiados» y «Rellenar todo el programa» con la casilla de borrar marcada (en «Opciones»): Séneca quedará igual que el programa editado.

## Evaluación desde la lista de PE (el panel abre el alumno)
No hace falta abrir el alumno a mano. En Séneca ve a la **lista de PE** («PROGRAMA ESPECIFICO (PE)», con los alumnos y sus cursos):
- **App → Séneca**, con los datos de la app pegados: el panel busca al alumno de los datos (compara las palabras del nombre sin tildes y en cualquier orden: «Apellidos, Nombre» o «Nombre Apellidos»; el NIE no se lee) y elige su PE del **curso de creación actual** (o, si no tiene, el más reciente). Muestra «Alumno: … — encontrado en Séneca» y el botón **▶ Abrir y volcar evaluación del 2T**: abre el menú de esa fila → **Valoración continua/final** y vuelca la evaluación con las mismas reglas de abajo (edita la del trimestre o la crea con +, nunca duplica, se para si falta la anterior, pulsa Aceptar, nunca «Finalizar» ni «Borrar»). **Solo abrir** se queda en la lista de valoraciones.
- **Séneca → App**: elige el alumno en el desplegable (o sale ya elegido si hay datos pegados) y pulsa **⬇ Abrir y copiar evaluación del 2T**.
- Si no está en la página que se ve, pasa las páginas de la lista (hasta 15) hasta encontrarlo; si no aparece, avisa (revisa los filtros: año académico, curso, unidad). Si hay varios PE posibles (dos alumnos con el mismo nombre o dos PE del mismo curso), muestra la lista corta para que elijas.
- Si en Séneca «Valoración continua/final» sale en gris (no disponible) para ese PE, se para y lo dice.

## Resultado de cada traspaso
Al terminar bien un traspaso automático (volcado o copia de evaluación, programa completo, mapa de relaciones), arriba del panel aparece un **check verde** «Traspaso completado» con qué se ha hecho, el alumno, el trimestre, cuántos objetivos e indicadores y la fecha y hora. Si algo falla, sale un bloque **rojo** con el paso donde se paró y el motivo. Se quita con × o al empezar otra acción.

Privacidad: los nombres de la lista de Séneca solo se usan en memoria para emparejar; no se guardan ni se copian en el JSON, y el NIE no sale de la página.

## Evaluación (valoraciones por trimestre)
En Séneca, abre el PE del alumno → **Valoración continua/final** («PE: VALORACION CONTINUA / FINAL DE LOS PROGRESOS REALIZADOS»). El panel muestra las valoraciones que hay y a qué trimestre corresponde cada una: se ordenan **por fecha**; la 1.ª es el **1T**, la 2.ª el **2T** y la 3.ª el **3T**. Elige el trimestre (por defecto el del calendario: septiembre–diciembre 1T, enero–marzo 2T, abril–agosto 3T).

Elige el trimestre con los botones **1T | 2T | 3T**.

**▶ Volcar evaluación del 2T** (sentido App → Séneca; necesita los datos pegados de la app; «Copiar para Séneca» ya incluye las valoraciones):
- Si ya existe la valoración de ese trimestre, la abre con **Editar**.
- Si existen justo las anteriores, crea una nueva con **+**: tipo «Contínua» en 1T y 2T, «Final» en 3T, con la **fecha del curso** para ese trimestre si la traen los datos (ver abajo); si no, con la fecha de hoy (si la última tiene fecha de hoy o posterior, el día siguiente a esa, para no cambiar el orden).
- **Fecha del curso** (`fechasValoracion`): la app la fija una vez por trimestre y curso (la pregunta al «Copiar para Séneca» o en Ajustes → Fechas de evaluación) para que todos los alumnos tengan la misma. Se usa al crear la valoración y, si la que ya existe tiene otra fecha y Séneca deja cambiarla, la corrige. Si esa fecha dejara las valoraciones desordenadas (p. ej. la del 2T antes que la del 1T, o el mismo día), **se para sin escribir nada** y lo explica. La fecha usada sale en el aviso de «Traspaso completado».
- Si falta alguna anterior (p. ej. vuelcas el 2T y no hay 1T), se para y avisa. **Nunca crea una duplicada.**
- Escribe la valoración de cada objetivo y, emparejando por el texto del indicador, la de cada indicador y sus observaciones. Lo que la app no tiene valorado en ese trimestre no se toca.
- Pulsa **Aceptar**, espera a ver la valoración en la lista e informa de cuántos objetivos e indicadores se han rellenado y de lo que no se ha encontrado (de la app en Séneca y al revés).
- Nunca pulsa «Finalizar» ni «Borrar valoración».

Con una valoración ya abierta (Editar o +), el panel muestra qué se escribiría y el botón **▶ Rellenar con el 2T y pulsar Aceptar**.

**⬇ Copiar evaluación del 2T de Séneca** (sentido Séneca → App; no necesita datos de la app): abre esa valoración con Editar, la lee y vuelve **sin guardar**. Copia un JSON con los objetivos, indicadores y valoraciones de ese trimestre (`"soloEvaluacion": true`). En la app, abre la ficha → **Más → Importar en esta ficha…** y pégalo: solo cambian las valoraciones y observaciones de los objetivos e indicadores con el mismo texto; el programa no se toca. Ese JSON no sirve para «Rellenar todo el programa».

### Formato (campos opcionales del JSON `pae-seneca`, versión 1)
```json
"objetivos": [{
  "objetivo": "…", "indicadores": ["Mantiene la atención 10 minutos."], "contenidos": [], "actividades": [], "competencias": [],
  "valoracion": { "1T": "EP", "2T": "C" },
  "evaluacion": [{ "indicador": "Mantiene la atención 10 minutos.", "1T": "EP", "2T": "C", "3T": "", "observaciones": "…" }]
}]
```
En la raíz puede venir `"fechasValoracion": { "1T": "18/12/2026", "2T": "19/03/2027" }` (dd/mm/aaaa, solo las fechas fijadas). `valoracion` lleva solo los trimestres con valor (NI, EP o C); `evaluacion`, solo los indicadores con algún dato, con el mismo texto que en `indicadores`. Al importar en una ficha, las valoraciones pegadas mandan sobre las que hubiera en los trimestres que traen valor (se puede deshacer).

Si el panel no se actualiza tras pulsar algo en Séneca, pulsa **↻ Actualizar**.
