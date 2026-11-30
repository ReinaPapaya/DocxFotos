# Plan de acción para el agente LLM — Proyecto DocxFotos

## Objetivo

Inspeccionar y corregir el ensamblador de documentos `.docx`, optimizar las imágenes antes de insertarlas, adaptar la paginación al espacio disponible y permitir añadir información opcional bajo cada imagen.

## Instrucción inicial

Antes de modificar código, inspecciona la estructura actual del proyecto, incluyendo:

- El backend Flask.
- La lógica de generación y ensamblado del `.docx`.
- El frontend y sus controles.
- La configuración de ejecución y despliegue.
- Las pruebas existentes, si las hay.

Después, presenta un diagnóstico breve de los problemas encontrados y un plan de cambios. Espera confirmación antes de realizar modificaciones importantes.

## Reglas acordadas

### Formatos y optimización de imágenes

- Usa formatos compatibles con Word, como JPEG o PNG, según el contenido de cada imagen.
- Evita formatos que puedan causar problemas de compatibilidad, como JPEG XL, HEIC o AVIF.
- Reduce las dimensiones de imágenes excesivamente grandes según el tamaño al que se mostrarán en el documento.
- Conserva la proporción de la imagen y evita una pérdida de calidad que resulte apreciable en el documento.
- Elimina metadatos u otros datos innecesarios cuando corresponda.
- Registra en los logs el tamaño original y el tamaño final de cada imagen.
- Si una imagen está dañada o su formato no es válido, devuelve un error claro.

### Transparencias y fondo

- Elimina el selector manual de color de fondo.
- Cuando una imagen transparente deba convertirse a un formato sin transparencia, aplana el fondo sobre blanco puro (`#FFFFFF`).
- No intentes detectar o replicar automáticamente el color de fondo definido en el `.docx`. Para este proyecto se asume que el fondo de la página suele ser blanco y se prioriza una solución sencilla y predecible.
- Si el marco gris de un píxel se utiliza como referencia visual para aislar el fondo, conserva esa función y evita que afecte al contenido de la imagen.

### Máximo de imágenes por página y paginación adaptativa

- El número N de imágenes por página es un **máximo**, no una cantidad que haya que completar.
- Antes de insertar una imagen, estima el espacio disponible en la página actual y el espacio que ocupará la imagen, incluidos los datos opcionales que se muestren debajo.
- Inserta solo las imágenes que quepan respetando los márgenes y el tamaño mínimo legible.
- Si una imagen no cabe, pasa a la página siguiente; no la reduzcas indefinidamente ni la fuerces en el espacio restante.
- Conserva la proporción de las imágenes.
- Usa el porcentaje de ocupación —por ejemplo, 60 % u 80 %— solo como referencia. La decisión debe basarse, en lo posible, en el espacio disponible y en el tamaño previsto de la imagen y su pie.
- Evita saltos de página innecesarios, desplazados o al final del documento.
- El agente debe inspeccionar primero la estructura del `.docx` actual y proponer cómo estimar el espacio disponible en esa implementación concreta. No debe asumir que un porcentaje de ocupación describe con precisión documentos que contienen texto, tablas u otros elementos.

**Ejemplo:** si N es 3 y queda espacio suficiente para una imagen, se inserta una y las otras pasan a la página siguiente. Si no cabe ninguna, se inicia una página nueva. No es necesario llenar cada página hasta N.

### Información opcional bajo las imágenes

Añade en la interfaz casillas independientes para elegir qué información incluir bajo cada imagen:

- Nombre del archivo.
- Fecha y hora.
- Numeración.
- Pie o texto personalizado.

La información seleccionada debe aparecer debajo de la imagen, en un orden coherente y consistente. Define claramente la fuente de la fecha y hora. Se recomienda usar los metadatos de captura cuando estén disponibles y, si no, seguir una alternativa explícita —por ejemplo, mostrar “sin fecha” o usar la fecha del archivo—. No uses la fecha y hora actuales como sustituto de la fecha de captura sin indicarlo claramente.

## Fases de trabajo

### Fase 1: Optimización de imágenes y fondo blanco

- Sustituir el guardado sistemático en PNG sin optimización por una selección adecuada de formato compatible.
- Reducir las dimensiones excesivas en función del tamaño previsto dentro del documento.
- Comprimir las imágenes procurando que la pérdida de calidad no sea apreciable.
- Aplanar sobre blanco puro las transparencias que deban convertirse a un formato sin transparencia.
- Eliminar el selector manual del color de fondo.
- Registrar en los logs el tamaño original y final de cada imagen.

### Fase 2: Paginación adaptativa y datos bajo las imágenes

- Corregir la inserción de saltos de página para que queden en la posición correspondiente y no se acumulen al final.
- Implementar N como máximo de imágenes por página.
- Estimar el espacio necesario para la imagen y la información opcional seleccionada antes de insertarlas.
- Adaptar el tamaño de la imagen al espacio disponible, respetando sus proporciones y un tamaño mínimo legible.
- Añadir las casillas para el nombre del archivo, fecha y hora, numeración y texto personalizado.
- Evitar lecturas repetidas e innecesarias dentro de bucles de procesamiento.
- Reemplazar todas las apariciones del marcador en el documento, incluidas tablas, encabezados y pies de página, cuando corresponda.
- Corregir el cálculo del ancho de las celdas laterales y revisar el filtro de archivos JPG/JPEG.

### Fase 3: Seguridad y manejo de errores

- Sanitizar el nombre del archivo de salida.
- Devolver errores claros ante archivos corruptos, formatos no válidos o fallos durante el ensamblado.
- Revisar y ajustar el límite de subida teniendo en cuenta la optimización de imágenes.
- Separar la configuración de desarrollo de la configuración de producción.

### Fase 4: Despliegue y mantenimiento

- Añadir un archivo de arranque para ejecutar el servidor en producción con una opción compatible, como Gunicorn.
- Añadir `.gitignore`.
- Crear un `README.md` con instrucciones básicas de instalación, configuración y uso.
- Añadir pruebas automáticas para los casos principales:
  - Optimización y conversión de imágenes.
  - Manejo de transparencias con fondo blanco.
  - Paginación cuando N es el máximo, no una cuota.
  - Imágenes que caben parcialmente en la página actual y continúan en la siguiente.
  - Opciones de información bajo la imagen.
  - Errores de archivos dañados o formatos no compatibles.

## Criterios de aceptación

El trabajo se considerará completo cuando:

- Las imágenes se procesen en formatos compatibles con Word y se reduzcan cuando sus dimensiones sean excesivas.
- Las transparencias se aplanen automáticamente sobre blanco puro, sin control manual de color.
- Los logs incluyan el tamaño de cada imagen antes y después del procesamiento.
- N funcione como máximo por página y el contenido continúe de manera coherente cuando no haya espacio suficiente.
- La información opcional seleccionada aparezca bajo cada imagen y no altere indebidamente la paginación.
- Los errores previsibles se comuniquen con mensajes claros.
- Las pruebas automáticas cubran los casos principales de optimización, paginación y pies de imagen.
