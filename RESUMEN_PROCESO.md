# 📋 Registro del Proceso de Prompting y Desarrollo

**Objetivo:** Documentar cómo se interactuó con el asistente de IA y cuáles fueron las instrucciones estratégicas (prompts) proporcionadas para lograr la automatización del Punto 2 del PDF (Liquidación del programa de Respuesta de la Demanda).

---

## 1. Interpretación Inicial y Reglas Claras
Para asegurar que el modelo no alucinara datos ni variables innecesarias, la primera fase del *prompting* se basó en restringir el alcance:

- **Instrucción dada al asistente:** *"Lee el PDF de Pregunta 2. Se debe calcular la desconexión verificada de todas las fronteras comerciales estrictamente usando la fórmula: MAX(0, LBC − CE)."*
- **Aclaración de Archivos:** El asistente preguntó si debía considerar otros archivos de generación. Se le indicó claramente mediante un prompt: *"No, el PDF solo habla de Lecturas, Mapeo y Ofertas. Nunca uses Recursos_Generacion.csv o Disponibilidad_Real.csv porque no aplican para este punto"*. Esto garantizó que la IA se enfocara solo en los insumos correctos.

## 2. Definición Estricta de la Lógica de Negocio
Una vez definidos los insumos, se procedió a guiar al asistente paso a paso en las reglas de cálculo de la Demanda de Respuesta:

- **Cruce de Datos Cualitativo:** Se solicitó explícitamente: *"Debes excluir o filtrar las fronteras que no tengan una oferta registrada en Ofertas.csv"*. Con esta instrucción el asistente construyó el bloque de filtrado inicial.
- **Manejo del Consumo (CE):** Para que la IA no promediara el consumo por error, el prompt fue preciso: *"El CE es la SUMA DIARIA de los 24 períodos (P1 a P24). Esto es un estándar."*

## 3. Estructuración del Entregable
Se guió al asistente para que la solución no fuera un simple código desordenado, sino una herramienta analítica paso a paso:

- **Estructura Requerida:** Se solicitó mediante prompts que la salida principal debía ser obligatoriamente un `analisis_desconexion_completo.xlsx` con cuatro hojas específicas (Resultado_Principal, Datos_Completos, Estadísticas y Resumen Ejecutivo), priorizando la legibilidad para el analista técnico. Además de un `Desconexion_mes_agen.csv` de salida para interconexiones.
- **Formato y Secuencia:** Se le exigió al asistente que escribiera código en Python puro (modular), dividiendo el flujo en pasos exactos:`Cargar`, `Limpiar y Unir`, `Calcular` y `Generar Reportes`, evitando la creación de Jupyter Notebooks para que quedara un script listo para desplegar.

## 4. Refinamiento y Corrección Final
Durante la iteración de la IA, se realizaron validaciones y *hot-fixes* mediante nuevos prompts para ajustar detalles:

- **Tratamiento de las variables de Excel:** Se introdujeron prompts específicos para afinar el código base y asegurar que la presentación final incluyera instrucciones precisas en los reportes (por ejemplo: *"Esta hoja contiene el resultado final..."*). Adicionalmente, se instruyó aplicar formato condicional estético (colores verdes para las filas con desconexión válida) y organizar estructuradamente toda la data de forma alfabética.
- **Lenguaje:** Se instruyó puntualmente: *"Quiero que uses un lenguaje técnico pero altamente natural y estructurado"*. Esto motivó la corrección final en los `README` generados para que tuvieran una redacción profesional y seria, en lugar de verbosidad automática de máquina.

> *Este documento refleja que el resultado del Punto 2 no fue una generación automática al azar, sino el producto de un diseño secuencial de prompts estructurados, validación de reglas de negocio del mercado mayorista y correcciones iterativas exigidas al asistente.*
