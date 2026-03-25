# Análisis de Desconexión Verificada - Respuesta de la Demanda (Noviembre 2025)

Este proyecto calcula la **Desconexión Verificada** del mecanismo de Respuesta de la Demanda (RD) en Colombia. Su objetivo es medir cuánta energía dejaron de consumir los participantes del programa comparado con su línea base.

## Fórmula Utilizada

El cálculo base que se usa para obtener el resultado de reducción es:

```text
Desconexión Verificada = MAX(0, LBC - CE)
```

Donde:
- **LBC**: Línea Base de Consumo (kWh). Lo que se esperaba que consumiera la frontera.
- **CE**: Consumo de Energía Real (kWh). Cuánto consumió la frontera efectivamente en el día.
- Se utiliza un `MAX(0, ...)` para garantizar que solo se reporten los ahorros; si el consumo fue mayor que la línea base, la desconexión se reporta como 0.

## Archivos de Entrada

El script utiliza 4 archivos CSV principales que deben estar un nivel arriba de la carpeta del proyecto para funcionar correctamente:

- `Lecturas_parte1.csv` y `Lecturas_parte2.csv`: Contienen los registros de consumo por período.
- `Mapeo.csv`: Nos indica la línea base de consumo (ValorLBC) y el agente responsable por frontera.
- `Ofertas.csv`: Lo utilizamos para filtrar exclusivamente a las fronteras que realmente están participando en el programa mediante una oferta válida.

## Archivos de Salida

Tras la ejecución del script, se generarán dos archivos en la misma carpeta:

1. **`Desconexion_mes_agen.csv`**: Un consolidado en CSV requerido con la estructura mensual, listando AGENTE, Desconexion_Verificada_kWh y Total_de_Fronteras.
2. **`analisis_desconexion_completo.xlsx`**: Un archivo de Excel que contiene 4 hojas con información más detallada: 
   - Resultado agrupado
   - Detalles de los cálculos
   - Estadísticas generales
   - Resumen ejecutivo

## Cómo Ejecutar

Abre una terminal, ubícate en esta misma carpeta y ejecuta:

```bash
python Punto_2/analisis_desconexion.py
```

El script buscará dinámicamente los datos un nivel arriba en tu sistema de carpetas, procesará los cruces y generará los resultados en pantalla, calculando las reducciones.
