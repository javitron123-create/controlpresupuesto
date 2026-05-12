# 📘 Manual de Configuración y Lógica del Sistema (Mayo 2026)

Este documento resume todas las configuraciones, reglas de negocio y fórmulas implementadas en el **Dashboard de Control Financiero**. Sirve como punto de referencia para auditorías y futuras expansiones.

---

## 1. Reglas de Negocio y Filtrado
Para garantizar la precisión de los datos, el sistema aplica las siguientes reglas automáticas:

### A. Categorías Oficiales de Costos
El sistema solo reconoce y suma las siguientes 8 partidas como presupuesto de costos operativo. Cualquier otra fila (como Totales o Subtotales de Excel) es ignorada para evitar duplicar valores:
1. `REMUNERACIONES (SALARIOS Y JORNALES)`
2. `EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)`
3. `EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)`
4. `SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)`
5. `TRANSPORTE`
6. `COMBUSTIBLES Y LUBRICANTES`
7. `MATERIALES`
8. `VARIOS`

### B. Limpieza de Datos (Moneda)
El sistema utiliza una lógica de limpieza inteligente (`cleanAmount`) que detecta automáticamente si el Excel usa puntos o comas como separadores de miles/decimales, asegurando que los montos siempre se procesen como números válidos.

---

## 2. Fórmulas de Análisis Estratégico

### A. Análisis de Eficiencia de Ingresos (Cobranza)
- **Ciclo de Cobro:** Promedio de días entre la fecha de `Emisión` y la `Fecha Pago`.
- **Eficiencia de Metas:** `(Cobrado Real / Presupuesto Total) * 100`.
- **Proyección de Cierre:** Estimación basada en el promedio de cobro histórico para predecir cuándo se recuperará la brecha pendiente.

### B. Análisis de Ejecución de Costos
- **Burn Rate:** `Total Gastado / Meses Transcurridos`. Indica el consumo mensual de dinero.
- **Proyección al Finalizar:** `Burn Rate * Meses Totales del Proyecto`. Pronostica si el proyecto terminará en ahorro o pérdida antes de que suceda.
- **Disponibilidad:** Diferencia absoluta entre el presupuesto asignado y el costo real acumulado.

---

## 3. Visualización y UX
- **Ingresos:** Representados por colores verdes (`#10b981`) y líneas de tendencia suaves.
- **Costos:** Representados por colores rojos/coral (`#ef4444`) y barras de ejecución.
- **Navegación Modular:** Separación clara entre el "Análisis Global" (Torre de Control) y los detalles específicos de "Presupuesto", "Costos" e "Ingresos".

---

## 4. Estructura de Datos (Firebase)
- `presupuesto_data`: Almacena la matriz de planificación.
- `costos_proyectos`: Almacena el historial de gastos ejecutados.
- `facturas_proyectos`: Almacena el estado de cobranza y facturación.

---
**Punto de Restauración Creado:** `backups/backup_2026_05_12_1140/`
En caso de error crítico, use los archivos `.bak` de esta carpeta para restaurar la lógica funcional.
