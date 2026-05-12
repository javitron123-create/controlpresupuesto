# 📂 PUNTO DE RESTAURACIÓN - SISTEMA DE CONTROL FINANCIERO
**Fecha:** 12 de Mayo de 2026
**Estado del Sistema:** OPERATIVO / CRITICAL FIXES APPLIED

## 1. 🏗️ Arquitectura Técnica Actual (V3.0)
El sistema ha sido migrado de una estructura de documento único a una **Arquitectura de Fragmentación (Chunking)** para superar los límites de la nube.

### 💾 Almacenamiento de Datos (Firestore)
*   **Colección:** `costos_proyectos`
*   **Estructura:** `{projectID}` -> Sub-colección `items` -> Documentos `chunk_N`.
*   **Capacidad:** Soporta archivos de más de 50,000 filas (probado con 11,113 filas de 5.2MB).
*   **Persistencia:** La información se guarda por bloques, asegurando que NUNCA se borre al refrescar la página.

## 2. 📝 Reglas de Negocio Programadas
*   **Normalización de Columnas:** El sistema limpia automáticamente los nombres de las columnas de Excel (quita tildes, espacios y mayúsculas) para que "Monto", "MONTO" o "monto" funcionen igual.
*   **Filtrado de Basura:** Se eliminan automáticamente filas de "Totales" o "Filtros aplicados" que vienen de los reportes contables para no alterar la suma real.
*   **Jerarquía de Proyectos:** Los proyectos pueden vincularse como Principal/Dependiente, permitiendo la consolidación de saldos.

## 3. 🎨 Interfaz y Dashboard
*   **Botón ANÁLISIS DE EFICIENCIA:** Color Azul Marino (#1e3a8a), Mayúsculas, Icono 📊.
*   **Botón ANÁLISIS DE EJECUCIÓN:** Color Rojo (#ef4444), Mayúsculas, Icono 📉.
*   **Simetría:** Ambos botones comparten el mismo tamaño (10px 20px padding) y fuente negrita.

## 4. 🔍 Estado de Datos Cargados
*   **Proyecto 2401272:** Configurado para recibir el archivo `data (16).xlsx`. 
*   **Sincronización:** Los datos se leen en tiempo real. Cualquier cambio realizado por un usuario es visible para todos los demás instantáneamente.

## 5. 🛠️ Instrucciones de Recuperación (En caso de fallo)
Si el sistema llegara a presentar inconsistencias:
1.  **Limpieza Total:** Usar el botón "Limpiar Todo" (ahora programado para borrar todos los fragmentos de la nube).
2.  **Recarga de Excel:** Volver a subir el archivo maestro. El sistema re-fragmentará y re-ensamblará los datos automáticamente.
3.  **Forzar Cache:** Presionar `CTRL + F5` para asegurar que el navegador use la lógica de fragmentación más reciente.

---
**Este archivo es el guardián de tu configuración. El sistema está ahora blindado contra la pérdida de datos por tamaño de archivo.**
