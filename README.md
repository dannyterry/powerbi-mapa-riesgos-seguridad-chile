# Power BI – Mapa de Casos y Factores de Riesgo (V & A Consulting Group)

## 📌 Descripción
Dashboard en Power BI para analizar **casos georreferenciados** y visualizar patrones por:
- **Comuna / Sector / Vecindario**
- **Tipo de lugar**
- **Situación**
- **Días**
- **Horario**
- **Factores de riesgo**

Incluye mapa tipo **heatmap** y una tabla de detalle para análisis operativo.

## 🎯 Objetivo
Apoyar la toma de decisiones identificando zonas y condiciones con mayor concentración de casos y factores de riesgo.

## 🧩 Fuentes de datos
- Archivos Excel alojados en **OneDrive/SharePoint**
- Integración automática para cargar **el archivo más reciente (.xlsx)** desde una carpeta definida (`datafreelance`).

## 🛠️ Tecnologías
- Power BI Desktop
- Power Query (M)
- SharePoint.Contents (conexión a OneDrive/SharePoint)
- Transformaciones avanzadas (unpivot, limpieza, joins, agrupaciones)

## 🔄 Proceso de datos (Power Query)
Principales pasos implementados:
- Conexión a sitio SharePoint personal y detección de biblioteca de documentos.
- Lectura del **Excel más reciente** por `Date modified`.
- Limpieza de caracteres en campos de coordenadas.
- Unpivot progresivo para normalizar:
  - Situación
  - Días
  - Horario
  - Factores de riesgo
- Filtros (solo registros con valores “Sí” en dimensiones relevantes).
- Join con tabla `coordenadas` por `Id` y expansión de `Latitud/Longitud`.
- Eliminación de errores, nulos y duplicados.
- Agrupación por `Id/Comuna/Sector/Vecindario/Tipo de Lugar` para generar texto consolidado:
  - Situación (lista única)
  - Factores (lista única)
  - Días (lista única)
  - Horario (lista única)

> Script M completo disponible en: `powerquery/base_peru_final_query.m`

## 📊 Visualizaciones incluidas
- **Mapa (heatmap)** de casos georreferenciados
- Barras por:
  - Tipo de lugar
  - Días
  - Horario
  - Factores de riesgo
- Tabla “Detalle de casos” con:
  - Comuna, Sector, Vecindario, Tipo de lugar, Situación

## 📷 Capturas
![Vista Principal](screenshots/principal.png)

## 🔗 Demo (Power BI Service)
Public view: (link disponible a solicitud / o versión demo)


## ⚠️ Privacidad
Este repositorio está preparado para **NO exponer datos sensibles** del cliente:


## 👤 Autor
Danny Alejandro – Power BI / Data
