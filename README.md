# ⚡ Automatización de Nómina y Reportes Financieros con Python

## 📌 Descripción del Proyecto
Herramienta avanzada desarrollada en **Python** para automatizar el procesamiento, cruce y formato ejecutivo de reportes de nómina complejos. Su propósito principal es eliminar las horas de trabajo manual repetitivo, reduciendo el margen de error humano y **devolviendo el recurso más valioso: el tiempo libre**.

## 💡 El Reto de Negocio
Los cierres de nómina semanales o quincenales suelen requerir la consolidación de múltiples fuentes de información (archivos de exportación de sistemas y bases de datos de personal por departamento). Cruzar estos datos a mano, calcular totales por sucursal (Zamora, Tijuana, San Quintín), separar liquidaciones y aplicar formato corporativo en Excel toma horas de esfuerzo operativo periódico.

## 🛠️ Solución Implementada
* **Interfaz Interactiva (Tkinter):** Solicita dinámicamente el número de nómina a procesar mediante una ventana emergente intuitiva antes de iniciar el flujo.
* **Arquitectura ETL en Python:** 
  * *Extract:* Carga defensiva de archivos `.xls` y `.xlsx` adaptándose a diferentes motores (`xlrd` / `openpyxl`).
  * *Transform:* Limpieza de registros, normalización de IDs de empleados, cruce de bases de datos mediante llaves comunes y clasificación geográfica automatizada.
  * *Load:* Generación de un libro de Excel estructurado en múltiples pestañas.
* **Diseño y Formato Ejecutivo (OpenPyXL):** Inyección automática de fórmulas de Excel (`SUM`, `SUMIF`, `COUNTIF`), aplicación de colores institucionales en totales, fijación de paneles e formato de moneda estandarizado (`$#,##0.00`).

## 🛠️ Tecnologías y Librerías Utilizadas
* **Python**
* **Pandas** (Manipulación y estructuración de datasets)
* **OpenPyXL** (Estilizado avanzado y creación de fórmulas nativas en Excel)
* **Tkinter** (Interfaz gráfica de usuario y diálogos interactivos)
* **Os / Sys** (Manejo dinámico de rutas locales)

---
*Desarrollado con enfoque de eficiencia operativa y optimización analítica.*
