# sap-se16n-salr-export

Jobs ABAP que exportan variantes **SE16N** y reportes estándar **S_ALR** a **PDF y XLSX iguales a los que se sacan desde SAP GUI**, y los dejan en el servidor y/o los mandan por mail.

Probado en SAP ECC 6.0 EHP6 (SAP_BASIS 731, sin sintaxis 7.40).

## Programas

### ZSE16N_VARIANT_EXPORT
Ejecuta una serie de pasos SE16N (tabla + variante guardada).

- XLSX con el mismo motor que *Exportar > Hoja de cálculo* de la grilla (`CL_SALV_BS_TT_UTIL`).
- PDF con el mismo camino que *Imprimir* (lista ALV a spool + conversión).
- Filtros adicionales por paso:
  - **Creado el** (ERDAT) con un rango de fechas.
  - **Deudores de paso N**: filtra por los deudores (KUNNR) que devolvió un paso anterior.
- Ejemplo: 1) KNA1 por fecha, 2) KNAT con los deudores del paso 1, 3) KNB1 por fecha.

### ZSALR_REPORT_EXPORT
Ejecuta reportes estándar por transacción (resuelve el programa desde TSTC/TSTCP), con variante opcional.

- XLSX: datos y catálogo del ALV (`CL_SALV_BS_RUNTIME_INFO`) con el motor de la exportación de la GUI.
- PDF:
  - ALV: el reporte va directo a spool, como *Imprimir lista ALV*.
  - Lista clásica: se imprime la lista de pantalla (132 columnas) con `WRITE_LIST`, como *Imprimir lista de pantalla*.
- Filtros: deudores creados en el rango (KNA1-ERDAT) y fecha de modificación.
- Ejemplo: S_ALR_87012179 (lista de deudores), S_ALR_87012215 (modif. gestión de créditos), S_ALR_87012182 (modif. de deudores).

### Pantallas

ZSE16N_VARIANT_EXPORT con la variante de job (KNA1 → KNAT → KNB1):

![ZSE16N_VARIANT_EXPORT](docs/zse16n_variant_export.png)

ZSALR_REPORT_EXPORT con los tres reportes S_ALR:

![ZSALR_REPORT_EXPORT](docs/zsalr_report_export.png)

Log del job de ZSALR_REPORT_EXPORT (SM37):

![Log del job](docs/job_log_zsalr.png)

## Salida (ambos)
- Directorio del servidor (AL11). Por defecto propone `DIR_TRANS/tmp`.
- Mail vía `CL_BCS` / SAPconnect: uno solo con todos los adjuntos o uno por paso/reporte.
- Los pasos sin registros no generan archivos ni mail.

## Uso en job
1. Guardar una variante del programa con el rango como **variable de fecha dinámica** (p. ej. *fecha actual - 7, fecha actual + 0*).
2. Crear el job en SM36 con un paso que use esa variante.

## Instalación
Con [abapGit](https://abapgit.org): crear un paquete y hacer *pull* de este repositorio.
