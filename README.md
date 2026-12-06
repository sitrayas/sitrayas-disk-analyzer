# Sitrayas Disk Analyzer

**Advanced Disk Space Management for Linux**

![Version](https://img.shields.io/badge/version-2.0.0-blue)
![Platform](https://img.shields.io/badge/platform-Linux-orange)
![Python](https://img.shields.io/badge/Python-3-green)
![License](https://img.shields.io/badge/license-MIT-yellow)

Sitrayas Disk Analyzer es una aplicación de escritorio para Linux, desarrollada para analizar, administrar y optimizar el espacio de almacenamiento de manera sencilla, eficiente y segura.

Inspirada en las funcionalidades de TreeSize, constituye una alternativa independiente y nativa para Linux.

## Características

- Detección automática de unidades de almacenamiento montadas.
- Análisis detallado del espacio en disco.
- Exploración jerárquica de archivos y carpetas.
- Visualización gráfica del almacenamiento.
- Búsqueda de archivos de gran tamaño.
- Filtrado por nombre, extensión y tamaño.
- Detección de archivos duplicados mediante SHA-256.
- Eliminación segura mediante la papelera.
- Historial de análisis mediante SQLite.
- Comparación del uso del almacenamiento.
- Exportación de informes en PDF, Excel, HTML y CSV.
- Interfaz gráfica en español.
- Compatibilidad con parámetros de línea de comandos.
- Automatización de análisis mediante Cron.
- Funcionamiento sin conexión a Internet.

## Sistemas compatibles

- Ubuntu
- Debian
- Linux Mint
- Otras distribuciones compatibles con las dependencias requeridas.

## Sistemas de archivos

- EXT4
- NTFS
- FAT32
- exFAT
- Volúmenes VeraCrypt montados

## Instalación

Descarga el paquete DEB disponible en la sección Releases y ejecuta:

```bash
sudo apt install ./sitrayas-disk-analyzer_2.0.0_all.deb
```

## Ejecutar la aplicación

```bash
sitrayas-disk-analyzer
```

## Ejecutar desde el código fuente

```bash
sudo apt install python3 python3-tk python3-openpyxl python3-reportlab fonts-dejavu-core libglib2.0-bin util-linux
```

```bash
python3 sitrayas-disk-analyzer-2.py
```

## Tecnologías utilizadas

- Python 3
- Tkinter
- SQLite
- SHA-256
- OpenPyXL
- ReportLab
- HTML
- CSV
- Debian Package System

## Seguridad

La aplicación realiza análisis de almacenamiento sin modificar los archivos. Las operaciones de eliminación de duplicados requieren intervención del usuario.

Se recomienda mantener copias de seguridad de la información importante.

## Estado del proyecto

Proyecto en desarrollo activo. Las contribuciones, sugerencias y reportes de errores son bienvenidos.

## Desarrollador

Pedro Josué Acuña Peña
- Alias: Sitrayas


## Licencia

MIT License.

Copyright © 2026 SitrayasTech.

Proyecto independiente sin afiliación con JAM Software ni TreeSize.
