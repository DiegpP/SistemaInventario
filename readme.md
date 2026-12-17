# StockMaster – Sistema de Automatización de Inventario

Aplicación web para la gestión y automatización de inventario, desarrollada con JavaScript y Google Apps Script, utilizando Google Sheets como sistema de almacenamiento de datos.

## Funcionalidades

- Consulta y visualización de productos.
- Registro de nuevos productos.
- Registro de entradas y salidas de inventario.
- Validación de existencias para evitar stock negativo.
- Historial de movimientos.
- Alertas de stock mínimo.
- Dashboard con indicadores generales.
- Cálculo del valor total del inventario.
- Interfaz web responsive.

## Tecnologías

- JavaScript ES6+
- Google Apps Script
- Google Sheets
- HTML5
- CSS3

## Arquitectura

La aplicación utiliza Google Sheets como fuente de datos y Google Apps Script como backend para procesar las operaciones y proporcionar información a la interfaz web.

La interfaz está construida con HTML, CSS y JavaScript, y se comunica con el backend mediante `google.script.run`.

## Estructura del proyecto

```text
StockMaster/
├── codigo.gs
├── index.html
├── js.html
├── estilos.html
├── README.md
└── .gitignore
```

## Instalación y configuración

1. Crear una hoja de cálculo de Google Sheets.
2. Crear un proyecto de Google Apps Script vinculado a la hoja.
3. Copiar los archivos del proyecto al editor de Apps Script.
4. Configurar las hojas necesarias para productos y movimientos.
5. Implementar la aplicación como una aplicación web desde Apps Script.

## Estado del proyecto

Primera versión funcional. Proyecto desarrollado con fines de aprendizaje y portafolio profesional.

## Autor

Juan Diego Peñata

GitHub: [DiegpP](https://github.com/DiegpP)
